"use strict";
const MAX_FILE = 64 * 1024 * 1024;
const MAX_XML = 12 * 1024 * 1024;
const decoder = new TextDecoder();
const word = /^word\/(document|header\d+|footer\d+|footnotes|endnotes)\.xml$/;
const namespaces = new Set([
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  "http://purl.oclc.org/ooxml/wordprocessingml/main"
]);

// Size hints for streaming writers that leave compressed sizes out of local headers.
function directory(view) {
  const sizes = new Map();
  const u32 = i => view.getUint32(i, true);
  const u16 = i => view.getUint16(i, true);
  for (let i = view.byteLength - 22; i >= Math.max(0, view.byteLength - 65557); i--) {
    if (u32(i) !== 0x06054b50) continue;
    let p = u32(i + 16);
    for (let n = 0; n < u16(i + 10) && p + 46 <= i && u32(p) === 0x02014b50; n++) {
      sizes.set(u32(p + 42), {size: u32(p + 20), crc: u32(p + 16)});
      p += 46 + u16(p + 28) + u16(p + 30) + u16(p + 32);
    }
    return sizes;
  }
  return null;
}

function crc32(bytes) {
  let value = -1;
  for (const byte of bytes) {
    value ^= byte;
    for (let n = 0; n < 8; n++) value = (value >>> 1) ^ ((value & 1) ? 0xedb88320 : 0);
  }
  return (~value) >>> 0;
}

async function inflate(bytes, budget) {
  const reader = new Blob([bytes]).stream()
    .pipeThrough(new DecompressionStream("deflate-raw")).getReader();
  const chunks = [];
  let size = 0, complete = true;
  try {
    while (true) {
      const {done, value} = await reader.read();
      if (done) break;
      size += value.length;
      if (size > budget) {
        await reader.cancel();
        return null;
      }
      chunks.push(value);
    }
  } catch {
    complete = false;
  }
  const data = new Uint8Array(size);
  let offset = 0;
  for (const chunk of chunks) {
    data.set(chunk, offset);
    offset += chunk.length;
  }
  return {data, complete};
}

const drawing = new Set([
  "http://schemas.openxmlformats.org/drawingml/2006/main",
  "http://purl.oclc.org/ooxml/drawingml/main"
]);
const odText = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
const odOffice = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
const formats = {
  docx: {path: word, root: /<(?:[\w.-]+:)?(?:document|hdr|ftr|footnotes|endnotes)\b[^>]*>/},
  pptx: {path: /^ppt\/slides\/slide\d+\.xml$/, root: /<(?:[\w.-]+:)?sld\b[^>]*>/},
  odt: {path: /^content\.xml$/, root: /<(?:[\w.-]+:)?document-content\b[^>]*>/},
  odp: {path: /^content\.xml$/, root: /<(?:[\w.-]+:)?document-content\b[^>]*>/}
};

function openDocumentText(doc) {
  const out = [];
  let extraSpaces = 0;
  const isAnnotation = node => node.namespaceURI === odOffice && node.localName === "annotation";
  // An annotation can contain paragraphs of its own. Prune it in both walks.
  const nodes = doc.createTreeWalker(doc, NodeFilter.SHOW_ELEMENT, {
    acceptNode: node => isAnnotation(node) ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT
  });
  while (nodes.nextNode()) {
    const el = nodes.currentNode;
    if (el.namespaceURI !== odText || !["p","h"].includes(el.localName)) continue;
    out.push("\n");
    const children = doc.createTreeWalker(el, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT |
      NodeFilter.SHOW_CDATA_SECTION, {
      acceptNode(node) {
        if (node.nodeType !== 1) return NodeFilter.FILTER_ACCEPT;
        if (isAnnotation(node)) return NodeFilter.FILTER_REJECT;
        if (node.namespaceURI === odText && ["p","h"].includes(node.localName)) return NodeFilter.FILTER_REJECT;
        return NodeFilter.FILTER_ACCEPT;
      }
    });
    while (children.nextNode()) {
      const node = children.currentNode;
      if (node.nodeType !== 1) { out.push(node.data); continue; }
      if (node.namespaceURI !== odText) continue;
      if (node.localName === "tab") out.push("\t");
      if (node.localName === "line-break") out.push("\n");
      if (node.localName === "s") {
        const count = Number(node.getAttributeNS(odText,"c") ?? 1);
        if (!Number.isSafeInteger(count) || count < 1 || (extraSpaces += count) > 1000000)
          throw Error("Invalid or excessive space count");
        out.push(" ".repeat(count));
      }
    }
  }
  return out.join("").slice(1);
}

function decodeXml(bytes) {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder("utf-16le").decode(bytes);
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder("utf-16be").decode(bytes);
  return decoder.decode(bytes);
}

function extract(xml, format) {
  if (/<!DOCTYPE|<!ENTITY/i.test(xml)) throw Error("Unsupported XML declarations");
  if ((xml.match(/</g) || []).length > 500000) throw Error("Too many XML elements");
  const parser = new DOMParser();
  const parse = s => parser.parseFromString(s, "application/xml");
  let doc = parse(xml);
  const partial = !!doc.querySelector("parsererror");
  if (partial) {
    // Keep complete blocks and retain the original namespace declarations.
    const opening = xml.match(formats[format].root);
    if (!opening) throw Error("Missing XML root");
    const paragraphs = [];
    let start = -1;
    const od = format === "odt" || format === "odp";
    // Keep annotation boundaries while finding blocks. Otherwise an inner
    // reviewer paragraph can replace its enclosing body paragraph.
    const tags = od
      ? /<!--[\s\S]*?(?:-->|$)|<!\[CDATA\[[\s\S]*?(?:\]\]>|$)|<\?[\s\S]*?(?:\?>|$)|<(\/?)(?:[^\s<>\/:]+:)?(annotation|p|h)(?=[\s/>])(?:[^<>"']|"[^"]*"|'[^']*')*>/g
      : /<([/]?)(?:[\w.-]+:)?p(?=[\s>])/g;
    let annotationDepth = 0;
    for (const tag of xml.matchAll(tags)) {
      if (od) {
        if (!tag[2] || tag[0].endsWith("/>")) continue;
        if (tag[2] === "annotation") {
          if (!tag[1]) annotationDepth++;
          else if (annotationDepth) annotationDepth--;
          continue;
        }
        if (annotationDepth) continue;
      }
      if (!tag[1]) start = tag.index;
      else if (start >= 0) {
        const end = xml.indexOf(">", tag.index);
        if (end < 0) break;
        paragraphs.push(xml.slice(start, end + 1));
        start = -1;
      }
    }
    if (!paragraphs.length) throw Error("No complete paragraphs");
    const root = opening[0].split(/[\s>]/)[0].slice(1);
    doc = parse(opening[0] + paragraphs.join("") + "</" + root + ">");
    if (doc.querySelector("parsererror")) throw Error("Broken paragraph markup");
  }
  if (format === "odt" || format === "odp") return {text: openDocumentText(doc), partial};
  const allowed = format === "pptx" ? drawing : namespaces;
  const out = [];
  const walker = doc.createTreeWalker(doc, NodeFilter.SHOW_ELEMENT);
  while (walker.nextNode()) {
    const el = walker.currentNode;
    if (!allowed.has(el.namespaceURI)) continue;
    switch (el.localName) {
      case "p": out.push("\n"); break;
      case "t": for (const child of el.childNodes) {
        if (child.nodeType === 3 || child.nodeType === 4) out.push(child.data);
      } break;
      case "tab": out.push("\t"); break;
      case "br": case "cr": out.push("\n"); break;
      case "noBreakHyphen": out.push("\u2011"); break;
    }
  }
  return {text: out.join("").replace(/^\n/, ""), partial};
}

async function recover(buffer, format = "docx") {
  if (buffer.byteLength > MAX_FILE) throw Error("Choose a file up to 64 MiB.");
  const view = new DataView(buffer), bytes = new Uint8Array(buffer);
  const sizes = directory(view);
  const notes = [], parts = [], seen = new Set();
  if (!sizes) notes.push("ZIP index missing. Scanned local file records.");
  let budget = MAX_XML, attempts = 0;
  for (let i = 0; i + 30 <= bytes.length; i++) {
    if (bytes[i] !== 80 || view.getUint32(i, true) !== 0x04034b50) continue;
    const u16 = n => view.getUint16(i + n, true);
    const u32 = n => view.getUint32(i + n, true);
    if (u16(26) > 80) continue;
    const name = decoder.decode(bytes.subarray(i + 30, i + 30 + u16(26)));
    if (!formats[format].path.test(name) || seen.has(name)) continue;
    if (++attempts > 64 || budget <= 0) { notes.push("Recovery limit reached."); break; }
    const start = i + 30 + u16(26) + u16(28);
    const entry = sizes?.get(i);
    const size = entry?.size || u32(18);
    if (u16(6) & 1) { notes.push(name + ": encrypted"); continue; }
    if (![0, 8].includes(u16(8)) || !size || start >= bytes.length) {
      notes.push(name + ": unsupported compression or missing size"); continue;
    }
    const input = bytes.subarray(start, start + size);
    try {
      const result = u16(8) === 0 ? {data: input, complete: true} : await inflate(input, budget);
      if (!result || result.data.length > budget) { notes.push("XML size limit reached."); break; }
      budget -= result.data.length;
      const {text, partial} = extract(decodeXml(result.data), format);
      if (!text.trim()) throw Error("No readable text");
      const verified = result.complete && input.length === size &&
        crc32(result.data) === (entry?.crc ?? u32(14));
      if (!verified || partial) notes.push(name + ": partial or checksum mismatch. Check the text.");
      parts.push({name, text, verified: verified && !partial});
      seen.add(name);
    } catch (err) { notes.push(name + ": " + err.message); }
  }
  if (format === "docx" && !seen.has("word/document.xml")) notes.push("Main document unavailable.");
  parts.sort((a,b) => a.name.localeCompare(b.name, "en", {numeric:true}));
  if (format === "pptx" && parts.length) {
    notes.push("Slides are listed by file number. Presentation order may differ.");
  }
  return {parts, notes};
}
