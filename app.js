"use strict";
const byId = id => document.getElementById(id);
const file = byId("file"), drop = byId("drop");
let busy = false;
function download(content, suffix) {
  const link = document.createElement("a");
  link.href = URL.createObjectURL(new Blob([content], {type:"text/plain;charset=utf-8"}));
  const base = byId("filename").textContent.replace(/\.[^.]+$/, "")
    .replace(/[<>:"/\\|?*\x00-\x1f\u202a-\u202e\u2066-\u2069]/g, "").replace(/^[. ]+|[. ]+$/g, "");
  link.download = (base || "DocRescue") + "-" + suffix + ".txt";
  link.click();
  setTimeout(() => URL.revokeObjectURL(link.href), 10000);
}
function countCodePoints(text) {
  let count = 0;
  for (const _ of text) count++;
  return count;
}
async function openFile(f) {
  if (!f || busy) return;
  busy = true;
  byId("status").textContent = "Reading locally…";
  try {
    const format = f.name.split(".").pop().toLowerCase();
    if (!Object.hasOwn(formats, format) || f.size > MAX_FILE)
      throw Error("Choose a DOCX, PPTX, ODT or ODP file up to 64 MiB.");
    const {parts,notes} = await recover(await f.arrayBuffer(), format);
    if (!parts.length) throw Error("No readable text found. Try another copy.\n" + notes.join("\n"));
    byId("filename").textContent = f.name;
    byId("report").textContent = [
      ...parts.map(p => {
        const count = countCodePoints(p.text);
        return p.name + " · " + count.toLocaleString() +
          (count === 1 ? " character · " : " characters · ") + (p.verified ? "checksum matched" : "review needed");
      }),
      ...notes
    ].join("\n");
    const showSource = parts.length > 1 || format === "pptx" ||
      (format === "docx" && parts[0].name !== "word/document.xml");
    byId("preview").textContent = parts.map(p =>
      showSource ? "— " + p.name + " —\n" + p.text : p.text).join("\n\n");
    const review = notes.length > 0 || parts.some(p => !p.verified);
    byId("summary").textContent = "Recovered " + parts.length + (parts.length === 1 ? " part." : " parts.") +
      (review ? " Review needed." : "");
    byId("status").textContent = "";
    byId("intro").hidden = true;
    byId("result").hidden = false;
    byId("reset").focus();
  } catch (err) {
    byId("status").textContent = err.message;
  } finally { busy = false; file.value = ""; }
}
byId("choose").onclick = () => file.click();
file.onchange = () => openFile(file.files[0]);
document.ondragover = e => e.preventDefault();
document.ondrop = e => e.preventDefault();
drop.ondragover = () => drop.classList.add("active");
drop.ondragleave = () => drop.classList.remove("active");
drop.ondrop = e => {
  drop.classList.remove("active");
  if (e.dataTransfer.files.length > 1) {
    byId("status").textContent = "Please choose one file at a time.";
    return;
  }
  openFile(e.dataTransfer.files[0]);
};
byId("save").onclick = () => download(byId("preview").textContent,"recovered");
byId("log").onclick = () => download(byId("report").textContent,"report");
byId("reset").onclick = () => {
  for (const id of ["report","preview","filename","summary"]) byId(id).textContent = "";
  byId("result").hidden = true;
  byId("intro").hidden = false;
  byId("choose").focus();
};
// Deliberately omit the ZIP directory and truncate the last paragraph.
byId("demo").onclick = () => {
  const encode = s => new TextEncoder().encode(s);
  const name = encode("word/document.xml");
  const data = encode('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Community garden · Saturday</w:t></w:r></w:p><w:p><w:r><w:t>Meet at the library at 10 am. Bring seeds and gloves.</w:t></w:r></w:p><w:p><w:r>');
  const h = new DataView(new ArrayBuffer(30));
  h.setUint32(0,0x04034b50,true);
  h.setUint32(18,data.length+50,true);
  h.setUint16(26,name.length,true);
  openFile(new File([h,name,data],"Garden notes (sample).docx"));
};
