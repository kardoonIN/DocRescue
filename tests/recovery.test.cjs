const {test,before,after}=require("node:test");
const assert=require("node:assert/strict");
const {chromium}=require("playwright");
const {pathToFileURL}=require("node:url");
const {resolve}=require("node:path");
const fs=require("node:fs");
const zlib=require("node:zlib");
const ns="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const xml=text=>'<w:document xmlns:w="'+ns+'"><w:body><w:p><w:r><w:t>'+text+'</w:t></w:r></w:p></w:body></w:document>';
function part(text,name="word/document.xml",method=8,flags=0) {
  const h=Buffer.alloc(30),raw=Buffer.from(text);
  const data=method===8?zlib.deflateRawSync(raw):raw;
  h.writeUInt32LE(0x04034b50);
  h.writeUInt16LE(20,4);
  h.writeUInt16LE(flags,6);
  h.writeUInt16LE(method,8);
  h.writeUInt32LE(zlib.crc32(raw),14);
  h.writeUInt32LE(data.length,18);
  h.writeUInt32LE(raw.length,22);
  h.writeUInt16LE(name.length,26);
  return Buffer.concat([h,Buffer.from(name),data]);
}
// Add a central directory to one local record for a recovery without warnings.
function indexed(record){
  const name=record.subarray(30,30+record.readUInt16LE(26));
  const entry=Buffer.alloc(46+name.length),end=Buffer.alloc(22);
  entry.writeUInt32LE(0x02014b50);
  entry.writeUInt16LE(20,4);
  record.copy(entry,6,4,30);
  name.copy(entry,46);
  end.writeUInt32LE(0x06054b50);
  end.writeUInt16LE(1,8);
  end.writeUInt16LE(1,10);
  end.writeUInt32LE(entry.length,12);
  end.writeUInt32LE(record.length,16);
  return Buffer.concat([record,entry,end]);
}
let browser,page;
const network=[];
before(async()=>{
  browser=await chromium.launch(process.env.EDGE ? {channel:"msedge"} : {});
  page=await browser.newPage();
  page.on("request",req=>{if(!req.url().startsWith("file:")) network.push(req.url())});
  page.setDefaultTimeout(4000);
});
after(async()=>{await browser?.close();assert.deepEqual(network,[])});
const load=()=>page.goto(pathToFileURL(resolve("index.html")).href);
async function read(buffer,ok=true,name="sample.docx"){
  await load();
  await page.setInputFiles("#file",{name,mimeType:"application/octet-stream",buffer});
  await page.waitForFunction(()=>!busy);
  assert.equal(await page.isVisible("#result"),ok,await page.textContent("#status"));
  return page.textContent(ok?"#preview":"#status");
}
test("multiple dropped files stay unread and a single drop still works",async()=>{
  await load();
  await page.evaluate(()=>{
    const read=File.prototype.arrayBuffer;
    window.reads=[];
    File.prototype.arrayBuffer=function(){window.reads.push(this.name);return read.call(this)};
  });
  const dropFiles=names=>page.evaluate(({names,bytes})=>{
    const dataTransfer=new DataTransfer();
    for(const name of names) dataTransfer.items.add(new File([new Uint8Array(bytes)],name));
    document.getElementById("drop").dispatchEvent(new DragEvent("drop",{dataTransfer}));
  },{names,bytes:[...part(xml("Recovered"))]});
  await dropFiles(["one.docx","two.docx"]);
  assert.deepEqual(await page.evaluate(()=>window.reads),[]);
  assert.match(await page.textContent("#status"),/choose one file/i);
  assert.equal(await page.isEnabled("#choose"),true);
  assert.equal(await page.isVisible("#result"),false);
  await dropFiles(["single.docx"]);
  await page.waitForFunction(()=>!busy);
  assert.deepEqual(await page.evaluate(()=>window.reads),["single.docx"]);
  assert.equal(await page.textContent("#preview"),"Recovered");
  assert.equal(await page.textContent("#status"),"");
});
test("raw deflate, Unicode, escaping and tabs without a directory", async()=>{
  assert.equal(await read(part(xml("नमस्ते &amp; &lt;script&gt;</w:t><w:tab/><w:t>🌿"))),"नमस्ते & <script>\t🌿");
  assert.match(await page.textContent("#report"),/checksum matched/);
});
test("counts Unicode code points and singular character in report and download",async()=>{
  for (const [text,expected] of [["🌿","1 character"],["A🌿","2 characters"],["abc","3 characters"]]){
    assert.equal(await read(part(xml(text))),text);
    const report=await page.textContent("#report");
    assert.match(report,new RegExp("word/document\\.xml · "+expected+" · checksum matched"));
    const download=page.waitForEvent("download");
    await page.click("#log");
    assert.equal(fs.readFileSync(await (await download).path(),"utf8"),report);
  }
});
test("UTF-16 Word XML with either byte order keeps Unicode and checksum",async()=>{
  const source=Buffer.from("\ufeff"+xml("नमस्ते 🌿"),"utf16le");
  for(const data of [source,Buffer.from(source).swap16()]){
    assert.equal(await read(part(data)),"नमस्ते 🌿");
    assert.match(await page.textContent("#report"),/checksum matched/);
  }
});
test("stored XML, multiple parts and unrelated entries",async()=>{
  const value=await read(Buffer.concat([part(xml("private"),"../word/document.xml"),part(xml("Title"),"word/header1.xml"),part(xml("Body"),undefined,0)]));
  assert.match(value,/Body[\s\S]*Title/);
  assert.doesNotMatch(value,/private/);
});
test("truncated XML preserves completed paragraphs",async()=>{
  assert.equal(await read(part(xml("saved").slice(0,-12))),"saved");
  assert.match(await page.textContent("#report"),/partial/);
});
test("checksum mismatch",async()=>{
  const data=part(xml("test"));
  data.writeUInt32LE(0,14);
  await read(data);
  assert.match(await page.textContent("#report"),/review needed/);
});
test("damaged main part does not hide intact footer",async()=>{
  const data=Buffer.concat([part("broken"),part(xml("footer"),"word/footer1.xml")]);
  const expected="— word/footer1.xml —\nfooter";
  assert.equal(await read(data),expected);
  const download=page.waitForEvent("download");
  await page.click("#save");
  assert.equal(fs.readFileSync(await (await download).path(),"utf8"),expected);
  assert.match(await page.textContent("#report"),/Main document unavailable/);
});
test("a lone Word header or note keeps its source, but the body stays plain",async()=>{
  for(const name of ["word/header2.xml","word/footnotes.xml","word/endnotes.xml"]){
    assert.equal(await read(part(xml("Garden"),name)),"— "+name+" —\nGarden");
  }
  assert.equal(await read(part(xml("Garden"))),"Garden");
});
test("rejects encryption, empty input, DTD, oversized XML, other formats",async()=>{
  assert.match(await read(part(xml("hidden"),undefined,0,1),false),/encrypted/);
  await read(Buffer.alloc(0),false);
  assert.match(await read(part("<!DOCTYPE x>"+xml("x")),false),/Unsupported/);
  assert.match(await read(part(xml("a".repeat(13*1024*1024))),false),/limit/);
  await read(part(xml("x")),false,"bad.doc");
});
test("download names use the current document after reset",async()=>{
  await load();
  for(const [name,base] of [["notes.v2.DOCX","notes.v2"],["re:port?.docx","report"],["....docx","DocRescue"],["new.docx","new"]]){
    await page.setInputFiles("#file",{name,mimeType:"application/octet-stream",buffer:part(xml("Text"))});
    await page.waitForSelector("#preview");
    for(const [button,suffix] of [["save","recovered"],["log","report"]]){
      const download=page.waitForEvent("download");
      await page.click("#"+button);
      assert.equal((await download).suggestedFilename(),base+"-"+suffix+".txt");
    }
    await page.click("#reset");
    assert.equal(await page.textContent("#filename"),"");
  }
});
test("Start over describes recovery at focus without announcing document details",async()=>{
  await load();
  const reset=page.getByRole("button",{name:"← Start over",exact:true});
  await page.evaluate(()=>{
    const button=document.getElementById("reset");
    button.addEventListener("focus",()=>{
      window.summaryAtFocus=document.getElementById(button.getAttribute("aria-describedby"))?.textContent;
    });
  });
  async function check(expected){
    await page.waitForSelector("#reset:focus");
    assert.equal(await reset.count(),1);
    assert.equal(await page.evaluate(()=>window.summaryAtFocus),expected);
    await reset.click();
    assert.equal(await page.textContent("#summary"),"");
  }
  await page.click("#demo");
  await check("Recovered 1 part. Review needed.");
  const clean=part(xml("Blue kite"));
  const choose=buffer=>page.setInputFiles("#file",{name:"kite.docx",mimeType:"application/octet-stream",buffer});
  await choose(indexed(clean));
  await check("Recovered 1 part.");
  await choose(Buffer.concat([clean,part(xml("Tail"),"word/footer1.xml")]));
  await check("Recovered 2 parts. Review needed.");
});
test("sample, both downloads, reset and mobile width",async()=>{
  await page.setViewportSize({width:375,height:780});
  await load();
  await page.click("#demo");
  await page.waitForSelector("#preview");
  assert.equal(await page.evaluate(()=>document.body.scrollWidth<=innerWidth),true);
  for (const [button,target] of [["save","preview"],["log","report"]]){
    const download=page.waitForEvent("download");
    await page.click("#"+button);
    assert.equal(fs.readFileSync(await (await download).path(),"utf8"),await page.textContent("#"+target));
  }
  await page.click("#reset");
  assert.equal(await page.textContent("#preview"),"");
});
const draw="http://schemas.openxmlformats.org/drawingml/2006/main";
const slide=s=>'<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="'+draw+'"><a:p><a:r><a:t>'+s+'</a:t></a:r></a:p></p:sld>';
const od=s=>'<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body>'+s+'</office:body></office:document-content>';
test("PPTX sorts numerically, excludes notes and salvages broken slides",async()=>{
  const input=Buffer.concat([
    part(slide("last"),"ppt/slides/slide10.xml"),
    part(slide("private note"),"ppt/notesSlides/notesSlide1.xml"),
    part(slide("first").slice(0,-8),"ppt/slides/slide2.xml"),
    part("corrupt","ppt/slides/slide3.xml")
  ]);
  const value=await read(input,true,"sample.PPTX");
  assert.match(value,/first[\s\S]*last/);
  assert.doesNotMatch(value,/private note/);
  assert.match(await page.textContent("#report"),/slide3.xml.*Missing/);
});
test("single surviving PPTX slide keeps its part label in preview and download",async()=>{
  const value=await read(part(slide("Garden"),"ppt/slides/slide7.xml"),true,"sample.pptx");
  assert.equal(value,"— ppt/slides/slide7.xml —\nGarden");
  const download=page.waitForEvent("download");
  await page.click("#save");
  assert.equal(fs.readFileSync(await (await download).path(),"utf8"),"— ppt/slides/slide7.xml —\nGarden");
});
test("ODT preserves headings, spans, repeated spaces and tabs",async()=>{
  const data=od('<text:h>Title</text:h><text:p>A<text:s text:c="3"/><text:span>B</text:span><text:tab/>C<text:line-break/>D</text:p>');
  assert.equal(await read(part(data,"content.xml"),true,"sample.odt"),"Title\nA   B\tC\nD");
});
for (const ext of ["odt","odp"]) {
  test(ext+" keeps reviewer notes out of partial recovery and downloads",async()=>{
    const inline="<text:p>Before<office:annotation><text:p>Reviewer note</text:p></office:annotation>After</text:p>";
    const note='<o:annotation xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0"><text:h>Review title</text:h></o:annotation>';
    const tail="<office:annotation><text:p>Private</text:p>";
    const data=od(inline+note+"<text:h>Next</text:h>"+tail).split("</office:body>")[0];
    const expected="BeforeAfter\nNext";
    assert.equal(await read(part(data,"content.xml"),true,"sample."+ext),expected);
    assert.match(await page.textContent("#report"),/review needed/);
    const download=page.waitForEvent("download");
    await page.click("#save");
    assert.equal(fs.readFileSync(await (await download).path(),"utf8"),expected);
  });
  test(ext+" excludes annotation paragraphs and headings from the preview and download",async()=>{
    const inline="<text:p>Before<office:annotation><text:p>Reviewer note</text:p></office:annotation>After</text:p>";
    const note='<o:annotation xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0"><text:h>Review title</text:h><text:p>More notes</text:p></o:annotation>';
    for (const [body,expected] of [[inline,"BeforeAfter"],[inline+note+"<text:p>Next</text:p>","BeforeAfter\nNext"]]) {
      assert.equal(await read(part(od(body),"content.xml"),true,"sample."+ext),expected);
      const download=page.waitForEvent("download");
      await page.click("#save");
      assert.equal(fs.readFileSync(await (await download).path(),"utf8"),expected);
    }
  });
}
test("partial ODT ignores annotation markers in comments and CDATA",async()=>{
  const body="<office:annotation/><text:p>Keep</text:p><office:annotation>"+
    "<!-- </office:annotation> --><![CDATA[</office:annotation>]]>"+
    "<text:p>Private</text:p></office:annotation><text:p>Next</text:p><text:p>lost";
  const data=od(body).split("</office:body>")[0];
  assert.equal(await read(part(data,"content.xml"),true,"sample.odt"),"Keep\nNext");
});
test("ODT keeps headings and paragraphs in order before an unfinished heading",async()=>{
  const data=od("<text:h>Title</text:h><text:p>Body</text:p><text:h>lost").split("</office:body>")[0];
  assert.equal(await read(part(data,"content.xml"),true,"sample.odt"),"Title\nBody");
  assert.match(await page.textContent("#report"),/review needed/);
});
test("ODP keeps a complete heading before a truncated paragraph",async()=>{
  const data=od("<text:h>Title</text:h><text:p>lost").split("</office:body>")[0];
  assert.equal(await read(part(data,"content.xml"),true,"sample.odp"),"Title");
  assert.match(await page.textContent("#report"),/review needed/);
});
test("ODP retains complete paragraphs before XML damage",async()=>{
  const data=od("<text:p>Safe</text:p><text:p>lost").split("</office:body>")[0];
  assert.equal(await read(part(data,"content.xml"),true,"sample.odp"),"Safe");
  assert.match(await page.textContent("#report"),/review needed/);
});
test("ODF space expansion is bounded and Word paths are excluded",async()=>{
  const data=od('<text:p><text:s text:c="9999999999"/></text:p>');
  assert.match(await read(part(data,"content.xml"),false,"sample.odt"),/excessive/);
  await read(part(xml("wrong")),false,"sample.pptx");
});
