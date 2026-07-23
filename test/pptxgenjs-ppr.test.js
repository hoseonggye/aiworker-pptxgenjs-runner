"use strict";
const test = require("node:test");
const assert = require("node:assert");
const JSZip = require("jszip");
const PptxGenJS = require("pptxgenjs");

test("Bug 1: multi-run paragraph (no breakLine) emits <=1 <a:pPr> per <a:p>", async () => {
  const pptx = new PptxGenJS();
  const slide = pptx.addSlide();
  slide.addText(
    [
      { text: "plain text ", options: { color: "888888" } },
      { text: "highlighted phrase", options: { bold: true, color: "FF0000" } },
      { text: " plain text.", options: { color: "888888" } },
    ],
    { x: 1, y: 1, w: 8, h: 1, align: "left" } // align makes pPr non-empty -> exposes the dup
  );
  const buf = await pptx.write({ outputType: "nodebuffer" });
  const zip = await JSZip.loadAsync(buf);
  const xml = await zip.file("ppt/slides/slide1.xml").async("string");

  const paras = xml.match(/<a:p>[\s\S]*?<\/a:p>/g) || [];
  assert.ok(paras.length > 0, "at least one <a:p> present");
  for (const p of paras) {
    const count = (p.match(/<a:pPr[\s>/]/g) || []).length;
    assert.ok(count <= 1, `paragraph has ${count} <a:pPr> (expected <=1):\n${p}`);
  }
  // Properties-preserved guard: the single hoisted <a:pPr> must retain the
  // paragraph's align, so a regression that DROPS properties (0 pPr) is caught
  // too — not only the duplication case.
  assert.ok(/<a:pPr[^>]*algn="l"/.test(xml), 'expected the hoisted <a:pPr> to retain algn="l"');
});
