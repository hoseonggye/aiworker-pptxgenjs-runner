"use strict";
const test = require("node:test");
const assert = require("node:assert");
const JSZip = require("jszip");
const PptxGenJS = require("pptxgenjs");
const { patchPptx } = require("../index.js");

/** Deck with a master that declares a title placeholder, as report agent preambles do. */
function newDeck() {
  const pptx = new PptxGenJS();
  pptx.defineLayout({ name: "CUSTOM", width: 13.33, height: 7.5 });
  pptx.layout = "CUSTOM";
  pptx.defineSlideMaster({
    title: "MASTER_0",
    background: { color: "FFFFFF" },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.58, y: 0.24, w: 6.09, h: 0.77 } } },
    ],
  });
  return pptx;
}

async function patchedSlide1(pptx) {
  const raw = await pptx.write({ outputType: "nodebuffer" });
  const out = await patchPptx(raw, "test");
  const zip = await JSZip.loadAsync(out);
  return zip.file("ppt/slides/slide1.xml").async("string");
}

test("Bug 6: an unfilled master placeholder is stripped (no 'Click to add title')", async () => {
  const pptx = newDeck();
  const slide = pptx.addSlide("MASTER_0");
  // Coordinate-positioned title, which is what template layout cloning emits —
  // the master's 'title' placeholder is left unfilled.
  slide.addText("AGS_SKAX", { x: 0.58, y: 3.7, w: 5.9, h: 1.22, fontSize: 60, bold: true });

  const xml = await patchedSlide1(pptx);
  assert.ok(!/<p:ph[\s>/]/.test(xml), `expected no placeholder shape, got:\n${xml}`);
  // The real text box must survive — exactly one shape left, with its text.
  assert.strictEqual((xml.match(/<p:sp>/g) || []).length, 1, "the coordinate text box must be kept");
  assert.ok(xml.includes("AGS_SKAX"), "slide text must be intact");
});

test("Bug 6: a filled placeholder is kept with its master-inherited geometry", async () => {
  const pptx = newDeck();
  const slide = pptx.addSlide("MASTER_0");
  slide.addText("Filled Title", { placeholder: "title", fontSize: 40, bold: true });

  const xml = await patchedSlide1(pptx);
  assert.ok(/<p:ph[^>]*type="title"/.test(xml), "filled placeholder must be kept");
  assert.ok(xml.includes("Filled Title"), "placeholder text must be intact");
  // Geometry comes from the master: x 0.58" -> 530352 EMU, y 0.24" -> 219456 EMU.
  assert.ok(
    /<a:off x="530352" y="219456"\/>/.test(xml),
    `filled placeholder must keep master x/y, got:\n${xml}`
  );
});

test("Bug 6: a whitespace-only placeholder is stripped too", async () => {
  const pptx = newDeck();
  const slide = pptx.addSlide("MASTER_0");
  slide.addText("   ", { placeholder: "title", fontSize: 40 });

  const xml = await patchedSlide1(pptx);
  assert.ok(!/<p:ph[\s>/]/.test(xml), `whitespace-only placeholder should be stripped:\n${xml}`);
});
