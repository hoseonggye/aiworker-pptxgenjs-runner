"use strict";
const test = require("node:test");
const assert = require("node:assert");
const JSZip = require("jszip");
const { patchPptx } = require("../index.js");

// Build a minimal .pptx zip containing one slide whose shape has an outerShdw
// with the given `dir` value. Only ppt/slides/slide1.xml matters for the dir clamp.
async function deckWithDir(dirVal) {
  const zip = new JSZip();
  const slide =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"' +
    ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
    "<p:cSld><p:spTree><p:sp><p:spPr><a:effectLst>" +
    `<a:outerShdw blurRad="50000" dist="38000" dir="${dirVal}" rotWithShape="0">` +
    '<a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr>' +
    "</a:outerShdw></a:effectLst></p:spPr></p:sp></p:spTree></p:cSld></p:sld>";
  zip.file("ppt/slides/slide1.xml", slide);
  return zip.generateAsync({ type: "nodebuffer" });
}

async function readSlide1(buf) {
  const zip = await JSZip.loadAsync(buf);
  return zip.file("ppt/slides/slide1.xml").async("string");
}

test("Bug 2: dir at the exclusive max 21600000 is wrapped to 0", async () => {
  const out = await patchPptx(await deckWithDir(21600000), "test");
  const m = (await readSlide1(out)).match(/dir="(\d+)"/);
  assert.ok(m, "dir attribute present");
  assert.ok(Number(m[1]) < 21600000, `dir must be < 21600000, got ${m[1]}`);
  assert.strictEqual(m[1], "0");
});

test("Bug 2: dir overflow 21700000 wraps to 100000", async () => {
  const out = await patchPptx(await deckWithDir(21700000), "test");
  const m = (await readSlide1(out)).match(/dir="(\d+)"/);
  assert.strictEqual(m[1], "100000");
});

test("Bug 2: a valid dir (2700000) is left untouched", async () => {
  const out = await patchPptx(await deckWithDir(2700000), "test");
  const m = (await readSlide1(out)).match(/dir="(\d+)"/);
  assert.strictEqual(m[1], "2700000");
});
