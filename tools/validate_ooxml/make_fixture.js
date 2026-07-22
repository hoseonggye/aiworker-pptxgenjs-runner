"use strict";
// Generates a representative deck (multi-run highlighted text + a shadowed shape)
// for the raw-XSD CI gate. Usage: node make_fixture.js <outPath.pptx>
const PptxGenJS = require("pptxgenjs");

const out = process.argv[2] || "deck.pptx";
const pptx = new PptxGenJS();
const slide = pptx.addSlide();
slide.addText(
  [
    { text: "plain text ", options: { color: "888888" } },
    { text: "highlighted phrase", options: { bold: true, color: "FF0000" } },
    { text: " plain text.", options: { color: "888888" } },
  ],
  { x: 1, y: 1, w: 8, h: 1, align: "left" }
);
slide.addShape("rect", {
  x: 1, y: 3, w: 3, h: 1,
  fill: { color: "4472C4" },
  shadow: { type: "outer", angle: 45, blur: 3, offset: 3, color: "000000", opacity: 0.4 },
});
pptx.writeFile({ fileName: out }).then(() => console.log("wrote", out));
