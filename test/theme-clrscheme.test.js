"use strict";
// pptxgenjs hard-coded the Office clrScheme into ppt/theme/theme1.xml. Template SVG
// graphics carry MsftOfcThm_* CSS classes that PowerPoint re-colors from the LIVE
// clrScheme, so the export showed Office accents while the LibreOffice-rendered
// preview showed the hex baked into the SVG. patches/pptxgenjs+4.0.1.patch teaches
// makeXmlTheme() to honor pptx.theme.clrScheme; these guard that.
const test = require("node:test");
const assert = require("node:assert");
const JSZip = require("jszip");
const PptxGenJS = require("pptxgenjs");

const SLOTS = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3",
  "accent4", "accent5", "accent6", "hlink", "folHlink"];

async function themeXml(configure) {
  const pptx = new PptxGenJS();
  if (configure) configure(pptx);
  pptx.addSlide().addText("x", { x: 1, y: 1, w: 2, h: 1 });
  const zip = await JSZip.loadAsync(await pptx.write({ outputType: "nodebuffer" }));
  return zip.file("ppt/theme/theme1.xml").async("string");
}

function slotValue(xml, slot) {
  const m = xml.match(new RegExp(`<a:${slot}>\\s*<a:(?:srgbClr|sysClr)[^>]*?(?:val|lastClr)="([0-9A-Fa-f]{6})"`));
  return m && m[1].toUpperCase();
}

test("clrScheme override lands in theme1.xml", async () => {
  // "Custom 74" — the palette from the template that surfaced this bug.
  const xml = await themeXml((pptx) => {
    pptx.theme = {
      clrScheme: {
        dk2: "F8F0E3", accent1: "224E7F", accent2: "385E88", accent3: "AA2070",
        accent4: "EC008C", accent5: "582156", accent6: "958EA2",
      },
    };
  });

  assert.strictEqual(slotValue(xml, "accent4"), "EC008C", "accent4 must be the template pink, not Office FFC000");
  assert.strictEqual(slotValue(xml, "accent3"), "AA2070");
  assert.strictEqual(slotValue(xml, "dk2"), "F8F0E3");
  // Unspecified slots keep the Office default rather than vanishing.
  assert.strictEqual(slotValue(xml, "hlink"), "0563C1");
  assert.ok(!/FFC000/.test(xml), "no Office accent4 should survive anywhere in the theme");
});

// Stock pptxgenjs 4.0.1's clrScheme, verbatim. A deck that passes no clrScheme must
// serialize to exactly this — the fix must not touch the path it isn't fixing
// (freemode/template-less decks), including the sysClr form for dk1/lt1.
const STOCK_CLR_SCHEME =
  '<a:clrScheme name="Office">' +
  '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>' +
  '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>' +
  '<a:dk2><a:srgbClr val="44546A"/></a:dk2>' +
  '<a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>' +
  '<a:accent1><a:srgbClr val="4472C4"/></a:accent1>' +
  '<a:accent2><a:srgbClr val="ED7D31"/></a:accent2>' +
  '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>' +
  '<a:accent4><a:srgbClr val="FFC000"/></a:accent4>' +
  '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>' +
  '<a:accent6><a:srgbClr val="70AD47"/></a:accent6>' +
  '<a:hlink><a:srgbClr val="0563C1"/></a:hlink>' +
  '<a:folHlink><a:srgbClr val="954F72"/></a:folHlink>' +
  "</a:clrScheme>";

function schemeOf(xml) {
  return xml.match(/<a:clrScheme[^>]*>[\s\S]*?<\/a:clrScheme>/)[0];
}

test("no override is byte-identical to stock pptxgenjs", async () => {
  assert.strictEqual(schemeOf(await themeXml(null)), STOCK_CLR_SCHEME);
  // theme set for fonts only must not drag the palette along either.
  const fontsOnly = await themeXml((pptx) => { pptx.theme = { headFontFace: "Avenir Next LT Pro" }; });
  assert.strictEqual(schemeOf(fontsOnly), STOCK_CLR_SCHEME);
  assert.match(fontsOnly, /Avenir Next LT Pro/, "the font override still applies");
});

test("an all-invalid override stays stock, name included", async () => {
  const xml = await themeXml((pptx) => { pptx.theme = { accent1: "nope", accent2: "" }; });
  assert.strictEqual(schemeOf(xml), STOCK_CLR_SCHEME);
});

test("overriding one slot leaves the other eleven stock", async () => {
  const xml = await themeXml((pptx) => { pptx.theme = { clrScheme: { accent4: "EC008C" } }; });
  assert.strictEqual(
    schemeOf(xml),
    STOCK_CLR_SCHEME
      .replace('name="Office"', 'name="Custom"')
      .replace('<a:accent4><a:srgbClr val="FFC000"/></a:accent4>',
               '<a:accent4><a:srgbClr val="EC008C"/></a:accent4>'),
  );
});

test("invalid hex falls back to the Office default", async () => {
  // An invalid srgbClr val makes PowerPoint prompt for repair, so garbage from the
  // template DB must never reach the XML.
  const xml = await themeXml((pptx) => {
    pptx.theme = { clrScheme: { accent1: "#22CC44", accent2: "nope", accent3: "", accent4: null, accent5: "12345" } };
  });

  assert.strictEqual(slotValue(xml, "accent1"), "22CC44", "leading # is stripped, value honored");
  assert.strictEqual(slotValue(xml, "accent2"), "ED7D31");
  assert.strictEqual(slotValue(xml, "accent3"), "A5A5A5");
  assert.strictEqual(slotValue(xml, "accent4"), "FFC000");
  assert.strictEqual(slotValue(xml, "accent5"), "5B9BD5", "5-digit hex is rejected");
  for (const m of xml.match(/<a:srgbClr val="[^"]*"/g) || []) {
    assert.match(m, /val="[0-9A-F]{6}"/, `invalid srgbClr survived: ${m}`);
  }
});

test("slot order matches CT_ColorScheme", async () => {
  // Wrong child order is schema-invalid and makes PowerPoint prompt for repair.
  const xml = await themeXml((pptx) => { pptx.theme = { clrScheme: { accent1: "224E7F" } }; });
  const scheme = xml.match(/<a:clrScheme[^>]*>[\s\S]*?<\/a:clrScheme>/)[0];
  const order = (scheme.match(/<a:(dk1|lt1|dk2|lt2|accent[1-6]|hlink|folHlink)>/g) || [])
    .map((t) => t.slice(3, -1));
  assert.deepStrictEqual(order, SLOTS);
});
