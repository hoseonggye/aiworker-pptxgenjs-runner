"use strict";

const express = require("express");
const { v4: uuidv4 } = require("uuid");
const fs = require("fs");
const path = require("path");
const { execSync } = require("child_process");
const os = require("os");

const app = express();
app.use(express.json({ limit: "100mb" }));

app.get("/health", (_req, res) => {
  res.json({ status: "ok" });
});

/**
 * POST /run
 * Body: {
 *   code: string,           // PPTXGenJS code
 *   images?: {              // optional base64-encoded images keyed by filename
 *     [name: string]: string
 *   }
 * }
 * Returns: PPTX binary file
 */
app.post("/run", async (req, res) => {
  const { code, images = {} } = req.body;

  if (!code || typeof code !== "string") {
    return res.status(400).json({ error: "code field is required" });
  }

  const runId = uuidv4();
  const t0 = Date.now();
  const lap = (label) => console.log(`[RUN ${runId}] [TIMING] ${label}: ${Date.now() - t0}ms`);

  console.log(`[RUN ${runId}] Started (images: ${Object.keys(images).length}, codeLen: ${code.length})`);

  const workDir = path.join(os.tmpdir(), "pptxgen", runId);
  fs.mkdirSync(workDir, { recursive: true });

  const scriptPath = path.join(workDir, "script.js");

  try {
    // Write base64 images to temp files so code can reference them
    const imageMap = {};
    for (const [name, b64] of Object.entries(images)) {
      const imgPath = path.join(workDir, name);
      fs.writeFileSync(imgPath, Buffer.from(b64, "base64"));
      imageMap[name] = imgPath;
    }

    // URL-based images (additive — base64 takes precedence for the same name)
    const image_urls = req.body.image_urls || {};
    for (const [name, url] of Object.entries(image_urls)) {
      if (name in imageMap) continue;
      try {
        const resp = await fetch(url);
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        const buf = Buffer.from(await resp.arrayBuffer());
        const imgPath = path.join(workDir, name);
        fs.writeFileSync(imgPath, buf);
        imageMap[name] = imgPath;
        console.log(`[RUN ${runId}] fetched image_url: ${name} (${buf.length} bytes)`);
      } catch (err) {
        console.warn(`[RUN ${runId}] failed to fetch image_url ${name}: ${err.message} — skipping`);
      }
    }
    lap("images written");

    // Build the wrapper script
    const wrapper = buildWrapper(code, imageMap);
    fs.writeFileSync(scriptPath, wrapper);
    lap("wrapper built and written");

    // Log the generated script for debugging
    console.log(`\n${"=".repeat(60)}`);
    console.log(`[RUN ${runId}] Generated script (${scriptPath}):`);
    console.log(`${"=".repeat(60)}`);
    console.log(wrapper);
    console.log(`${"=".repeat(60)}\n`);

    // Execute the script
    let execResult;
    try {
      execResult = execSync(`node "${scriptPath}"`, {
        cwd: workDir,
        env: { ...process.env, NODE_PATH: path.join(__dirname, "node_modules") },
        timeout: 60000,
        stdio: ["ignore", "pipe", "pipe"],
      });
      lap("script execution done");
      console.log(`[RUN ${runId}] Script stdout:`, execResult?.toString() || "(empty)");
    } catch (execErr) {
      lap("script execution failed");
      const stderr = execErr.stderr ? execErr.stderr.toString() : "";
      const stdout = execErr.stdout ? execErr.stdout.toString() : "";
      console.error(`[RUN ${runId}] Script FAILED`);
      console.error(`[RUN ${runId}] stderr:`, stderr);
      console.error(`[RUN ${runId}] stdout:`, stdout);

      const filesAfterError = fs.readdirSync(workDir);
      console.error(`[RUN ${runId}] Files in workDir:`, filesAfterError);

      return res.status(500).json({
        error: "Script execution failed",
        details: stderr || stdout || execErr.message,
        runId,
        filesInWorkDir: filesAfterError,
      });
    }

    // List files in workDir for debugging
    const filesInWorkDir = fs.readdirSync(workDir);
    console.log(`[RUN ${runId}] Files in workDir:`, filesInWorkDir);

    // Pick up whichever .pptx file was written into workDir
    const pptxFile = filesInWorkDir.find((f) => f.endsWith(".pptx"));
    if (!pptxFile) {
      console.error(`[RUN ${runId}] No .pptx file found! Files:`, filesInWorkDir);
      return res.status(500).json({
        error: "Script ran but no .pptx file was produced.",
        hint: "Ensure your code either calls pptx.writeFile() or assigns the instance to __pptxInstance.",
        runId,
        filesInWorkDir,
      });
    }

    console.log(`[RUN ${runId}] Success! Sending ${pptxFile}`);
    let pptxBuffer = fs.readFileSync(path.join(workDir, pptxFile));
    pptxBuffer = await patchPptx(pptxBuffer, runId);
    lap(`pptx read (${pptxBuffer.length} bytes)`);
    res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.presentationml.presentation");
    res.setHeader("Content-Disposition", `attachment; filename="output.pptx"`);
    res.send(pptxBuffer);
    lap("response sent");
  } catch (err) {
    console.error(`[RUN] Unexpected error:`, err);
    return res.status(500).json({
      error: "Unexpected error",
      details: err.message,
      stack: err.stack,
    });
  } finally {
    try {
      fs.rmSync(workDir, { recursive: true, force: true });
    } catch (_) {}
    lap("total (including cleanup)");
  }
});

/**
 * POST /render
 * Body: {
 *   preamble_code: string,    // PPTXGenJS init + defineSlideMaster
 *   slide_code: string,       // single slide: addSlide() + content
 *   image_urls?: {            // {filename: url} — fetched at render time
 *     [name: string]: string
 *   }
 * }
 * Returns: image/png bytes (first slide rendered as PNG)
 */
app.post("/render", async (req, res) => {
  const { preamble_code, slide_code, image_urls = {} } = req.body;

  if (!preamble_code || typeof preamble_code !== "string") {
    return res.status(400).json({ error: "preamble_code is required" });
  }
  if (!slide_code || typeof slide_code !== "string") {
    return res.status(400).json({ error: "slide_code is required" });
  }

  const CONVERTER_URL = process.env.CONVERTER_URL;
  if (!CONVERTER_URL) {
    return res.status(500).json({ error: "CONVERTER_URL env var not set" });
  }

  const runId = uuidv4();
  const t0 = Date.now();
  const lap = (label) => console.log(`[RENDER ${runId}] [TIMING] ${label}: ${Date.now() - t0}ms`);

  console.log(`[RENDER ${runId}] Started`);

  const workDir = path.join(os.tmpdir(), "pptxgen", runId);
  fs.mkdirSync(workDir, { recursive: true });

  try {
    // 1. Fetch image URLs → temp files
    const imageMap = {};
    for (const [name, url] of Object.entries(image_urls)) {
      try {
        const resp = await fetch(url);
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        const buf = Buffer.from(await resp.arrayBuffer());
        const imgPath = path.join(workDir, name);
        fs.writeFileSync(imgPath, buf);
        imageMap[name] = imgPath;
      } catch (err) {
        console.warn(`[RENDER ${runId}] failed to fetch ${name}: ${err.message} — skipping`);
      }
    }
    lap("images fetched");

    // 2. Combine preamble + single slide → run via pptxgenjs
    const combinedCode = `${preamble_code}\n${slide_code}`;
    const scriptPath = path.join(workDir, "script.js");
    fs.writeFileSync(scriptPath, buildWrapper(combinedCode, imageMap));

    try {
      execSync(`node "${scriptPath}"`, {
        cwd: workDir,
        env: { ...process.env, NODE_PATH: path.join(__dirname, "node_modules") },
        timeout: 60000,
        stdio: ["ignore", "pipe", "pipe"],
      });
    } catch (execErr) {
      const stderr = execErr.stderr?.toString() || "";
      console.error(`[RENDER ${runId}] Script FAILED: ${stderr}`);
      return res.status(500).json({
        error: "Script execution failed",
        details: stderr || execErr.message,
        runId,
      });
    }
    lap("pptxgenjs executed");

    // 3. Pick up .pptx output
    const files = fs.readdirSync(workDir);
    const pptxFile = files.find((f) => f.endsWith(".pptx"));
    if (!pptxFile) {
      return res.status(500).json({ error: "No .pptx file produced", runId });
    }

    let pptxBuffer = fs.readFileSync(path.join(workDir, pptxFile));
    pptxBuffer = await patchPptx(pptxBuffer, runId);
    lap("pptx patched");

    // 4. Convert PPTX → PNG via aiworker-pptx-converter
    const formData = new FormData();
    const blob = new Blob([pptxBuffer], {
      type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    });
    formData.append("file", blob, "presentation.pptx");

    let convertResp;
    try {
      convertResp = await fetch(`${CONVERTER_URL}/convert-slides`, {
        method: "POST",
        body: formData,
      });
      if (!convertResp.ok) {
        const errText = await convertResp.text();
        throw new Error(`Converter ${convertResp.status}: ${errText}`);
      }
    } catch (err) {
      console.error(`[RENDER ${runId}] Converter call failed: ${err.message}`);
      return res.status(500).json({
        error: "PNG conversion failed",
        details: err.message,
        runId,
      });
    }
    lap("converter called");

    // 5. Extract first slide PNG from converter response
    // Converter returns: { slides: [{ index, base64_png, ... }, ...] }
    const converterJson = await convertResp.json();
    const slides = converterJson.slides || [];
    if (slides.length === 0) {
      return res.status(500).json({ error: "Converter returned no slides", runId });
    }

    const pngBase64 = slides[0].base64_png;
    const pngBytes = Buffer.from(pngBase64, "base64");
    lap("png extracted");

    res.setHeader("Content-Type", "image/png");
    res.send(pngBytes);
    lap("response sent");
  } catch (err) {
    console.error(`[RENDER ${runId}] Unexpected error:`, err);
    return res.status(500).json({ error: "Unexpected error", details: err.message });
  } finally {
    try {
      fs.rmSync(workDir, { recursive: true, force: true });
    } catch (_) {}
  }
});

/**
 * Fix a PPTXGenJS v3 bug where [Content_Types].xml gets one slideMasterN.xml
 * Override entry per slide instead of per actual master file, producing ghost
 * references that make PowerPoint/LibreOffice prompt for repair.
 *
 * Strategy: load the ZIP, collect which slideMasterN.xml files actually exist,
 * then strip any Override entry whose file is absent.
 */
async function patchPptx(pptxBuffer, runId) {
  let JSZip;
  try {
    JSZip = require("jszip");
  } catch (_) {
    console.warn(`[RUN ${runId}] jszip not available — skipping PPTX patch`);
    return pptxBuffer;
  }

  try {
    const zip = await JSZip.loadAsync(pptxBuffer);
    let changed = false;

    // ── Fix 1: Remove ghost slideMaster entries from [Content_Types].xml ──
    const existingMasters = new Set(
      Object.keys(zip.files).filter(
        (f) =>
          /^ppt\/slideMasters\/slideMaster\d+\.xml$/.test(f) &&
          !zip.files[f].dir
      )
    );

    const ctFile = zip.files["[Content_Types].xml"];
    if (ctFile) {
      const ctXml = await ctFile.async("string");
      const ctPatched = ctXml.replace(
        /<Override[^>]*PartName="\/ppt\/slideMasters\/(slideMaster\d+\.xml)"[^>]*\/>/g,
        (match, filename) => {
          const zipPath = `ppt/slideMasters/${filename}`;
          if (existingMasters.has(zipPath)) return match;
          console.log(`[RUN ${runId}] patch: removing ghost Content_Types entry for ${filename}`);
          changed = true;
          return "";
        }
      );
      if (ctPatched !== ctXml) {
        zip.file("[Content_Types].xml", ctPatched);
      }
    }

    // ── Fix 2: Deduplicate cNvPr id values within each slide ──
    // PPTXGenJS can assign the same id to a Table and a preceding shape,
    // which makes PowerPoint prompt for repair.
    const slideFiles = Object.keys(zip.files).filter(
      (f) => /^ppt\/slides\/slide\d+\.xml$/.test(f)
    );
    for (const sf of slideFiles) {
      const xml = await zip.files[sf].async("string");
      const seen = new Set();
      let maxId = 0;
      let hasDupe = false;

      // First pass: find max id and detect duplicates
      xml.replace(/(<[^>]*cNvPr[^>]*) id="(\d+)"/g, (_, _pre, idStr) => {
        const id = parseInt(idStr, 10);
        if (id > maxId) maxId = id;
        if (seen.has(id)) hasDupe = true;
        seen.add(id);
        return _;
      });

      if (!hasDupe) continue;

      // Second pass: reassign duplicate ids
      const usedIds = new Set();
      let nextId = maxId + 1;
      const fixed = xml.replace(
        /(<[^>]*cNvPr[^>]*) id="(\d+)"/g,
        (match, prefix, idStr) => {
          const id = parseInt(idStr, 10);
          if (!usedIds.has(id)) {
            usedIds.add(id);
            return match;
          }
          // Duplicate — assign a new unique id
          const newId = nextId++;
          usedIds.add(newId);
          console.log(`[RUN ${runId}] patch ${sf}: cNvPr id ${id} -> ${newId} (dedup)`);
          changed = true;
          return `${prefix} id="${newId}"`;
        }
      );
      zip.file(sf, fixed);
    }

    // ── Fix 3: Clamp out-of-range OOXML attribute values in slides ──
    // LLM-generated code can produce shadow/effect properties with values
    // exceeding OOXML spec limits (e.g. alpha > 100000, dir > 21600000),
    // which makes PowerPoint prompt for repair.
    const xmlFiles = Object.keys(zip.files).filter(
      (f) => /^ppt\/(slides|slideLayouts|slideMasters)\/[^/]+\.xml$/.test(f)
    );
    const clampRules = [
      // a:alpha val — percentage × 1000, range 0..100000
      { re: /(<a:alpha\s+val=")(\d+)(")/g, max: 100000 },
      // blurRad — EMUs, max 2147483647 but practical limit ~20M
      { re: /(blurRad=")(\d+)(")/g, max: 20000000 },
      // dist — EMUs
      { re: /((?:^|[\s"])dist=")(\d+)(")/g, max: 20000000 },
      // dir — 60000ths of a degree, max 21600000 (360°)
      { re: /((?:^|[\s"])dir=")(\d+)(")/g, max: 21600000 },
    ];
    for (const xf of xmlFiles) {
      let xml = await zip.files[xf].async("string");
      let fileChanged = false;
      for (const rule of clampRules) {
        xml = xml.replace(rule.re, (match, pre, valStr, post) => {
          const val = parseInt(valStr, 10);
          if (val <= rule.max) return match;
          const clamped = Math.min(val, rule.max);
          console.log(`[RUN ${runId}] patch ${xf}: clamped ${pre.trim()}${val} -> ${clamped}`);
          changed = true;
          fileChanged = true;
          return `${pre}${clamped}${post}`;
        });
      }
      if (fileChanged) zip.file(xf, xml);
    }

    // ── Fix 4: Add missing <a:effectLst/> in <p:bgPr> and fix empty <a:ln> ──
    // PPTXGenJS omits <a:effectLst/> after fill in <p:bgPr> and generates
    // empty <a:ln></a:ln> without children.  PowerPoint may flag these.
    const allXmlFiles = Object.keys(zip.files).filter(
      (f) => /^ppt\/.*\.xml$/.test(f) && !f.includes("/_rels/")
    );
    for (const xf of allXmlFiles) {
      let xml = await zip.files[xf].async("string");
      let fileChanged = false;

      // 4a. <p:bgPr> must have <a:effectLst/> after its fill element
      if (xml.includes("<p:bgPr>") && !/<p:bgPr>[^]*?<a:effectLst/s.test(xml)) {
        const before = xml;
        xml = xml.replace(/<\/a:(?:solidFill|gradFill|blipFill|pattFill|grpFill)>\s*<\/p:bgPr>/g,
          (match) => {
            if (match.includes("effectLst")) return match;
            return match.replace("</p:bgPr>", "<a:effectLst/></p:bgPr>");
          }
        );
        if (xml !== before) {
          console.log(`[RUN ${runId}] patch ${xf}: added missing <a:effectLst/> in <p:bgPr>`);
          changed = true;
          fileChanged = true;
        }
      }

      // 4b. Empty <a:ln></a:ln> or <a:ln/> → <a:ln><a:noFill/></a:ln>
      if (xml.includes("<a:ln></a:ln>") || xml.includes("<a:ln/>")) {
        xml = xml.replace(/<a:ln><\/a:ln>/g, "<a:ln><a:noFill/></a:ln>");
        xml = xml.replace(/<a:ln\/>/g, "<a:ln><a:noFill/></a:ln>");
        console.log(`[RUN ${runId}] patch ${xf}: fixed empty <a:ln> elements`);
        changed = true;
        fileChanged = true;
      }

      // 4c. Empty <a:tblPr/> → inject "No Style, No Grid" table style
      // PowerPoint requires <a:tableStyleId> inside <a:tblPr>; without it
      // the file is flagged for repair.
      const tblStyleTag = '<a:tableStyleId>{2D5ABB26-0587-4C30-8999-92F81FD0307C}</a:tableStyleId>';
      if (xml.includes("<a:tblPr/>") || /<a:tblPr>\s*<\/a:tblPr>/.test(xml)) {
        xml = xml.replace(/<a:tblPr\/>/g, `<a:tblPr firstRow="1" bandRow="1">${tblStyleTag}</a:tblPr>`);
        xml = xml.replace(/<a:tblPr>\s*<\/a:tblPr>/g, `<a:tblPr firstRow="1" bandRow="1">${tblStyleTag}</a:tblPr>`);
        console.log(`[RUN ${runId}] patch ${xf}: injected tableStyleId into empty <a:tblPr>`);
        changed = true;
        fileChanged = true;
      }

      // 4d. Invalid anchor values — OOXML only accepts "t", "ctr", "b"
      // PptxGenJS passes valign:'mid'/'bot'/'center' through verbatim.
      if (/anchor="(?:mid|bot|center)"/.test(xml)) {
        xml = xml.replace(/anchor="mid"/g, 'anchor="ctr"');
        xml = xml.replace(/anchor="bot"/g, 'anchor="b"');
        xml = xml.replace(/anchor="center"/g, 'anchor="ctr"');
        console.log(`[RUN ${runId}] patch ${xf}: fixed invalid anchor values`);
        changed = true;
        fileChanged = true;
      }

      if (fileChanged) zip.file(xf, xml);
    }

    // ── Fix 5: Replace fake PNG files (SVG data saved with .png extension) ──
    // PptxGenJS v4+ creates dual PNG+SVG references for SVG images, but without
    // a rasterizer (sharp/canvas) it copies raw SVG bytes into the .png file.
    // PowerPoint expects valid PNG binary data → flags the file for repair.
    // Fix: replace fake PNGs with a valid 1x1 transparent PNG fallback.
    // Modern PowerPoint (2019+) will still use the real SVG via <asvg:svgBlip>.
    const PNG_MAGIC = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
    const FALLBACK_PNG = Buffer.from(
      "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVQI12NgAAIABQABNjN9GQAAAABJRU5ErkJggg==",
      "base64"
    );
    for (const filePath of Object.keys(zip.files)) {
      if (!filePath.startsWith("ppt/media/") || !filePath.endsWith(".png")) continue;
      const entry = zip.file(filePath);
      if (!entry) continue;
      const data = await entry.async("nodebuffer");
      if (data.length >= 8 && data.subarray(0, 8).equals(PNG_MAGIC)) continue;
      console.log(`[RUN ${runId}] patch: replacing fake PNG with valid fallback: ${filePath} (${data.length} bytes of non-PNG data)`);
      zip.file(filePath, FALLBACK_PNG);
      changed = true;
    }

    if (!changed) return pptxBuffer;

    const fixed = await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
    console.log(`[RUN ${runId}] PPTX patched successfully`);
    return fixed;
  } catch (err) {
    console.warn(`[RUN ${runId}] PPTX patch failed (returning original):`, err.message);
    return pptxBuffer;
  }
}

/**
 * Escape literal newlines/CRs inside single- and double-quoted JS string
 * literals so that LLM-generated code with Python/JSON-decoded \n chars
 * doesn't produce a SyntaxError when written to a .js file.
 * Template literals (backtick strings) and comments are passed through unchanged.
 */
function escapeLiteralNewlinesInStrings(code) {
  let result = '';
  let i = 0;
  while (i < code.length) {
    const ch = code[i];
    // Line comment — pass through to end of line
    if (ch === '/' && code[i + 1] === '/') {
      const end = code.indexOf('\n', i);
      if (end === -1) { result += code.slice(i); break; }
      result += code.slice(i, end + 1);
      i = end + 1;
      continue;
    }
    // Block comment — pass through
    if (ch === '/' && code[i + 1] === '*') {
      const end = code.indexOf('*/', i + 2);
      if (end === -1) { result += code.slice(i); break; }
      result += code.slice(i, end + 2);
      i = end + 2;
      continue;
    }
    // Template literal — pass through as-is (backtick strings allow real newlines)
    if (ch === '`') {
      let j = i + 1;
      let depth = 1;
      while (j < code.length && depth > 0) {
        const c = code[j];
        if (c === '\\') { j += 2; continue; }
        if (c === '`') { depth--; j++; continue; }
        j++;
      }
      result += code.slice(i, j);
      i = j;
      continue;
    }
    // Single or double quoted string — escape any literal newlines inside
    if (ch === "'" || ch === '"') {
      let str = ch;
      let j = i + 1;
      while (j < code.length) {
        const c = code[j];
        if (c === '\\') { str += code.slice(j, j + 2); j += 2; continue; }
        if (c === '\r') { str += '\\r'; j++; continue; }
        if (c === '\n') { str += '\\n'; j++; continue; }
        str += c;
        j++;
        if (c === ch) break;
      }
      result += str;
      i = j;
      continue;
    }
    result += ch;
    i++;
  }
  return result;
}

/**
 * Build the wrapper script that sandboxes LLM-generated code.
 * Key features:
 * - Patches writeFile to use write('nodebuffer') + fs.writeFileSync (reliable)
 * - Auto-captures pptx instances for fallback
 * - Resolves shape name aliases (camelCase, lowercase, etc.)
 * - Resolves string shape arguments in addShape()
 */
function buildWrapper(code, imageMap) {
  code = escapeLiteralNewlinesInStrings(code);
  return `
const _OrigPptxGenJS = require("pptxgenjs");
const _path = require("path");
const fs = require("fs");

// Image map: filename -> absolute path on disk
// Use var so LLM code can re-declare 'images' without TDZ errors
var images = ${JSON.stringify(imageMap)};

// Pre-declare so LLM code can do:  __pptxInstance = new PptxGenJS();
var __pptxInstance;

// Build shape lookup with common aliases so LLM-generated names resolve correctly
const _rawShapes = new _OrigPptxGenJS().shapes;
const _shapeAliases = {
  TRIANGLE: _rawShapes.ISOSCELES_TRIANGLE,
  RECT: _rawShapes.RECTANGLE,
  ROUND_RECT: _rawShapes.ROUNDED_RECTANGLE,
  ROUNDED_RECT: _rawShapes.ROUNDED_RECTANGLE,
  ROUND_RECTANGLE: _rawShapes.ROUNDED_RECTANGLE,
  CIRCLE: _rawShapes.OVAL,
  ELLIPSE: _rawShapes.OVAL,
  ARROW: _rawShapes.RIGHT_ARROW,
  ARROW_RIGHT: _rawShapes.RIGHT_ARROW,
  ARROW_LEFT: _rawShapes.LEFT_ARROW,
  ARROW_UP: _rawShapes.UP_ARROW,
  ARROW_DOWN: _rawShapes.DOWN_ARROW,
  FREEFORM: _rawShapes.CUSTOM_GEOMETRY,
  // camelCase / lowercase aliases LLMs commonly generate
  rect: _rawShapes.RECTANGLE,
  rectangle: _rawShapes.RECTANGLE,
  roundRect: _rawShapes.ROUNDED_RECTANGLE,
  roundedRect: _rawShapes.ROUNDED_RECTANGLE,
  roundedRectangle: _rawShapes.ROUNDED_RECTANGLE,
  line: _rawShapes.LINE,
  oval: _rawShapes.OVAL,
  circle: _rawShapes.OVAL,
  triangle: _rawShapes.ISOSCELES_TRIANGLE,
  diamond: _rawShapes.DIAMOND,
  chevron: _rawShapes.CHEVRON,
  trapezoid: _rawShapes.TRAPEZOID,
  parallelogram: _rawShapes.PARALLELOGRAM,
  rightArrow: _rawShapes.RIGHT_ARROW,
  leftArrow: _rawShapes.LEFT_ARROW,
  upArrow: _rawShapes.UP_ARROW,
  downArrow: _rawShapes.DOWN_ARROW,
};
const _shapesProxy = new Proxy(_rawShapes, {
  get(target, prop) {
    if (prop in target) return target[prop];
    if (prop in _shapeAliases) return _shapeAliases[prop];
    const upper = String(prop).toUpperCase();
    if (upper in target) return target[upper];
    if (upper in _shapeAliases) return _shapeAliases[upper];
    return undefined;
  }
});

// Resolve a shape argument: handles shape objects, string names, and aliases
function _resolveShape(shapeArg) {
  if (shapeArg && typeof shapeArg === 'object') return shapeArg;
  if (typeof shapeArg === 'string') {
    const resolved = _shapesProxy[shapeArg];
    if (resolved) return resolved;
  }
  return shapeArg;
}

/**
 * Normalize addChart() data argument.
 *
 * PptxGenJS requires: array of series objects — [{name, labels, values}, ...]
 * LLMs frequently generate a plain object: {labels: [...], values: [...]}
 * or a nested form: {series: [...]}
 *
 * This function converts all common LLM mis-formats to the correct array form
 * so the internal addChartDefinition() .forEach() call never sees a non-array.
 */
function _normalizeChartData(data) {
  if (!data) return data;

  if (Array.isArray(data)) {
    // Already an array — normalise each series entry
    return data.map((series, i) => {
      if (!series || typeof series !== 'object') return series;
      const out = Object.assign({}, series);
      if (!out.name) out.name = 'Series ' + (i + 1);
      if (!Array.isArray(out.labels)) out.labels = out.labels != null ? [out.labels] : [];
      if (!Array.isArray(out.values)) out.values = out.values != null ? [out.values] : [];
      return out;
    });
  }

  if (typeof data === 'object') {
    // {series: [...]} wrapper
    if (Array.isArray(data.series)) return _normalizeChartData(data.series);
    // {data: [...]} wrapper
    if (Array.isArray(data.data)) return _normalizeChartData(data.data);
    // Flat {labels, values} — single-series shorthand
    if (data.labels !== undefined || data.values !== undefined) {
      return [{
        name: data.name || 'Series 1',
        labels: Array.isArray(data.labels) ? data.labels : (data.labels != null ? [data.labels] : []),
        values: Array.isArray(data.values) ? data.values : (data.values != null ? [data.values] : []),
      }];
    }
  }

  return data;
}

// Auto-capture last pptx instance and track writeFile calls
let __lastPptxInstance;
let __writeFileCalled = false;

function PptxGenJS() {
  const instance = new _OrigPptxGenJS();

  // Expose shapes via all common property names LLMs use
  for (const alias of ['shapes', 'ShapeType', 'ShapeTypes', 'Shapes', 'shapeType', 'shapeTypes']) {
    Object.defineProperty(instance, alias, { get: () => _shapesProxy, configurable: true });
  }

  // Patch defineSlideMaster: filter out image objects where path/data resolved to
  // undefined (happens when images[key] returns undefined for a missing asset key).
  const origDefineSlideMaster = instance.defineSlideMaster.bind(instance);
  instance.defineSlideMaster = function(opts) {
    if (opts && Array.isArray(opts.objects)) {
      const filtered = opts.objects.filter(obj => {
        if (obj && obj.image && !obj.image.data && !obj.image.path) {
          console.warn('[wrapper] defineSlideMaster: skipping image object with no path/data (missing images key)');
          return false;
        }
        return true;
      });
      opts = Object.assign({}, opts, { objects: filtered });
    }
    return origDefineSlideMaster(opts);
  };

  // Patch addSlide to return slides with defensive addShape, addImage, and addChart
  const origAddSlide = instance.addSlide.bind(instance);
  instance.addSlide = function(...args) {
    const slide = origAddSlide(...args);

    // Fix: resolve string/alias shape names
    const origAddShape = slide.addShape.bind(slide);
    slide.addShape = function(shapeArg, opts) {
      return origAddShape(_resolveShape(shapeArg), opts);
    };

    // Fix: skip addImage() calls where path/data is undefined (missing images key)
    const origAddImage = slide.addImage.bind(slide);
    slide.addImage = function(opts) {
      if (!opts || (!opts.path && !opts.data)) {
        console.warn('[wrapper] addImage() skipped: path and data are both missing/undefined');
        return slide;
      }
      return origAddImage(opts);
    };

    // Fix: normalise addChart() data from LLM object format to PptxGenJS array format
    const origAddChart = slide.addChart.bind(slide);
    slide.addChart = function(type, data, opts) {
      const normalised = _normalizeChartData(data);
      if (normalised !== data) {
        console.log('[wrapper] addChart() data normalised from', typeof data, 'to array of', normalised ? normalised.length : 0, 'series');
      }
      return origAddChart(type, normalised, opts);
    };

    return slide;
  };

  // Patch writeFile: use write('nodebuffer') + fs.writeFileSync for reliability
  // pptxgenjs writeFile() can silently fail in some Node contexts
  const origWrite = instance.write.bind(instance);
  instance.writeFile = async function(opts) {
    const fileName = (opts && opts.fileName) || 'output.pptx';
    console.log('[wrapper] writeFile intercepted, fileName:', fileName);
    try {
      const buf = await origWrite({ outputType: 'nodebuffer' });
      const outPath = _path.resolve(process.cwd(), fileName);
      fs.writeFileSync(outPath, buf);
      console.log('[wrapper] Wrote', buf.length, 'bytes to', outPath);
      __writeFileCalled = true;
    } catch (e) {
      console.error('[wrapper] writeFile error:', e);
      throw e;
    }
    return fileName;
  };

  // Auto-capture for fallback
  __lastPptxInstance = instance;
  __pptxInstance = instance;

  return instance;
}

// Global shape aliases for LLM code that uses bare variables
const shapes = _shapesProxy;
const ShapeType = _shapesProxy;
const ShapeTypes = _shapesProxy;
const Shapes = _shapesProxy;

// Hijack require: any require('pptxgenjs') in LLM code returns our patched constructor
// Must use var — const/let would cause TDZ with the built-in require above
const _origRequire = module.require.bind(module);
module.require = function(mod) {
  if (mod === 'pptxgenjs' || mod === 'pptxgenjs/dist/pptxgen.cjs') return PptxGenJS;
  return _origRequire(mod);
};
// Also alias common variable names LLMs use for the constructor
var pptxgen = PptxGenJS;
var PptxGen = PptxGenJS;
var pptxGen = PptxGenJS;
var PPTXGENJS = PptxGenJS;

(async () => {
  ${code}

  // Fallback: ensure a .pptx file is written
  const _inst = __pptxInstance || __lastPptxInstance;
  const _hasPptx = fs.readdirSync(process.cwd()).some(f => f.endsWith('.pptx'));
  console.log('[wrapper] Fallback check: hasPptx=' + _hasPptx + ' writeFileCalled=' + __writeFileCalled + ' hasInstance=' + !!_inst);
  if (!_hasPptx && !__writeFileCalled && _inst) {
    console.log('[wrapper] Fallback: writing output.pptx via patched writeFile...');
    await _inst.writeFile({ fileName: "output.pptx" });
  }
})().then(() => {
  process.exit(0);
}).catch((err) => {
  console.error('[wrapper] Fatal error:', err);
  process.exit(1);
});
`;
}

const PORT = process.env.PORT || 8002;
app.listen(PORT, () => {
  console.log(`pptxgenjs-runner listening on port ${PORT}`);
});
