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
    const pptxBuffer = fs.readFileSync(path.join(workDir, pptxFile));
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
 * Build the wrapper script that sandboxes LLM-generated code.
 * Key features:
 * - Patches writeFile to use write('nodebuffer') + fs.writeFileSync (reliable)
 * - Auto-captures pptx instances for fallback
 * - Resolves shape name aliases (camelCase, lowercase, etc.)
 * - Resolves string shape arguments in addShape()
 */
function buildWrapper(code, imageMap) {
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
