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
  const { code, images = {}, roundedImages = {}, shapeGeoms = [] } = req.body;

  if (!code || typeof code !== "string") {
    return res.status(400).json({ error: "code field is required" });
  }

  // Deterministic templates carry their real <p:txStyles> (per-outline-level
  // title/body/other font styles PptxGenJS has no API to author) as an inert
  // base64 comment — see MasterCodeGenerator.generate_definitions. Harmless to
  // leave in the executed script; just pull it out for patchPptx.
  let masterTxStylesXml = "";
  const txStylesMatch = code.match(/\/\/ __MASTER_TX_STYLES_B64__:(\S+)/);
  if (txStylesMatch) {
    try {
      masterTxStylesXml = Buffer.from(txStylesMatch[1], "base64").toString("utf-8");
    } catch (_) {
      masterTxStylesXml = "";
    }
  }

  const runId = uuidv4();
  const t0 = Date.now();
  const lap = (label) => console.log(`[RUN ${runId}] [TIMING] ${label}: ${Date.now() - t0}ms`);

  console.log(`[RUN ${runId}] Started (images: ${Object.keys(images).length}, codeLen: ${code.length})`);

  const workDir = path.join(os.tmpdir(), "pptxgen", runId);
  fs.mkdirSync(workDir, { recursive: true });

  const scriptPath = path.join(workDir, "script.js");

  try {
    // Write base64 images to temp files or download presigned URLs — all in parallel
    const { Readable } = require('stream');
    const { pipeline } = require('stream/promises');
    const imageMap = {};

    await Promise.all(Object.entries(images).map(async ([name, val]) => {
      const imgPath = path.join(workDir, name);
      imageMap[name] = imgPath;
      if (val.startsWith("http://") || val.startsWith("https://")) {
        const fetchRes = await fetch(val);
        if (!fetchRes.ok) throw new Error(`Failed to fetch ${val}: ${fetchRes.statusText}`);
        await pipeline(Readable.fromWeb(fetchRes.body), fs.createWriteStream(imgPath));
      } else {
        fs.writeFileSync(imgPath, Buffer.from(val, "base64"));
      }
    }));

    lap("images written/downloaded");

    // Map rounded-corner source images to content hashes so we can locate them in the
    // generated PPTX (PptxGenJS renames media to imageN.ext, losing the original name).
    const crypto = require("crypto");
    const roundedHashes = {}; // sha256(fileBytes) -> roundRect adj (OOXML val units)
    for (const [name, adj] of Object.entries(roundedImages || {})) {
      const p = imageMap[name];
      try {
        if (p && fs.existsSync(p)) {
          const h = crypto.createHash("sha256").update(fs.readFileSync(p)).digest("hex");
          roundedHashes[h] = adj;
        }
      } catch (_) { /* ignore unreadable source */ }
    }

    // Build the wrapper script
    const wrapper = buildWrapper(code, imageMap);
    fs.writeFileSync(scriptPath, wrapper);
    lap("wrapper built and written");

    // Log the generated script for debugging
    console.log(`\n${"=".repeat(60)}`);
    console.log(`[RUN ${runId}] Generated script (${scriptPath}):`);
    console.log(`${"=".repeat(60)}`);
    // console.log(wrapper);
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
    pptxBuffer = await patchPptx(pptxBuffer, runId, roundedHashes, shapeGeoms, masterTxStylesXml);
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
 * Fix a PPTXGenJS v3 bug where [Content_Types].xml gets one slideMasterN.xml
 * Override entry per slide instead of per actual master file, producing ghost
 * references that make PowerPoint/LibreOffice prompt for repair.
 *
 * Strategy: load the ZIP, collect which slideMasterN.xml files actually exist,
 * then strip any Override entry whose file is absent.
 */
/** Build an OOXML <a:custGeom> from points (inches, shape-relative) + shape ext (EMU). */
function buildCustGeom(points, close, cx, cy) {
  const EMU = 914400;
  const clamp = (v, max) => Math.max(0, Math.min(max, Math.round(v)));
  const pos = points.filter((p) => Array.isArray(p) && p.length >= 2);
  let d = "";
  pos.forEach((p, i) => {
    const px = clamp(p[0] * EMU, cx);
    const py = clamp(p[1] * EMU, cy);
    d += i === 0
      ? `<a:moveTo><a:pt x="${px}" y="${py}"/></a:moveTo>`
      : `<a:lnTo><a:pt x="${px}" y="${py}"/></a:lnTo>`;
  });
  if (close) d += "<a:close/>";
  return `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>` +
    `<a:rect l="0" t="0" r="${cx}" b="${cy}"/>` +
    `<a:pathLst><a:path w="${cx}" h="${cy}">${d}</a:path></a:pathLst></a:custGeom>`;
}

/** Build an OOXML <a:custGeom> verbatim from raw path segments (original path-space
 * coords + path w/h). Reproduces the exact source geometry — curves and all — by
 * letting the renderer scale the path to the shape ext, instead of tracing re-sampled,
 * re-scaled line points. `raw` is a list of { w, h, cmds:[{t,p|wR,hR,st,sw}] }. */
function buildCustGeomRaw(raw) {
  const pt = (p) => `<a:pt x="${Math.round(p[0])}" y="${Math.round(p[1])}"/>`;
  let maxW = 0, maxH = 0;
  const paths = raw.map((path) => {
    maxW = Math.max(maxW, path.w); maxH = Math.max(maxH, path.h);
    let d = "";
    for (const c of path.cmds || []) {
      if (c.t === "m" && c.p) d += `<a:moveTo>${pt(c.p[0])}</a:moveTo>`;
      else if (c.t === "l" && c.p) d += `<a:lnTo>${pt(c.p[0])}</a:lnTo>`;
      else if (c.t === "c" && c.p) d += `<a:cubicBezTo>${c.p.map(pt).join("")}</a:cubicBezTo>`;
      else if (c.t === "q" && c.p) d += `<a:quadBezTo>${c.p.map(pt).join("")}</a:quadBezTo>`;
      else if (c.t === "a") d += `<a:arcTo wR="${c.wR}" hR="${c.hR}" stAng="${c.st}" swAng="${c.sw}"/>`;
      else if (c.t === "z") d += "<a:close/>";
    }
    return `<a:path w="${path.w}" h="${path.h}">${d}</a:path>`;
  }).join("");
  return `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>` +
    `<a:rect l="0" t="0" r="${maxW}" b="${maxH}"/>` +
    `<a:pathLst>${paths}</a:pathLst></a:custGeom>`;
}

// Compute a normAutofit fontScale (%) for a <p:sp> whose text overflows its box.
// PptxGenJS emits a bare <a:normAutofit/> for fit:'shrink', but the "shrink" only
// works if a fontScale is precomputed — LibreOffice/PptxGenJS never compute it, so
// the text renders full-size and overflows (title bleeds onto the subtitle, list
// titles run into their description column). Here the .pptx already holds the
// RESOLVED text (dynamic values are literal <a:t> runs by now), so we can estimate
// wrapped-line height against the box and pick a scale that fits. Returns a percent
// in [40,100]; 100 means "no shrink needed". Heuristic (avg glyph ≈ 0.55×fontSize,
// line height ≈ 1.2×fontSize) — approximate, but far better than no shrink at all.
const _EMU = 914400;
function computeAutofitScale(spXml) {
  const ext = spXml.match(/<a:ext\s+cx="(\d+)"\s+cy="(\d+)"\s*\/>/);
  if (!ext) return 100; // inherited geometry — can't measure, leave as-is
  const cx = +ext[1], cy = +ext[2];
  const bodyPr = (spXml.match(/<a:bodyPr\b[^>]*>/) || spXml.match(/<a:bodyPr\b[^>]*\/>/) || [""])[0];
  const ins = (re, def) => { const m = bodyPr.match(re); return m ? +m[1] : def; };
  const lIns = ins(/lIns="(-?\d+)"/, 91440), rIns = ins(/rIns="(-?\d+)"/, 91440);
  const tIns = ins(/tIns="(-?\d+)"/, 45720), bIns = ins(/bIns="(-?\d+)"/, 45720);
  const innerW = Math.max(0.1, (cx - lIns - rIns) / _EMU);
  const innerH = Math.max(0.1, (cy - tIns - bIns) / _EMU);

  const paras = spXml.match(/<a:p>[\s\S]*?<\/a:p>/g) || [];
  const items = [];
  for (const p of paras) {
    const text = [...p.matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)]
      .map((m) => m[1]).join("").replace(/&[a-z]+;/gi, "x");
    const brs = (p.match(/<a:br\b[^>]*\/?>/g) || []).length;
    const szs = [...p.matchAll(/\bsz="(\d+)"/g)].map((m) => +m[1]);
    const fs = (szs.length ? Math.max(...szs) : 1800) / 100; // pt
    items.push({ len: text.length, brs, fs });
  }
  if (!items.some((it) => it.len > 0)) return 100; // no measurable text

  const maxFs = Math.max(...items.map((it) => it.fs));
  for (let pct = 100; pct >= 40; pct -= 5) {
    let lines = 0;
    for (const it of items) {
      const fs = (it.fs * pct) / 100;
      const charsPerLine = Math.max(1, innerW / ((0.55 * fs) / 72));
      lines += Math.max(1, Math.ceil(it.len / charsPerLine)) + it.brs;
    }
    const neededH = lines * (((maxFs * pct) / 100 / 72) * 1.2);
    if (neededH <= innerH) return pct;
  }
  return 40; // floor — never shrink below 40% (keep it readable, accept slight overflow)
}

async function patchPptx(pptxBuffer, runId, roundedHashes = {}, shapeGeoms = [], masterTxStylesXml = "") {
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
      // a:alpha val — percentage × 1000, range 0..100000 (inclusive max OK)
      { re: /(<a:alpha\s+val=")(\d+)(")/g, max: 100000 },
      // blurRad — EMUs, practical inclusive cap ~20M
      { re: /(blurRad=")(\d+)(")/g, max: 20000000 },
      // dist — EMUs (inclusive cap)
      { re: /((?:^|[\s"])dist=")(\d+)(")/g, max: 20000000 },
      // dir — ST_PositiveFixedAngle: 60000ths of a degree, must be < 21600000
      // (EXCLUSIVE; 21600000 == 360deg is invalid). Wrap overflow into [0, max).
      { re: /((?:^|[\s"])dir=")(\d+)(")/g, max: 21600000, wrap: true },
    ];
    for (const xf of xmlFiles) {
      let xml = await zip.files[xf].async("string");
      let fileChanged = false;
      for (const rule of clampRules) {
        xml = xml.replace(rule.re, (match, pre, valStr, post) => {
          const val = parseInt(valStr, 10);
          if (rule.wrap) {
            // Exclusive upper bound: only values >= max are invalid.
            if (val < rule.max) return match;
            const wrapped = val % rule.max; // always in [0, max)
            console.log(`[RUN ${runId}] patch ${xf}: wrapped ${pre.trim()}${val} -> ${wrapped}`);
            changed = true;
            fileChanged = true;
            return `${pre}${wrapped}${post}`;
          }
          if (val <= rule.max) return match;
          const clamped = rule.max; // val > max here, so Math.min(val, max) == max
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

    // ── Fix 6: Rounded-rectangle corners on content images ──
    // PptxGenJS has no API to round image corners (rounding:true = full ellipse), so we
    // inject <a:prstGeom prst="roundRect"> into the <p:pic> whose media matches a source
    // image flagged as rounded (matched by content hash — filenames are lost on export).
    if (roundedHashes && Object.keys(roundedHashes).length) {
      try {
        const crypto = require("crypto");
        // media basename -> adj
        const mediaAdj = {};
        for (const f of Object.keys(zip.files)) {
          if (!f.startsWith("ppt/media/") || zip.files[f].dir) continue;
          const data = await zip.files[f].async("nodebuffer");
          const h = crypto.createHash("sha256").update(data).digest("hex");
          if (h in roundedHashes) mediaAdj[f.split("/").pop()] = roundedHashes[h];
        }
        if (Object.keys(mediaAdj).length) {
          const slideFiles6 = Object.keys(zip.files).filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f));
          for (const sf of slideFiles6) {
            const relsPath = sf.replace(/slides\/(slide\d+\.xml)$/, "slides/_rels/$1.rels");
            if (!zip.files[relsPath]) continue;
            const relsXml = await zip.files[relsPath].async("string");
            const rid2media = {};
            // Attribute-order-independent: match each Relationship tag, then pull Id/Target.
            const relRe = /<Relationship\b[^>]*\/>/g;
            let rel;
            while ((rel = relRe.exec(relsXml)) !== null) {
              const id = (rel[0].match(/\bId="([^"]+)"/) || [])[1];
              const tgt = (rel[0].match(/\bTarget="([^"]+)"/) || [])[1];
              if (id && tgt) rid2media[id] = tgt.split("/").pop();
            }
            const roundedRids = new Set(
              Object.entries(rid2media).filter(([, media]) => media in mediaAdj).map(([rid]) => rid)
            );
            if (!roundedRids.size) continue;
            let xml = await zip.files[sf].async("string");
            let n = 0;
            xml = xml.replace(/<p:pic\b[\s\S]*?<\/p:pic>/g, (picBlock) => {
              const em = picBlock.match(/r:embed="([^"]+)"/);
              if (!em || !roundedRids.has(em[1])) return picBlock;
              const adj = mediaAdj[rid2media[em[1]]];
              const geomXml =
                `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${adj}"/></a:avLst></a:prstGeom>`;
              n++;
              if (/<a:prstGeom\b[\s\S]*?<\/a:prstGeom>/.test(picBlock)) {
                return picBlock.replace(/<a:prstGeom\b[\s\S]*?<\/a:prstGeom>/, geomXml);
              }
              if (/<a:prstGeom\b[^>]*\/>/.test(picBlock)) {
                return picBlock.replace(/<a:prstGeom\b[^>]*\/>/, geomXml);
              }
              if (picBlock.includes("</a:xfrm>")) {
                return picBlock.replace("</a:xfrm>", "</a:xfrm>" + geomXml);
              }
              return picBlock.replace("</p:spPr>", geomXml + "</p:spPr>");
            });
            if (n > 0) {
              zip.file(sf, xml);
              changed = true;
              console.log(`[RUN ${runId}] patch ${sf}: rounded corners on ${n} image(s)`);
            }
          }
        }
      } catch (e) {
        console.warn(`[RUN ${runId}] rounded-corner injection failed:`, e.message);
      }
    }

    // ── Fix 7: Freeform (custGeom) shapes ──
    // The LLM emits a placeholder shape at the correct bounding box; replace its geometry with
    // the real freeform path (built as OOXML custGeom), matched by bbox. Unmatched shapes stay.
    if (Array.isArray(shapeGeoms) && shapeGeoms.length) {
      try {
        const EMU = 914400, TOL = 0.06;
        const slideFiles7 = Object.keys(zip.files).filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f));
        for (const sf of slideFiles7) {
          let xml = await zip.files[sf].async("string");
          let n = 0;
          xml = xml.replace(/<p:sp(?:\s[^>]*)?>[\s\S]*?<\/p:sp>/g, (sp) => {
            if (!/<a:prstGeom\b/.test(sp) && !/<a:custGeom\b/.test(sp)) return sp;
            const off = sp.match(/<a:off\s+x="(-?\d+)"\s+y="(-?\d+)"\s*\/>/);
            const ext = sp.match(/<a:ext\s+cx="(\d+)"\s+cy="(\d+)"\s*\/>/);
            if (!off || !ext) return sp;
            const x = (+off[1]) / EMU, y = (+off[2]) / EMU;
            const cx = +ext[1], cy = +ext[2];
            const w = cx / EMU, h = cy / EMU;
            const m = shapeGeoms.find((g) =>
              g && g.left != null &&
              Math.abs(g.left - x) <= TOL && Math.abs(g.top - y) <= TOL &&
              Math.abs(g.width - w) <= TOL && Math.abs(g.height - h) <= TOL &&
              Array.isArray(g.points) && g.points.length >= 2);
            if (!m) return sp;
            const geom = (Array.isArray(m.raw) && m.raw.length)
              ? buildCustGeomRaw(m.raw)
              : buildCustGeom(m.points, m.close, cx, cy);
            n++;
            if (/<a:prstGeom\b[\s\S]*?<\/a:prstGeom>/.test(sp)) return sp.replace(/<a:prstGeom\b[\s\S]*?<\/a:prstGeom>/, geom);
            if (/<a:prstGeom\b[^>]*\/>/.test(sp)) return sp.replace(/<a:prstGeom\b[^>]*\/>/, geom);
            if (/<a:custGeom\b[\s\S]*?<\/a:custGeom>/.test(sp)) return sp.replace(/<a:custGeom\b[\s\S]*?<\/a:custGeom>/, geom);
            return sp;
          });
          if (n > 0) {
            zip.file(sf, xml);
            changed = true;
            console.log(`[RUN ${runId}] patch ${sf}: injected ${n} freeform custGeom`);
          }
        }
      } catch (e) {
        console.warn(`[RUN ${runId}] freeform injection failed:`, e.message);
      }
    }

    // ── Fix 8: Remove PPTXGenJS's unused auto-generated "DEFAULT" layout ──
    // PPTXGenJS always creates one extra slideLayout named "DEFAULT" alongside any
    // real defineSlideMaster() layouts, even when every addSlide() names a real
    // master. It carries no content and no slide ever uses it, but it inflates the
    // layout count PowerPoint shows in Slide Master view (e.g. 11 instead of the
    // template's 10). Remove it ONLY when a slide-by-slide scan confirms zero
    // slides reference it — never touch a layout that is actually in use.
    try {
      const usedLayoutFiles = new Set();
      for (const sf of Object.keys(zip.files).filter((f) => /^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/.test(f))) {
        const relsXml = await zip.files[sf].async("string");
        for (const m of relsXml.matchAll(/Target="(?:\.\.\/)?slideLayouts\/(slideLayout\d+\.xml)"/g)) {
          usedLayoutFiles.add(m[1]);
        }
      }

      const masters8 = Object.keys(zip.files).filter((f) => /^ppt\/slideMasters\/slideMaster\d+\.xml$/.test(f));
      for (const mf of masters8) {
        const masterRelsPath = mf.replace(/slideMasters\/(slideMaster\d+\.xml)$/, "slideMasters/_rels/$1.rels");
        if (!zip.files[masterRelsPath]) continue;
        let masterXml = await zip.files[mf].async("string");
        let masterRelsXml = await zip.files[masterRelsPath].async("string");

        // rId -> layout filename, restricted to slideLayout relationships.
        const rid2layout = {};
        for (const m of masterRelsXml.matchAll(/<Relationship\b[^>]*Id="(rId\d+)"[^>]*Target="(?:\.\.\/)?slideLayouts\/(slideLayout\d+\.xml)"[^>]*\/>/g)) {
          rid2layout[m[1]] = m[2];
        }

        for (const [rid, layoutFile] of Object.entries(rid2layout)) {
          if (usedLayoutFiles.has(layoutFile)) continue; // in use by a real slide — never touch
          const layoutPath = `ppt/slideLayouts/${layoutFile}`;
          if (!zip.files[layoutPath]) continue;
          const layoutXml = await zip.files[layoutPath].async("string");
          const nameMatch = layoutXml.match(/<p:cSld[^>]*\bname="([^"]*)"/);
          if (!nameMatch || nameMatch[1] !== "DEFAULT") continue; // only ever remove PptxGenJS's own default

          // Remove the master's <p:sldLayoutId> entry pointing at this rId.
          const sldLayoutIdRe = new RegExp(`<p:sldLayoutId\\b[^>]*r:id="${rid}"[^>]*/>`);
          if (!sldLayoutIdRe.test(masterXml)) continue; // structure not as expected — bail, don't guess
          masterXml = masterXml.replace(sldLayoutIdRe, "");

          // Remove the master's own relationship entry for this rId.
          const relEntryRe = new RegExp(`<Relationship\\b[^>]*Id="${rid}"[^>]*/>`);
          if (!relEntryRe.test(masterRelsXml)) continue;
          masterRelsXml = masterRelsXml.replace(relEntryRe, "");

          // Remove the [Content_Types].xml Override for this layout (if present).
          const ct = zip.files["[Content_Types].xml"];
          if (ct) {
            const ctXml = await ct.async("string");
            const overrideRe = new RegExp(`<Override\\b[^>]*PartName="/ppt/slideLayouts/${layoutFile}"[^>]*/>`);
            if (overrideRe.test(ctXml)) {
              zip.file("[Content_Types].xml", ctXml.replace(overrideRe, ""));
            }
          }

          zip.remove(layoutPath);
          const layoutRelsPath = layoutPath.replace(/slideLayouts\/(slideLayout\d+\.xml)$/, "slideLayouts/_rels/$1.rels");
          if (zip.files[layoutRelsPath]) zip.remove(layoutRelsPath);

          changed = true;
          console.log(`[RUN ${runId}] patch: removed unused DEFAULT layout ${layoutFile} from ${mf}`);
        }

        zip.file(mf, masterXml);
        zip.file(masterRelsPath, masterRelsXml);
      }
    } catch (e) {
      console.warn(`[RUN ${runId}] unused-DEFAULT-layout removal failed:`, e.message);
    }

    // ── Fix 9: Precompute normAutofit fontScale so "shrink text on overflow" renders ──
    // PptxGenJS emits a bare <a:normAutofit/> for fit:'shrink' but never computes the
    // scale, so renderers show full-size text that overflows its box. Estimate the
    // fit against the box (text is resolved literals by now) and inject fontScale +
    // lnSpcReduction so LibreOffice/PowerPoint actually shrink the text.
    try {
      const slideFiles9 = Object.keys(zip.files).filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f));
      for (const sf of slideFiles9) {
        let xml = await zip.files[sf].async("string");
        let n = 0;
        xml = xml.replace(/<p:sp(?:\s[^>]*)?>[\s\S]*?<\/p:sp>/g, (sp) => {
          if (!/<a:normAutofit\s*\/>/.test(sp)) return sp; // only bare (uncomputed) autofit
          let pct;
          try { pct = computeAutofitScale(sp); } catch { return sp; }
          if (pct == null || pct >= 100) return sp;
          const lnRed = pct <= 70 ? 20000 : 10000;
          n++;
          return sp.replace(
            /<a:normAutofit\s*\/>/,
            `<a:normAutofit fontScale="${pct * 1000}" lnSpcReduction="${lnRed}"/>`,
          );
        });
        if (n > 0) {
          zip.file(sf, xml);
          changed = true;
          console.log(`[RUN ${runId}] patch ${sf}: computed autofit fontScale for ${n} text box(es)`);
        }
      }
    } catch (e) {
      console.warn(`[RUN ${runId}] autofit fontScale injection failed:`, e.message);
    }

    // ── Fix 10: Replace the master's generic <p:txStyles> with the template's real one ──
    // PptxGenJS has no API for per-outline-level (title/body/other, lvl1-9) master
    // text styles, so it always emits its own generic default. When the template's
    // real <p:txStyles> was carried through as a comment (see the /run handler),
    // swap it in — pure text formatting, no image/rels dependencies, so a direct
    // substitution is safe.
    if (masterTxStylesXml && masterTxStylesXml.includes("<p:txStyles") && masterTxStylesXml.includes("</p:txStyles>")) {
      try {
        const masters9 = Object.keys(zip.files).filter((f) => /^ppt\/slideMasters\/slideMaster\d+\.xml$/.test(f));
        for (const mf of masters9) {
          const masterXml = await zip.files[mf].async("string");
          if (!/<p:txStyles>[\s\S]*?<\/p:txStyles>/.test(masterXml)) continue;
          const patched = masterXml.replace(/<p:txStyles>[\s\S]*?<\/p:txStyles>/, masterTxStylesXml);
          if (patched !== masterXml) {
            zip.file(mf, patched);
            changed = true;
            console.log(`[RUN ${runId}] patch ${mf}: replaced generic <p:txStyles> with the template's real one`);
          }
        }
      } catch (e) {
        console.warn(`[RUN ${runId}] txStyles replacement failed:`, e.message);
      }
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
 * Build the wrapper script that sandboxes LLM-generated code.
 * Key features:
 * - Patches writeFile to use write('nodebuffer') + fs.writeFileSync (reliable)
 * - Auto-captures pptx instances for fallback
 * - Resolves shape name aliases (camelCase, lowercase, etc.)
 * - Resolves string shape arguments in addShape()
 */
function buildWrapper(code, imageMap) {
  // Neutralize LLM re-declarations of the injected `images` var. A `const images = ...` (or `let`)
  // shadows the injected binding and self-references it before init → TDZ crash
  // ("Cannot access 'images' before initialization"). Rename the throwaway declaration so later
  // `images[...]` references resolve to our injected var instead.
  code = code.replace(/\b(const|let|var)\s+images\b/g, "$1 _droppedImages");

  // Same TDZ hazard for `PptxGenJS`: some LLM/sample code adds a habitual
  // `const PptxGenJS = require('pptxgenjs');` at the top, thinking it needs to
  // import the library itself. `const`/`let` are hoisted (with a temporal dead
  // zone) to the top of their enclosing block, so that line shadows the
  // wrapper's own top-level `function PptxGenJS(){...}` for the WHOLE script —
  // including every earlier `new PptxGenJS()` call, which now throws
  // "Cannot access 'PptxGenJS' before initialization". Uncaught inside the
  // async IIFE, so the failure is silent: no file, no stderr, just an empty
  // "ran but no .pptx" result. Renaming the throwaway declaration removes the
  // shadow entirely, matching the `images` fix above.
  code = code.replace(/\b(const|let|var)\s+PptxGenJS\b/g, "$1 _droppedPptxGenJS");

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
      const resolved = _resolveShape(shapeArg);
      // Guard: a CUSTOM_GEOMETRY with no (or <2) positional points renders as an INVISIBLE
      // shape — the block silently disappears. Fall back to a rectangle so it stays visible.
      if (resolved === _rawShapes.CUSTOM_GEOMETRY) {
        const pts = opts && Array.isArray(opts.points) ? opts.points : [];
        const positional = pts.filter(p => p && typeof p === 'object' && typeof p.x === 'number');
        if (positional.length < 2) {
          console.warn('[wrapper] CUSTOM_GEOMETRY without points -> RECTANGLE fallback (kept visible)');
          return origAddShape(_rawShapes.RECTANGLE, opts);
        }
      }
      return origAddShape(resolved, opts);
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

    // Fix: coerce bare strings inside an addText() runs array into { text } objects.
    // PptxGenJS sets item.options on each run and crashes on a raw string
    // ("Cannot create property 'options' on string"). LLMs sometimes mix strings
    // and objects in the array despite the prompt forbidding it.
    const origAddText = slide.addText.bind(slide);
    slide.addText = function(text, opts) {
      let t = text;
      if (Array.isArray(t)) {
        let coerced = false;
        t = t.map(item => {
          if (typeof item === 'string') { coerced = true; return { text: item }; }
          return item;
        });
        if (coerced) console.warn('[wrapper] addText(): coerced bare string run(s) to { text } objects');
      }
      return origAddText(t, opts);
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

// Export internals for testing; only start the server when run directly.
module.exports = { app, patchPptx, buildWrapper };

if (require.main === module) {
  const PORT = process.env.PORT || 8002;
  app.listen(PORT, () => {
    console.log(`pptxgenjs-runner listening on port ${PORT}`);
  });
}
