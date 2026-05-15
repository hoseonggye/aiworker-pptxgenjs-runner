#!/usr/bin/env node
/**
 * Standalone PPTXGenJS render script.
 *
 * Usage:
 *   node render.js               # writes output.pptx in the current directory
 *   node render.js --to-image    # also converts slides to PNG (requires LibreOffice)
 *   node render.js --out my.pptx # custom output filename
 *
 * Edit the CODE variable below with your PPTXGenJS code.
 * PptxGenJS is pre-imported — start with: new PptxGenJS() or new pptxgen()
 */

"use strict";

const fs = require("fs");
const os = require("os");
const path = require("path");
const { execSync } = require("child_process");
const { randomUUID } = require("crypto");
const { buildWrapper, patchPptx } = require("./lib");

// ── YOUR CODE HERE ─────────────────────────────────────────────────────────
const CODE = `
// SKMS use score comparison
{
  const slide = prs.addSlide();
  addBase(slide);
  addDecor(slide, 1);

  slide.addText('How Much Do We Use SKMS?', {
    x: 0.9,
    y: 0.34,
    w: 9.4,
    h: 0.52,
    fontFace: 'Tw Cen MT',
    fontSize: 30,
    bold: true,
    color: '000000',
    fit: 'shrink',
    valign: 'top',
  });
  slide.addText('Agreement score vs actual utilization score', {
    x: 0.92,
    y: 0.9,
    w: 6.4,
    h: 0.26,
    fontFace: 'Avenir Next LT Pro Light',
    fontSize: 14,
    color: '5B5160',
    valign: 'top',
  });

  slide.addChart(pptx.ChartType.column, [
    { name: 'Score', labels: ['Agreement', 'Use'], values: [83, 73] },
  ], {
    x: 0.95,
    y: 1.6,
    w: 6.1,
    h: 4.65,
    chartColors: ['4D90EF'],
    showLegend: false,
    showTitle: false,
  });

  addMetricTile(slide, 7.5, 1.75, 4.0, 1.35, 83, 'Agreement', '4D90EF');
  addMetricTile(slide, 7.5, 3.35, 4.0, 1.35, 73, 'Use', 'FF9413');

  slide.addShape(pptx.ShapeType.roundRect, {
    x: 7.5,
    y: 5.0,
    w: 4.0,
    h: 1.0,
    rectRadius: 0.08,
    line: { color: '2BC2B4', pt: 1 },
    fill: { color: 'F2FBFA' },
  });
  slide.addText('Gap: 10 points', {
    x: 7.7,
    y: 5.22,
    w: 3.6,
    h: 0.3,
    fontFace: 'Tw Cen MT',
    fontSize: 20,
    bold: true,
    color: '2BC2B4',
    align: 'center',
    valign: 'top',
    fit: 'shrink',
  });
  addFooter(slide, 5);
}
`;
// ──────────────────────────────────────────────────────────────────────────

async function main() {
  const args = process.argv.slice(2);
  const toImage = args.includes("--to-image");
  const outIdx = args.indexOf("--out");
  const outputFile = path.resolve(outIdx !== -1 ? args[outIdx + 1] : "output.pptx");

  const workDir = path.join(os.tmpdir(), "pptxgen", randomUUID());
  fs.mkdirSync(workDir, { recursive: true });

  try {
    const scriptPath = path.join(workDir, "script.js");
    fs.writeFileSync(scriptPath, buildWrapper(CODE, {}));

    try {
      execSync(`node "${scriptPath}"`, {
        cwd: workDir,
        env: { ...process.env, NODE_PATH: path.join(__dirname, "node_modules") },
        timeout: 60000,
        stdio: "inherit",
      });
    } catch (err) {
      console.error("Script execution failed.");
      process.exit(1);
    }

    const pptxName = fs.readdirSync(workDir).find((f) => f.endsWith(".pptx"));
    if (!pptxName) {
      console.error("No .pptx file produced. Make sure your code calls pptx.writeFile() or creates a PptxGenJS instance.");
      process.exit(1);
    }

    let buffer = fs.readFileSync(path.join(workDir, pptxName));
    buffer = await patchPptx(buffer, "local");

    fs.writeFileSync(outputFile, buffer);
    console.log(`Saved: ${outputFile}`);

    if (toImage) {
      const outDir = path.join(path.dirname(outputFile), path.basename(outputFile, ".pptx") + "_images");
      fs.mkdirSync(outDir, { recursive: true });
      try {
        execSync(`libreoffice --headless --convert-to png --outdir "${outDir}" "${outputFile}"`, {
          stdio: "inherit",
        });
        console.log(`Images saved to: ${outDir}/`);
      } catch {
        console.error("Image conversion failed. Is LibreOffice installed?");
      }
    }
  } finally {
    fs.rmSync(workDir, { recursive: true, force: true });
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
