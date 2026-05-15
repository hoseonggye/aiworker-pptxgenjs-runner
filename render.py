#!/usr/bin/env python3
"""
Standalone PPTXGenJS render script — works as a plain script or inside Jupyter.

As a script:
    python render.py
    python render.py --to-image
    python render.py --out my.pptx

In a Jupyter cell:
    from render import render
    render(CODE)
    render(CODE, to_image=True)          # show slide previews (needs LibreOffice)
    render(CODE, images={"bg.png": ...}) # pass image bytes by filename

The service at localhost:8002 is used when available; falls back to running
node directly (no server needed) otherwise.
"""

import base64
import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path

RUNNER_DIR = Path(__file__).parent  # same directory as index.js / lib.js
SERVICE_URL = "http://localhost:8002"

# ── YOUR CODE HERE ─────────────────────────────────────────────────────────
CODE = """
let pptx = new PptxGenJS();
// Examples of practicing the basic spirit of SKMS with larger headers.
const slide4 = pptx.addSlide();
slide4.background = { color: 'FFFFFF' };
slide4.addText('Sharing Examples of Practicing the Basic Spirit of SKMS in Daily Work', { x: 0.92, y: 0.25, w: 11.8, h: 1.0, fontFace: 'Tw Cen MT', fontSize: 30, bold: true, color: '000000', fit: 'shrink', valign: 'top' });
const exY = 1.55;
const exH = 0.9;
const examples = [
  ['Good 4Ps', 'Act with professionalism, people focus, passion, and proactive ownership.'],
  ['Leading by Example', 'Show the standard first so the team can follow naturally.'],
  ['Teamwork', 'Share information early and help remove blockers together.'],
  ['Spirit', 'Keep a positive mindset and stay committed under pressure.'],
  ['SUPEX-centered', 'Choose the best practical solution that improves the whole process.']
];
examples.forEach((e, i) => {
  const y = exY + i * exH;
  slide4.addShape(pptx.shapes.ROUNDED_RECTANGLE, { x: 0.92, y, w: 11.5, h: 0.75, rectRadius: 0.08, line: { color: i % 2 === 0 ? '4D90EF' : '2BC2B4', pt: 1 }, fill: { color: i % 2 === 0 ? 'E8E8E8' : 'FFFFFF' } });
  slide4.addShape(pptx.shapes.ROUNDED_RECTANGLE, { x: 1.08, y: y + 0.08, w: 3.0, h: 0.5, rectRadius: 0.06, line: { color: i % 2 === 0 ? '4D90EF' : '2BC2B4', pt: 1 }, fill: { color: i % 2 === 0 ? '4D90EF' : '2BC2B4' } });
  slide4.addText(e[0], { x: 1.15, y: y + 0.12, w: 2.86, h: 0.28, fontFace: 'Tw Cen MT', fontSize: 20, bold: true, color: 'FFFFFF', fit: 'shrink', align: 'center', valign: 'mid' });
  slide4.addText(e[1], { x: 4.25, y: y + 0.08, w: 7.8, h: 0.35, fontFace: 'Avenir Next LT Pro Light', fontSize: 16, color: '000000', fit: 'shrink', valign: 'top' });
});"""
# ──────────────────────────────────────────────────────────────────────────


def render(code=CODE, output="output.pptx", to_image=False, images=None):
    """
    Execute PPTXGenJS code and write a .pptx file.

    Args:
        code:     PPTXGenJS JavaScript string. PptxGenJS is pre-imported.
        output:   Output filename (default: output.pptx).
        to_image: If True, also convert slides to PNG via LibreOffice.
        images:   {filename: bytes} dict — available in code as images["filename"].

    Returns the output path as a string.
    """
    images = images or {}
    pptx_bytes = _call_service(code, images) or _run_node(code, images)

    out = str(output)
    Path(out).write_bytes(pptx_bytes)
    print(f"Saved: {out}")

    if to_image:
        _to_images(out)

    return out


def _call_service(code, images):
    """Try the running local service. Returns bytes on success, None on failure."""
    try:
        import requests  # optional dependency
    except ImportError:
        return None
    try:
        image_map = {name: base64.b64encode(data).decode() for name, data in images.items()}
        resp = requests.post(
            f"{SERVICE_URL}/run",
            json={"code": code, "images": image_map},
            timeout=120,
        )
        resp.raise_for_status()
        return resp.content
    except Exception:
        return None


def _run_node(code, images):
    """Run PPTXGenJS code via node subprocess using lib.js. Returns bytes."""
    lib_path = RUNNER_DIR / "lib.js"
    node_modules = RUNNER_DIR / "node_modules"

    with tempfile.TemporaryDirectory(prefix="pptxgen_") as tmpdir:
        tmpdir = Path(tmpdir)

        # Write image files to temp dir
        image_map = {}
        for name, data in images.items():
            img_bytes = data if isinstance(data, (bytes, bytearray)) else base64.b64decode(data)
            img_path = tmpdir / name
            img_path.write_bytes(img_bytes)
            image_map[name] = str(img_path)

        # Bootstrap script: build wrapper via lib.js, run it, patch and emit bytes
        bootstrap = f"""
const {{ buildWrapper, patchPptx }} = require({json.dumps(str(lib_path))});
const fs = require('fs');
const path = require('path');
const {{ execSync }} = require('child_process');

const workDir = {json.dumps(str(tmpdir))};
const scriptPath = path.join(workDir, 'script.js');
fs.writeFileSync(scriptPath, buildWrapper(
    {json.dumps(code)},
    {json.dumps(image_map)}
));
execSync('node ' + JSON.stringify(scriptPath), {{
    cwd: workDir,
    env: {{ ...process.env, NODE_PATH: {json.dumps(str(node_modules))} }},
    timeout: 60000,
    stdio: 'inherit',
}});

const pptxName = fs.readdirSync(workDir).find(f => f.endsWith('.pptx'));
if (!pptxName) {{ process.stderr.write('No .pptx produced\\n'); process.exit(1); }}

(async () => {{
    let buf = fs.readFileSync(path.join(workDir, pptxName));
    buf = await patchPptx(buf, 'local');
    process.stdout.write(buf);
}})().catch(e => {{ process.stderr.write(String(e) + '\\n'); process.exit(1); }});
"""
        result = subprocess.run(
            ["node", "-e", bootstrap],
            cwd=str(RUNNER_DIR),
            capture_output=True,
            timeout=90,
        )
        if result.returncode != 0:
            sys.stderr.buffer.write(result.stderr)
            raise RuntimeError("node execution failed")
        if result.stderr:
            sys.stderr.buffer.write(result.stderr)
        return result.stdout


def _to_images(pptx_path):
    out_dir = Path(pptx_path).stem + "_images"
    os.makedirs(out_dir, exist_ok=True)
    try:
        subprocess.run(
            ["libreoffice", "--headless", "--convert-to", "png", "--outdir", out_dir, pptx_path],
            check=True,
        )
        print(f"Images saved to: {out_dir}/")
        # Jupyter inline preview (optional — no-op outside notebooks)
        try:
            from IPython.display import Image, display
            for img in sorted(Path(out_dir).glob("*.png")):
                display(Image(filename=str(img)))
        except ImportError:
            pass
    except (FileNotFoundError, subprocess.CalledProcessError) as e:
        print(f"Image conversion failed ({e}). Is LibreOffice installed?", file=sys.stderr)


if __name__ == "__main__":
    _to_image = "--to-image" in sys.argv
    _out_idx = sys.argv.index("--out") if "--out" in sys.argv else -1
    _output = sys.argv[_out_idx + 1] if _out_idx != -1 else "output.pptx"
    render(to_image=_to_image, output=_output)
