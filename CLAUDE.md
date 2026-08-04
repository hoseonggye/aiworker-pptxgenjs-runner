# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What This Is

A Node.js microservice that safely executes LLM-generated PPTXGenJS JavaScript code in isolated temp directories and returns generated PowerPoint (.pptx) files. Part of the AIWorker ecosystem.

The entire application is a single file: `index.js` (~600 lines, no TypeScript, no build step).

## Commands

```bash
npm start          # Start the server (port 8002)
node index.js      # Same thing

# Docker
docker build -t pptxgenjs-runner .
docker run -p 8002:8002 pptxgenjs-runner

# Manual test
curl -X POST http://localhost:8002/run \
  -H "Content-Type: application/json" \
  -d '{"code": "let pptx = new PptxGenJS(); let slide = pptx.addSlide(); slide.addText(\"Hello\", {x:1, y:1}); pptx.writeFile({fileName:\"test.pptx\"});"}'
```

There are no tests, linting, or type checking configured.

## Architecture

### Request Flow

```
POST /run { code, images? }
  → Create /tmp/pptxgen/{uuid}/ workdir
  → Write base64 images to disk
  → buildWrapper() wraps LLM code with defensive patches
  → execSync('node script.js') with 60s timeout
  → patchPptx() fixes OOXML validity issues via jszip
  → Return binary .pptx (cleanup workdir in finally block)
```

### Three Core Functions in index.js

1. **`buildWrapper(code, imageMap, workDir)`** (~240 lines) - Wraps arbitrary LLM code with:
   - Shape name alias Proxy (resolves `rect`/`RECT`/`rectangle`/`RECTANGLE` etc.)
   - Image path map injection + `addImage()` guards (skip undefined paths)
   - Chart data normalization (`_normalizeChartData`) for inconsistent LLM output formats
   - `writeFile()` patching to use `fs.writeFileSync` directly
   - Constructor aliases (`pptxgen`, `PptxGen`, `pptxGen`, `PPTXGENJS`)
   - `require('pptxgenjs')` hijacking to return wrapped constructor
   - Auto-fallback `writeFile()` if no .pptx detected and `__pptxInstance` exists

2. **`patchPptx(buffer)`** - Post-processes PPTX ZIP to fix 6 categories of OOXML issues:
   - Ghost slideMaster entries in `[Content_Types].xml`
   - Duplicate `cNvPr` id values within slides
   - Out-of-range attributes (alpha, blurRad, dist, dir)
   - Empty/missing XML elements (`<a:ln/>`, `<a:effectLst/>`, anchor values)
   - Fake PNG files (SVG bytes in .png containers from PPTXGenJS v4+)
   - Empty placeholder shapes (`<p:sp>` with `<p:ph>` and no text) that PowerPoint
     renders as "Click to add title / body" prompts

3. **`POST /run` handler** - Orchestrates the flow above with UUID-based run isolation, timing metrics, and structured error responses.

### Key Design Decisions

- **No true sandbox**: Code runs via `execSync` in an isolated temp dir, but this is NOT a security sandbox. The Docker container is the security boundary.
- **Graceful degradation**: If `patchPptx()` fails, the original unpatched file is returned with a warning log.
- **All logging uses `[RUN {runId}]` prefix** with optional `[TIMING]` for perf tracking.
- **jszip is lazy-loaded** inside `patchPptx()` only when needed (not a declared dependency in package.json but present in node_modules).

## Deployment

- **CI/CD**: Azure Pipelines (`azure-pipelines.yml`) - builds Docker image, pushes to ACR, deploys to AKS after manual approval
- **K8s namespace**: `aiworker-tools` (configs in `deployment/k8s/`)
- **Resources**: 50m-200m CPU, 256Mi-500Mi memory, 1 replica
- **Port**: 8002 (hardcoded, no env config)
