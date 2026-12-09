# PPT-Agent V1.1 Progress

Updated: 2026-12-09

Reference: `D:\download\ppt_agent_task_1_6.md`

## Status legend

- [x] Implemented and covered by tests
- [~] Implemented in a simplified form
- [ ] Missing or requires architecture migration

## Task 1: Template analysis and health

- [x] Vendor/ad page filtering, floating-note stripping, genre-page filtering.
- [x] Closing-slide detection and replaceable-stock-photo hashing.
- [x] Theme palette, slot geometry, grouped-shape traversal, navigation synchronization.
- [x] Template hash/version cache.
- [~] Canonical module is `src/template_analyzer.py`; the reference path `core/template_analyzer.py` is not used.
- [x] Persisted `health_report` with grade, score, usable layout inventory, theme fonts and actionable warnings.
- [x] Upstream 12,000+ SVG icon library, compact index, Chinese aliases,
  recoloring and native injection are integrated.

## Task 2: Multi-source ingestion and distillation

- [x] PDF, DOCX, PPTX, Markdown/text, spreadsheet, image, media, web, directory and ZIP ingestion.
- [x] Page-indexed source bundle, tables, image assets and sparse-page VLM fallback.
- [x] Conditional distillation with sections, metrics, references and abbreviation support.
- [x] PDF image extraction retains embedded images and now crops vector figures using `Figure N`/`图 N` caption anchors.
- [ ] Canonical module paths are `src/ingestors` and `src/distiller.py`, not `core/pdf_ingestor.py` and `core/distiller.py`.

## Task 3: Queue, state machine and model gateway

- [x] Deterministic workflow states and HITL suspension.
- [x] Persisted source bundle, plan, QA payload and resumable awaiting-confirmation jobs.
- [x] Two-worker local thread queue with bounded concurrency.
- [ ] Redis + ARQ distributed queue is not installed.
- [x] Server-Sent Events endpoint with snapshot, heartbeat and terminal events.
- [x] Per-job `RLock` serializes outline confirmation, regeneration and rebuilds within the current process.
- [ ] Provider failover and explicit thinking/non-thinking mode configuration are incomplete.

## Task 4: Narrative planning and visual routes

- [x] Academic narrative planner, speaker notes and HITL outline confirmation.
- [x] Paper figure, native table/chart, sandbox chart and AI/fallback concept routes.
- [x] Four deterministic 300-DPI sandbox chart types.
- [x] `editable_diagram` route and native rounded-shape/connector compiler.
- [x] Visual routing now exposes all five V1.1 routes.

## Task 5: OOXML building, rendering and repair

- [x] Native OOXML cloning, grouped-shape edits, pictures, tables, speaker notes and navigation.
- [x] LibreOffice renderer, code hard gates and Contact Sheet VLM reflection loop.
- [x] Failure states preserve the failed step instead of resetting the UI.
- [~] Canonical builder lives in `src/pptx_builder.py`; render/QA are split across `src/rendering.py`, `src/visual_qa.py` and `core/qc_reflector.py`.
- [ ] Dedicated render pool, memory hard-limit and per-task LibreOffice profile isolation are not explicit.

## Task 6: Web workbench and acceptance

- [x] Four-screen vanilla SPA, upload, outline confirmation, build/progress and delivery/download.
- [x] Optional access token, same-origin upload guard and retention cleanup.
- [x] Current REST endpoints for jobs, status, plan, confirm, repaint, preview and download.
- [ ] React + Vite + TypeScript client is not present.
- [x] SSE, template upload/profile endpoint, `confirm-outline` alias and slide-regenerate endpoint.
- [x] Natural-language per-slide refinement for trim, font, visual, layout and navigation actions.
- [x] Template IDs can be reused directly when creating a job.
- [x] Baseline `H160` synthetic regression and upload-trial tests exist.

## Verification log

- 2026-12-09: Repository audit started.
- Final local regression: 144 passed, 2 skipped.
- Working-tree fixes already present: grouped-shape fallback, cleanup protection, failure-state UI, 6-label confirmation handling, awaiting-job restoration, external-picture-safe QC.
- Benchmark attachments were ingested and planned through DeepSeek; an 11-page deck was rebuilt from the real template and 86-page PDF.
- Final deck re-opened in PowerPoint, exported to 11 PNGs, passed the code gate with populated notes, and received a manual page-by-page visual inspection.
- Known platform migration gaps remain: React/Vite, Redis/ARQ and provider
  failover.

## PPT Master Integration

- Upstream source: `https://github.com/hugohe3/ppt-master`
- Upstream license: MIT, preserved as `core/vendor/ppt_master/LICENSE`.
- Upstream converter:
  - `skills/ppt-master/scripts/svg_to_pptx.py`
  - `skills/ppt-master/scripts/svg_to_pptx/`
  - Python dependency closure: 143 vendored files.
- Upstream icon library:
  - `skills/ppt-master/templates/icons/`
  - 12,027 SVG files indexed after synchronization.
  - Style packs: `tabler-outline` 5,138; `simple-icons` 3,675;
    `phosphor-duotone` 1,518; `tabler-filled` 1,055; `chunk-filled` 641.
- PowerPoint SVG mapping constraints:
  - Root `viewBox` must use a zero origin, finite positive dimensions and
    PowerPoint-supported slide size; 1 SVG px maps to 9,525 EMU.
  - Native-stable primitives include ordinary shapes, lines, editable text,
    supported pictures, fills and outlines.
  - Tables/charts are native only with explicit replacement metadata and
    `--native-charts-and-tables`.
  - SmartArt, OLE, video, 3D, VBA and arbitrary Office extension XML do not
    have a generic SVG compiler mapping and require direct preservation or
    explicit fallback.
- Local integration:
  - `core/svg_slot_injector.py` compiles into a grouped `spTree` fragment,
    remaps relationship IDs, renumbers shape IDs and scales proportionally.
  - `core/icon_service.py` provides Chinese alias lookup, fuzzy search,
    recoloring and native icon injection.
  - `src/pptx_builder.py` now supports `svg_content` and `icon_placements`.
  - Large upstream assets are ignored; indexes and adapters are committed.
- Required rebuild commands:

```powershell
.\.venv\Scripts\python.exe scripts\vendor_ppt_master.py
.\.venv\Scripts\python.exe scripts\sync_ppt_master_icons.py
$env:PYTHONUTF8='1'
.\.venv\Scripts\python.exe -m pytest -q
```

- Latest full regression: `149 passed, 2 skipped`.
- Local SVG test compiled three rounded process nodes, two arrows and Chinese
  labels into an editable group; two themed icons were also injected.
- Next builder call points:
  - Set `SlidePagePlan.svg_content` for a full SVG definition.
  - Set `SlidePagePlan.icon_placements` for per-slide native icons.
  - Both are applied by `src/pptx_builder.py` when the page uses the
    `editable_diagram` route.

## Quality Pipeline

- Model mode now defaults on the upload page; the offline route is retained as
  a limited preview rather than the recommended delivery path.
- Added a deterministic page-direction pass inspired by PPT Master's
  `page job → composition → carrier` contract (`src/layout_director.py`).
  - Content pages can no longer reuse the cover or a dark section-divider page.
  - Paper figures and generated charts are retargeted to the largest evidence
    slot instead of four-column thumbnail slots.
  - Parallel text is mapped to card headers and detail slots with title
    compaction; sample hub/KPI scaffolds are rejected for text-only pages.
  - Titles strip planner meta-prefixes and continuation suffixes while staying
    grounded in source text.
- The layout audit now treats the top navigation rail and logo as template
  chrome, preventing false red error markers for the logo/`UNIVERSITY` overlap.
- Added a narrative-editor pass inspired by PPT Master's communication contract
  and page-rhythm rules.
  - Selects a 10-12 page presentation roster.
  - Removes blank, duplicate, fragment-title, and repeated table pages.
  - Rewrites page titles as supported action/topic titles.
  - Adds a grounded per-page takeaway where the template has an empty aside or
    commentary slot.
- Added deterministic page-boundary handling:
  - Restores a template cover when the plan starts on a body prototype.
  - Restores the template closing slide when the editor drops it.
  - Replaces repeated dark section-divider pages with content-oriented layouts.
- Added bounded table-to-chart promotion:
  - Up to four numeric table pages become chart-with-commentary pages.
  - Exact or non-numeric tables remain native PowerPoint tables.
  - Cached chart tables are rendered through the existing chart pipeline.
- Added table capacity degradation:
  - Oversized tables retain the rows and columns that fit and emit a warning;
    they no longer abort the entire job.
  - Text or table rows containing an unverified number are removed or grounded
    without discarding the rest of the deck.
- Added native table styling for headers, alternating row fills, numeric
  alignment and dark/light contrast.
- Added regression coverage for narrative editing, page-count pruning,
  table-to-chart promotion, cover/closing restoration and static asset
  revalidation.
- Added regression coverage for layout direction, title compaction, evidence
  slot selection, duplicate page pruning, and header-chrome collision
  exclusion.

## Latest Local Verification

- Full Python regression: `169 passed, 2 skipped`.
- Real template `综述论文答辩PPT模板.pptx` with the local PDF ingestion route:
  16 template pages analyzed, 86-page paper ingested, 15 tables and 18 image
  assets extracted, 14-page editable local preview built and rendered.
- The local preview is not presented as a model-quality result because this
  machine currently has no LLM/VLM key. Model-mode deployment remains the
  public delivery path.

## Release

- Railway deployment `7dc335d0-9d81-4a00-91fa-44ea085ae0f0` succeeded.
- Public URL: `https://ppt-agent-production-4c3b9f47.up.railway.app`
- `/healthz` returned `ok`.
- DeepSeek `deepseek-flash` remains available.
- GitHub image workflow completed successfully after moving Cairo-heavy
  dependencies out of the runtime build path.
- Contact Sheet defects now map through the imported `QAIssue` model; the
  prior `NameError` path is covered by a regression test.

