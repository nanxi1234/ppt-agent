# PPT Master Quality Pipeline

The default model workflow borrows four principles from the vendored
`hugohe3/ppt-master` project instead of treating it as an SVG-only converter.

1. **Plan the communication before the page.** A narrative-editor pass runs
   after slot filling. It selects a presentation-sized roster, removes blank or
   duplicate pages, rewrites fragment labels into action titles, and records a
   grounded takeaway for each retained page.
2. **Choose the information model deliberately.** Numeric comparison tables
   that fit a chart-capable layout become chart pages. Exact or non-numeric
   tables remain native PowerPoint tables.
3. **Preserve page rhythm.** The pipeline restores the template cover and
   closing roles and retargets repeated dark section-divider pages to
   content-oriented layouts.
4. **Fail closed or degrade safely.** Unsupported SVG conversion fails
   explicitly. Oversized tables are bounded to the slot's capacity with a
   visible warning. Missing or expired jobs no longer look like successful
   downloads.

Relevant implementation:

- `src/planner.py`: narrative editing, blank-page pruning, layout
  diversification, table promotion, cover/closing restoration.
- `src/visual_pipeline.py`: chart rendering and visual asset placement.
- `src/pptx_builder.py`: styled native tables and editable slide construction.
- `core/svg_slot_injector.py`: PPT Master SVG-to-DrawingML integration.
- `core/icon_service.py`: indexed icon search and editable icon injection.

The local/offline route remains available for processing without API keys, but
it is explicitly labeled as a limited preview. Model mode is the default when
the configured text model is available.
