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
- `src/layout_director.py`: a deterministic page-direction pass that treats
  the template page as a carrier, not a planning instruction. It keeps the
  cover/closing structural, rejects dark divider pages for dense content,
  rejects sample hub/KPI scaffolds for text-only pages, moves paper figures
  and charts into the largest evidence slot, and distributes parallel text
  across matching card columns.
- `src/visual_pipeline.py`: chart rendering and visual asset placement.
- `src/pptx_builder.py`: styled native tables and editable slide construction.
- `core/svg_slot_injector.py`: PPT Master SVG-to-DrawingML integration.
- `core/icon_service.py`: indexed icon search and editable icon injection.

The direction pass also normalizes page titles. It strips model meta-prefixes
such as `保留关键证据：`, removes continuation suffixes, prefers source-grounded
card headings, and compacts titles to the target slot without inventing a
claim. This follows the upstream rule that the page brief owns content and
relationships while the executor owns the carrier and geometry.

The layout audit now treats the top navigation rail and its logo as template
chrome. It no longer reports the intentional overlap between a logo and a
`UNIVERSITY` navigation label as a body-text collision. Real body text,
figures, charts, and tables are still checked against the rendered safe area.

The local/offline route remains available for processing without API keys, but
it is explicitly labeled as a limited preview. Model mode is the default when
the configured text model is available.
