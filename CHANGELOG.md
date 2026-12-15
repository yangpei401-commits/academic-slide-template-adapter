# Changelog

All notable changes to `academic-slide-template-adapter` (pgdeck). Dates are local build dates; all results quoted here are from synthetic local self-tests, not benchmark scores.

## [1.1.0] — 2026-12-15

### Added
- **Placeholder-linked native exhibits**: tables and charts built into a content placeholder now receive `<p:ph idx=… type=…>` on `p:graphicFrame/p:nvGraphicFramePr/p:nvPr` and take over the placeholder name (`placeholder_linked_exhibit`). Audit counts them (`table_placeholder_linked`, `chart_placeholder_linked`) and validates their layout linkage/geometry.
- **Plan pre-flight validation** (`deckctl.py validate-plan`): dependency-free structural/semantic checks (kinds, figure paths, layout names against a template, table/chart/metrics shapes, chart types, scatter x-values, evidence anchors, `slide_count_target`). `build` runs it internally and refuses invalid plans; `build_report.json` gains `plan_validation`.
- **Template brief** (`inspect-template --brief`): writes `template_brief.md/.json` with a compact layout/theme cheat-sheet and prints only that view.
- **Page-scoped evidence verification**: `audit` parses `<!-- page: N -->` markers from `source_text.md`; quotes are normalized (NFKC, punctuation/whitespace stripped) and checked on the cited page first; label/quote page mismatches are warnings (`evidence_page_mismatch`, anchor `partial`, `page_match=false`); numeric tokens are checked on cited pages first, with `numeric_page_mismatch` (found elsewhere) distinct from `numeric_claims_unverified` (not found); summary adds `numeric_scope`, `page_scope` fields.
- **Layout sanity checks**: partial-overlap detection (`shape_overlap`; full containment such as text-on-card allowed), title wrapping (`title_wraps`), caption alignment/proximity (`caption_detached`; layout caption placeholders allow larger gaps), and fontTools glyph-coverage check (`glyph_missing`).
- **Renderer robustness**: `--help`-driven flag/template discovery for `office-renderer`, `%PDF` validation, `PGDECK_RENDERER_CMD` environment variable, `{outdir}` PDF pickup, broader argument forms, `onlyoffice-converter` handling; PyMuPDF/pypdf fallbacks for PDF pages, fonts and per-page images when Poppler tools are missing (`fonts_source`/`images_source` in the summary).
- **Source figure assets**: caption-guided page crops (~220 DPI) and PyMuPDF embedded-image fallback; manifest `figure_assets` + per-caption `image_candidates`; inferred caption entries when a crop exists without parsed caption.
- **Starting deck complex-shape detection** (`group`, `connector`, `smartart`, `ole_object`, `custom_geometry`) and `extract-deck --render` producing PNG page renders and `page_render` / `_page_render` fallback paths.
- **In-place upgrades**: deck-wide title-size normalization across slides sharing a layout; native table row-height growth or font compaction (10 pt floor), logged as `resize_table_rows` / `shrink_table_to_fit`.
- **Nested `output_contract` support**: recursive placeholder/empty-leaf filling with semantic key mapping (any depth), nested file-path mapping (including `<case_id>`/`<slide_count>` tokens), `contract_fill` record (`fields_filled`, `filled_paths`, `unresolved`), and recursive `verify-output` checks.
- **Accessibility & theme linkage**: `descr` alt text on pictures, tables and charts (`alt` field or caption-derived); table header text, metric values and labels now use theme `schemeClr` rather than hard-coded RGB.
- **Self-test & ecosystem files**: `deckctl.py selftest` with fully synthetic fixtures (20 checks), `LICENSE.txt` (MIT), `CONTRIBUTING.md` (including a ready-to-copy GitHub Actions workflow), GitHub issue/PR templates.

### Changed
- Content rectangles now start below the **actual title shape bottom** (fixes title vs. metric-card overlap caused by consuming the title group before computing the content rect).
- `contain` figures with captions landing in a non-picture content placeholder are rebuilt as a contained picture in the upper band with a reserved caption band (logged fallback), instead of overlapping the caption with the picture.
- Font discovery resolves Windows/offline font family names via filename hints and lazy fontTools name-table parsing, complementing `fc-list`/`fc-match`.
- Audit schema `pgdeck-audit/1.1`, render `pgdeck-render/1.1`, result `pgdeck-result/1.1`, starting deck `pgdeck-starting-deck/1.1`.
- Package version `1.1.0`; file count 32 (still text-only, < 2 MB).

### Fixed
- `shape_overlap` false positives on layout-provided caption placeholders (deliberate spacing) and `glyph_missing` false positives when theme EA fonts were not indexed by family name on Windows.
- Metric cards overlapping tall title placeholders on layouts with 1.25 in titles.
- `verify-output` now fails on nested missing contract keys instead of checking only top level.

## [1.0.0] — 2026-12-15

- Initial public release: template inspection, source extraction (PDF/MD/DOCX/images), template-faithful builder with placeholder inheritance and fit ladder, native tables/charts/metrics, speaker notes, independent audit (template/fit/fonts/images/tables/evidence/numbers), renderer detection + PDF/PNG verification, finalize/verify-output, in-place normalization, CLI `pipeline`.
- Synthetic local validation: 8-slide deck, audit 0 fail / 0 warn, 8/8 anchors, 20/20 numeric tokens, mock render 8 pages, full pipeline in ~2.6 s.
