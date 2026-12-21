# Changelog

All notable changes to `academic-slide-template-adapter` (pgdeck). Dates are local build dates; all results quoted here are from synthetic local self-tests, not benchmark scores.

## [1.3.0] — 2026-12-21

### Added
- **Renderer diagnostics**: `render` issue levels now `info`/`warn`/`fail`; Type3/mock font notices and mock-only missing-image notices are `info` (not counted in status), real non-Type3 non-embedded fonts remain `warn`; `font_diagnostics` (Type3 list, non-embedded count) in `render_report.json`; failed renderer reporting verified by selftest (`failed` + `pdf_export_failed`).
- **Preview visual statistics**: `preview_ink_ratio`, `preview_bbox`, `preview_border_ink` per slide; `blank_render` now also checks ink ratio; `preview_content_near_edge` warning for dark border bleed (skipped for full dark backgrounds); `summary.visual_checks` and `summary.infos`.
- **Starting-deck complex-object fallback**: `extract-deck --render` crops per-object `assets/complex_sNN_k.png` images from rendered pages and records `fallback_image`, `complex_fallbacks` (`starting_deck/1.2`); Markdown summary lists them.
- **Source extraction depth**: OCR returns mean confidence, low-confidence pages and actual language packs (`ocr_pages`); XLSX reader fills merged ranges where openpyxl exposes them and supports `inlineStr` in raw XML; DOCX raw-XML fallback preserves headings and tables; CSV/TSV encoding fallback UTF-8/GB18030/Big5/Latin-1.
- **Typography/constraints**: CJK kinsoku in `textfit` (closing punctuation cannot start a line, opening punctuation cannot end one); Chinese numerals parsed for slide count and duration (`八页`, `五分钟`, `二十页`); audience regex excludes trailing punctuation; draft slide notes quote the first extracted sentence with the anchor when available.
- **Layout inheritance**: multi-figure grids prefer picture-placeholder geometry (`geometry_source: picture_placeholder`) and only log `placeholder_fallback` when no usable picture placeholder exists.
- **Output/contract**: extension-driven contract inference (`<presentation.pptx>`, `<audit.json>`, `<executive_summary>`, `<list>`), additional Chinese aliases; additive `result.executive_summary`, `primary_limitations`, `status_rationale`; schema versions `pgdeck-result/1.3`, `pgdeck-render/1.3`, `pgdeck-audit/1.3`, `pgdeck-source/1.2`; plan schema accepts 1.0–1.3; `pipeline` reports `timings_s`.
- **Benchmark ablation**: one-fault-at-a-time checks (`image_distorted`, `chart_data_mismatch`, `plan_is_draft`, `notes_missing`) recorded in `benchmark.json/.md` (synthetic, not a platform score).
- **Docs**: `docs/renderer-compatibility.md`, `docs/security-and-ci.md`; README/SKILL/SUBMISSION/design/references updated for 1.3; 48 files total.

### Fixed
- Title-size outlier threshold unified at 8 pt (`inplace` normalization and `audit.title_size_outliers`), removing spurious audit warnings on legitimate 44 vs 37 pt fit pairs while still catching injected outliers.
- `draft.ENTITY_RE` regular expression closing parenthesis (latent import-time failure exposed by selftest).
- Numeric normalization handles `.5` vs `0.5`, trailing zeros and Unicode minus/dash; quote normalization dehyphenates line breaks and soft hyphens.
- Multi-figure grid no longer always logs a placeholder fallback when the layout supplies picture-placeholder geometry.
- `selftest --full` now 33 checks.

## [1.2.0] — 2026-12-21

### Added
- **Bootstrap and routing**: `init` (doctor + extract-source + inspect-template + template-lint + draft-plan + autofix + validate-plan, parses constraints from `case.json`/`task.md`), `draft-plan`, `plan-autofix`, `route`, `template-lint`, and `pipeline --mode auto|build|inplace` + `--draft-plan` + `--slides`/`--language`; pipeline writes `template_brief.json` + `template_lint.json` and reports mode/route/elapsed.
- **Template lint** (`template_lint.json/.md`): layouts/masters/theme stats, layouts without title/content, duplicate placeholder idx, missing picture placeholder, theme font/color gaps, unusual aspect, latent footer geometry; `docs/template-authoring.md` explains fixes.
- **Multi-figure slides**: `figures` (1–6, 2–6 placed) + `figure_grid`/`figures_layout` (`[cols, rows]`, `"2x1"`, column count); per-figure caption band + alt text; validate-plan/build support; evidence map includes `exhibits.figures`.
- **Vector/raster asset normalisation**: SVG/EMF/WMF via cairosvg/inkscape/LibreOffice/ImageMagick/rsvg-convert; PDF via pdftoppm; CMYK/YCbCr/LAB/I;16/F/1/huge/TIFF/BMP → RGB PNG; conversion cache; unconvertible vector skipped with `figure_skipped` warning; logged as `asset_converted`.
- **Chart fallback**: native chart failure → matplotlib PNG (`chart_fallback` `matplotlib_png`) → native table (`native_table`); chart font follows theme minor Latin when supported.
- **Source breadth**: `.csv/.tsv` and `.xlsx/.xlsm` tables (openpyxl or raw XML fallback) in `tables_data`/`tables`; `.potm` templates recognised; Poppler-only caption crops via `pdftotext -bbox-layout` + `pdftoppm` + Pillow (`method: poppler_bbox`, `dpi: 220`, `bbox_pt`); tesseract OCR for scanned PDFs with adaptive `eng`/`chi_sim` selection (`ocr_pages`, warning).
- **Contract robustness**: Chinese/English alias keys, nested list-of-dicts, `/app/output/...` absolute targets, typed placeholders (`<int>/<float>/<bool>/<list>`) coercion, literal preservation, selected artifact copies; standard aliases in `result.json` (`main_result`, `evidence`, `rendering`, `files`, `template`, `audit`); `output_manifest.json` with sha256 of every delivered file; `verify-output --strict`.
- **Deeper audit**: `chart_data_mismatch` (native chart series values checked against source), content-quality warnings (`plan_is_draft`, `draft_placeholder_left`, `narrative_missing_cover`, `narrative_missing_conclusion`, `narrative_thin`, `title_too_long`, `bullet_density_high`, `bullet_too_long`, `notes_too_short`, `notes_draft_placeholder`, `language_mismatch`, `timing_dense`, `timing_sparse`), `content_quality` block in `audit_report.json`; quote checks mark `quote_verified: null` when no source text is available; audit uses the same resolved theme font files as build when available.
- **Renderer/PDF improvements**: `environment/resources.yaml` harvesting of tool paths and command templates (`{in}/{output}/{outdir}`, `$IN/$OUT/...`), custom command templates tried before built-in guesses, `render_report` records renderer `source`/`cmd_template`/helper attempts, `mock_preview` auto-detection for synthetic `mock_render.py`, edge-clipping via `pdftotext -bbox` when available; `render` CLI exits 1 on `failed`.
- **Error handling**: `ERROR_CODES` registry and `suggest_fix` hints in fatal JSON; top-level catch writes `work/error_report.json` and structured `E_INTERNAL`; `--quiet`/`PGDECK_QUIET`; missing plan → `E_NOT_FOUND`, invalid plan → `E_PLAN_INVALID`.
- **Language/typography**: `a:rPr@lang/@altLang` set on slide and notes runs for `zh-CN`/`en-US`; theme font consistency in audit; table/chart styling improvements retained/extended.
- **Tests and assets**: `selftest --full` (28 checks: adds template-lint, draft-plan, multi-figure, vector skip, chart fallback/mismatch, Chinese/nested/absolute contract, non-ASCII path, Python 3.9 syntax); `benchmark` (synthetic naive baseline vs pgdeck, `benchmark.json/.md`, explicitly not a platform score); JSON Schemas (`result`, `audit_report`, `render_report`, `starting_deck`, `contract_fill`); `templates/contracts/example_contract.json`; `examples/synthetic_source.md` + `examples/synthetic_case.json`; `docs/design.md`, `docs/related-work.md`, `docs/template-authoring.md`; `references/error-codes.md`; updated `SKILL.md`, README, references.

### Fixed
- JSON round-trip key-type bug in `_base_sizes` (`titleStyle`/`bodyStyle` level `1` vs `"1"`): templates with a 44 pt master title style are now respected instead of silently falling back to 32 pt (surfaced by the benchmark).
- Audit/build font-metric mismatch that could report false `title_wraps`/`text_overflow` when build used resolved font files and audit used heuristics.
- `inplace` / `build` temp directories now use `make_temp_dir` (normal permissions) instead of `tempfile.mkdtemp`, avoiding Windows sandbox ACL `PermissionError` on `os.listdir`.
- `convert` is no longer treated as ImageMagick on Windows (`convert.exe` is a system tool).
- OCR language list adapts to installed tesseract packs (local environment had only `eng`).
- `extract.py` `.potm` recognition and `ooxml.is_potx` template-content-type handling.
- Quote verification no longer false-fails when `audit` is run without a source manifest.
- `selftest` mock render no longer fails `pdf_image_missing` when pypdf is installed (`mock_preview: true`).

### Schema versions
- Audit `pgdeck-audit/1.2`, render `pgdeck-render/1.2`, result `pgdeck-result/1.2`, starting deck unchanged (`pgdeck-starting-deck/1.1`), source manifest `pgdeck-source/1.1`. Package version `1.2.0`.
- Local synthetic validation: `selftest` 20/20 (~2.7 s), `selftest --full` 28/28 (~3.8 s), legacy 8-slide pipeline audit `pass` (0 fail/0 warn), 6-slide synthetic benchmark audit 0 fail (pgdeck) vs 9 fail (naive baseline). No real platform score is produced by these tools.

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
