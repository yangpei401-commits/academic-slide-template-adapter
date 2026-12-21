# CLI reference — `deckctl.py`

Run from the installed skill directory (evaluation container: `/skills/weekly-skill`):

```bash
python3 /skills/weekly-skill/scripts/deckctl.py <command> [options]
```

All commands print a compact JSON summary to stdout. Missing required input exits non-zero with `{"ok": false, "error": "..."}` on stderr. Run logs are appended to `<work>/run_log.jsonl` when `--work` is known.

## `doctor`

```bash
deckctl.py doctor [--work DIR] [--resources-yaml PATH]
```

Reports Python version, `python-pptx` version, discovered binaries (`office-renderer`, `soffice`, `libreoffice`, `unoconv`, `pptx2pdf`, `pdftoppm`, `pdftocairo`, `pdftotext`, `pdfinfo`, `pdffonts`, `pdfimages`, helper tools), Python modules (`pptx`, `lxml`, `PIL`, `fitz`, `pypdf`, `docx`, `matplotlib`), and any `resources.yaml` excerpt. Use it before anything else.

## `inspect-template`

```bash
deckctl.py inspect-template <template.pptx|potx> --out WORK_DIR [--brief] [--work DIR]
```

Writes `template_report.json` and `template_report.md`:

- slide size (EMU/in/ratio/aspect), `.potx` detection
- theme color scheme (resolved hex) and major/minor fonts (latin/ea/cs/scripts)
- masters: placeholders, `tx_styles_pt` (titleStyle/bodyStyle/otherStyle)
- layouts: name, type, non-latent placeholders with `idx`, type, geometry (in), inherited-from-master flag, default sizes, latent footer/slide-number geometry, non-placeholder decoration count
- existing slides in the template (preview text), notes master presence

Always writes `template_brief.md` and `template_brief.json` (compact layout cheat-sheet: names, types, `idx:type@x,y,w,h`, theme fonts/colors). `--brief` prints only that compact view instead of the full `layouts_summary`, saving output tokens. Works without `python-pptx` (raw OOXML via `zipfile` + `lxml`).

## `extract-source`

```bash
deckctl.py extract-source <input_dir> --out WORK_DIR/source [--no-render] [--work DIR]
```

Walks `input_dir` (recursively) and writes:

- `source_text.md` — extracted text with `<!-- page: N -->` markers per PDF page
- `source_manifest.json` — files with sha256; documents (pages, chars, extraction method, first-page head, DOI/arXiv hints); captions (`figures`, `tables`: page, kind, number, text, `image_candidates`); `figure_assets` (caption-guided page crops at ~220 DPI via PyMuPDF, with page/bbox/px, plus embedded-image candidates); images; page renders; candidate templates/decks; warnings
- `source_manifest.md` — human summary
- `assets/` — embedded images (`pdfimages -png` when available; PyMuPDF fallback when `pdfimages` is missing) and `crop_pXX_figureN.png` caption-guided crops
- `pages/` — rendered PDF pages (`pdftoppm -png -r 110`, or PyMuPDF 200 DPI fallback) for pages with captions/images

PDF text: `pdftotext -layout` → PyMuPDF → pypdf. `.md/.txt/.docx` are supported; images inventoried; `.pptx/.potx` classified as template vs starting deck (by filename/extension, not parsed here). Captions match `Figure/Fig./Table/图/表 + number`.

## `extract-deck`

```bash
deckctl.py extract-deck <starting_deck.pptx> --out WORK_DIR/starting [--render] [--work DIR]
```

Requires `python-pptx`. Writes `starting_deck.json`, `starting_plan_skeleton.json`, `starting_deck.md`, and `assets/` (pictures). Extracts per slide: layout name, shape list (text paragraphs with levels/font sizes, tables, charts with categories/series, picture files with px/crop), notes, and a best-effort plan skeleton with `_needs_review: true`.

Detects complex constructs per shape (`group`, `connector`, `smartart`, `ole_object`, `custom_geometry`) and records `complex_shapes` + `complex_shape_count` in `starting_deck.json`. With `--render`, renders the starting deck through the normal render pipeline (`starting_deck.pdf`, `starting_pages/slide-XX.png`), stores `rendered` status in the report, adds `page_render` / `_page_render` to slides and skeleton, and (v1.3) crops each complex shape from the rendered page into `assets/complex_sNN_k.png` with `fallback_image` on the shape and `complex_fallbacks` in `starting_deck.json`/Markdown for controlled per-object fallback.

## `validate-plan`

```bash
deckctl.py validate-plan PLAN.json [--template TEMPLATE.pptx] [--template-report REPORT.json] [--out DIR] [--json] [--work DIR]
```

Pre-flight structural validation without extra dependencies: JSON object, non-empty slides, required/typed fields, kinds (unknown kinds warn), bullets/columns/table/chart/metrics shapes, chart types and series values, scatter x-values, figure path existence (relative to the plan file), figure mode/focal/crop ranges, layout_name existence when `--template` is given, `slide_count_target` vs slide count, evidence anchors/quotes, derived_numbers, timing_s. Prints `ERROR`/`WARNING` lines + summary; with `--out` writes `plan_validation.json`; with `--json` prints the full report; exits 1 if there are errors. `build` runs the same validator internally and refuses to start when errors exist; its report stores `plan_validation`.

## `build`

```bash
deckctl.py build PLAN.json --template TEMPLATE.pptx --out WORK_DIR/deck.pptx --work WORK_DIR [--keep-template-slides]
```

By default removes sample slides that already exist in the template (logged as `removed_template_slides`), then adds one slide per plan entry from a template layout. Writes `build_report.json/.md` and appends `change_log.jsonl`. Reports per slide: layout choice/score/candidates, placeholder fills (idx, base/chosen font size, overflow estimates), figures (mode, placeholder linked, px, box), tables, metrics, notes, removed empty placeholders, warnings, and summary counts (including `placeholder_linked_exhibits`).

Native tables/charts built into a content placeholder are **placeholder-linked**: the graphicFrame receives `<p:ph idx=...>` and takes over the placeholder's name, so it inherits from the layout; change log records `placeholder_linked_exhibit`. Alt text from `alt` (or generated from the caption) is written to `descr` on pictures, tables and charts. Theme scheme colors are used for table header text (`lt1`/`dk1` chosen by contrast), metric values (`accent1`/`dk2`) and labels (`tx1`).

## `inplace`

```bash
deckctl.py inplace STARTING_DECK.pptx --out WORK_DIR/deck.pptx [--template TEMPLATE.pptx] [--plan PLAN.json] --work WORK_DIR
```

Conservative fixes on a deck that already uses the target template: restore explicit placeholder geometry drift, clamp shapes into the slide, remove empty placeholders, replace missing fonts with theme fonts, grow unreadably small text / shrink overflowing text along a ladder, expand non-placeholder textboxes if slide space allows, normalize title-size outliers across slides sharing a layout (>8 pt from the layout mode, matching audit), fix squeezed native tables (grow row heights or shrink fonts down to a 10 pt floor), fix stretched non-placeholder pictures, attach notes from the plan, add missing slide numbers/footer. Logs every change in `build_report.json` and `change_log.jsonl`.

## `audit`

```bash
deckctl.py audit WORK_DIR/deck.pptx [--template TEMPLATE] [--plan PLAN.json] [--source-manifest MANIFEST] --work WORK_DIR
```

Writes `audit_report.json/.md`. Independent from the builder (re-opens the PPTX). Checks: template slide size/theme/layout parts; placeholder linkage and geometry override for `p:sp`, `p:pic` **and `p:graphicFrame`** (tables/charts); text fit with conservative metrics; font size floors per role (title/body/caption); contrast for resolved colors (including scheme colors); missing explicit fonts; slide bounds; picture distortion (>1.5% fail), effective PPI (<72 fail, <100 warn), invalid crops; table height overflow and font floor; empty placeholder prompts; notes coverage; slide count vs `slide_count_target`; title-size outliers per layout; footer consistency; slide-number fields; partial shape overlaps (`shape_overlap`); title wrapping (`title_wraps`); caption proximity/alignment (`caption_detached`); glyph coverage of theme fonts via fontTools (`glyph_missing`); evidence anchors (page bounds, figure/table labels against manifest captions, label page mismatch → `evidence_page_mismatch` warn, NFKC/punctuation-normalized quotes scoped to the cited page when page markers exist); numeric tokens checked first on the cited page(s) then document-wide (`numeric_page_mismatch` vs `numeric_claims_unverified`); `derived_numbers` allowlist. Report summary includes `anchors_partial`, `anchors_page_mismatch`, `numeric_tokens_page_mismatch`, `numeric_scope`, `page_scoped_checks`, `source_pages_parsed`, `table_placeholder_linked`, `chart_placeholder_linked`, `text_overlap_warnings`, `glyph_check`.

Overall: `pass` | `warn` | `fail`. Every issue has `level`, `code`, `message`, optional `slide`.

## `render`

```bash
deckctl.py render WORK_DIR/deck.pptx --pdf-out WORK_DIR/deck.pdf --previews-dir WORK_DIR/previews --work WORK_DIR \
    [--renderer-cmd "<cmd with {in} {out} {outdir}>"] [--dpi 110] [--resources-yaml PATH]
```

Detects a PPTX→PDF renderer (`office-renderer` probed with `--help`-derived flags/templates plus many common argument forms, `soffice`/`libreoffice --headless --convert-to pdf`, `unoconv`, `pptx2pdf`, `onlyoffice-converter`) or uses `--renderer-cmd` / the `PGDECK_RENDERER_CMD` environment variable. `{in}`, `{out}`, `{outdir}` are substituted per token after quote-aware splitting (Windows paths safe). Output is only accepted if it starts with `%PDF`; if a tool writes its PDF into `{outdir}`, that file is picked up and recorded.

PDF→PNG: `pdftoppm -png -r DPI` → `pdftocairo` → PyMuPDF; files normalized to `previews/slide-01.png …`.

Writes `render_report.json/.md`: status (`ok` | `warn` | `fail` | `failed` | `unavailable`), renderer and attempts, page count and match, previews, PDF fonts (`pdffonts` with PyMuPDF/pypdf fallback) with embedded flags, `font_diagnostics` (Type3 list / non-embedded count), theme-font match / substitution hint, CJK font check, images per page (`pdfimages` with PyMuPDF/pypdf fallback) vs deck pictures, per-slide text coverage (character multiset of alphanumerics+CJK), blank preview std plus v1.3 `preview_ink_ratio`/`preview_bbox`/`preview_border_ink`, issues (`info`/`warn`/`fail`; `info` not counted in status), and summary source fields (`pdf_valid`, `renderer`, `pages_text_method`, `fonts_source`, `images_source`, `edge_clip_checked`, `infos`, `visual_checks`). `mock_preview: true` auto-detected for `mock_render.py` downgrades mock-only font/image notices to `info`; failed renderers report `failed` + `pdf_export_failed`.

## `finalize`

```bash
deckctl.py finalize WORK_DIR/deck.pptx [--case /input/case.json] [--plan PLAN.json] [--pdf WORK_DIR/deck.pdf] \
    [--previews-dir WORK_DIR/previews] --work WORK_DIR --out /app/output
```

Copies deliverables and writes:

| File | Content |
|---|---|
| `deck.pptx`, `deck.pdf`, `previews/slide-XX.png` | editable deck, rendered PDF, previews |
| `result.json` | status, case_id, deliverables, template compliance, evidence verification, render check, sources, uncertainty, limitations, change log, `contract_fill` **plus every nested `output_contract` key** (unknown fields preserved; string `<placeholder>`/empty leaves filled recursively by semantic key mapping — `deck_path`, `artifacts.audit_report`, `checks.render_status`, `checks.slide_count_target`, etc.; unresolved placeholders listed in `contract_fill.unresolved`; contract-specified file paths copied, including nested lists/dicts and `<case_id>` tokens) |
| `page_evidence_map.json/.md` | per-slide claim, layout, exhibits, evidence anchors with verification flags, uncertainty, audit issues |
| `speaker_notes.md` | spoken script per slide with suggested timings summing to `duration_min` |
| `template_report.*`, `audit_report.*`, `render_report.*`, `build_report.*`, `change_log.json`, `run_log.jsonl`, `source_manifest.*` | evidence for reproducibility |

Status logic: `success` = deck opens + audit has 0 fail + render status ok/warn (no fail) + page count not mismatched; `partial` = deck usable but audit/render failures, unavailable renderer, or missing reports; `failed` = deck cannot be opened.

## `verify-output`

```bash
deckctl.py verify-output /app/output [--case /input/case.json]
```

Checks `result.json` fields, `case_id`, all `output_contract` keys/items **recursively** (nested dict/list leaves), deliverable files exist, PPTX opens and slide count matches, audit has no failures, preview files exist, contract paths exist (with `<case_id>` substitution), and contract placeholders resolved. Exits 1 on any failure. Warnings (non-ok render status, non-existent descriptive contract paths, unresolved contract placeholders) are listed but do not fail.

## `verify-skill`

```bash
deckctl.py verify-skill /path/to/skill_package
```

Validates the authoring package constraints: ≤ 50 files, ≤ 500 KB each, ≤ 2 MB total, text (UTF-8) only, no symlinks, `SKILL.md` with valid YAML `name`/`description`, referenced paths exist, `SUBMISSION.md` covers 好任务/好作品/好效果.

## `selftest`

```bash
deckctl.py selftest --work DIR [--quick] [--keep]
```

Runs a fully synthetic end-to-end check inside `DIR`: generates a template, source with `<!-- page: N -->` markers and captions, figures, a 6-slide plan (cover/claim/figure/table/chart/two-column), nested dict and list `output_contract` cases, fault-injection deck and overlap fixture. Asserts validate-plan accept/reject, build slide count, placeholder-linked table/chart (including `p:ph` on `p:graphicFrame`), audit 0 fail, evidence/numeric page-scoping, mock render (matplotlib; skipped with `--quick` or when matplotlib is missing), nested/list contract fill + verify-output, fault detection, inplace changes and fixed-deck audit. Writes `selftest_report.json/.md` under `DIR`; exits 1 on any failed check. All fixtures are synthetic and local.

## `pipeline`

```bash
deckctl.py pipeline --input-dir /input [--template T] --plan /app/work/deck_plan.json [--case /input/case.json] \
    --work-dir /app/work --out-dir /app/output [--renderer-cmd "..."] [--skip-extract]
```

Runs extract-source (if needed) → inspect-template (uses `--template`, `case.json` template field, or the first candidate; also writes `template_brief.md`) → build → audit → render → finalize → verify-output. Returns one summary JSON including `contract_unresolved`. Convenient after the plan is written or for re-running the whole chain after edits.

## v1.2 commands and options

### Global

- `deckctl.py --version` → `pgdeck 1.3.0`.
- `deckctl.py --quiet <cmd>` (or `PGDECK_QUIET=1`) suppresses non-essential stderr warnings; JSON summaries are still printed.
- Fatal errors are JSON on stderr with `error_code` + `hint`; see `references/error-codes.md`. Unexpected exceptions also write `work/error_report.json` when a work dir is known.

### `init`

```bash
deckctl.py init --input-dir /input --work-dir /app/work --out-dir /app/output \
    [--case case.json] [--template T] [--slides N] [--language en|zh] [--no-render]
```

One-call bootstrap: capabilities (`doctor.json`) → `extract-source` → template `inspect-template` → `template-lint` → `draft-plan` (+ `plan-autofix`) → `validate-plan`. Writes `work/deck_plan.json` marked `_draft: true` and prints source/template/constraint summary + advice. It parses slide count/duration/audience/language/template from `case.json` and `task.md` synonyms when present; it never invents scientific content. Review/rewrite the draft plan before building. Exit 0 even if the draft validates with warnings; `--strict` makes validation errors exit 1.

### `template-lint`

```bash
deckctl.py template-lint <template.pptx|potx|potm> --out DIR
```

Inspects the template and writes `template_lint.json/.md` (in `--out` or the template directory). Reports layouts, masters, theme colors, layouts without title/content, duplicate placeholder idx, missing picture placeholder, theme font gaps, unusual aspect and latent footer geometry. Exit 1 only on `error`-level issues (`no_layouts`/`no_report`).

### `draft-plan` / `plan-autofix`

```bash
deckctl.py draft-plan --input-dir /input --out work/deck_plan.json --work work \
    [--manifest work/source/source_manifest.json] [--case case.json] [--template T] \
    [--slides N] [--language en|zh] [--no-render] [--no-adjust-target] [--strict]
deckctl.py plan-autofix work/deck_plan.json [--manifest manifest.json] [--template T] \
    [--out fixed_plan.json | --write] [--adjust-target]
```

`draft-plan` extracts when no manifest is given, chooses a template, derives constraints, proposes cover/claim/headings/figures/tables/chart/limitations/conclusion/reference slides from extracted lines/placeholders/captions, materialises image candidates into `work/assets/`, and pads/trims to the target count. Output is conservative and marked `_draft`. `plan-autofix` fills mechanical omissions only: ids/kinds/titles, exhibit captions/source_ref/alt, evidence anchors from captions (fallback `p.1`), draft notes placeholders, and optionally adjusts `slide_count_target`.

### `route`

```bash
deckctl.py route --input-dir /input [--template T] [--case case.json] [--out route.json]
```

Finds the starting deck and decides `inplace` when every slide already uses a target-template layout name and slide sizes match (within 0.05 in), else `rebuild`/`build` with a reason and counts. Used by `pipeline --mode auto`.

### `pipeline` v1.2 options

```bash
deckctl.py pipeline ... [--mode auto|build|inplace] [--draft-plan] [--slides N] [--language en|zh]
```

- `--mode auto` (default): route → `inplace` when safe, otherwise `build` (requires a plan).
- `--mode inplace`: force in-place repair on the detected starting deck.
- `--draft-plan`: if `--plan` does not exist, generate a draft plan first (still marked `_draft`).
- Writes `template_brief.json` and `template_lint.json` in the work dir, includes `mode`, `route` and `elapsed_s` in the summary.

### `render` v1.2

Renderer discovery now also parses `environment/resources.yaml` (explicit path, `/input/environment/...`, `/app/...`, cwd) for absolute tool paths and command templates containing `{in}/{input}/{out}/{output}/{outdir}/{out_dir}` or `$IN/$INPUT/$OUT/$OUTPUT/$OUTDIR`. Custom templates are tried before built-in guesses and accept any valid PDF produced in the working directory. The report records `renderer.source`, `cmd_template`, helper attempts, `mock_preview`, and performs PDF edge-clipping checks when `pdftotext -bbox` is available. `mock_preview` is set automatically for the synthetic `mock_render.py` script so text-only mock PDFs do not false-fail image checks. CLI exit code is 1 when `status == "failed"`; JSON summary still printed.

### `verify-output --strict`

`verify-output OUT --case case.json --strict` adds failures for unresolved contract placeholders, render status other than `ok`, missing PDF deliverable, missing previews and `output_manifest.json` mismatches/missing. Non-strict keeps these as warnings.

## v1.3 additions

- **Pipeline timings**: `pipeline` summary includes `timings_s` for `extract_s`, `template_s`, `build_s`, `audit_s`, `render_s`, `finalize_s` alongside total `elapsed_s`.
- **Result summary**: `result.json` adds `executive_summary` (status, slide count, audit fail/warn, render status/pages, contract fields filled/unresolved, key limitations, headline), `primary_limitations`, and `status_rationale`; schema `pgdeck-result/1.3` (audit `/1.3`, render `/1.3`, source `/1.2`, starting deck `/1.2`).
- **Contract extension inference**: placeholders naming a file type map even under novel keys (`<presentation.pptx>` → deck, `<audit.json>` → audit report, `<executive_summary>` → executive summary, `<list>` → list value); extra Chinese aliases (`执行摘要`, `主要限制`, `幻灯片文件`, `演示文件`).
- **Render diagnostics**: `info` level for Type3/mock font and mock-image notices (`font_diagnostics` records Type3 fonts); `warn` for real non-embedded fonts, preview `blank_render`/`preview_content_near_edge`, text coverage/edge clipping; `fail` for invalid PDF/export/page-count/coverage below 0.65/real missing images/CJK missing. See `docs/renderer-compatibility.md`.
- **Preview visual stats**: per-slide `preview_ink_ratio`, `preview_bbox`, `preview_border_ink`; `summary.visual_checks.preview_stats`.
- **Selftest**: `selftest --full` = 33 checks (adds CJK kinsoku, Chinese numeral constraints, extension contract/executive summary, failed renderer status, preview statistics); `benchmark` adds one-fault ablation (`image_distorted`, `chart_data_mismatch`, `plan_is_draft`, `notes_missing`).
- **New docs**: `docs/renderer-compatibility.md` (discovery, levels, real-renderer calibration), `docs/security-and-ci.md` (data handling, macro safety, CI).

### `selftest --full`

`selftest --work DIR [--quick] [--full]` — base checks 20; `--full` adds 8: template-lint, draft-plan validity, multi-figure grid, vector figure graceful skip, `chart_data_mismatch`, Chinese/nested/absolute contract, non-ASCII output path, Python 3.9 syntax parse of all modules. Writes `selftest_report.json/.md`.

### `benchmark`

```bash
deckctl.py benchmark --work DIR [--quick]
```

Generates synthetic template/source/plan/case in `DIR`, builds a deliberately naive python-pptx baseline (default 4:3 template, text boxes, stretched fixed-size picture, no notes/contract) and pgdeck on the same inputs, audits both, optionally renders both with the mock renderer. Writes `benchmark.json/.md` with build time, audit counts, rework pages, placeholder inheritance %, linked table/chart, max image aspect error, evidence/numeric counts, render status and delta. **Synthetic only; not a platform score.** Exits 1 if pgdeck audit has failures.
