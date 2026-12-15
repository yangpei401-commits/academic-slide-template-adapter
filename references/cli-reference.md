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
deckctl.py inspect-template <template.pptx|potx> --out WORK_DIR [--work DIR]
```

Writes `template_report.json` and `template_report.md`:

- slide size (EMU/in/ratio/aspect), `.potx` detection
- theme color scheme (resolved hex) and major/minor fonts (latin/ea/cs/scripts)
- masters: placeholders, `tx_styles_pt` (titleStyle/bodyStyle/otherStyle)
- layouts: name, type, non-latent placeholders with `idx`, type, geometry (in), inherited-from-master flag, default sizes, latent footer/slide-number geometry, non-placeholder decoration count
- existing slides in the template (preview text), notes master presence

Works without `python-pptx` (raw OOXML via `zipfile` + `lxml`).

## `extract-source`

```bash
deckctl.py extract-source <input_dir> --out WORK_DIR/source [--no-render] [--work DIR]
```

Walks `input_dir` (recursively) and writes:

- `source_text.md` — extracted text with `<!-- page: N -->` markers per PDF page
- `source_manifest.json` — files with sha256; documents (pages, chars, extraction method, first-page head, DOI/arXiv hints); captions (`figures`, `tables`: page, kind, number, text); images; page renders; candidate templates/decks; warnings
- `source_manifest.md` — human summary
- `assets/` — embedded images extracted with `pdfimages -png` (when available)
- `pages/` — rendered PDF pages (`pdftoppm -png -r 110`) for pages with captions/images

PDF text: `pdftotext -layout` → PyMuPDF → pypdf. `.md/.txt/.docx` are supported; images inventoried; `.pptx/.potx` classified as template vs starting deck (by filename/extension, not parsed here). Captions match `Figure/Fig./Table/图/表 + number`.

## `extract-deck`

```bash
deckctl.py extract-deck <starting_deck.pptx> --out WORK_DIR/starting [--work DIR]
```

Requires `python-pptx`. Writes `starting_deck.json`, `starting_plan_skeleton.json`, `starting_deck.md`, and `assets/` (pictures). Extracts per slide: layout name, shape list (text paragraphs with levels/font sizes, tables, charts with categories/series, picture files with px/crop), notes, and a best-effort plan skeleton with `_needs_review: true`.

## `build`

```bash
deckctl.py build PLAN.json --template TEMPLATE.pptx --out WORK_DIR/deck.pptx --work WORK_DIR [--keep-template-slides]
```

By default removes sample slides that already exist in the template (logged as `removed_template_slides`), then adds one slide per plan entry from a template layout. Writes `build_report.json/.md` and appends `change_log.jsonl`. Reports per slide: layout choice/score/candidates, placeholder fills (idx, base/chosen font size, overflow estimates), figures (mode, placeholder linked, px, box), tables, metrics, notes, removed empty placeholders, warnings, and summary counts.

## `inplace`

```bash
deckctl.py inplace STARTING_DECK.pptx --out WORK_DIR/deck.pptx [--template TEMPLATE.pptx] [--plan PLAN.json] --work WORK_DIR
```

Conservative fixes on a deck that already uses the target template: restore explicit placeholder geometry drift, clamp shapes into the slide, remove empty placeholders, replace missing fonts with theme fonts, grow unreadably small text / shrink overflowing text along a ladder, expand non-placeholder textboxes if slide space allows, fix stretched non-placeholder pictures, attach notes from the plan, add missing slide numbers/footer. Logs every change in `build_report.json` and `change_log.jsonl`.

## `audit`

```bash
deckctl.py audit WORK_DIR/deck.pptx [--template TEMPLATE] [--plan PLAN.json] [--source-manifest MANIFEST] --work WORK_DIR
```

Writes `audit_report.json/.md`. Independent from the builder (re-opens the PPTX). Checks: template slide size/theme/layout parts; placeholder linkage and geometry override; text fit with conservative metrics; font size floors per role (title/body/caption); contrast for explicit colors; missing explicit fonts; slide bounds; picture distortion (>1.5% fail), effective PPI (<72 fail, <100 warn), invalid crops; table height overflow and font floor; empty placeholder prompts; notes coverage; slide count vs `slide_count_target`; title-size outliers per layout; footer consistency; slide-number fields; evidence anchors (page bounds, figure/table labels against manifest captions, verbatim quotes); numeric tokens on slides vs source text; `derived_numbers` allowlist.

Overall: `pass` | `warn` | `fail`. Every issue has `level`, `code`, `message`, optional `slide`.

## `render`

```bash
deckctl.py render WORK_DIR/deck.pptx --pdf-out WORK_DIR/deck.pdf --previews-dir WORK_DIR/previews --work WORK_DIR \
    [--renderer-cmd "<cmd with {in} {out} {outdir}>"] [--dpi 110] [--resources-yaml PATH]
```

Detects a PPTX→PDF renderer (`office-renderer` probed with common argument forms and its `--help`, `soffice`/`libreoffice --headless --convert-to pdf`, `unoconv`, `pptx2pdf`) or uses `--renderer-cmd`. `{in}`, `{out}`, `{outdir}` are substituted per token after quote-aware splitting (Windows paths safe).

PDF→PNG: `pdftoppm -png -r DPI` → `pdftocairo` → PyMuPDF; files normalized to `previews/slide-01.png …`.

Writes `render_report.json/.md`: status (`ok` | `warn` | `fail` | `failed` | `unavailable`), renderer and attempts, page count and match, previews, PDF fonts (`pdffonts`) with embedded flags, theme-font match / substitution hint, CJK font check, images per page vs deck pictures, per-slide text coverage (character multiset of alphanumerics+CJK), blank preview std, issues.

## `finalize`

```bash
deckctl.py finalize WORK_DIR/deck.pptx [--case /input/case.json] [--plan PLAN.json] [--pdf WORK_DIR/deck.pdf] \
    [--previews-dir WORK_DIR/previews] --work WORK_DIR --out /app/output
```

Copies deliverables and writes:

| File | Content |
|---|---|
| `deck.pptx`, `deck.pdf`, `previews/slide-XX.png` | editable deck, rendered PDF, previews |
| `result.json` | status, case_id, deliverables, template compliance, evidence verification, render check, sources, uncertainty, limitations, change log **plus every `output_contract` key** (unknown fields preserved; placeholder-like values filled with standard fields; contract-specified paths copied) |
| `page_evidence_map.json/.md` | per-slide claim, layout, exhibits, evidence anchors with verification flags, uncertainty, audit issues |
| `speaker_notes.md` | spoken script per slide with suggested timings summing to `duration_min` |
| `template_report.*`, `audit_report.*`, `render_report.*`, `build_report.*`, `change_log.json`, `run_log.jsonl`, `source_manifest.*` | evidence for reproducibility |

Status logic: `success` = deck opens + audit has 0 fail + render status ok/warn (no fail) + page count not mismatched; `partial` = deck usable but audit/render failures, unavailable renderer, or missing reports; `failed` = deck cannot be opened.

## `verify-output`

```bash
deckctl.py verify-output /app/output [--case /input/case.json]
```

Checks `result.json` fields, `case_id`, all `output_contract` keys/items, deliverable files exist, PPTX opens and slide count matches, audit has no failures, preview files exist. Exits 1 on any failure. Warnings (non-ok render status, non-existent descriptive contract paths) are listed but do not fail.

## `verify-skill`

```bash
deckctl.py verify-skill /path/to/skill_package
```

Validates the authoring package constraints: ≤ 50 files, ≤ 500 KB each, ≤ 2 MB total, text (UTF-8) only, no symlinks, `SKILL.md` with valid YAML `name`/`description`, referenced paths exist, `SUBMISSION.md` covers 好任务/好作品/好效果.

## `pipeline`

```bash
deckctl.py pipeline --input-dir /input [--template T] --plan /app/work/deck_plan.json [--case /input/case.json] \
    --work-dir /app/work --out-dir /app/output [--renderer-cmd "..."] [--skip-extract]
```

Runs extract-source (if needed) → inspect-template (uses `--template`, `case.json` template field, or the first candidate) → build → audit → render → finalize → verify-output. Returns one summary JSON. Convenient after the plan is written or for re-running the whole chain after edits.
