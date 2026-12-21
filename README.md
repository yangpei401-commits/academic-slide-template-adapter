# Academic Slide Template Adapter (pgdeck)

Version **1.3.0** · Skill name `academic-slide-template-adapter`

A self-contained, text-only Skill + Python toolkit for turning a paper or research material into an editable, template-faithful academic presentation, with page-level evidence traceability, speaker notes, layout/fit auditing and rendered PDF/PNG verification.

The Skill is loaded by an agent (e.g. DeepSeek Harness) that receives `/input/case.json`, `task.md`, source materials and a `.pptx/.potx` template. The agent writes a small `deck_plan.json` (claims, bullets, figures, tables, notes, evidence anchors, optional alt text); this toolkit does the template inspection, source extraction, layout-faithful building, independent auditing, rendering checks and result assembly.

## Contents

Public repository: <https://github.com/yangpei401-commits/academic-slide-template-adapter>

```
GITHUB_URL.txt                   public repository link (first line) + entry file (second line)
SKILL.md                         agent-facing operating manual (YAML frontmatter + workflow)
SUBMISSION.md                    good task / good work / good effect summary
README.md                        this file
CHANGELOG.md                     version history (1.3.0 / 1.2.0 / 1.1.0 / 1.0.0)
CONTRIBUTING.md                  development setup, package rules, PR checklist
LICENSE.txt                      MIT license
requirements.txt                 Python dependencies + optional extras
references/
  cli-reference.md               every command, option, output
  plan-schema.md                 deck_plan.json schema, validation, layout-matching rules
  layout-and-typography.md       inheritance, placeholder-linked exhibits, fit ladder, theme rules, in-place fixes
  evidence-and-output.md         anchors, page-scoped checks, nested output_contract, result.json
  qa-checklist.md                audit/render issue codes, fixes, manual visual checklist
  troubleshooting.md             environment/renderer/font/PDF/starting-deck recovery
  interface-example.md           minimal, explicitly synthetic interface example
  error-codes.md                 unified ERROR_CODES, exit status, env vars, recovery
docs/
  design.md                      architecture, module map, design decisions, efficiency, ablation
  related-work.md                positioning vs common slide approaches (no benchmark claims)
  template-authoring.md          how to prepare a template that passes template-lint
  renderer-compatibility.md      renderer discovery, PDF verification levels, real-renderer calibration
  security-and-ci.md             data handling, macro safety, package rules, CI workflow
templates/
  deck_plan.schema.json          JSON Schema (draft-07) for deck_plan.json
  example_plan.json              illustrative 3-slide skeleton (synthetic)
  contracts/example_contract.json  Chinese/nested/absolute/typed output_contract example
  schemas/{result,audit_report,render_report,starting_deck,contract_fill}.schema.json
examples/
  synthetic_source.md            synthetic source excerpt with page markers and captions
  synthetic_case.json            matching synthetic case/task + output_contract example
.github/
  ISSUE_TEMPLATE/bug_report.md, feature_request.md
  pull_request_template.md
scripts/
  deckctl.py                     CLI entry point (doctor, inspect-template, extract-source, extract-deck,
                                 validate-plan, build, inplace, audit, render, finalize, verify-output,
                                 verify-skill, template-lint, draft-plan, plan-autofix, init, route,
                                 benchmark, selftest, pipeline)
  pgdeck/util.py                 shared helpers, error registry/hints, sandbox-safe scratch dirs
  pgdeck/ooxml.py                raw OOXML template inspection (lxml + zipfile), brief/markdown reports
  pgdeck/textfit.py              font discovery (fc-list/fc-match/fontTools), measurement, fit ladder, glyph coverage
  pgdeck/plan.py                 plan pre-flight validation (incl. multi-figure)
  pgdeck/extract.py              source extraction (PDF/DOCX/CSV/TSV/XLSX, Poppler/PyMuPDF crops, OCR) + starting deck
  pgdeck/build.py                template-faithful builder, multi-figure grid, asset normalisation + in-place repair
  pgdeck/audit.py                independent audit incl. chart data and content-quality warnings
  pgdeck/render.py               renderer/resources.yaml probing, PDF/PNG export, render verification, fallbacks
  pgdeck/finalize.py             result.json, recursive output_contract (Chinese/nested/absolute/typed), manifest
  pgdeck/draft.py                template lint, draft plan, mechanical plan autofix
  pgdeck/bench.py                synthetic baseline-vs-pgdeck comparison
  pgdeck/selftest.py             synthetic end-to-end (`--full` extended) self-test
```

All files are UTF-8 text (48 files): Markdown documents, text files, JSON schemas/templates and Python modules. No binaries, no third-party templates, no prepared answers. A copy-paste CI workflow definition (verify-skill + doctor + selftest) is included in `CONTRIBUTING.md` and `docs/security-and-ci.md`.

## Requirements

- Python ≥ 3.9
- `python-pptx >= 1.0` (building/in-place/audit/render text checks), `lxml >= 4.6`, `Pillow >= 9.0`
- Optional: `XlsxWriter` (native editable charts via python-pptx)
- Optional at runtime: Poppler (`pdftotext`, `pdftoppm`, `pdfinfo`, `pdffonts`, `pdfimages`) and/or PyMuPDF / pypdf for PDF reading, rendering, fonts/images inspection and caption-guided crops; `fontTools` for glyph coverage and offline font-family resolution; `matplotlib` for native-chart fallback and the synthetic `selftest` mock renderer; `openpyxl` or raw XML fallback for XLSX; `tesseract` for OCR of scanned PDFs; `cairosvg` / Inkscape / LibreOffice / ImageMagick for vector figure conversion; `office-renderer` / LibreOffice / `unoconv` / `pptx2pdf` / `onlyoffice-converter` or a custom command (`--renderer-cmd`, `PGDECK_RENDERER_CMD`, or `environment/resources.yaml` command templates) for PPTX→PDF; system fonts for measurement (heuristic fallback works without any font files).

```bash
python3 -m pip install -r requirements.txt
python3 scripts/deckctl.py doctor --work /app/work
python3 scripts/deckctl.py selftest --work /tmp/pgdeck_selftest --full
python3 scripts/deckctl.py benchmark --work /tmp/pgdeck_bench
```

`inspect-template` and `extract-source` work without `python-pptx` (raw OOXML via lxml/zipfile + Poppler/PyMuPDF/pypdf when present).

## Quick start

```bash
SKILL_DIR=/skills/weekly-skill   # or the folder containing this README
PY=python3
$PY $SKILL_DIR/scripts/deckctl.py doctor --work /app/work
# one-call bootstrap: extract + inspect + lint + draft plan (+ constraints)
$PY $SKILL_DIR/scripts/deckctl.py init --input-dir /input --work-dir /app/work --out-dir /app/output
# review/rewrite /app/work/deck_plan.json
$PY $SKILL_DIR/scripts/deckctl.py plan-autofix /app/work/deck_plan.json --manifest /app/work/source/source_manifest.json \
    --template /input/TEMPLATE.pptx --write
$PY $SKILL_DIR/scripts/deckctl.py validate-plan /app/work/deck_plan.json \
    --template /input/TEMPLATE.pptx --out /app/work
$PY $SKILL_DIR/scripts/deckctl.py pipeline --input-dir /input --template /input/TEMPLATE.pptx \
    --plan /app/work/deck_plan.json --case /input/case.json --work-dir /app/work --out-dir /app/output
$PY $SKILL_DIR/scripts/deckctl.py verify-output /app/output --case /input/case.json --strict
```

`extract-source`, `inspect-template`, `build`, `audit`, `render`, `finalize` and `verify-output` remain available as individual commands (see `references/cli-reference.md`). `pipeline` runs extract → inspect-template → route/build-or-inplace → audit → render → finalize → verify in one command; `--mode auto` uses `inplace` when a starting deck already uses the target template's layouts and slide size, otherwise `build`; `--draft-plan` generates a draft plan if `--plan` is missing.

## Design principles

1. **Real template inheritance.** Slides are added from actual template layouts; text placeholders stay linked (`p:ph`, no explicit xfrm); pictures inside placeholders remain `p:pic` + `p:ph` and are cropped to fit (never stretched). Tables and charts built into a content placeholder carry `<p:ph>` on their `p:graphicFrame` (layout-linked; counted by audit). Any fallback is recorded with a reason.
2. **Readable, predictable typography.** Template default sizes are the base; text descends a 0.92 ladder to explicit floors (title 20, body 14, caption 9, reference 11). Unresolved overflow is reported, never hidden by microscopic fonts. Content boxes start below the real title bottom; the audit also flags partial overlaps, wrapped titles and detached captions.
3. **Evidence-first content, page scoped.** Every content slide carries page/figure/table anchors; quotes (NFKC/punctuation-normalized) and numeric tokens are checked first against the cited page (when `source_text.md` has page markers), then document-wide; page mismatches are distinguished from missing items; computed numbers can be declared with a derivation.
4. **Independent verification.** `audit` re-opens the built PPTX (does not trust the builder) and checks template compliance, placeholder linkage/geometry (sp/pic/graphicFrame), text fit, font size/contrast/font availability, glyph coverage, image distortion/PPI/crops, slide bounds, table overflow, notes, footer/page numbers, slide count, title consistency, overlaps, captions and evidence. `render` verifies `%PDF` validity, page count, per-slide text coverage, image presence, fonts/embeddings, CJK capability and non-blank previews, with PyMuPDF/pypdf fallbacks.
5. **Honest, complete deliverables.** `result.json` computes `status` from audit/render outcomes, recursively preserves and fills nested `output_contract` fields (tracking `contract_fill.unresolved`), and lists `limitations`; a missing renderer yields `partial`, not a fabricated PDF.
6. **Budget-friendly.** Deterministic scripts do measurement and checks; the agent writes the content plan, runs `validate-plan`, and reviews flagged issues. Pipeline runs in seconds; `init` generates a draft plan and `plan-autofix` fills mechanical omissions.

### v1.2 additions

- **Bootstrap and routing**: `init` (doctor + extract + inspect + template-lint + draft plan), `draft-plan`, `plan-autofix`, `route`, `pipeline --mode auto|build|inplace` and `--draft-plan`.
- **Template quality gate**: `template-lint` flags missing title/content/picture placeholders, duplicate idx, theme font/color gaps, unusual aspect and latent footer geometry; `docs/template-authoring.md` explains how to prepare a template.
- **Multi-figure & assets**: `figures: [...]` grids (2–6) with caption per figure; SVG/EMF/WMF/PDF conversion or graceful skip; CMYK/huge/TIFF/BMP normalisation; native chart matplotlib/table fallback (`chart_fallback`).
- **Source breadth**: CSV/TSV/XLSX tables (openpyxl or raw XML), `.potm` templates, Poppler-only `pdftotext -bbox-layout` + `pdftoppm` caption crops (`poppler_bbox`), and tesseract OCR for scanned PDFs (adaptive `eng`/`chi_sim`; recorded as `ocr_pages` + warning).
- **Robust contracts and verification**: Chinese/English aliases, nested list-of-dicts, `/app/output/...` absolute paths, typed placeholders (`<int>/<list>/<bool>`), literal preservation, `output_manifest.json` sha256, `verify-output --strict`.
- **Deeper audit**: `chart_data_mismatch`, content-quality warnings (`plan_is_draft`, `draft_placeholder_left`, `narrative_*`, `title_too_long`, `bullet_density_high`, `bullet_too_long`, `notes_too_short`, `notes_draft_placeholder`, `language_mismatch`, `timing_*`), audit/build font-metric consistency, quote checks marked unchecked when no source text exists.
- **Reliability and diagnostics**: unified `ERROR_CODES` + `hint` in JSON errors, `work/error_report.json` on unexpected failure, `--quiet`, renderer discovery from `environment/resources.yaml`, `render_report` records renderer source/command/helper tools, PDF edge-clipping checks via `pdftotext -bbox` where available.
- **Verification assets**: `selftest --full` (33 checks in v1.3), synthetic `benchmark` (`benchmark.json/.md`, explicitly not a platform score), JSON Schemas for result/audit/render/starting_deck/contract_fill, contract and source/case examples, `docs/design.md`, `docs/related-work.md`, `docs/template-authoring.md`, `docs/renderer-compatibility.md`, `docs/security-and-ci.md`, `references/error-codes.md`.

### v1.3 additions

- **Renderer diagnostics and visual checks**: `render` issues now have `info`/`warn`/`fail` levels; Type3/mock font notices and mock-only missing-image notices are `info` (not counted in status), real non-embedded fonts remain warnings. Preview statistics (`preview_ink_ratio`, `preview_bbox`, `preview_border_ink`) detect blank/dark-border previews; `render_report.summary.visual_checks` records them; failed renderers report `failed` + `pdf_export_failed` (selftest checked).
- **CJK typography**: basic kinsoku in `textfit._tokenize`/`wrap_text` keeps closing punctuation (`，。！？、；：）》」』】`) off line starts and opening punctuation off line ends; mixed CJK/Latin width still measured per token. Basic CJK numerals (`八页`, `五分钟`, `二十页`) are parsed by `parse_task_constraints`.
- **Starting-deck object fallback**: `extract-deck --render` now crops each complex shape (group/SmartArt/OLE/custom geometry) from the rendered page into `assets/complex_sNN_k.png`, stores `fallback_image` on the shape and `complex_fallbacks` in `starting_deck.json`, instead of only offering a whole-page image.
- **Source extraction**: OCR records mean confidence, low-confidence pages and actual language packs in `ocr_pages`; XLSX reader fills merged ranges (openpyxl) and handles `inlineStr`/shared strings in raw XML; DOCX raw-XML fallback preserves headings and table rows (`w` tables); CSV/TSV tries UTF-8, GB18030, Big5 and Latin-1 before replacement.
- **Multi-figure geometry**: grids use the picture placeholder's inherited geometry when the layout provides one (logged as `geometry_source: picture_placeholder`), falling back to the content rectangle only when no usable picture placeholder exists.
- **Contract/output**: extension-driven mapping for novel keys (`<presentation.pptx>`, `<audit.json>`, `<executive_summary>`, `<list>`), additional Chinese aliases, `result.executive_summary`, `primary_limitations`, `status_rationale`, result schema `pgdeck-result/1.3`, render `pgdeck-render/1.3`, audit `pgdeck-audit/1.3`; `pipeline` reports per-stage `timings_s`.
- **Plan schema/example**: plan schema accepts versions 1.0–1.3, `schema_version` 1.2 in draft/extract examples; title threshold unified at 8 pt in `inplace` and `audit`; audit numeric normalization adds `.5`/`0.5`, trailing-zero and Unicode-minus variants; quote normalization dehyphenates line breaks and soft hyphens.
- **Benchmark/ablation**: `benchmark` includes a synthetic one-fault-at-a-time ablation (`image_distorted`, `chart_data_mismatch`, `plan_is_draft`, `notes_missing`) in `benchmark.json/.md`; still explicitly not a platform score.
- **Tests**: `selftest --full` now 33 checks (adds CJK kinsoku, Chinese numeral constraints, extension/executive-summary contract, failed-renderer status, preview visual statistics).

## Local validation performed (synthetic, illustrative)

All fixtures are synthetic and generated by `scripts/pgdeck/selftest.py` or kept outside the package; results are local self-test measurements, not benchmark scores.

**Built-in `selftest` — 20/20 checks passed; `selftest --full` — 33/33 checks passed (~5.5 s on v1.3)** (Windows 11, Python 3.12, `python-pptx` 1.0.2, matplotlib mock renderer, pypdf 6.1.3; no real office renderer, no PyMuPDF):

- Synthetic 16:9 template (11 layouts) + 2-page source with `<!-- page: N -->` markers + figures + 6-slide plan (cover / claim / figure / table / chart / two-column) + nested dict and list `output_contract` cases + fault-injection deck.
- `validate-plan` accepts the good plan and rejects a broken plan (3+ errors: target mismatch, missing figure, wrong layout, bad table row); build produced 6 slides, 12 placeholder-linked fills, **2 placeholder-linked exhibits** (table + chart with `<p:ph>` on `p:graphicFrame`), 1 logged fallback (contain figure with reserved caption band), 0 overflow.
- Audit: **0 fail / 0 warn**, 6/6 evidence anchors verified, page-scoped checks active (2 pages parsed), 10 numeric tokens matched on cited pages, table/chart placeholder counts 1/1.
- Mock render: valid `%PDF`, 6 pages, 6 PNG previews, status `ok` in v1.3 (Type3/mock font notices and mock-only missing images are `info` diagnostics; preview ink/bbox stats recorded), text coverage 1.0. No real PPTX→PDF renderer was available; these are synthetic preview checks, not a visual quality claim.
- Nested contract: 7 placeholders filled across top level and nested `artifacts`/`checks`, 0 unresolved; `verify-output` passed; list-type contract passed.
- Fault injection (7 pt body text, missing font, title-size outlier, squeezed table rows, distorted picture, missing notes) detected by audit; `inplace` applied 15 changes (font fallback, grow/shrink text, `normalize_title_size` 1, `resize_table_rows` 1, picture aspect) and the fixed deck audited 0 fail; overlap fixture produced `shape_overlap`.
- Re-run on an 8-slide Chinese/English synthetic deck (metrics cards, table, figure, charts, two-column, document-wide source without page markers): 16 placeholder-linked fills + 1 placeholder-linked exhibit, 1 logged fallback, audit `pass` (0 fail / 0 warn), 8/8 anchors, 20/20 numeric tokens verified document-wide, status `success`, `verify-output` ok, 11 contract fields filled / 0 unresolved, full `pipeline` in ~2.5 s wall.
- v1.2 extended checks (`selftest --full`): template-lint, draft-plan validation, multi-figure grid (2 placements), unrenderable SVG graceful skip, forced chart failure → `chart_fallback` matplotlib PNG, `chart_data_mismatch` detection, Chinese/nested/absolute `/app/output` contract with `<int>` coercion and literal preservation, non-ASCII output path, and Python 3.9 syntax parse of all modules.
- v1.3 extended checks (`selftest --full`, 33 checks): CJK kinsoku wrapping, Chinese numeral constraints (`八页`/`五分钟`), extension-driven contract inference + executive summary, failed renderer status (`failed`/`pdf_export_failed`), preview visual statistics.
- Additional local v1.2/v1.3 probes: resource-YAML custom renderer command executed and produced 8-page PDF + 8 previews; OCR fallback (tesseract `eng`) extracted text from a scanned PDF and recorded `ocr_pages`; CSV and XLSX extraction produced table rows; Poppler-only caption crops produced `crop_p02_figure1.png` / `crop_p02_table1.png`; per-object complex-shape crops tested in the synthetic deck extraction path.
- `benchmark` (synthetic, local): naive baseline vs pgdeck on 6 slides — see `benchmark` output; not a platform score.

Environment limits of that run: no real PPTX→PDF renderer (render verified with a synthetic matplotlib PDF/PNG stand-in through the same code path); pypdf is installed and exercised; PyMuPDF, openpyxl and pdfplumber are absent and their fallbacks were exercised. The evaluation runtime supplies the real `office-renderer` and PDF tools.

## Provenance, license and maintenance

- Original implementation written for this task; no code copied from third-party Skills. `python-pptx` (MIT), `lxml` (BSD-3), `Pillow` (MIT-CMU) are used as libraries and not bundled. MIT license in `LICENSE.txt`; contribution rules in `CONTRIBUTING.md`.
- No template files, logos, or real paper data are included; the package is text-only and contains no credentials.
- Version 1.3.0; see `CHANGELOG.md`. To maintain: keep `SKILL.md` workflow and `references/` consistent with `deckctl.py` subcommands; run `selftest --full`, `benchmark` and `verify-skill` after changes (`scripts/pgdeck/*` are plain Python with clear module boundaries: ooxml / textfit / plan / extract / build / audit / render / finalize / draft / bench / selftest). `CONTRIBUTING.md` and `docs/security-and-ci.md` contain a GitHub Actions workflow you can drop into `.github/workflows/selftest.yml` to run the same checks.
- Compatibility: Python 3.9+ syntax (checked by `selftest --full`), tested on Windows with paths containing spaces/Unicode and `.potx` templates; Linux evaluation container compatible.

## Known limits

- Complex vector diagrams/groups/SmartArt/OLE in starting decks are not recreated natively: the extractor flags them (`complex_shapes`) and, with `--render`, crops per-object fallback images (`complex_fallbacks`/`fallback_image`), or `inplace` can preserve them when the deck already uses the target template. Real-renderer verification still needs calibration in the evaluation container (see `docs/renderer-compatibility.md`).
- Caption-guided page crops work with PyMuPDF when installed, or with Poppler `pdftotext -bbox-layout` + `pdftoppm` + Pillow (no PyMuPDF required); without either, extraction degrades to text-only with warnings. pypdf fallback for fonts/images is best-effort.
- Vector figures (SVG/EMF/WMF) require an external converter; without one they are skipped with `figure_skipped` rather than embedded. `.potm` working copies are converted to `.pptx`; macros are not executed/preserved.
- OCR depends on tesseract and its language packs; the local probe had only `eng`, so `chi_sim` was not tested locally.
- The auditor's text-fit estimate uses font metrics or a conservative heuristic; rendered PDF verification and manual review of 2–4 previews remain the ground truth for visual layout.
- Glyph coverage (`glyph_missing`) depends on `fontTools` and the theme font files being resolvable; when unavailable the check is reported as not checked rather than passing silently.
- Render/substitution checks are diagnostic: they report fonts and coverage, they do not visually judge aesthetics.
