# Academic Slide Template Adapter (pgdeck)

Version **1.1.0** · Skill name `academic-slide-template-adapter`

A self-contained, text-only Skill + Python toolkit for turning a paper or research material into an editable, template-faithful academic presentation, with page-level evidence traceability, speaker notes, layout/fit auditing and rendered PDF/PNG verification.

The Skill is loaded by an agent (e.g. DeepSeek Harness) that receives `/input/case.json`, `task.md`, source materials and a `.pptx/.potx` template. The agent writes a small `deck_plan.json` (claims, bullets, figures, tables, notes, evidence anchors, optional alt text); this toolkit does the template inspection, source extraction, layout-faithful building, independent auditing, rendering checks and result assembly.

## Contents

Public repository: <https://github.com/yangpei401-commits/academic-slide-template-adapter>

```
GITHUB_URL.txt                   public repository link (first line) + entry file (second line)
SKILL.md                         agent-facing operating manual (YAML frontmatter + workflow)
SUBMISSION.md                    good task / good work / good effect summary
README.md                        this file
CHANGELOG.md                     version history (1.1.0 / 1.0.0)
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
templates/
  deck_plan.schema.json          JSON Schema (draft-07) for deck_plan.json
  example_plan.json              illustrative 3-slide skeleton (synthetic)
.github/
  ISSUE_TEMPLATE/bug_report.md, feature_request.md
  pull_request_template.md
scripts/
  deckctl.py                     CLI entry point (doctor, inspect-template, extract-source, extract-deck,
                                 validate-plan, build, inplace, audit, render, finalize, verify-output,
                                 verify-skill, selftest, pipeline)
  pgdeck/util.py                 shared helpers
  pgdeck/ooxml.py                raw OOXML template inspection (lxml + zipfile), brief/markdown reports
  pgdeck/textfit.py              font discovery (fc-list/fc-match/fontTools), measurement, fit ladder, glyph coverage
  pgdeck/plan.py                 plan pre-flight validation
  pgdeck/extract.py              source material extraction + figure crops + starting deck extraction
  pgdeck/build.py                template-faithful builder + in-place normalization
  pgdeck/audit.py                independent audit
  pgdeck/render.py               renderer probing, PDF/PNG export, render verification, PDF fallbacks
  pgdeck/finalize.py             result.json, recursive output_contract, evidence maps, notes, self-checks
  pgdeck/selftest.py             synthetic end-to-end self-test
```

All files are UTF-8 text (32 files): 15 Markdown documents, 3 text files, 2 JSON templates and 12 Python files. No binaries, no third-party templates, no prepared answers. A copy-paste CI workflow definition (verify-skill + doctor + selftest) is included in `CONTRIBUTING.md`.

## Requirements

- Python ≥ 3.9
- `python-pptx >= 1.0` (building/in-place/audit/render text checks), `lxml >= 4.6`, `Pillow >= 9.0`
- Optional: `XlsxWriter` (native editable charts via python-pptx)
- Optional at runtime: Poppler (`pdftotext`, `pdftoppm`, `pdfinfo`, `pdffonts`, `pdfimages`) and/or PyMuPDF / pypdf for PDF reading, rendering, fonts/images inspection and caption-guided crops; `fontTools` for glyph coverage and offline font-family resolution; `matplotlib` for the synthetic `selftest` mock renderer; `office-renderer` / LibreOffice / `unoconv` / `pptx2pdf` / `onlyoffice-converter` or a custom command (`--renderer-cmd` or `PGDECK_RENDERER_CMD`) for PPTX→PDF; system fonts for measurement (heuristic fallback works without any font files).

```bash
python3 -m pip install -r requirements.txt
python3 scripts/deckctl.py doctor --work /app/work
python3 scripts/deckctl.py selftest --work /tmp/pgdeck_selftest
```

`inspect-template` and `extract-source` work without `python-pptx` (raw OOXML via lxml/zipfile + Poppler/PyMuPDF/pypdf when present).

## Quick start

```bash
SKILL_DIR=/skills/weekly-skill   # or the folder containing this README
PY=python3
$PY $SKILL_DIR/scripts/deckctl.py doctor --work /app/work
$PY $SKILL_DIR/scripts/deckctl.py extract-source /input --out /app/work/source
$PY $SKILL_DIR/scripts/deckctl.py inspect-template /input/TEMPLATE.pptx --out /app/work --brief
# write /app/work/deck_plan.json (see references/plan-schema.md and templates/example_plan.json)
$PY $SKILL_DIR/scripts/deckctl.py validate-plan /app/work/deck_plan.json \
    --template /input/TEMPLATE.pptx --out /app/work
$PY $SKILL_DIR/scripts/deckctl.py build /app/work/deck_plan.json --template /input/TEMPLATE.pptx \
    --out /app/work/deck.pptx --work /app/work
$PY $SKILL_DIR/scripts/deckctl.py audit /app/work/deck.pptx --template /input/TEMPLATE.pptx \
    --plan /app/work/deck_plan.json --source-manifest /app/work/source/source_manifest.json --work /app/work
$PY $SKILL_DIR/scripts/deckctl.py render /app/work/deck.pptx --pdf-out /app/work/deck.pdf \
    --previews-dir /app/work/previews --work /app/work
$PY $SKILL_DIR/scripts/deckctl.py finalize /app/work/deck.pptx --case /input/case.json \
    --plan /app/work/deck_plan.json --pdf /app/work/deck.pdf --previews-dir /app/work/previews \
    --work /app/work --out /app/output
$PY $SKILL_DIR/scripts/deckctl.py verify-output /app/output --case /input/case.json
```

After the plan exists, `pipeline` runs extract → inspect-template → build → audit → render → finalize → verify in one command.

## Design principles

1. **Real template inheritance.** Slides are added from actual template layouts; text placeholders stay linked (`p:ph`, no explicit xfrm); pictures inside placeholders remain `p:pic` + `p:ph` and are cropped to fit (never stretched). Tables and charts built into a content placeholder carry `<p:ph>` on their `p:graphicFrame` (layout-linked; counted by audit). Any fallback is recorded with a reason.
2. **Readable, predictable typography.** Template default sizes are the base; text descends a 0.92 ladder to explicit floors (title 20, body 14, caption 9, reference 11). Unresolved overflow is reported, never hidden by microscopic fonts. Content boxes start below the real title bottom; the audit also flags partial overlaps, wrapped titles and detached captions.
3. **Evidence-first content, page scoped.** Every content slide carries page/figure/table anchors; quotes (NFKC/punctuation-normalized) and numeric tokens are checked first against the cited page (when `source_text.md` has page markers), then document-wide; page mismatches are distinguished from missing items; computed numbers can be declared with a derivation.
4. **Independent verification.** `audit` re-opens the built PPTX (does not trust the builder) and checks template compliance, placeholder linkage/geometry (sp/pic/graphicFrame), text fit, font size/contrast/font availability, glyph coverage, image distortion/PPI/crops, slide bounds, table overflow, notes, footer/page numbers, slide count, title consistency, overlaps, captions and evidence. `render` verifies `%PDF` validity, page count, per-slide text coverage, image presence, fonts/embeddings, CJK capability and non-blank previews, with PyMuPDF/pypdf fallbacks.
5. **Honest, complete deliverables.** `result.json` computes `status` from audit/render outcomes, recursively preserves and fills nested `output_contract` fields (tracking `contract_fill.unresolved`), and lists `limitations`; a missing renderer yields `partial`, not a fabricated PDF.
6. **Budget-friendly.** Deterministic scripts do measurement and checks; the agent writes the content plan, runs `validate-plan`, and reviews flagged issues. Pipeline runs in seconds.

## Local validation performed (synthetic, illustrative)

All fixtures are synthetic and generated by `scripts/pgdeck/selftest.py` or kept outside the package; results are local self-test measurements, not benchmark scores.

**Built-in `selftest` — 20/20 checks passed in ~3 s** (Windows 11, Python 3.12, `python-pptx` 1.0.2, matplotlib mock renderer; no real office renderer, no PyMuPDF/pypdf installed):

- Synthetic 16:9 template (11 layouts) + 2-page source with `<!-- page: N -->` markers + figures + 6-slide plan (cover / claim / figure / table / chart / two-column) + nested dict and list `output_contract` cases + fault-injection deck.
- `validate-plan` accepts the good plan and rejects a broken plan (3+ errors: target mismatch, missing figure, wrong layout, bad table row); build produced 6 slides, 12 placeholder-linked fills, **2 placeholder-linked exhibits** (table + chart with `<p:ph>` on `p:graphicFrame`), 1 logged fallback (contain figure with reserved caption band), 0 overflow.
- Audit: **0 fail / 0 warn**, 6/6 evidence anchors verified, page-scoped checks active (2 pages parsed), 10 numeric tokens matched on cited pages, table/chart placeholder counts 1/1.
- Mock render: valid `%PDF`, 6 pages, 6 PNG previews, status `ok`, text coverage 1.0.
- Nested contract: 7 placeholders filled across top level and nested `artifacts`/`checks`, 0 unresolved; `verify-output` passed; list-type contract passed.
- Fault injection (7 pt body text, missing font, title-size outlier, squeezed table rows, distorted picture, missing notes) detected by audit; `inplace` applied 15 changes (font fallback, grow/shrink text, `normalize_title_size` 1, `resize_table_rows` 1, picture aspect) and the fixed deck audited 0 fail; overlap fixture produced `shape_overlap`.
- Re-run on an 8-slide Chinese/English synthetic deck (metrics cards, table, figure, charts, two-column, document-wide source without page markers): 16 placeholder-linked fills + 1 placeholder-linked exhibit, 1 logged fallback, audit `pass` (0 fail / 0 warn), 8/8 anchors, 20/20 numeric tokens verified document-wide, status `success`, `verify-output` ok, 11 contract fields filled / 0 unresolved, full `pipeline` in ~2.9 s wall / 2.0 s internal.

Environment limits of that run: no real PPTX→PDF renderer (render verified with a synthetic matplotlib PDF/PNG stand-in through the same code path), and PyMuPDF/pypdf/fontTools-based branches were exercised where available (fontTools installed; PyMuPDF/pypdf fallbacks degraded gracefully with `fonts_source/images_source = null` rather than failing). The evaluation runtime supplies the real `office-renderer` and PDF tools.

## Provenance, license and maintenance

- Original implementation written for this task; no code copied from third-party Skills. `python-pptx` (MIT), `lxml` (BSD-3), `Pillow` (MIT-CMU) are used as libraries and not bundled. MIT license in `LICENSE.txt`; contribution rules in `CONTRIBUTING.md`.
- No template files, logos, or real paper data are included; the package is text-only and contains no credentials.
- Version 1.1.0; see `CHANGELOG.md`. To maintain: keep `SKILL.md` workflow and `references/` consistent with `deckctl.py` subcommands; run `selftest` and `verify-skill` after changes (`scripts/pgdeck/*` are plain Python with clear module boundaries: ooxml / textfit / plan / extract / build / audit / render / finalize / selftest). `CONTRIBUTING.md` contains a GitHub Actions workflow you can drop into `.github/workflows/selftest.yml` to run the same checks.
- Compatibility: Python 3.9+ on Linux (evaluation container), Windows and macOS. Windows paths with spaces/Unicode and `.potx` templates are handled.

## Known limits

- Complex vector diagrams/groups/SmartArt/OLE in starting decks are not recreated natively: the extractor flags them (`complex_shapes`), can render page images (`extract-deck --render`) for a documented fallback, or `inplace` can preserve them when the deck already uses the target template.
- Caption-guided page crops and the PyMuPDF fallbacks require `pymupdf`; without it, extraction uses Poppler `pdfimages`/`pdftoppm` when present, otherwise it degrades to text-only with explicit warnings. pypdf fallback for fonts/images is best-effort.
- The auditor's text-fit estimate uses font metrics or a conservative heuristic; rendered PDF verification and manual review of 2–4 previews remain the ground truth for visual layout.
- Glyph coverage (`glyph_missing`) depends on `fontTools` and the theme font files being resolvable; when unavailable the check is reported as not checked rather than passing silently.
- Render/substitution checks are diagnostic: they report fonts and coverage, they do not visually judge aesthetics.
