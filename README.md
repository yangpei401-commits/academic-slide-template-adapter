# Academic Slide Template Adapter (pgdeck)

Version **1.0.0** · Skill name `academic-slide-template-adapter`

A self-contained, text-only Skill + Python toolkit for turning a paper or research material into an editable, template-faithful academic presentation, with page-level evidence traceability, speaker notes, layout/fit auditing and rendered PDF/PNG verification.

The Skill is loaded by an agent (e.g. DeepSeek Harness) that receives `/input/case.json`, `task.md`, source materials and a `.pptx/.potx` template. The agent writes a small `deck_plan.json` (claims, bullets, figures, tables, notes, evidence anchors); this toolkit does the template inspection, source extraction, layout-faithful building, independent auditing, rendering checks and result assembly.

## Contents

Public repository: <https://github.com/yangpei401-commits/academic-slide-template-adapter>

```
GITHUB_URL.txt                   public repository link (first line) + entry file (second line)
SKILL.md                         agent-facing operating manual (YAML frontmatter + workflow)
SUBMISSION.md                    good task / good work / good effect summary
README.md                        this file
requirements.txt                 Python dependencies
references/
  cli-reference.md               every command, option, output
  plan-schema.md                 deck_plan.json schema and layout-matching rules
  layout-and-typography.md       inheritance, fit ladder, figures/tables/charts, theme rules
  evidence-and-output.md         anchors, numeric checks, result.json, output package
  qa-checklist.md                audit/render issue codes, fixes, manual visual checklist
  troubleshooting.md             environment/renderer/font/PDF/starting-deck recovery
  interface-example.md           minimal, explicitly synthetic interface example
templates/
  deck_plan.schema.json          JSON Schema (draft-07) for deck_plan.json
  example_plan.json              illustrative 3-slide skeleton (synthetic)
scripts/
  deckctl.py                     CLI entry point
  pgdeck/util.py                 shared helpers
  pgdeck/ooxml.py                raw OOXML template inspection (lxml + zipfile)
  pgdeck/textfit.py              font discovery, measurement, fit ladder
  pgdeck/extract.py              source material extraction + starting deck extraction
  pgdeck/build.py                template-faithful builder + in-place normalization
  pgdeck/audit.py                independent audit
  pgdeck/render.py               renderer detection, PDF/PNG export, render verification
  pgdeck/finalize.py             result.json, evidence maps, notes, self-checks
```

All files are UTF-8 text (24 files): 9 Markdown documents, 2 JSON templates, 1 requirements file, 1 URL pointer file and 10 Python files. No binaries, no third-party templates, no prepared answers.

## Requirements

- Python ≥ 3.9
- `python-pptx >= 1.0` (building/in-place/audit/render text checks), `lxml >= 4.6`, `Pillow >= 9.0`
- Optional: `XlsxWriter` (native editable charts via python-pptx)
- Optional at runtime: Poppler (`pdftotext`, `pdftoppm`, `pdfinfo`, `pdffonts`, `pdfimages`) or PyMuPDF/pypdf for PDF reading/rendering; `office-renderer` / LibreOffice / `unoconv` / `pptx2pdf` or a custom command for PPTX→PDF; system fonts for measurement (fallback heuristic works without any font files).

```bash
python3 -m pip install -r requirements.txt
python3 scripts/deckctl.py doctor --work /app/work
```

`inspect-template` and `extract-source` work without `python-pptx` (raw OOXML via lxml/zipfile + Poppler/PyMuPDF/pypdf when present).

## Quick start

```bash
SKILL_DIR=/skills/weekly-skill   # or the folder containing this README
PY=python3
$PY $SKILL_DIR/scripts/deckctl.py doctor --work /app/work
$PY $SKILL_DIR/scripts/deckctl.py extract-source /input --out /app/work/source
$PY $SKILL_DIR/scripts/deckctl.py inspect-template /input/TEMPLATE.pptx --out /app/work
# write /app/work/deck_plan.json (see references/plan-schema.md and templates/example_plan.json)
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

1. **Real template inheritance.** Slides are added from actual template layouts; placeholders stay linked (`p:ph`, no explicit xfrm); pictures inside placeholders remain `p:pic` + `p:ph` and are cropped to fit (never stretched). Any fallback is recorded with a reason.
2. **Readable, predictable typography.** Template default sizes are the base; text descends a 0.92 ladder to explicit floors (title 20, body 14, caption 9, reference 11). Unresolved overflow is reported, never hidden by microscopic fonts.
3. **Evidence-first content.** Every content slide carries page/figure/table anchors; quotes and numeric tokens are checked against the extracted source text; computed numbers can be declared with a derivation. Missing/uncertain data is stated, not invented.
4. **Independent verification.** `audit` re-opens the built PPTX (does not trust the builder) and checks template compliance, placeholder linkage/geometry, text fit, font size/contrast/font availability, image distortion/PPI/crops, slide bounds, table overflow, notes, footer/page numbers, slide count, title consistency and evidence. `render` verifies PDF page count, per-slide text coverage, image presence, fonts/embeddings, CJK capability and non-blank previews.
5. **Honest deliverables.** `result.json` computes `status` from audit/render outcomes, preserves every `output_contract` field, and lists `limitations`; a missing renderer yields `partial`, not a fabricated PDF.
6. **Budget-friendly.** Deterministic scripts do measurement and checks; the agent only writes the content plan and reviews flagged issues. Pipeline runs in seconds.

## Local validation performed (synthetic, illustrative)

A synthetic 16:9 template (12 theme colors, customized fonts, 11 layouts) plus synthetic paper text, a figure and a `case.json` with `output_contract` were used to test the toolkit. Measured results of that self-test:

- 8-slide deck built: 15 placeholder-linked fills, 2 documented fallbacks (table in content placeholder geometry; bullets in a textbox below metric cards to avoid overlap), 0 overflow; 100 % of slides use placeholder-linked shapes; audit overall `pass` (0 fail, 0 warn), 8/8 evidence anchors verified, 20/20 numeric tokens matched.
- Fault injection: stretched picture, 8 pt body text, out-of-bounds textbox, missing notes, bogus `p.9 Fig. 7` anchor and an unverified `42.7%` number were all detected (`image_distorted`, `image_low_ppi`, `body_too_small`, `shape_out_of_bounds`, `text_overflow`, `notes_missing`, `evidence_unverified`, `numeric_claims_unverified`).
- `inplace` on the defective deck fixed the geometry drift, font size, out-of-bounds shape, notes and picture (remaining issue: the injected unverified number, reported as warning).
- `extract-deck` produced a structured starting-deck JSON + plan skeleton; `.potx` templates, native charts, two-column layouts, side-by-side figure+bullets and PDF extraction (2-page PDF with caption/table detection and page rendering) were exercised.
- Render path was validated with a synthetic PDF/PNG stand-in because no office renderer was installed in the local Windows test environment; PDF page count, 100 % text coverage, image presence, fonts and 8 PNG previews were verified. On the evaluation runtime the real office-renderer is auto-detected or supplied via `--renderer-cmd`.
- One-shot `pipeline` completed the full chain (extract → build → audit → render → finalize → verify) in 2.64 s on the synthetic inputs.

These are self-test measurements on synthetic data, not official benchmark scores. The platform runs the fixed cases and produces the comparison.

## Provenance, license and maintenance

- Original implementation written for this task; no code copied from third-party Skills. `python-pptx` (MIT), `lxml` (BSD-3), `Pillow` (MIT-CMU) are used as libraries and not bundled.
- No template files, logos, or real paper data are included; the package is text-only and contains no credentials.
- Version 1.0.0. To maintain: keep `SKILL.md` workflow and `references/` consistent with `deckctl.py` subcommands; run `verify-skill` and the synthetic self-test after changes (`scripts/pgdeck/*` are plain Python with clear module boundaries: ooxml / textfit / extract / build / audit / render / finalize).
- Compatibility: Python 3.9+ on Linux (evaluation container), Windows and macOS. Windows paths with spaces/Unicode and `.potx` templates are handled.

## Known limits

- Complex vector diagrams in starting decks are not recreated natively; rebuild text/pictures/tables/charts, or use a documented high-resolution image fallback.
- Automatic figure extraction from PDFs depends on `pdfimages`; otherwise use page renders (`pages/page_XX.png`) and crop manually.
- The auditor's text-fit estimate uses heuristic or local-font metrics; PDF verification is the ground truth for rendered layout.
- `alt` text in figures is recorded in the plan but not yet written into picture XML.
- Render/substitution checks are diagnostic: they report fonts and coverage, they do not visually judge aesthetics. Inspect 2–4 PNG previews manually.
