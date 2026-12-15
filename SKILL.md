---
name: academic-slide-template-adapter
description: Adapt a paper or research materials into an editable, template-faithful academic presentation (.pptx) with page-level evidence maps, speaker notes, layout/font/figure QA, and rendered PDF/PNG verification. Use when given source material plus a .pptx/.potx template (and optionally a starting deck to adapt), for Chinese or English academic talks, and whenever template inheritance, text overflow, image aspect ratio, caption/figure traceability, font consistency or export fidelity must be verifiable.
---

# Academic Slide Template Adapter (pgdeck)

Build a slide deck that a researcher can actually edit and defend: every slide comes from a layout of the supplied template, every claim points to a page/figure/table in the source material, every figure keeps its aspect ratio, and the exported PDF/PNG is checked against the PPTX.

This skill ships deterministic Python tools (`scripts/deckctl.py`) plus this playbook. Use the tools for template inspection, source extraction, building, auditing, rendering checks and result assembly; use your judgment for the scientific narrative and slide plan.

## 1. Non-negotiables

1. **The template is authoritative.** Build every slide from a layout in the supplied `.pptx/.potx` (or keep the starting deck's layouts when it already uses the target template). Preserve slide → layout → master → theme inheritance. Never start from a blank default presentation, and never replace theme fonts/colors globally.
2. **No fabricated science.** Use only the provided materials. Every content slide carries evidence anchors (page/section/figure/table). Numbers on slides must be found in the source text, traceable to a figure/table, or explicitly declared as derived. Put uncertainty on the slide plan and in `result.json`; if the material is unreadable, say so instead of inventing.
3. **Deliver the full package under the output directory** (`/app/output` by default): editable `.pptx`, rendered `.pdf` + per-slide PNG previews, `result.json` (with **all original `output_contract` fields** and `case_id`), page-level evidence map, speaker notes, and reports (template, audit, render, change log). Work files go under `/app/work`.
4. **Respect fixed constraints** in `task.md` and `/input/case.json`: audience, duration, slide count, language, template, output contract, naming. Read the actual files; do not assume from labels.
5. **Budget discipline.** Evaluation budget is tight (about 64 model requests, 900 s, 16 384 tokens per response). Batch tool calls, let scripts do measurement, read only the PDF pages/sections you need, and allow at most one audit→fix→rebuild→render loop.

## 2. First 60 seconds

```bash
SKILL_DIR="${SKILL_DIR:-/skills/weekly-skill}"   # installed skill directory
PY=python3
$PY "$SKILL_DIR/scripts/deckctl.py" doctor --work /app/work
ls -la /input /app 2>/dev/null
```

Read `/input/task.md`, `/input/case.json`, and `environment/resources.yaml` (locations vary: `/input/environment/resources.yaml`, `/app/environment/resources.yaml`, or `./environment/resources.yaml`). `doctor` reports whether `python-pptx` is importable, which renderer binaries exist (`office-renderer`, `soffice`, `libreoffice`, …), and which PDF tools are available.

- If `python-pptx` is missing: `$PY -m pip install python-pptx lxml pillow` (or run through the runtime's scientific-python tool) and re-run `doctor`.
- If no renderer is detected: read `environment/resources.yaml` for the `office-renderer` entry, run it with `--help`, and pass the discovered command to `deckctl.py render --renderer-cmd "<cmd with {in} {out}>"`.

## 3. Workflow

### Phase 1 — Extract source material and build an evidence ledger

```bash
$PY "$SKILL_DIR/scripts/deckctl.py" extract-source /input --out /app/work/source
```

Outputs under `/app/work/source/`: `source_text.md` (page markers `<!-- page: N -->`), `source_manifest.json` (documents, pages, captions with page/number, images, page renders, candidate templates/decks, DOI hints), plus `assets/` and `pages/` when Poppler/PyMuPDF is available.

Read `source_manifest.json` first, then only the relevant pages of `source_text.md`. For figures, use extracted `assets/` images or the rendered `pages/page_XX.png`; crop/select the right image into `/app/work/assets/`. If a PDF is scanned/unreadable, use the provided OCR tool and record that fact in uncertainty.

Write down an evidence ledger as you read: for every claim you intend to use, record `anchor` (e.g. `p.4 §3.2 Fig. 2`, `p.1 Table 1`, `p.7 Limitations`) and, when useful, a short verbatim `quote` (the auditor checks quotes against the extracted text).

### Phase 2 — Inspect the template (and any starting deck)

```bash
$PY "$SKILL_DIR/scripts/deckctl.py" inspect-template <template.pptx|potx> --out /app/work
# only if a starting deck is provided:
$PY "$SKILL_DIR/scripts/deckctl.py" extract-deck <starting_deck.pptx> --out /app/work/starting
```

`template_report.json` / `.md` gives slide size, theme colors and fonts, every layout with placeholder `idx:type@geometry` and default font sizes. Pick a layout per slide role from the actual layout names — do not guess layout names.

**Decision rule when a starting deck is provided**

| Situation | Action |
|---|---|
| Starting deck already uses the target template's masters/layouts (same template, or template not separate) | `deckctl.py inplace <deck> --out <work/deck.pptx> --template <template> --plan <plan> --work <work>` (keeps all design objects; fixes geometry drift, missing fonts, unreadable/overflowing text, stretched pictures, out-of-bounds shapes, notes, page numbers) |
| Starting deck is a different/legacy template, or the task says "migrate/adapt to template" | `extract-deck` → refine `starting_plan_skeleton.json` into `/app/work/deck_plan.json` → `build` on the target template |

### Phase 3 — Write `/app/work/deck_plan.json`

Follow `references/plan-schema.md` and the skeleton in `templates/example_plan.json`. Cover the paper main line with slide roles such as `cover`, `agenda`, `claim` (problem/gap), `method`, `figure` (key result exhibit), `table` / `chart` / `metrics`, `limitations`, `conclusion`, `reference`.

Rules of thumb:
- Slide count = the fixed target in `case.json`/`task.md` (if given). If none is given, 1 slide per 1–1.5 min of talk; aim 8–14 slides for 10–15 min.
- Title = the takeaway claim, not a topic label; keep it short enough to hold one line at the template title size (roughly ≤ 28 CJK chars or ≤ 60 Latin chars).
- 3–5 bullets per slide, ≤ 2 lines each at body size; move detail into speaker notes. Use `**text**` for emphasis.
- Every `figure`/`table`/`chart` has `caption` (include its figure/table number) and `source_ref` (page + original figure number). Cite original paper numbers (e.g. "Figure 2") — do not renumber away from the source.
- `notes` = 40–90 words (or ~80–160 Chinese characters) of spoken script per content slide; `evidence` = list of anchors with claims; `uncertainty` = any caveat the audience should hear (or from the case).
- Language: match the case requirement (default: language of `task.md`/materials). Keep technical terms and numbers exact.

### Phase 4 — Build

```bash
$PY "$SKILL_DIR/scripts/deckctl.py" build /app/work/deck_plan.json \
    --template <template.pptx> --out /app/work/deck.pptx --work /app/work
```

The builder selects a layout for each slide, fills cloned placeholders (title/body/subtitle/picture), fits text along a font-size ladder down to readable floors (title ≥ 20 pt, body ≥ 14 pt, caption ≥ 9 pt), scales/crops images without distortion, adds native tables/charts/metrics cards, writes speaker notes, and adds footer/page numbers. Anything it cannot inherit is logged as a `placeholder_fallback` in `build_report.json` — read the warnings.

If a slide got the wrong layout, set `layout_name` explicitly from `template_report.json`. If a warning says `figure file not found`, fix the path (relative paths resolve from the plan file's directory).

### Phase 5 — Audit and fix

```bash
$PY "$SKILL_DIR/scripts/deckctl.py" audit /app/work/deck.pptx \
    --template <template.pptx> --plan /app/work/deck_plan.json \
    --source-manifest /app/work/source/source_manifest.json --work /app/work
```

Read `audit_report.json` (or summary). `FAIL` items must be fixed: shorten text or split content, fix image crop/path, fix a wrong anchor, replace unreadable fonts, remove out-of-bounds shapes. `WARN` items should be reviewed; fix when cheap. Typical loop: edit `deck_plan.json` → `build` → `audit` (at most one or two iterations).

### Phase 6 — Render and verify

```bash
$PY "$SKILL_DIR/scripts/deckctl.py" render /app/work/deck.pptx \
    --pdf-out /app/work/deck.pdf --previews-dir /app/work/previews --work /app/work
# if auto-detection fails and you found the runtime renderer usage:
#   ... render ... --renderer-cmd "office-renderer convert {in} --output {out}"
```

`render` exports PPTX → PDF (and PDF → PNG via Poppler/PyMuPDF), then checks: page count vs slide count, per-slide text coverage from the PDF, image count per page, embedded fonts, non-blank previews. Inspect 2–4 key PNG previews (cover, a dense text slide, a figure/table slide) with the image-viewing tool if available. Look for overlap, clipping, missing glyphs, unreadable sizes. If rendering fails, record the exact cause; never claim a rendered PDF that does not exist.

### Phase 7 — Finalize and self-check

```bash
$PY "$SKILL_DIR/scripts/deckctl.py" finalize /app/work/deck.pptx \
    --case /input/case.json --plan /app/work/deck_plan.json \
    --pdf /app/work/deck.pdf --previews-dir /app/work/previews \
    --work /app/work --out /app/output
$PY "$SKILL_DIR/scripts/deckctl.py" verify-output /app/output --case /input/case.json
```

`finalize` copies deliverables, writes `result.json` (preserving every `output_contract` field and any contract-specified file paths), `page_evidence_map.json/.md`, `speaker_notes.md`, `change_log.json`, `run_log.jsonl` and reports. `verify-output` must return `ok: true`. Report the honest `status` (`success` / `partial` / `failed`) plus `limitations` to the user; a partial result must name what is missing (e.g. renderer unavailable).

**One-shot alternative after the plan exists:**

```bash
$PY "$SKILL_DIR/scripts/deckctl.py" pipeline --input-dir /input --template <template.pptx> \
    --plan /app/work/deck_plan.json --case /input/case.json \
    --work-dir /app/work --out-dir /app/output [--renderer-cmd "..."]
```

## 4. What the scripts guarantee (and what they record)

- **Template inheritance**: slides are created with `prs.slides.add_slide(layout)` from the template; placeholders remain linked (`<p:ph>` with no explicit xfrm). Pictures inserted into PICTURE/OBJECT/BODY placeholders stay placeholder-linked (`p:pic` + `p:ph`) and are cropped to fit their geometry — never stretched.
- **Placeholder fallbacks**: when a placeholder is missing or a textbox is needed (e.g. bullets beside a full-width content placeholder), the builder uses layout geometry/safe content rectangles and logs `placeholder_fallback` with a reason.
- **Readable fit ladder**: font sizes descend from the template's default size (factor 0.92) down to floors; unresolved overflow is reported as a warning, never silently hidden. Long titles shrink only within the layout's own size hierarchy.
- **Figures/tables/charts/metrics**: contain or cover (crop with focal point) scaling; effective PPI and aspect distortion audited; native editable tables/charts; metrics as editable theme-colored cards.
- **Theme fidelity**: no global font/color overrides; theme scheme colors used via `schemeClr` where possible; contrast checked (≥ 4.5 normal, ≥ 3 large).
- **Evidence ledger**: anchors are parsed for page and figure/table labels and checked against the extracted caption index; verbatim quotes are checked; numeric tokens on slides are checked against the source text (unmatched tokens are listed as warnings; declare intentionally derived numbers in `derived_numbers`).
- **Batch consistency**: layout usage, placeholder inheritance %, title size distribution, footer text and slide-number fields, slide count vs target, notes coverage, slide bounds.
- **Render verification**: PDF page count, per-slide text coverage, per-page image count vs pictures in deck, embedded/CJK fonts, blank preview detection, `pdffonts`-based substitution hints.

## 5. Failure handling (quick reference)

| Symptom | Action |
|---|---|
| `python-pptx is not importable` | install with the scientific-python tool / `pip install python-pptx lxml pillow`; `inspect-template` and `extract-source` still work without it (raw OOXML path) |
| Renderer unavailable / `renderer_unavailable` | read `environment/resources.yaml`, run the office-renderer `--help`, pass `--renderer-cmd "<cmd> {in} {out}"`; if it truly cannot be used, deliver PPTX + audit and set status `partial` with the reason |
| `text_overflow` / `text_tight_fit` | shorten bullets/title, move detail to notes, or choose a layout with a larger content area; rebuild |
| `image_distorted` / `image_low_ppi` | use `mode: contain` or `cover` with `focal`; replace low-res image with a higher-resolution crop from the PDF page render |
| `evidence_unverified` | re-check the PDF page/figure number in `source_text.md`/`source_manifest.json`; correct the anchor; never keep a made-up anchor |
| `numeric_claims_unverified` | verify the number in the source text; if it is computed, add `{"value": "...", "derivation": "..."}` under `derived_numbers` on that slide, otherwise remove/correct it |
| `notes_missing` | add `notes` in the plan for that slide; re-run build |
| `placeholder_idx_not_in_layout` / wrong layout | set `layout_name` explicitly; do not edit template masters |
| Template is `.potx` | supported: the builder converts a working copy to `.pptx`; never overwrite the input template |
| Starting deck has vector diagrams/complex shapes that cannot be rebuilt | prefer `inplace` if it already uses the target template; otherwise record the limitation and rebuild native text/pictures; use a rendered page image only as a documented fallback, not as a silent substitution |
| Scanned PDF (no text layer) | use the runtime OCR tool, then note the OCR path and uncertainty in the plan/result |
| Renderer produces PDF but text coverage is low | check fonts (CJK font missing?), text boxes with autofit, or overflowing text; fix and re-render once |

## 6. Reference files (read when needed)

- `references/cli-reference.md` — every command, option and output file.
- `references/plan-schema.md` — full `deck_plan.json` schema, field semantics, layout hints.
- `references/layout-and-typography.md` — inheritance, fit ladder, figures/tables/charts, theme/contrast, in-place rules.
- `references/evidence-and-output.md` — evidence anchors, numeric checks, `result.json`/`output_contract`, deliverable naming.
- `references/qa-checklist.md` — audit/render issue codes and fixes, manual visual checklist.
- `references/troubleshooting.md` — environment/renderer/font/PDF/starting-deck recovery.
- `references/interface-example.md` — a minimal, explicitly synthetic example of input → plan → output.
- `templates/deck_plan.schema.json`, `templates/example_plan.json` — machine-readable schema and copyable plan skeleton.
- `scripts/` — `deckctl.py` + `pgdeck/` package; `requirements.txt` lists dependencies.

Whenever the task materials contradict this playbook, the task materials and the original paper win. Do not invent results, scores, or benchmark comparisons.
