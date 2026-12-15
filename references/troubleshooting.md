# Troubleshooting and recovery

## Environment

| Symptom | Cause | Recovery |
|---|---|---|
| `playground` / `python3` missing | CLI/runtime not on PATH | use the environment's documented python; `doctor` reports the interpreter |
| `python-pptx is not importable` | dependency not installed | `python3 -m pip install python-pptx lxml pillow` or use the scientific-python tool; `inspect-template`/`extract-source` still work without it |
| charts fail (`XlsxWriter` missing) | python-pptx needs XlsxWriter to embed chart workbooks | `pip install xlsxwriter` or replace the chart with a figure/table; the build logs `chart_failed` |
| `resources.yaml` not found | runtime places it elsewhere | pass `--resources-yaml PATH`; `doctor` lists candidate locations |

## Renderer (`office-renderer`) discovery

1. Run `doctor`; check `capabilities.binaries` and `resources_yaml_excerpt`.
2. If a binary named `office-renderer` exists, run it with `--help` (and with no args) to see whether it takes `convert <in> --out <pdf>`, `<in> <pdf>`, etc. The renderer tries several common forms automatically; if none match, pass the exact form with placeholders:
   ```bash
   deckctl.py render deck.pptx --pdf-out deck.pdf --previews-dir previews --work work \
       --renderer-cmd '"office-renderer" convert {in} --output {out}'
   ```
   Placeholders are replaced per argument token after quote-aware splitting, so quoted paths with spaces and Windows backslashes work (`"{in}"` is not required; templating happens before splitting).
3. If the runtime `pdf-render-tool` is a separate binary for PDF→PNG, the built-in Poppler/PyMuPDF path is usually enough; otherwise convert the PDF to PNG with the runtime tool and place files as `previews/slide-01.png…` before `finalize` (note the manual step in change/log).
4. If no renderer exists at all: finish with the PPTX, audit and reports; `render` returns `status: "unavailable"`, `finalize` sets `status: "partial"` with the limitation. Never fabricate a PDF.

## PDF text / asset extraction

- `extract-source` chooses `pdftotext -layout` → PyMuPDF (`fitz`) → `pypdf`.
- If no text is detected (scanned PDF), run the runtime OCR tool, save the OCR text as `source_text.md` in the work directory and mention OCR in plan `uncertainty` and `result.limitations`. Do not invent pages/figures.
- If `pdftoppm`/`pdfimages` are absent, page renders are skipped; you can still crop figures from a PDF via PyMuPDF (`page.get_pixmap(dpi=200)`) or the runtime `pdf-render-tool` and save PNGs under `/app/work/assets/`.
- Caption text may include the next lines; the extractor stops at headings/numbered sections. When in doubt, read the page text around `<!-- page: N -->`.

## Template problems

| Problem | Recovery |
|---|---|
| `.potx` template | supported: a working `.pptx` copy is created in the work directory; input is untouched |
| Template has sample slides | removed by `build` by default (`--keep-template-slides` keeps them) |
| Layout name unknown | open `template_report.md`; set `layout_name` exactly; check placeholder types (`TITLE`, `OBJECT`, `PICTURE`, `BODY`, `SUBTITLE`) |
| Layout lacks a needed placeholder | builder logs `placeholder_fallback`; pick a layout with the right placeholders or accept the geometry/safe-rect fallback |
| Template is 4:3 or custom size | the builder reads slide size and uses proportional margins; verify content rect visually |
| Theme has no `ea` font | `doctor`/template report shows theme fonts; the font resolver falls back to installed CJK fonts (Noto/YaHei/SimSun) for measurement; rendering depends on installed fonts — check PDF fonts and limitation note |

## Fonts

- Theme fonts are inherited; the builder never sets explicit typefaces.
- If the render PDF shows tofu/replacement characters: install/point to a CJK font or set the theme's `ea` font in a copy of the template (do not edit the original); record the substitution in `result.limitations`.
- `explicit_font_not_installed` comes from existing/starting decks; `inplace` removes such explicit typefaces so the theme applies.

## Starting deck edge cases

- Prefer `inplace` when the starting deck already uses the target template masters/layouts: it preserves all shapes, charts and diagrams.
- If the starting deck uses a different template, extract it (`extract-deck`) and rebuild on the target template. Complex vector diagrams/group shapes cannot be recreated natively by the builder:
  - keep the slide's text/pictures/tables/charts;
  - if a diagram is essential, render/export it as a high-resolution PNG (e.g. from `pdf-render-tool` or the runtime office renderer), place it as a figure with proportional scaling, and record this substitution in `notes`, `change_log` and `result.limitations`;
  - never stretch or silently drop it.
- `extract-deck` marks `_needs_review: true`; metrics cards may appear as bullets in the skeleton — consolidate them into `metrics` or bullets as appropriate.

## Audit failures that keep coming back

- `text_overflow` at floor: the content is genuinely too much for the chosen layout. Shorten to ≤ 4–5 bullets, move detail to notes, or use a layout with a larger body area (e.g. Two Content with columns, or split into two slides if the slide count allows).
- `image_low_ppi`: enlarge the source crop rather than the displayed image; re-render the PDF page at 200–300 DPI and crop the figure.
- `numeric_claims_unverified`: check the number in `source_text.md`; if it is a sum/difference/percentage, either state the source numbers and add a `derived_numbers` entry with the derivation, or remove the computed value.
- `evidence_unverified`: the anchor page/figure may follow the source's own numbering (e.g. "Extended Data Fig. 1", "Supplementary Fig. 2"); use a label the extractor captured, or add a page/quote that can be verified.
- `slide_count_mismatch`: the fixed count in `case.json`/`task.md` wins; merge or split slides in the plan.

## Time/budget overrun

- Avoid re-reading the full PDF: rely on `source_text.md` page slices and `source_manifest.json`.
- Use `pipeline` after editing the plan to re-run build→audit→render→finalize in one command (typically a few seconds).
- Cap the fix loop at 1–2 iterations; prioritize audit FAILs and render failures, accept documented WARNs, finalize early with an honest `partial` status if time runs short.
