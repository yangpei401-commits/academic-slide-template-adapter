# Troubleshooting and recovery

## Environment

| Symptom | Cause | Recovery |
|---|---|---|
| `playground` / `python3` missing | CLI/runtime not on PATH | use the environment's documented python; `doctor` reports the interpreter |
| `python-pptx is not importable` | dependency not installed | `python3 -m pip install python-pptx lxml pillow` or use the scientific-python tool; `inspect-template`/`extract-source` still work without it |
| charts fail (`XlsxWriter` missing) | python-pptx needs XlsxWriter to embed chart workbooks | `pip install xlsxwriter` or replace the chart with a figure/table; the build logs `chart_failed` |
| `resources.yaml` not found | runtime places it elsewhere | pass `--resources-yaml PATH`; `doctor` lists candidate locations |

## Renderer (`office-renderer`) discovery

1. Run `doctor`; check `capabilities.binaries`, `capabilities.resources_hints`, `resources_yaml_excerpt` and `env_renderer_cmd`.
2. If a binary named `office-renderer` exists, run it with `--help` (and with no args) to see whether it takes `convert <in> --out <pdf>`, `<in> <pdf>`, etc. The renderer reads `--help` (looks for `convert`, `--output/--out/-o`, `--input/-i`, `--format/-f`, `{in}/{out}/{outdir}` placeholders), tries a wide set of argument forms, and accepts a PDF found in `{outdir}` — but a result only counts if it starts with `%PDF`. If none match, pass the exact form with placeholders or export `PGDECK_RENDERER_CMD`:
   ```bash
   deckctl.py render deck.pptx --pdf-out deck.pdf --previews-dir previews --work work \
       --renderer-cmd '"office-renderer" convert {in} --output {out}'
   # or once per shell:
   export PGDECK_RENDERER_CMD='"office-renderer" convert {in} --output {out}'
   ```
   Placeholders are replaced per argument token after quote-aware splitting, so quoted paths with spaces and Windows backslashes work (`"{in}"` is not required; templating happens before splitting).
3. If the runtime `pdf-render-tool` is a separate binary for PDF→PNG, the built-in Poppler/PyMuPDF path is usually enough; otherwise convert the PDF to PNG with the runtime tool and place files as `previews/slide-01.png…` before `finalize` (note the manual step in change/log).
4. If PDFs are present but Poppler fonts/images tools (`pdffonts`, `pdfimages`, `pdfinfo`) are missing, the render report falls back to PyMuPDF or pypdf for pages/fonts/images (fields may be `null` when neither is installed); this is recorded in `summary.fonts_source/images_source` and never crashes the check.
5. If no renderer exists at all: finish with the PPTX, audit and reports; `render` returns `status: "unavailable"`, `finalize` sets `status: "partial"` with the limitation. Never fabricate a PDF.

## PDF text / asset extraction

- `extract-source` chooses `pdftotext -layout` → PyMuPDF (`fitz`) → `pypdf`.
- If no text is detected (scanned PDF), run the runtime OCR tool, save the OCR text as `source_text.md` in the work directory and mention OCR in plan `uncertainty` and `result.limitations`. Do not invent pages/figures.
- When `pdfimages`/`pdftoppm` are absent, PyMuPDF supplements embedded images and caption-guided page crops (~220 DPI, bbox recorded) when `fitz` is installed; the manifest field `figure_assets` and each caption's `image_candidates` list what was found. If neither Poppler nor PyMuPDF is available, crop from the runtime `pdf-render-tool` or record the limitation.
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

- Prefer `inplace` when the starting deck already uses the target template masters/layouts: it preserves all shapes, charts and diagrams, and also fixes title-size outliers and squeezed table rows.
- If the starting deck uses a different template, extract it (`extract-deck`) and rebuild on the target template. The extraction report lists `complex_shapes` (`group`, `connector`, `smartart`, `ole_object`, `custom_geometry`). Complex vector diagrams/group shapes cannot be recreated natively by the builder:
  - keep the slide's text/pictures/tables/charts;
  - run `extract-deck --render` to get controlled page renders (`starting_pages/slide-XX.png`, `rendered.status` in `starting_deck.json`), place the needed page as a figure (`_page_render` is already in the skeleton) with proportional scaling, and record this substitution in `notes`, `change_log` and `result.limitations`;
  - never stretch or silently drop it.
- `extract-deck` marks `_needs_review: true`; metrics cards may appear as bullets in the skeleton — consolidate them into `metrics` or bullets as appropriate.

## Audit failures that keep coming back

- `text_overflow` at floor: the content is genuinely too much for the chosen layout. Shorten to ≤ 4–5 bullets, move detail to notes, or use a layout with a larger body area (e.g. Two Content with columns, or split into two slides if the slide count allows).
- `image_low_ppi`: enlarge the source crop rather than the displayed image; re-render the PDF page at 200–300 DPI and crop the figure.
- `numeric_claims_unverified`: check the number in `source_text.md`; if it is a sum/difference/percentage, either state the source numbers and add a `derived_numbers` entry with the derivation, or remove the computed value.
- `evidence_unverified`: the anchor page/figure may follow the source's own numbering (e.g. "Extended Data Fig. 1", "Supplementary Fig. 2"); use a label the extractor captured, or add a page/quote that can be verified. A label/quote that exists on another page is only `evidence_page_mismatch` (warn).
- `shape_overlap` / `title_wraps` / `caption_detached`: shorten the title so it holds one line, trim/split bullets, choose a layout with a larger body or a caption placeholder, or reduce the number of metrics cards; rebuild and check the preview PNG.
- `glyph_missing`: fontTools found non-ASCII characters absent from the theme font files; replace exotic symbols (arrows, math signs) with supported characters or select a theme/CJK font that covers them.
- `validate-plan` errors: the CLI prints exact JSON paths (`slides[2].figure file not found: ...`); fix those before building — `build` refuses invalid plans.
- `slide_count_mismatch`: the fixed count in `case.json`/`task.md` wins; merge or split slides in the plan.
- `verify-output` contract failures: inspect `result.json.contract_fill.unresolved` and `contract_file_mapping` (paths with unresolved `<...>` are skipped); fix the contract key names or the plan `case_id`.

## Time/budget overrun

- Avoid re-reading the full PDF: rely on `source_text.md` page slices and `source_manifest.json`.
- Use `pipeline` after editing the plan to re-run build→audit→render→finalize in one command (typically a few seconds).
- Cap the fix loop at 1–2 iterations; prioritize audit FAILs and render failures, accept documented WARNs, finalize early with an honest `partial` status if time runs short.

## v1.2 failure modes

- **`E_PLAN_INVALID` / plan not found**: `init` or `draft-plan` creates a draft; `plan-autofix` fills mechanical omissions; `validate-plan` prints exact JSON paths. `pipeline --draft-plan` creates a plan automatically if missing (review `_draft`).
- **`renderer_unavailable` despite a renderer in `resources.yaml`**: check the YAML command template uses `{in}/{out}` (or `$IN/$OUT`); `doctor` lists `resource_commands`; `render_report.json.attempts` records each attempt and command source. On Windows, `convert.exe` is never treated as ImageMagick.
- **`pdf_image_missing` on a synthetic mock preview**: `mock_preview: true` downgrades this to a warning; do not use the mock to judge image fidelity.
- **`verify-output --strict` fails on render status**: `--strict` intentionally treats `warn` as non-ok; fix render warnings or run non-strict and list them in limitations.
- **Chinese/nested contract fields unresolved**: check `contract_fill.unresolved`; aliases cover common Chinese labels, but a truly novel key can be added as a literal or mapped by passing a standard key in the contract. Typed placeholders `<int>`/`<list>` are coerced only when the mapped value fits.
- **Vector figure skipped**: install cairosvg/inkscape/LibreOffice/ImageMagick, or pre-export the vector figure to PNG/PDF; the build logs `figure_skipped` and continues, so the deck is still usable.
- **Chart fallback used**: `chart_fallback` (matplotlib PNG or native table) means native chart XML failed; review the slide preview and note editability is reduced for that exhibit.
- **Scanned PDF OCR used**: `ocr_pages` and a warning are recorded; tesseract uses `eng` when `chi_sim` is unavailable. Verify OCR text before citing; otherwise record unreadable pages as uncertainty.
- **Unexpected error**: read `work/error_report.json` (`error_code: E_INTERNAL`, hint); partial `work` reports/decks are preserved; rerun the failing command after fixing the cause.
- **`make_temp_dir` / Windows permissions**: the toolkit avoids `tempfile.mkdtemp` restrictive ACLs; if a custom environment blocks scratch writes, pass `--work` under a writable directory.

## v1.3 failure modes

- **Mock render `status=warn` vs `ok`**: v1.3 marks Type3/mock font notices and mock-only image notes as `info`; if a real render reports `warn`, inspect `font_diagnostics` and actual PDF fonts (`pdffonts`/pypdf) — only non-Type3 non-embedded fonts, low coverage, blank preview or edge text should remain warnings.
- **`preview_content_near_edge`**: dark pixels touch the preview border; check whether it is a design bleed/footer or real clipping (skipped for full dark backgrounds). Open the preview before changing layout.
- **`failed` + `pdf_export_failed`**: the renderer command exited non-zero/timed out or did not write a valid PDF; inspect `render_report.json.attempts` (command paths only) and test the renderer manually. `unavailable` means no renderer was discovered; pass `--renderer-cmd`/`PGDECK_RENDERER_CMD` or fix `resources.yaml`.
- **Complex starting-deck objects**: run `extract-deck --render`; per-object `complex_sNN_k.png` crops are stored under `assets/` and listed in `complex_fallbacks`/`fallback_image`. If the renderer is unavailable, the report flags `complex_shapes` but cannot crop; use `inplace` when the deck already uses the target template or record the limitation.
- **OCR confidence**: `ocr_pages` entries include `confidence`, `low_confidence_pages`, `languages`; low-confidence pages trigger an extra warning. Verify numbers/text from those pages or record uncertainty.
- **Chinese wraps into punctuation at line start**: v1.3 `textfit._tokenize` binds closing punctuation to the previous token and opening punctuation to the next; if a custom engine still breaks differently, rely on rendered previews and shorten text.
- **Contract field `<...>` unresolved with novel key**: extension-first inference covers `.pptx/.pdf/.json/.md/.png` and `executive_summary`/`list`; for other novel keys add a standard alias in the contract or record the unresolved field in limitations.
- **Real renderer calibration**: see `docs/renderer-compatibility.md`; the local suite uses a synthetic matplotlib PDF/PNG stand-in and does not prove Office rendering fidelity.
