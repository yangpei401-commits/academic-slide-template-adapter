# Renderer compatibility and PDF verification (v1.3)

pgdeck does not bundle an office renderer. `render` discovers a tool, runs it with a command template, then independently verifies the PDF and previews. This document records the contract, the diagnostic levels added in v1.3, and what must be checked on the real evaluation runtime.

## Renderer discovery order

1. `--renderer-cmd "<cmd> {in} {out}"` (also `{in}/{out}/{outdir}`, `$IN/$OUT/$OUTDIR` forms).
2. `PGDECK_RENDERER_CMD` environment variable.
3. `--resources-yaml PATH` or `environment/resources.yaml` under the work/input tree: string paths to tools and command templates are harvested; templates are tried before built-in guesses. `render_report.json.renderer.source` / `attempts` record where the command came from.
4. Built-in guesses (`office-renderer`, LibreOffice/soffice, `unoconv`, `pptx2pdf`, `onlyoffice-converter`) probed via `--help`/subcommand parsing.

The renderer command must write a valid `%PDF` to the output path and exit 0. A timeout, non-zero exit, missing file or invalid PDF is reported as `render=unavailable` (no renderer detected) or `render=failed` (`pdf_export_failed`); the attempt list keeps the exact command (with paths only, never credentials).

## What the verifier checks

- PDF validity (`%PDF`), page count vs PPTX slide count, per-slide text coverage (thresholds 0.65 fail / 0.85 warn), replacement characters U+FFFD.
- Fonts: embedded flags, Type3 diagnostics, theme-font names in the PDF, CJK-capable font presence when CJK text exists.
- Images per page vs expected pictures; missing images are `fail` on a real render, `info` on a synthetic mock (`mock_preview: true`).
- Preview PNGs: blank/ink statistics, content bounding box, border ink; `blank_render` and `preview_content_near_edge` are warnings; `summary.visual_checks.preview_stats` records whether stats ran.
- PDF text boxes touching the page edge (`pdftotext -bbox` required): `edge_clip_checked` and `pdf_text_near_edge` warnings.
- All checks are diagnostic: a rendered PDF and human review of 2–4 previews remain the ground truth for visual quality.

## Diagnostic levels (v1.3)

`render` issues now have three levels:

| level | counted in status? | meaning |
|---|---|---|
| `fail` | yes | PDF/export/coverage errors that block a valid render |
| `warn` | yes | real warnings worth review (e.g. non-Type3 non-embedded fonts, low text coverage, blank preview, edge text) |
| `info` | no | diagnostic notes from synthetic/mock or Type3 fonts; do not turn a mock preview into a strict-verification failure |

`mock_preview` is auto-detected when the renderer command contains `mock_render.py`, and mock output downgrades `pdf_image_missing`, theme-font mismatch and Type3/non-embedded font notices to `info`. This keeps `verify-output --strict` meaningful for synthetic self-tests while still reporting the facts. On a real renderer, Type3 is reported as `font_diagnostics.type3_fonts` and `pdf_fonts_diagnostic` (`info`); non-Type3 non-embedded fonts remain `warn`.

## Calibration checklist for the real runtime

The local development environment has no `office-renderer`; local tests use a synthetic matplotlib PDF/PNG stand-in. Before trusting the verifier in the evaluation container:

1. Run `deckctl.py doctor --work /app/work` and read `capabilities.renderer` / `resource_commands`.
2. Run `deckctl.py render deck.pptx --pdf-out work/deck.pdf --previews-dir work/previews --work work`.
3. Inspect `render_report.json.summary` (`renderer`, `fonts_source`, `images_source`, `edge_clip_checked`, `visual_checks`) and `issues` levels.
4. Open 2–4 previews manually: cover, densest text, figure/table, and any slide with `pdf_text_near_edge` or `preview_content_near_edge`.
5. If the real renderer emits a PDF but checks fail, first verify it is not a mock (`mock_preview=false`), then inspect fonts/images with `pdfinfo`, `pdffonts`, `pdfimages` or `pypdf`/PyMuPDF and adjust only the command (never suppress failures).

## Known limits

- Real Office rendering can differ from PowerPoint (line breaking, font fallback, theme effects). The verifier checks signals, not aesthetics.
- `pdftotext -bbox` layout differs between Poppler versions; edge detection is conservative (1 pt page-edge margin).
- Preview border-ink detection is skipped when the whole preview is dominated by dark pixels (`ink_ratio >= 0.80`) to avoid flagging dark templates.
- No real renderer is bundled; missing renderer yields `status=partial` with the exact limitation.
