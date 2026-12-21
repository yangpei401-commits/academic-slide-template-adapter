# QA checklist and issue-code reference

## 1. Audit issue codes

| Code | Level | Meaning | Typical fix |
|---|---|---|---|
| `slide_size_mismatch` | fail | Deck slide size differs from template | build from the template; do not resize |
| `layout_not_from_template` | fail | A slide uses a layout part that is not in the template | rebuild on a template layout; set `layout_name` |
| `layout_name_not_in_template` | warn | Layout name missing from template report | verify template identity |
| `theme_color_diff` | warn | Deck theme colors differ from template | do not edit theme; rebuild from template |
| `placeholder_idx_not_in_layout` | warn | Placeholder idx/type not present on the layout | rebuild; placeholder may be orphaned |
| `placeholder_geometry_override` | warn | Placeholder has explicit xfrm deviating from layout > 0.02 in (sp/pic/graphicFrame) | remove explicit xfrm (`inplace` does this) |
| `shape_out_of_bounds` | fail | Shape extends outside the slide | move/resize/shorten; `inplace` clamps |
| `shape_overlap` | warn | Two substantive shapes (text/picture/table/chart) partially overlap > 12% of the smaller shape (full containment such as text-on-card is allowed) | shorten text, move shapes, change layout, rebuild |
| `title_wraps` | warn | Title wraps to ≥ 2 lines at its chosen size | shorten the title (one-line takeaway) or use a layout with a wider title |
| `caption_detached` | warn | Caption textbox misaligned horizontally (< 20% width overlap) or > 0.55 in from its exhibit (layout caption placeholders allow 1.6 in) | keep caption in the layout's caption placeholder or directly under the figure/table/chart |
| `empty_placeholder_prompt` | fail | "Click to add text"/"单击此处"/Lorem remains | remove empty placeholder (builder does) or fill it |
| `title_too_small` | fail | Title font < 20 pt | shorten title or use a layout with more title space |
| `body_too_small` | fail | Body font < 11 pt | shorten text; never shrink to unreadable |
| `body_below_14pt` | warn | Body font 11–13.5 pt | shorten text to stay ≥ 14 pt |
| `caption_too_small` / `caption_small` | fail / warn | Caption < 9 pt / < 10 pt | shorten caption or increase figure space |
| `text_overflow` | fail | Estimated required height > available × 1.08 | trim text, move detail to notes, change layout |
| `text_tight_fit` | warn | Ratio 1.00–1.08 | minor trim for safety |
| `low_contrast` | warn | Explicit text color below 4.5:1 (3:1 for ≥18 pt) | use theme text color (`tx1`) or darker variant |
| `image_distorted` | fail | Displayed aspect differs from visible source aspect > 1.5% | use `mode: contain` or `cover` with `focal`; never set width/height independently |
| `image_invalid_dimensions` | fail | Picture displayed width/height ≤ 0.01 in | remove explicit geometry; rebuild |
| `image_low_ppi` | fail / warn | Effective PPI < 72 / < 100 | use higher-resolution crop/page render |
| `invalid_crop` | fail | Crop fractions negative or sum ≥ 1 | fix `crop`/`focal` |
| `table_overflow` | fail | Estimated table height exceeds space to slide bottom | fewer rows/cols, smaller font (≥10 pt), shorter labels |
| `table_font_small` | warn | Table font < 10 pt | trim table |
| `notes_missing` | fail / warn | Notes planned but absent / content slide lacks notes | add `notes` in plan and rebuild |
| `evidence_unverified` | fail | Anchor page out of range, figure/table label not in captions, or quote not found anywhere in the source | correct anchor from `source_manifest.json`/`source_text.md`; never fabricate |
| `evidence_page_mismatch` | warn | Label/quote exists in the document but not on the cited page (anchor stays verified, marked `partial`, `page_match=false`) | correct the page number in the anchor |
| `evidence_partial` | warn | Anchor has notes without hard failure (e.g. caption index unavailable) | add page/quote or accept as warning with limitation note |
| `numeric_claims_unverified` | warn | Number(s) not found anywhere in source text | verify/correct; declare derived numbers in `derived_numbers` |
| `numeric_page_mismatch` | warn | Number(s) not on the cited page(s) but present elsewhere in the document (`scoped_out`) | correct the page anchor or move the number to the slide that cites its page |
| `glyph_missing` | warn | Non-ASCII character(s) in slide text missing from theme font cmap (fontTools check) | replace unsupported symbols or use a theme/CJK font that covers them; record limitation if unfixable |
| `slide_count_mismatch` | fail | Slides ≠ `slide_count_target` | add/merge slides in the plan to hit the fixed target |
| `title_size_outliers` | warn | Within one layout, a title differs > 6 pt from the layout mode | shorten the outlier title or accept as responsive fit |
| `footer_inconsistent` | warn | Different footer texts across slides | set a single `meta.footer` |
| `page_numbers_missing` / `page_numbers_partial` | warn | No/partial slide-number fields | set `meta.page_numbers: true`; rebuild/inplace |
| `explicit_font_not_installed` | warn | Non-theme explicit font missing locally | remove explicit font (theme applies) |

## 2. Render issue codes

| Code | Level | Meaning | Fix |
|---|---|---|---|
| `renderer_unavailable` | warn (status `unavailable`) | No PPTX→PDF renderer found | read `environment/resources.yaml`, discover `office-renderer` usage, use `--renderer-cmd` or `PGDECK_RENDERER_CMD` |
| `pdf_export_failed` | fail (status `failed`) | Renderer ran but produced no valid `%PDF` | inspect `attempts[].stderr`, try another renderer form/`--renderer-cmd`; check the help-derived flags |
| `page_count_mismatch` | fail | PDF pages ≠ deck slides | re-export; check renderer did not drop hidden/empty slides |
| `png_preview_failed` | warn | PDF exists, PNG conversion failed | use the runtime pdf-render-tool / PyMuPDF, or inspect PDF directly |
| `pdf_fonts_not_embedded` | warn | `pdffonts` (or fallback) shows non-embedded fonts | convert with the runtime office renderer that embeds fonts; record limitation |
| `font_substitution_suspected` | warn | Theme font names not seen in PDF font list | check if a metric-compatible substitute is used; record in limitations |
| `cjk_font_missing_in_pdf` | fail | CJK text present but no CJK-capable/Unicode font in PDF | install/use a CJK font (theme ea font) in the renderer environment |
| `pdf_text_mismatch` | fail | Slide text coverage < 0.65 | text lost/overflowed/clipped in export; fix deck and re-render |
| `pdf_text_partial` | warn | Coverage 0.65–0.85 | check special glyphs, cropped textboxes, font substitution |
| `pdf_replacement_char` | warn | PDF text has U+FFFD | missing glyph/font; switch theme CJK font or fix character |
| `pdf_image_missing` | fail | PDF page has fewer images than deck pictures | image not rendered (unsupported format, broken link); convert to PNG/JPG |
| `blank_render` | warn | Preview std < 2 | blank page / export failure |

## 3. Manual visual check (use the image viewer on 2–4 previews)

- [ ] Cover: title/subtitle/author readable, not clipped, template branding visible.
- [ ] Content slide: title fits one or two lines, bullets do not touch footer, no overlap with images or cards.
- [ ] Figure slide: image undistorted, axes/legend legible, caption + source visible and adjacent to the figure.
- [ ] Table/chart slide: header readable, no row spilling past the bottom, caption visible.
- [ ] Footer and page number consistent, not overlapping content.
- [ ] Chinese/English glyphs render (no boxes/tofu); special symbols (arrows, ≥, ×, µ) are visible.
- [ ] Notes exist and match the slide's claim.

## 4. `verify-output` checklist (must be `ok: true`)

- [ ] `result.json` exists, `case_id` present, `status` valid.
- [ ] All `output_contract` keys/items satisfied **recursively** (nested dict/list leaves); `contract_fill.unresolved` empty; contract-specified files exist (including `<case_id>` tokens).
- [ ] `deck.pptx` exists, opens, slide count equals `result.slide_count`.
- [ ] `deck.pdf` and `previews/*.png` exist when render succeeded.
- [ ] `page_evidence_map.*`, `speaker_notes.md`, `template/audit/render` reports present.
- [ ] `template_compliance.audit_counts.fail == 0`.

If a check fails, fix the cause and re-run `finalize` / `verify-output`; do not hand-edit `result.json` to mask a failure.

## 5. Final message to the user

State: output directory, status (`success/partial/failed`), slide count, which template layouts were used, audit result (fails/warns), render result (PDF pages, previews), evidence anchors verified, and every limitation/uncertainty (e.g. renderer unavailable, unverified numbers, OCR used, synthetic/partial data). Do not claim benchmark scores or comparisons that the platform has not produced.

## 6. v1.2 checks to add

- [ ] `template_lint.json` reviewed (error-level issues fixed; `layouts_without_title`/`content` understood).
- [ ] Plan is not still `_draft`; no `draft_placeholder_left` / `notes_draft_placeholder`; audience-facing titles are claims.
- [ ] Multi-figure slides: each figure has caption/source_ref/alt; grid does not overflow (audit + preview).
- [ ] `chart_data_mismatch` absent, or derived values declared in `derived_numbers`.
- [ ] Content-quality warnings reviewed: narrative cover/conclusion, bullet density/length, notes length, language, timing.
- [ ] `render_report.json` shows `renderer.source` (CLI / resources.yaml / env) and any helper fallbacks; mock previews are labelled `mock_preview: true`.
- [ ] `pdf_text_near_edge` absent (or reviewed in the preview); `edge_clip_checked` reflects whether `pdftotext -bbox` was available.
- [ ] `result.json.contract_fill.unresolved` empty; nested/Chinese/absolute contract paths copied; `output_manifest.json` exists and passes `verify-output --strict` (or every non-strict warning is listed in limitations).
- [ ] Starting-deck tasks: `route`/pipeline `mode` is recorded (`inplace` only when layouts+size match); inplace report shows changes/no unresolved failures.
- [ ] If OCR/vector fallback was used, it is named in limitations/uncertainty; no fabricated text/figures.

## 7. v1.3 checks

- [ ] `render_report.json` issue levels reviewed: `info` are diagnostics (Type3/mock fonts, mock image notes) and do not lower status; `warn`/`fail` are real review items. On a real renderer `mock_preview` must be `false`.
- [ ] Preview stats present (`preview_ink_ratio`, `preview_bbox`, `preview_border_ink`; `summary.visual_checks.preview_stats`); no `blank_render`/`preview_content_near_edge` without review.
- [ ] Starting deck with complex objects: `extract-deck --render` produced `complex_fallbacks`/`fallback_image` crops (or `inplace` preserved native objects); record limitation if neither is possible.
- [ ] `result.json` has `executive_summary`, `primary_limitations`, `status_rationale`; `contract_fill.unresolved` empty; schema `pgdeck-result/1.3` (or documented older version).
- [ ] Multi-figure slides record `geometry_source` (`picture_placeholder` or `content_rect`); `placeholder_fallback` only when fallback is real.
- [ ] OCR results: check `ocr_pages` confidence/low-confidence pages and language packs; verify numbers before citing.
- [ ] Pipeline `timings_s` reviewed when time is tight; benchmark ablation is explicitly labelled synthetic, not a platform score.
