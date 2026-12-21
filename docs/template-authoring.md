# Authoring a template that works well with pgdeck

Use `deckctl.py template-lint template.pptx --out work/` before building. The lint report checks the template's structural affordances; it does not judge visual design.

## Recommended structure

- **Slide size**: set the intended aspect ratio (16:9 or 4:3) in the template before use. The deck uses the template's slide size; a mismatch is a build/audit failure.
- **Named layouts**: give every layout a descriptive name (`Title Slide`, `Section Header`, `Title and Content`, `Two Content`, `Picture with Caption`, `Comparison`, `Conclusion`, `References`). pgdeck matches exact `layout_name` first, then kind hints and placeholder composition; exact, stable names make plans portable.
- **Real placeholders**: use PowerPoint placeholders rather than text boxes for title, body/content, subtitle, picture, table/chart and captions. Body/object placeholders (`idx=1`) let tables and charts inherit geometry and background.
- **Title placeholders**: include one `title`/`ctrTitle` placeholder on content and cover layouts. Keep title font size moderately large (e.g. 28–40 pt on 16:9); the fit ladder starts from the master's `titleStyle` size and will shrink to a 20 pt floor (24 pt for covers) if needed.
- **Content placeholders**: keep margins and bottom space for footer/page numbers (about 0.4–0.55 in). Avoid stacking a decorative card over the content area; the content rectangle starts below the title placeholder bottom.
- **Picture layouts**: a `PICTURE` placeholder gives true placeholder-linked cover fills. For `contain` figures without cropping, pgdeck may replace the picture placeholder with a contain-fit picture and log `placeholder_fallback`; this is expected and safe.
- **Tables/charts**: keep at least one body/object placeholder large enough for a 4–8 row table or a chart; the builder reuses its `<p:ph idx>` on the `p:graphicFrame`. Font floor for tables is 10 pt, so very tall tables should use a dedicated layout with a larger content area.
- **Theme**: set theme major/minor Latin and East Asian fonts and theme colors rather than hard-coded RGB on every shape. Avoid exotic non-ASCII glyphs (arrows, math symbols) unless the theme fonts cover them; the audit reports `glyph_missing`.
- **Footer/slide numbers**: either include latent footer/slide-number placeholders in the layout or leave space at the bottom; pgdeck adds text boxes/fields from the layout's latent geometry when the plan requests a footer/page numbers.
- **Macros**: `.potx` and `.potm` are accepted; the builder converts a **working copy** to `.pptx` (`potm` macros are not executed or preserved in the working deck). Prefer `.potx` when macros are irrelevant.

## Checklist from `template-lint`

| Code | Level | Meaning / action |
|---|---|---|
| `no_report` | error | template report missing/corrupt |
| `no_layouts` | error | template has no readable slide layouts; it cannot be used as a template |
| `few_layouts` | warn | 1 layout only; content slides fall back to safe rectangles |
| `layouts_without_title` | warn | some layouts have no TITLE/CTR_TITLE placeholder |
| `layouts_without_content` | warn | some layouts have no BODY/OBJECT/TABLE/CHART/PIC placeholder |
| `no_picture_placeholder` | info | no picture placeholder in any layout; figures use contain-fit picture shapes, still aspect-correct |
| `duplicate_placeholder_idx` | warn | duplicate placeholder idx inside a layout; fix in PowerPoint (can confuse inheritance) |
| `no_theme_fonts` | warn | theme major/minor lacks a Latin font; defaults will be used |
| `no_ea_font` | info | theme minor font lacks an East Asian slot; CJK relies on renderer fallback |
| `sparse_theme_colors` | warn | theme color scheme has fewer than 6 entries |
| `unusual_aspect` | info | slide aspect is far from 16:9/4:3; proportional margins are used |
| `no_latent_footer_number` | info | layouts expose no latent footer/slide-number placeholder; footer defaults are used |

Treat `error` items as blockers, `warn` as things to fix when cheap, and `info` as informational. When lint and actual render disagree, trust the rendered preview for visual issues and the audit for structural/evidence issues. (The lint intentionally uses a small, stable code set; `template_lint.json` is always the source of truth for the current version.)
