# `deck_plan.json` schema (v1.1)

The plan is the only hand-authored input to `build`. It is a JSON object; paths inside resolve relative to the plan file's directory (or are absolute). See `templates/deck_plan.schema.json` for the machine-readable schema and `templates/example_plan.json` for an illustrative skeleton. Validate it before building with `deckctl.py validate-plan` (see below); `build` runs the same checks and refuses to start on errors.

## Top level

| Field | Type | Meaning |
|---|---|---|
| `schema_version` | string | `"1.2"` (1.0–1.3 accepted; newer fields additive) |
| `case_id` | string | Copy from `case.json` (used by `result.json`) |
| `meta` | object | Deck-wide metadata (see below) |
| `slides` | array | Ordered slide plans (one entry per slide) |
| `source_refs` | object | Optional: `{"paper": "Author et al., 2025, Journal", "materials": [...]}` — only from actual source text |
| `_notes` | string | Optional author note (ignored by build) |

## `meta`

| Field | Type | Default | Meaning |
|---|---|---|---|
| `title` | string | — | Deck title (used for cover if cover.title is empty) |
| `subtitle` | string | null | Cover subtitle |
| `author`, `affiliation`, `date` | string | null | Cover metadata; also used by a cover slide with no explicit `subtitle` |
| `language` | string | — | `"zh"` / `"en"` / other BCP-47; match the task |
| `audience` | string | null | Recorded in notes/speaker notes; informs tone |
| `duration_min` | number | null | Talk duration; used to suggest per-slide timings in `speaker_notes.md` |
| `slide_count_target` | integer | null | Fixed slide count from `case.json`/`task.md`; audit fails if deck differs |
| `footer` | string | `""` | Footer text on non-cover slides (short, consistent) |
| `page_numbers` | boolean | `true` | Add slide-number field on non-cover slides |
| `cover_no_footer` | boolean | `true` | Skip footer/number on cover |
| `footer`/`page_numbers` are placed using the layout's latent `ftr`/`sldNum` placeholder geometry when present, otherwise a bottom-margin default |

## `slides[]` — common fields

| Field | Type | Required | Meaning |
|---|---|---|---|
| `id` | string | recommended | e.g. `S01` (stable id in evidence map) |
| `kind` | string | yes | `cover`, `agenda`, `claim` (problem/gap), `method`, `results`, `figure`, `table`, `chart`, `metrics`, `limitations`, `conclusion`, `reference`, `section`, `two_col`, `content`, `quote` |
| `layout_name` | string | no | Exact template layout name (highest priority in layout matching) |
| `layout_hint` | string or array | no | Keyword/name hints (e.g. `"Two Content"`, `"Picture with Caption"`, `"Two Content / 两栏"`) |
| `title` | string | content slides | Action title (the takeaway). Cover may omit and use `meta.title` |
| `subtitle` | string | no | Cover/section subtitle |
| `bullets` | array | no | Strings or `{"text", "level": 0-4, "emphasis": bool, "color": "#RRGGBB" or theme token}`. Supports `**bold**` inline markers |
| `columns` | array[2] | no | `[{"heading": "...", "bullets": [...]}, {...}]` — fills two content placeholders on two-column layouts, else two side-by-side textboxes |
| `figure` | object | no | See below |
| `table` | object | no | See below |
| `chart` | object | no | See below |
| `metrics` | array | no | `[{"value": "0.83", "label": "...", "source_ref": "p.3 §4"}]` — 2–4 cards |
| `notes` | string | content slides | Speaker script (40–90 words / ~80–160 Chinese chars) |
| `evidence` | array | content slides | `[{"anchor": "p.4 Fig. 2", "claim": "...", "type": "text|figure|table|data", "quote": "optional verbatim"}]` |
| `uncertainty` | string | no | Caveat to state aloud; copied into notes and `result.json` |
| `timing_s` | number | no | Explicit timing override for speaker notes |
| `derived_numbers` | array | no | `[{"value": "18.6%", "derivation": "..."}]` — numbers intentionally computed from source numbers; auditor accepts them as declared-derived |
| `no_footer` | boolean | no | Skip footer/page number on this slide |

### `figure`

| Field | Type | Default | Meaning |
|---|---|---|---|
| `path` | string | required | Image file (PNG/JPG; SVG/WMF if backend supports). Relative to plan file |
| `caption` | string | recommended | e.g. `"Figure 1 \| Accuracy across five folds."` (keep original paper number) |
| `source_ref` | string | recommended | e.g. `"p.5 Fig. 1"`; appended to caption if not already present |
| `mode` | `"cover"` or `"contain"` | `"cover"` when using a picture placeholder, else `"contain"` | `cover` fills the container by cropping (never stretching); `contain` letterboxes inside the container |
| `focal` | `[x, y]` in 0..1 | `[0.5, 0.5]` | Crop focus for `cover` (e.g. `[0.2, 0.5]` keeps the left side) |
| `crop` | `[l, t, r, b]` fractions | null | Extra crop applied after the cover/contain fit |
| `alt` | string | null | Accessibility description; written to OOXML `descr` on the picture (falls back to `"Figure: <caption>"`) |

Placement logic: PICTURE placeholder → placeholder-linked `p:pic` (geometry inherited); OBJECT/BODY placeholder without bullets → placeholder-linked `p:pic` if possible (when `mode: contain` and a caption is present, the placeholder is replaced by a contained picture in the upper band so the caption band below is free, logged as a fallback); bullets + single full-width content placeholder → bullets textbox left (38%) + picture right (62%) with a logged fallback; bullets + two content placeholders → left placeholder text, right placeholder geometry picture; caption goes to the layout's remaining body placeholder (e.g. Picture with Caption) or a small textbox under the figure.

### `table`

| Field | Type | Meaning |
|---|---|---|
| `columns` | array[string] | Header cells |
| `rows` | array[array[string]] | Body cells |
| `caption`, `source_ref` | string | Caption line under the table |
| `col_widths` | array[number] | Relative column weights (auto-derived from text length if omitted) |
| `font_size` | number | Base size (ladder 14→10 pt by default) |
| `header` | boolean | Header row styled with theme `accent1` and contrast-picked `lt1`/`dk1` scheme text |
| `zebra` | boolean | Light `lt2` banding on alternating rows (default true) |
| `alt` | string | Accessibility description written to the table graphicFrame `descr` (falls back to `"Table: <caption>"`) |

Tables are native editable PPTX tables. When built into a content placeholder, the `p:graphicFrame` takes over the placeholder's `<p:ph idx=...>` (placeholder-linked, `placeholder_linked_exhibit` in the build report). The builder estimates row heights from text wrapping and shrinks font along the ladder before flagging overflow; `inplace` grows/shrinks existing table rows down to a 10 pt floor.

### `chart`

| Field | Type | Meaning |
|---|---|---|
| `type` | `"column" \| "bar" \| "line" \| "pie" \| "scatter"` | Native editable chart |
| `categories` | array[string] | Category labels (not scatter) |
| `series` | array[`{"name", "values": [numbers]}`] | Scatter supports optional `"x_values"` per series or `"x_values"` at chart level |
| `x_values` | array[numbers] | Scatter x values |
| `title`, `x_axis`, `y_axis` | string | Optional chart/axis titles |
| `caption`, `source_ref` | string | Caption under the chart |
| `alt` | string | Accessibility description written to the chart graphicFrame `descr` (falls back to `"Chart: <title/caption>"`) |

Charts are created with `python-pptx` + XlsxWriter (embedded workbook); theme colors apply. When built into a content placeholder, the `p:graphicFrame` takes over the placeholder's `<p:ph idx=...>` (placeholder-linked, `placeholder_linked_exhibit`). If chart creation fails (missing dependency or bad data), the build logs `chart_failed` and the rest of the deck continues.

## Pre-flight validation (`validate-plan`)

`deckctl.py validate-plan PLAN.json [--template T.pptx]` checks without third-party dependencies:

- **Errors**: plan not an object; empty/absent slides; non-object slide; missing `kind`; non-string title; wrong types for bullets/columns/evidence/derived_numbers/timing_s; `layout_name` not present in the template (when `--template` is given); figure missing `path` or file not found (relative to plan file), bad `mode`/`focal`/`crop`; table missing columns/rows; chart wrong type/missing series/non-numeric values/scatter missing `x_values`; metrics not 1–4 objects with non-empty value+label; `slide_count_target` not matching the slide count.
- **Warnings**: unknown `kind`, missing/duplicate id, content slide without title/notes/evidence anchors, table row length mismatch, chart categories mismatch/missing, missing `schema_version`, `col_widths` length mismatch.

Exit code 1 on errors. `--out DIR` writes `plan_validation.json`; `--json` prints the full report.

## Layout matching (how `build` chooses a layout)

1. `layout_name` exact match (case/spacing-insensitive) → score +1000.
2. `layout_hint` exact/partial name matches → +300/+120.
3. Kind-specific synonyms (English + Chinese) matched against layout names.
4. Placeholder compatibility: content slides need a content-capable placeholder; cover prefers title+subtitle; figure prefers a PICTURE placeholder; two_col prefers two content placeholders; vertical/blank layouts are penalized.
5. Best score wins; `build_report.json` lists the chosen layout, score, reasons and top candidates. If the result is wrong, set `layout_name` explicitly from `template_report.json` — do not edit the template.

## Evidence and numeric rules

- Anchor format: free text containing at least one of `p.N` / `page N` / `第N页` and/or `Fig. N` / `Table N` / `图N` / `表N`, optionally `§section`.
- Audit parses the page and labels; page must be within the document page count; figure/table labels must exist in the extracted caption index (when captions were found). A label found on a different page than the anchor is a warning (`evidence_page_mismatch`, anchor stays verified but `partial`), not a failure.
- If you add `"quote"`, audit checks it after NFKC normalization and stripping whitespace/punctuation (case-insensitive). When the anchor names a page and `source_text.md` has page markers, the quote is first checked on that page; found only elsewhere → `evidence_page_mismatch` warning; not found anywhere → fail (`evidence_unverified`).
- Visible numbers on slides (title, bullets, table cells, metrics, captions) are compared with the source text. When the source has page markers, a number is first checked against the cited page(s): found there counts as verified (`anchor_page`); found only elsewhere → warning `numeric_page_mismatch`; not found anywhere → warning `numeric_claims_unverified`. A number that is genuinely derived (difference, percentage) goes in `derived_numbers` with a `derivation` explanation; otherwise fix it.

## Skeleton to copy

```json
{
  "schema_version": "1.0",
  "case_id": "<from case.json>",
  "meta": {
    "title": "<deck title>",
    "subtitle": "<cover subtitle>",
    "author": "<authors>", "affiliation": "<affiliation>", "date": "<year>",
    "language": "zh", "audience": "<audience>", "duration_min": 10,
    "slide_count_target": 12,
    "footer": "<short footer>", "page_numbers": true
  },
  "slides": [
    {
      "id": "S01", "kind": "cover",
      "title": "<title>", "subtitle": "<subtitle>",
      "notes": "<spoken opening>",
      "evidence": [{"anchor": "p.1 title/abstract", "claim": "paper title and topic", "type": "text"}],
      "uncertainty": "<if any>"
    },
    {
      "id": "S02", "kind": "claim", "layout_hint": "Title and Content",
      "title": "<takeaway claim>",
      "bullets": ["<point 1 with **key number**>", "<point 2>", "<point 3>"],
      "notes": "<spoken script>",
      "evidence": [{"anchor": "p.2 §1", "claim": "<claim>", "type": "text"}]
    }
  ]
}
```

## v1.2 additions

- **Multi-figure slide**: a slide may define `figures: [{path, caption, source_ref, alt, mode, focal, crop}, ...]` (1–6 items; build places 2–6). `figure` is ignored when `figures` is present. `figure_grid` / `figures_layout` accepts `[cols, rows]`, `"2x1"`, or an integer column count; omitted → automatic grid. In `validate-plan`, non-empty `figures` must have valid paths and ≤ 6 placed figures. Each figure gets its own caption band + alt text; `figure` and `figures` are both reflected in `page_evidence_map.json`.
- **Asset formats**: `path` may point to PNG/JPG/WebP/TIFF/BMP/SVG/EMF/WMF/PDF. Raster modes/sizes are normalised to RGB PNG; vector files require a converter (cairosvg/inkscape/LibreOffice/ImageMagick) or the figure is skipped with `figure_skipped` warning. Plan validation checks existence of the path (relative to the plan file).
- **Draft plans**: `draft-plan` emits all standard fields plus `_draft: true`, derived `meta` fields and `evidence` anchors from captions/pages. Remove `_draft` after reviewing; the audit warns `plan_is_draft` until then.
- **Content quality**: the audit also warns on missing cover/conclusion, long titles, >6 bullet points, >220-char bullets, short/draft notes, language mismatch and dense/sparse timing. These are quality hints, not source-verification failures.
- **Schema**: `templates/deck_plan.schema.json` documents `figures`, `figure_grid`, `figures_layout`; v1.3 schema accepts `schema_version` 1.0–1.3 (draft/extract emit `"1.2"`) and keeps `additionalProperties: true` for forward compatibility.
- **Draft/autofix**: `plan-autofix` never invents claims/numbers; it fills mechanical fields, optionally adjusts `slide_count_target`, and writes `fixes` in its output. `--write` overwrites the input plan only when `--out` is absent.
- **v1.3 draft/constraint notes**: `parse_task_constraints` parses Chinese numerals (`八页`, `五分钟`, `二十页`) and trims trailing punctuation from audience; draft slide notes quote the first extracted sentence with its anchor when available; `draft-plan`/extract skeleton emit `schema_version: "1.2"`. Multi-figure grids prefer picture-placeholder geometry (`geometry_source: picture_placeholder`) and fall back to the content rectangle only when none is usable.
