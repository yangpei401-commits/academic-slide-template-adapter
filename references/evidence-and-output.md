# Evidence, result.json and output package

## 1. Source extraction and anchors

`extract-source` produces:

- `source_text.md` — text with `<!-- page: N -->`; use this to quote numbers and claims accurately.
- `source_manifest.json`:
  - `documents[]`: `rel`, `kind` (`pdf`/`text`/`docx`), `pages`, `text_method`, `char_count`, `sha256`, `first_page_head` (raw first lines — never treat as a clean citation without reading), `doi_hints`, `arxiv_hints`, `captions[]`
  - `figures[]` / `tables[]`: `page`, `kind`, `number`, `text` (caption lead + continuation)
  - `images[]`: extracted embedded images (`page`, `path`) when `pdfimages` is available
  - `page_renders[]`: rendered pages (`page`, `path`) for pages with captions/images
  - `candidate_templates[]` / `candidate_decks[]`: `.pptx/.potx` files classified by name/extension
  - `warnings[]`

Anchor conventions (parsed by `audit`):

- page: `p.4`, `pp. 4-5`, `page 4`, `第4页` — first number is checked against the document page count of the manifest.
- figure/table: `Fig. 2`, `Figure 2`, `Extended Data Fig. 1`, `图2`, `Table 1`, `表1` — checked against the extracted caption index for that kind and number; if both page and label are given, the caption page must match.
- sections: `§3.2`, `Methods`, `Limitations` — recorded but not machine-verified; pair with a page or quote.
- `quote`: verbatim string from the source (whitespace-normalized, case-insensitive) — verified against `source_text.md`.

If a PDF is scanned, `extract-source` warns that no text was extracted; use the runtime OCR tool, put OCR text into the work directory and note the OCR provenance and uncertainty. Do not invent page numbers or figures.

## 2. Numeric verification

For each slide, `audit` collects numeric tokens from visible text (title, bullets, table cells, metric values, plan captions): numbers with decimals, `%`, or at least two digits (single digits are ignored).

- Pass if the token (or its unsigned/percent-stripped variant) appears in the extracted source text or captions.
- Unmatched tokens are reported as `numeric_claims_unverified` (warning) with the list.
- Intentionally derived numbers go in the slide's `derived_numbers`:
  ```json
  "derived_numbers": [{"value": "18.6%", "derivation": "0.13 / 0.70 relative gain; stated in Abstract"}]
  ```
  Values in `derived_numbers` are treated as declared-derived (not silently verified).
- Tokens inside evidence anchors (e.g. `p.4 Fig. 2`) are not treated as slide claims.

If a number comes from reading a chart/figure image, state that in `uncertainty` and in the `evidence` claim.

## 3. `result.json`

`finalize` writes `/app/output/result.json`. If `/input/case.json` has an `output_contract`:

- **Dict contract**: every key is copied into `result.json`. Keys using common aliases are filled with computed values: `case_id`, `status`, `summary`, `pptx`/`deck`/`presentation`, `pdf`, `evidence_map`/`page_evidence_map`, `speaker_notes`/`notes`, `slide_count`, `slide_count_target`, `sources`, `uncertainty`, `limitations`, `change_log`, `render_check`, `template_compliance`, `evidence_verification`, `deliverables`/`artifacts`/`outputs`. Template placeholders like `"<success|partial|failed>"` are replaced when the key matches one of these aliases; unknown keys and their original values are preserved verbatim.
- **List contract**: the list is preserved under `output_contract`; field-name items are satisfied by the standard fields; file-path items (containing a file extension) are checked; recognized artifacts are copied to those relative paths (a leading `output/` is stripped) and recorded in `contract_file_mapping`.
- For any contract path like `deliverables/slides.pptx` or `evidence/map.json`, keyword/extension heuristics map it to the matching artifact (`deck.pptx`, `page_evidence_map.json` or `.md`, `speaker_notes.md`, `template_report.json`, `audit_report.json`, `render_report.json`, `change_log.json`, previews).

Standard top-level fields always present:

| Field | Meaning |
|---|---|
| `schema_version` | `pgdeck-result/1.0` |
| `case_id` | from `case.json` / plan / file name |
| `status` | `success` \| `partial` \| `failed` (computed honestly, see below) |
| `summary` | one-line status metrics |
| `slide_count`, `slide_count_target` | actual vs required |
| `pptx`, `pdf`, `previews[]`, `page_evidence_map`, `speaker_notes` | relative paths under the output directory |
| `deliverables` | map of artifact kind → relative path(s) |
| `template_compliance` | audit's compliance block + `audit_overall`, `audit_counts`: slide count, layout usage, placeholder shapes, placeholder inheritance %, theme fonts/colors, pictures/tables/charts, slide numbers, title sizes |
| `evidence_verification` | anchors total/verified, numeric tokens checked/unmatched, manifest usage |
| `render_check` | render status, pages, page-count match, summary, PDF fonts, non-embedded fonts, theme-font mismatch hints, PDF sha256 |
| `sources[]` | documents/template/plan/deck with sha256 and page counts |
| `uncertainty[]` | per-slide uncertainty statements from the plan |
| `limitations[]` | fail codes, render warnings/unavailability, unverified numbers, count mismatch, missing manifest, etc. |
| `change_log` | path to `change_log.json` (all builder/in-place changes per run) |
| `run_log` | path to `run_log.jsonl` (command history) |
| `output_contract_preserved` | bool |
| `contract_file_mapping` | contract path → artifact mapping (if any) |

Status determination in `finalize`:

- `failed`: PPTX missing or cannot be opened.
- `partial`: audit missing or has any FAIL; render status is `failed`/`unavailable`/missing; render has any FAIL; or PDF page count ≠ slide count.
- `success`: otherwise (audit `pass` or `warn`, render `ok` or `warn`, page count matches or render warns only).

Never change `status` manually to make it look better; explain limitations in the final message instead.

## 4. Output directory layout

```
/app/output/
  deck.pptx                     editable deck
  deck.pdf                      rendered PDF (if renderer produced it)
  previews/slide-01.png ...     per-slide PNG previews
  result.json
  page_evidence_map.json        machine-readable per-slide evidence
  page_evidence_map.md          human-readable evidence table
  speaker_notes.md              spoken script + timings + anchors + uncertainty
  template_report.json/.md      template inspection
  audit_report.json/.md         independent audit
  render_report.json/.md        render + PDF/PNG verification
  build_report.json/.md         builder decisions/fallbacks/fits
  change_log.json               cumulative changes
  run_log.jsonl                 command history
  source_manifest.json/.md      extraction manifest
  (contract-specified copies, if any)
```

## 5. Speaker notes

`build` writes each slide's `notes`, `[Evidence]` anchors, and `[Uncertainty]` into the PPTX notes pane. `finalize` also writes `speaker_notes.md`: per-slide script, evidence anchors, uncertainty, and suggested timings derived from `meta.duration_min` (cover/section weight 0.5, agenda 0.7, reference 0.5, content 1.0; explicit `timing_s` respected).

## 6. Reproducibility record

`build_report.json` (layout choice + scores, placeholder fills, fallbacks, fit decisions, removed placeholders), `change_log.json` (all runs with plan sha256 and timestamps), `run_log.jsonl` (commands with timings), `template_report.json` (template sha256, theme, layouts), `audit_report.json` (independent checks), `render_report.json` (renderer commands/attempts, PDF hash, fonts, page checks), and source/template/plan hashes in `result.json` together allow another person to re-run the pipeline and compare outputs page by page.
