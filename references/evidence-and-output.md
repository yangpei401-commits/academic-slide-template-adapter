# Evidence, result.json and output package

## 1. Source extraction and anchors

`extract-source` produces:

- `source_text.md` — text with `<!-- page: N -->`; use this to quote numbers and claims accurately.
- `source_manifest.json`:
  - `documents[]`: `rel`, `kind` (`pdf`/`text`/`docx`), `pages`, `text_method`, `char_count`, `sha256`, `first_page_head` (raw first lines — never treat as a clean citation without reading), `doi_hints`, `arxiv_hints`, `captions[]`
  - `figures[]` / `tables[]`: `page`, `kind`, `number`, `text` (caption lead + continuation), `image_candidates[]` (caption-guided page crops and embedded images from the same page, when available)
  - `figure_assets[]`: caption-guided page crops (~220 DPI via PyMuPDF) with `page`, `kind`, `label`, `number`, `caption`, `path`, `dpi`, `px`, `bbox_pt`, `embedded_image_candidates[]`; also used to create inferred caption entries when a crop exists without a parsed caption
  - `images[]`: extracted embedded images (`page`, `path`) when `pdfimages` or PyMuPDF is available
  - `page_renders[]`: rendered pages (`page`, `path`) for pages with captions/images
  - `candidate_templates[]` / `candidate_decks[]`: `.pptx/.potx` files classified by name/extension
  - `warnings[]`

Anchor conventions (parsed by `audit`):

- page: `p.4`, `pp. 4-5`, `page 4`, `第4页` — first number is checked against the document page count of the manifest.
- figure/table: `Fig. 2`, `Figure 2`, `Extended Data Fig. 1`, `图2`, `Table 1`, `表1` — checked against the extracted caption index for that kind and number. If both page and label are given: label missing → fail; label exists but on another page → warning `evidence_page_mismatch` (anchor stays verified, `partial: true`, `page_match: false`).
- sections: `§3.2`, `Methods`, `Limitations` — recorded but not machine-verified; pair with a page or quote.
- `quote`: string from the source; compared after NFKC normalization and stripping whitespace/punctuation (case-insensitive). When the anchor carries a page and `source_text.md` has `<!-- page: N -->` markers, the quote is checked on that page first; found only in another part of the document → `evidence_page_mismatch` warning; not found anywhere → `evidence_unverified` fail.

If a PDF is scanned, `extract-source` warns that no text was extracted; use the runtime OCR tool, put OCR text into the work directory and note the OCR provenance and uncertainty. Do not invent page numbers or figures.

## 2. Numeric verification

For each slide, `audit` collects numeric tokens from visible text (title, bullets, table cells, metric values, plan captions): numbers with decimals, `%`, or at least two digits (single digits are ignored).

- **Page-scoped (when `source_text.md` has page markers and the slide's anchors name page(s))**: the token is first checked against the cited page text/numbers.
  - Found on a cited page → verified, counted under `numeric_scope.anchor_page`.
  - Found only elsewhere in the document → verified as a source number but flagged as warning `numeric_page_mismatch` (`scoped_out`, counted under `numeric_scope.document_only`) — fix the anchor page or move the claim.
  - Not found anywhere → warning `numeric_claims_unverified`.
- **Document-wide (no page markers or no page in anchors)**: pass if the token (or its unsigned/percent-stripped variant) appears in the source text/captions; unmatched → `numeric_claims_unverified`.
- Intentionally derived numbers go in the slide's `derived_numbers`:
  ```json
  "derived_numbers": [{"value": "18.6%", "derivation": "0.13 / 0.70 relative gain; stated in Abstract"}]
  ```
  Values in `derived_numbers` are treated as declared-derived (not silently verified). A plain string list of values is also accepted.
- Tokens inside evidence anchors (e.g. `p.4 Fig. 2`) are not treated as slide claims.
- `audit_report.json.evidence` records `anchors_total`, `anchors_verified`, `anchors_partial`, `anchors_page_mismatch`, `numeric_tokens_checked`, `numeric_tokens_unmatched`, `numeric_tokens_page_mismatch`, `numeric_scope`, `page_scoped_checks`, `source_pages_parsed`, `quote_normalization`.

If a number comes from reading a chart/figure image, state that in `uncertainty` and in the `evidence` claim.

## 3. `result.json`

`finalize` writes `/app/output/result.json`. If `/input/case.json` has an `output_contract`:

- **Dict contract**: every key is copied into `result.json` **recursively**. String values that look like template placeholders (`"<success|partial|failed>"`, `"<path to deck.pptx>"`, `"<render status>"`, …) or are empty/`null` are filled by semantic key mapping at any nesting depth: exact/normalized key names first, then fragments — `case`, `status`, `summary`, `pptx`/`deck`/`presentation`, `pdf`, `evidence*`, `note*`/`script`, `slide_count_target`, `slide_count`, `template*`, `audit*`, `render*`, `change*`, `source*`, `uncertain*`, `limitation*`/`caveat`, `preview*`/`png`, `deliverable*`/`artifact*`/`output_file*`. Path-like placeholders (`<path…>`, containing `/` or a file extension) resolve to the corresponding deliverable file path. `contract_fill` records `fields_filled`, `filled_paths` and `unresolved` placeholders; unknown keys and their original values are preserved verbatim. Lists whose items are all placeholders/empty are replaced when the key maps to a list (e.g. `previews`).
- **List contract**: the list is preserved under `output_contract`; field-name items are satisfied by the standard fields; file-path items (containing an extension or `dir/file.ext`) are checked recursively (including dict items inside lists); recognized artifacts are copied to those relative paths (a leading `output/` or `outputs/` is stripped) and recorded in `contract_file_mapping`. `<case_id>`/`{case_id}`/`<slide_count>` tokens in target paths are substituted; unresolved `<...>` targets are skipped and recorded as `unresolved: true`.
- For any contract path like `deliverables/slides.pptx`, `evidence/map.json` or a nested `{"artifacts": {"report": "audit/report.json"}}`, keyword/extension heuristics map it to the matching artifact (`deck.pptx`, `page_evidence_map.json` or `.md`, `speaker_notes.md`, `template_report.json`, `audit_report.json`, `render_report.json`, `change_log.json`, previews).

Standard top-level fields always present:

| Field | Meaning |
|---|---|
| `schema_version` | `pgdeck-result/1.3` |
| `case_id` | from `case.json` / plan / file name |
| `status` | `success` \| `partial` \| `failed` (computed honestly, see below) |
| `summary` | one-line status metrics |
| `slide_count`, `slide_count_target` | actual vs required |
| `pptx`, `pdf`, `previews[]`, `page_evidence_map`, `speaker_notes` | relative paths under the output directory |
| `deliverables` | map of artifact kind → relative path(s) |
| `template_compliance` | audit's compliance block + `audit_overall`, `audit_counts`: slide count, layout usage, placeholder shapes, placeholder inheritance %, `table_placeholder_linked`/`chart_placeholder_linked`, theme fonts/colors, pictures/tables/charts, `text_overlap_warnings`, `glyph_check`, slide numbers, title sizes |
| `evidence_verification` | anchors total/verified/partial/page-mismatch, numeric tokens checked/unmatched/page-mismatch, numeric scope breakdown, page-scoped flags, manifest usage |
| `render_check` | render status, pages, page-count match, summary, PDF fonts, non-embedded fonts, theme-font mismatch hints, PDF sha256 |
| `sources[]` | documents/template/plan/deck with sha256 and page counts |
| `uncertainty[]` | per-slide uncertainty statements from the plan |
| `limitations[]` | fail codes, render warnings/unavailability, unverified numbers, count mismatch, missing manifest, etc. |
| `change_log` | path to `change_log.json` (all builder/in-place changes per run) |
| `run_log` | path to `run_log.jsonl` (command history) |
| `output_contract_preserved` | bool |
| `contract_file_mapping` | contract path → artifact mapping (if any) |
| `contract_fill` | contract present?, type, `fields_filled`, `filled_paths[]`, `unresolved[]` |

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

`build_report.json` (layout choice + scores, placeholder fills, fallbacks, fit decisions, removed placeholders), `change_log.json` (all runs with plan sha256 and timestamps), `run_log.jsonl` (commands with timings), `template_report.json` (template sha256, theme, layouts), `audit_report.json` (independent checks), `render_report.json` (renderer commands/attempts, PDF hash, fonts, page checks), and source/template/plan hashes in `result.json` together allow another person to re-run the pipeline and compare outputs page by page. `output_manifest.json` records `path`, `bytes` and `sha256` of every delivered output file; `verify-output` checks it when present.

## 7. v1.2 contract and output details

- **Contract shapes**: nested dict/list, Chinese or English keys, typed placeholders (`<int>`, `<float>`, `<bool>`, `<list>`), absolute `/app/output/...` or `output/`-prefixed file targets, and literal values (kept as-is). Aliases include `主结果`/`main_result`/`primary_result`, `文件清单`/`deliverables`/`files`, `证据映射`/`evidence_map`, `讲稿`/`speaker_notes`, `模板报告`, `审计报告`, `渲染报告`, `变更记录`, `来源`, `不确定性`, `限制`, `案例编号`, `状态`, `摘要`, `页数`, `目标页数`, `渲染状态` and English equivalents. Filled paths are listed in `contract_fill.filled_paths`; anything unresolved is listed in `contract_fill.unresolved` and is a warning (failure under `--strict`).
- **Standard aliases in `result.json`**: alongside legacy fields (`deliverables`, `template_compliance`, `evidence_verification`, `render_check`, `sources`, `uncertainty`, `limitations`, `change_log`, reports), v1.2 writes `main_result`, `evidence`, `rendering`, `files`, `template`, `audit`; these are additive and keep old consumers working.
- **Strict verification**: `verify-output --strict` fails on unresolved contract placeholders, non-ok render status, missing PDF, missing previews, or manifest mismatches. Without `--strict` these remain warnings; `audit` failures are always failures.
- **Output manifest**: `output_manifest.json` is written after `result.json`; it excludes itself. If you copy/edit an output file manually, the manifest check will flag a mismatch (re-run `finalize`/`verify-output` instead of hand-editing).
- **Quotes without source text**: if `audit` receives no manifest or no source text, quote verification is marked unchecked (`quote_verified: null`) instead of failing. Anchor/label checks still run when a manifest is supplied.
- **Evidence map**: slide entries include `exhibits.figure`, `exhibits.figures` (multi-figure list), `exhibits.table`, `exhibits.chart`; audit issue codes are attached per slide.

## 8. Content-quality warning codes (v1.2)

`plan_is_draft`, `draft_placeholder_left`, `narrative_missing_cover`, `narrative_missing_conclusion`, `narrative_thin`, `title_too_long`, `bullet_density_high`, `bullet_too_long`, `notes_too_short`, `notes_draft_placeholder`, `language_mismatch`, `timing_dense`, `timing_sparse`. They are heuristic `warn` findings (not `fail`) and recorded in `audit_report.json.content_quality`; fix them when cheap, or explain in `limitations`/`uncertainty` if intentional.

## 9. v1.3 result and contract additions

- `result.json` adds `executive_summary` (`status`, `slide_count`, `slide_count_target`, `audit_fails`, `audit_warns`, `render_status`, `render_pages`, `contract_fields_filled`, `contract_unresolved`, `key_limitations`, `headline`), `primary_limitations` (first 8) and `status_rationale` (audit counts, render status/pages, page count match, preview count, status rule). These are additive; `summary` remains a string.
- Extension-first contract inference: a placeholder naming a file type maps even when its key is novel — `<presentation.pptx>`/`<...ppt...>` → deck path, `<audit.json>` → audit report, `<render.json>` → render report, `<evidence.json>` → page evidence map, `<executive_summary>` → executive summary object, `<list>` on a list-mapped key → list; `<...png...>` → previews. Literal values still win when they do not match a placeholder pattern.
- New aliases: `执行摘要`, `结果摘要`, `主要限制`, `关键限制`, `幻灯片文件`, `演示文件`, plus existing Chinese/English sets.
- `source_manifest` schema `pgdeck-source/1.2`; OCR entries include `confidence`, `low_confidence_pages`, `languages`; starting deck schema `pgdeck-starting-deck/1.2` with `complex_fallbacks`; audit `pgdeck-audit/1.3`, render `pgdeck-render/1.3`.
- `pipeline` prints `timings_s` (`extract_s`, `template_s`, `build_s`, `audit_s`, `render_s`, `finalize_s`); benchmark reports ablation results (synthetic, not a score).
