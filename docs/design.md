# pgdeck design notes (v1.3.0)

## Goal and boundary

pgdeck is a deterministic toolkit for one narrow problem: turning provided research material into an editable academic slide deck that stays faithful to a supplied `.pptx/.potx/.potm` template, with evidence anchors and a verifiable output package. It does **not** write the scientific narrative for the author and does not invent numbers, citations or conclusions. The LLM plans content; the tools measure, build, audit and package.

## Modules

| Module | Responsibility | Key outputs |
|---|---|---|
| `deckctl.py` | CLI entry, argument parsing, structured errors/exit codes, `run_log.jsonl` | JSON summaries, `error_report.json` on unexpected failure |
| `pgdeck.util` | JSON/IO, hashing, subprocess wrapper, error registry and hints, sandbox-safe scratch dirs | — |
| `pgdeck.ooxml` | Raw OOXML inspection: masters, layouts, placeholders, theme fonts/colors, latent geometry; `.potx/.potm` handling | `template_report.json/.md`, `template_brief.*` |
| `pgdeck.extract` | Source extraction: text/PDF/DOCX/CSV/TSV/XLSX, captions, embedded images, Poppler/PyMuPDF crops, tesseract OCR | `source_manifest.json`, `source_text.md`, assets/pages |
| `pgdeck.plan` | Plan validation: structure, layouts, figure paths, chart/table shape, multi-figure lists | validation errors/warnings |
| `pgdeck.textfit` | Font discovery, width/height estimation with Pillow/fontTools and heuristic fallback, fit ladder, glyph coverage | fit estimates |
| `pgdeck.build` | Template-faithful build and conservative in-place repair; placeholder linkage; tables/charts; footer/notes; asset normalization | `deck.pptx`, `build_report.json` |
| `pgdeck.audit` | Independent checks: template compliance, overflow, overlap, captions, images, notes, evidence/numbers, chart data, content quality | `audit_report.json/.md` |
| `pgdeck.render` | Renderer discovery (CLI, resources.yaml, env), PDF export, PDF→PNG, render verification, visual preview statistics, diagnostic levels | `deck.pdf`, `previews/`, `render_report.json` |
| `pgdeck.finalize` | Output package: contract-preserving `result.json`, extension-driven contract inference, evidence map, speaker notes, logs, manifest, verification | `result.json`, `output_manifest.json`, reports |
| `pgdeck.draft` | Conservative `draft-plan` / `plan-autofix` / `template-lint`; Chinese numeral constraints | draft plan, lint report |
| `pgdeck.bench` | Explicitly synthetic baseline-vs-pgdeck comparison | `benchmark.json/.md` |
| `pgdeck.selftest` | Synthetic end-to-end and extended (`--full`) checks | `selftest_report.json/.md` |

## Design decisions

1. **Inheritance over drawing.** Slides are created from template layouts; placeholders keep `<p:ph>` with no explicit transform unless fallback is unavoidable. Placeholder-linked pictures, tables and charts are counted separately, and every fallback is logged with a reason.
2. **Measure before claiming.** Fit estimates use the same resolved theme font files in build and audit when available; without font files both fall back to the same conservative heuristic. The audit remains independent of build code and reports `FAIL`/`WARN` rather than silently hiding problems.
3. **Graceful degradation.** Optional dependencies (`fitz`, `pypdf`, `openpyxl`, `pdfplumber`, fontTools, cairosvg, tesseract, LibreOffice) are probed at runtime. Missing tools reduce fidelity or switch to a fallback, and the limitation is recorded in reports rather than crashing the whole task. A chart that cannot be created as native XML becomes a matplotlib PNG, then a native table, with `chart_fallback`.
4. **Evidence is checked twice.** The auditor verifies anchors against extracted captions and quotes with normalization; numeric tokens are checked first on the cited page(s), then document-wide (reported as page mismatch vs unverified), and native chart values are checked separately (`chart_data_mismatch`). Derived numbers must be explicitly declared in `derived_numbers`.
5. **Contracts are data.** `output_contract` is preserved recursively. Chinese/English alias keys are mapped by semantics; typed placeholders (`<int>`, `<list>`, `<bool>`) are coerced; literal values are kept; contract-specified files are copied relative to the output directory; `output_manifest.json` hashes every delivered file for independent checks.
6. **Starting decks are routed, not guessed.** `route` compares the starting deck's slide layouts and slide size with the target template. Only when every slide already uses a target-template layout and sizes match does `pipeline --mode auto` run `inplace`; otherwise it requires a plan and rebuilds.
7. **Sandbox-safe scratch dirs.** `make_temp_dir` creates directories with normal permissions; this avoids `tempfile.mkdtemp` ACL issues observed under Windows sandboxed runs.
8. **Synthetic evidence only in self-tests.** `selftest`, `benchmark` and their reports explicitly mark data as synthetic; no platform score is produced or claimed by these tools.
9. **Diagnostics are not failures.** `render` separates `info` diagnostics (Type3/mock font notices, mock-only missing images) from `warn` (real review items) and `fail` (invalid render); only fail/warn affect `render.status` and `verify-output --strict`. This avoids synthetic self-tests failing strict verification while keeping real problems visible (`docs/renderer-compatibility.md`).
10. **Measure and report, do not hide fallback.** Multi-figure grids prefer the layout's picture-placeholder geometry (`geometry_source: picture_placeholder`), record `content_rect` fallback when absent; complex starting-deck objects get per-object page crops (`complex_fallbacks`) when rendered; every fallback still has a code and reason.
11. **Extraction keeps provenance.** OCR records mean word confidence and low-confidence pages; Chinese numeral constraints and contract extension inference are explicit heuristics with recorded sources/rules; no scientific numbers are synthesized.

## Efficiency

The pipeline is designed for the evaluation budget (about 64 model requests, 900 s, 16k tokens per response): one command runs extract/inspect/build/audit/render/finalize; the plan can be drafted and autofixed mechanically; source extraction limits PDF pages (24 for renders, 8 for OCR); reports are compact JSON; `--quick` skips render assertions in self-test; `--quiet` suppresses non-essential warnings; `pipeline` reports per-stage `timings_s` (extract/template/build/audit/render/finalize). On the local synthetic benchmark (see `benchmark.md` in a fresh run), pgdeck takes a fraction of a second longer to build six slides than a naive python-pptx baseline, but removes 9 audit failures (including placeholder inheritance, image distortion and table/chart linkage), raises placeholder-linked slide coverage from 0% to 100%, and reduces pages with audit issues from 6 to 4; remaining warnings are content-quality hints on synthetic text. The v1.3 benchmark also runs one-fault-at-a-time ablation checks (`image_distorted`, `chart_data_mismatch`, `plan_is_draft`, `notes_missing`) and records whether each check fires; results are synthetic, not a platform score.
