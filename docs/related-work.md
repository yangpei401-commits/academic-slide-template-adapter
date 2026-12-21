# Related work and positioning

This note describes the problem space and how pgdeck differs from common alternatives. It makes no benchmark claims about other products; all quantitative evidence in this repository comes from the explicitly synthetic local benchmark or the skill's own self-tests.

## Approaches to slide generation

- **Direct OOXML/library scripting** (`python-pptx`, `pptxgenjs`, `Apache POI`): flexible and editable, but each task re-implements template layout selection, placeholder inheritance, fit estimation, table/chart linkage and audit logic. A naive script typically starts from a default template or adds text boxes, which breaks template fidelity.
- **Markdown-based slide tools** (Marp, Slidev, Pandoc with `reference-doc`): fast for authored-from-scratch talks and good for developer workflows, yet the output usually derives from the tool's own theme; adapting to an arbitrary institutional `.pptx/.potx` template and auditing the resulting placeholder inheritance is not their primary goal.
- **Design/office suites and AI deck builders**: strong at visual templates and quick drafts, but the evaluation target here requires an editable `.pptx` that inherits a *specific supplied template*, keeps page-level evidence anchors, and produces reproducible audit/render/result artifacts under a fixed output contract.
- **PDF/LaTeX slide systems** (Beamer): high-quality typesetting but not editable PowerPoint templates; converting into an institutional template is a different workflow.

## What pgdeck adds

1. **Template-first construction**: slides are added from actual template layouts; pictures/tables/charts remain placeholder-linked where possible, and fallbacks are logged.
2. **Evidence and number auditing**: page/figure/table anchors, normalized quotes, page-scoped numeric claims, chart-data checks and explicit derived-number declarations.
3. **Verification of the rendered artifact**: PDF page count, text coverage, image count, font embedding/substitution and preview checks, with graceful fallbacks when optional tools are missing.
4. **Complete, contract-preserving packaging**: recursive `output_contract` filling (including Chinese/nested/absolute-path forms), evidence map, speaker notes, change log, run log, output manifest and `verify-output --strict`.
5. **Starting-deck routing**: `route` and `pipeline --mode auto` choose in-place repair when the starting deck already uses the target template, avoiding unnecessary rebuilds.
6. **Local self-verification**: synthetic `selftest` (`--quick` / `--full`) and a synthetic baseline comparison; these are engineering checks, not claims about platform scores.

## Limitations

- It does not invent content, search the literature, or judge scientific validity beyond source anchoring.
- Complex starting-deck objects (SmartArt, OLE, grouped vector diagrams) are not rebuilt node-for-node; in-place repair or documented rendered-page fallback is used.
- Real rendering depends on an external PPTX→PDF converter (LibreOffice/office-renderer/etc.); without one the result is honestly marked `partial`.
- Synthetic benchmark numbers are small and local; they are not a substitute for a platform evaluation.
