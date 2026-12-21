# Security, privacy and CI notes (v1.3)

## Data handling

- pgdeck runs locally; it makes no network calls and uploads no source material.
- Templates are read as OOXML. Macros in `.potm`/`.pptm` are never executed; `.potm` is copied to a `.pptx` working path for building. Macro behavior is not preserved.
- Source text, figures and generated reports stay under the requested `--work`/`--out` directories. Temporary directories use `make_temp_dir` and are removed after PDF/OCR extraction.
- No credentials are read or written by the toolkit. `verify-skill` rejects symlinks, binary files, oversized files and secret-like patterns in the submission package. Trace exports redact `asp_...`, `ghp_...`, `sk-...` and Bearer tokens.

## Template/source safety

- Do not place real unpublished manuscripts or private templates in the public repository; test fixtures in this package are synthetic and generated at runtime.
- The audit reports numbers/anchors it can verify against extracted text; it cannot judge whether the study itself is correct or whether a private template is licensed for reuse.
- Remove private paths from reports before sharing them (reports include absolute work paths by design for reproducibility).

## Package constraints

- Text-only submission: ≤ 50 files, ≤ 500 KB per file, ≤ 2 MB total, no symlinks, no binary fixtures.
- `verify-skill` checks these constraints and allowed extensions (including `LICENSE.txt`).

## CI

The repository keeps the CI workflow definition in `CONTRIBUTING.md` instead of `.github/workflows/` because the publishing token used for this release lacks the `workflow` scope. A maintainer with workflow permission should add `.github/workflows/selftest.yml` with:

```yaml
name: selftest
on: [push, pull_request]
jobs:
  selftest:
    runs-on: ubuntu-latest
    steps:
      - uses: actions/checkout@v4
      - uses: actions/setup-python@v5
        with: {python-version: "3.12"}
      - run: python -m pip install -r requirements.txt matplotlib fonttools
      - run: python -B scripts/deckctl.py doctor --work /tmp/pgdeck_work
      - run: python -B scripts/deckctl.py selftest --work /tmp/pgdeck_selftest --full
      - run: python -B scripts/deckctl.py benchmark --work /tmp/pgdeck_bench
      - run: python -B scripts/deckctl.py verify-skill .
```

The package's `selftest --full` (33 checks in v1.3) is the canonical local gate; it checks the build/audit/render/finalize path plus Python 3.9 syntax, contract variants, CJK kinsoku, Chinese numeral constraints, failed-renderer reporting and preview statistics.
