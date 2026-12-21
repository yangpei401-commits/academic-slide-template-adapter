# Contributing

Thanks for improving `academic-slide-template-adapter` (pgdeck). The project is a text-only Skill package plus a small pure-Python toolkit.

## Ground rules

1. **Keep the package text-only and small.** ≤ 50 files, ≤ 500 KB per file, ≤ 2 MB total, UTF-8 text only, no symlinks, no binary fixtures (`.pptx/.pdf/.png/...`) inside the skill directory. Generate synthetic fixtures at test time (see `scripts/pgdeck/selftest.py`).
2. **No credentials, no real paper data, no prepared answers.** Tests must be synthetic and clearly labelled.
3. **Preserve the contract.** Do not remove existing CLI options/report fields without a changelog note; `result.json` must keep recursively preserving `output_contract` keys.
4. **Honest reporting.** Never claim a score, benchmark comparison or rendered PDF that was not produced by the code in the same run. Keep `status` computed from audit/render outcomes.

## Development setup

```bash
python3 -m venv .venv && . .venv/bin/activate
python3 -m pip install -r requirements.txt
python3 -m pip install matplotlib fonttools   # optional extras used by selftest / glyph checks
python3 scripts/deckctl.py doctor --work /tmp/pgdeck_work
python3 scripts/deckctl.py selftest --work /tmp/pgdeck_selftest --full
python3 scripts/deckctl.py benchmark --work /tmp/pgdeck_bench
python3 scripts/deckctl.py verify-skill .
```

On Windows use `py -3` or the runtime Python; the CLI is invoked as `python scripts/deckctl.py ...`. All scripts are import-safe and never write bytecode into the package if you run with `-B` / `PYTHONDONTWRITEBYTECODE=1`.

## Where things live

| Path | Responsibility |
|---|---|
| `scripts/deckctl.py` | argparse CLI; thin command wrappers + logging (`run_log.jsonl`) |
| `scripts/pgdeck/ooxml.py` | raw OOXML template inspection, theme parsing, brief/markdown reports |
| `scripts/pgdeck/textfit.py` | font discovery (`fc-list`, `fc-match`, filename hints, fontTools), measurement, fit ladder, glyph coverage |
| `scripts/pgdeck/plan.py` | plan pre-flight validation (`validate-plan`, also used by `build`) |
| `scripts/pgdeck/extract.py` | source extraction (PDF/MD/DOCX/images, captions, crops) and starting-deck extraction |
| `scripts/pgdeck/build.py` | template-faithful builder + `inplace` normalization |
| `scripts/pgdeck/audit.py` | independent audit (re-opens PPTX; never trusts builder reports) |
| `scripts/pgdeck/render.py` | renderer probing, PDF→PNG, PDF verification, fallbacks |
| `scripts/pgdeck/finalize.py` | `finalize`, recursive `output_contract` (aliases/typed/absolute paths), `output_manifest.json`, `verify-output`, `verify-skill` |
| `scripts/pgdeck/draft.py` | `template-lint`, `draft-plan`, mechanical `plan-autofix` |
| `scripts/pgdeck/bench.py` | synthetic baseline-vs-pgdeck benchmark (not a platform score) |
| `scripts/pgdeck/selftest.py` | synthetic end-to-end self-test (`--full` extended checks) |
| `scripts/pgdeck/util.py` | shared helpers, `ERROR_CODES`/`suggest_fix`, sandbox-safe `make_temp_dir` |
| `references/`, `docs/`, `templates/`, `examples/`, `SKILL.md` | agent-facing playbook and schemas/examples; keep commands, flags, codes and schema in sync with code |

## What to run before a pull request

1. `python3 scripts/deckctl.py selftest --work /tmp/pgdeck_selftest --full` (expect `ok: true`, all checks pass; mock render needs matplotlib).
2. `python3 scripts/deckctl.py benchmark --work /tmp/pgdeck_bench` (synthetic comparison; expect pgdeck audit 0 fail; this is not a platform score).
3. `python3 scripts/deckctl.py verify-skill .`
4. If you changed audit codes or CLI flags: update `SKILL.md`, `references/cli-reference.md`, `references/qa-checklist.md`, `references/plan-schema.md`, `references/error-codes.md` and `CHANGELOG.md` in the same change.
5. If you changed `result.json` or contract handling: update `references/evidence-and-output.md` and add a nested/Chinese/absolute contract case to `selftest.py`.
6. If you changed template authoring/lint codes: update `docs/template-authoring.md`.
7. Keep `__pycache__`/`.pyc` out of the package (`PYTHONDONTWRITEBYTECODE=1`, `python -B`); keep the package ≤ 50 files / ≤ 2 MB.

## Continuous integration

Save the following as `.github/workflows/selftest.yml` to run the package checks on every push/PR (the workflow file is kept out of the distributed package so the text-only skill zip stays minimal):

```yaml
name: selftest
on: [push, pull_request]
permissions:
  contents: read
jobs:
  selftest:
    runs-on: ubuntu-latest
    timeout-minutes: 15
    steps:
      - uses: actions/checkout@v4
      - uses: actions/setup-python@v5
        with: {python-version: "3.11"}
      - run: python -m pip install -r requirements.txt matplotlib fonttools
      - run: python -B scripts/deckctl.py verify-skill .
      - run: python -B scripts/deckctl.py doctor --work /tmp/pgdeck_work
      - run: python -B scripts/deckctl.py selftest --work /tmp/pgdeck_selftest --full
      - run: python -B scripts/deckctl.py benchmark --work /tmp/pgdeck_bench
```

## Reporting issues

Use the GitHub issue templates (bug report / feature request). Include: command line, Python version, OS, relevant `audit_report.json` issue codes, and whether a renderer was available. Do not attach confidential papers, templates or tokens; reduce to a synthetic snippet.

## Style

- Pure standard library + the declared dependencies; lazy-import optional modules (`fitz`, `pypdf`, `fontTools`, `matplotlib`, `docx`, `xlsxwriter`) and degrade gracefully with explicit warnings.
- Deterministic outputs (except timestamps), stable issue codes, no hidden state between commands.
- Prefer small helper functions with docstrings explaining the OOXML detail being handled (e.g. `p:ph` on `p:graphicFrame`).
