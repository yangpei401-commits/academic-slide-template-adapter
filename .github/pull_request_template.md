## What changed

-

## Checklist

- [ ] `python -B scripts/deckctl.py selftest --work /tmp/pgdeck_selftest` passes (mock render needs matplotlib)
- [ ] `python -B scripts/deckctl.py verify-skill .` passes
- [ ] Docs updated in sync (`SKILL.md`, `references/cli-reference.md`, `references/qa-checklist.md`, `references/plan-schema.md`, `references/evidence-and-output.md`, `CHANGELOG.md`) where commands/codes/schema changed
- [ ] No binaries, `__pycache__`, credentials or real paper/template data added to the package
- [ ] New audit/plan/render behavior covered by a synthetic case in `selftest.py` (or explanation why not)
- [ ] Report fields and `result.json` contract preservation remain backward compatible (or breaking change is documented)
- [ ] CI workflow copied from `CONTRIBUTING.md` (if the repository keeps `.github/workflows/`) stays in sync with local checks
