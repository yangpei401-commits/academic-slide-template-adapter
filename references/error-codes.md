# Error codes, exit status and recovery hints

`deckctl.py` prints machine-readable JSON on stderr for fatal errors:

```json
{"ok": false, "error": "...", "error_code": "E_PLAN_INVALID", "hint": "..."}
```

Unexpected exceptions are caught at the top level, printed in the same shape, and (when a work directory is known) written to `work/error_report.json` with `ts`, `command`, `error`, `error_code`, `hint` and a `recovery` note. Partial reports/decks already written stay on disk.

## Exit status

| Exit | Meaning |
|---|---|
| 0 | command completed (check the JSON `ok`/`status` fields; `audit` failures are reflected in `audit_report.json`, `verify-output` returns non-zero on failure) |
| 1 | command ran but reported failure (e.g. `selftest` check failed, `benchmark` not ok, `template-lint` errors, top-level unexpected error) |
| 2 | usage/input error: bad arguments, missing plan/template/input, invalid plan |
| 3 | required Python dependency missing (e.g. `python-pptx` for `audit`) |
| 130 | interrupted by user (Ctrl-C) |

## Registry (`pgdeck.util.ERROR_CODES`)

| Code | Meaning | Typical fix |
|---|---|---|
| `E_USAGE` | invalid arguments or missing required input | read the command `--help`; pass required paths |
| `E_NOT_FOUND` | file/directory/template/plan not found | verify `/input` paths; pass `--template`/`--plan` explicitly |
| `E_MISSING_DEP` | Python package or tool unavailable | `pip install python-pptx lxml pillow`; optional packages degrade gracefully |
| `E_PLAN_INVALID` | `deck_plan.json` failed validation | run `validate-plan <plan> --template <template>`; fix listed JSON paths |
| `E_BUILD_FAILED` | deck build failed | read error + `build_report.json`; check figure paths / template |
| `E_AUDIT_FAILED` | audit could not run / blocking failures | read `audit_report.json` `issues` and fix FAILs |
| `E_RENDER_UNAVAILABLE` | no PPTX→PDF renderer detected | read `environment/resources.yaml`, pass `--renderer-cmd` or set `PGDECK_RENDERER_CMD` |
| `E_RENDER_FAILED` | renderer failed to produce a valid PDF | inspect `render_report.json.attempts`; test the renderer manually |
| `E_CONTRACT_UNRESOLVED` | output_contract unresolved | inspect `result.json.contract_fill.unresolved` and `verify-output --strict` |
| `E_TIMEOUT` | external tool timed out | reduce page limits / use `--quick` / rerun with a longer timeout |
| `E_INTERNAL` | unexpected internal error | read `work/error_report.json`; rerun the failing step independently |

## Environment controls

| Variable | Effect |
|---|---|
| `PGDECK_RENDERER_CMD` | default renderer command template, e.g. `office-renderer convert {in} --output {out}`; supports `{in}/{input}/{out}/{output}/{outdir}/{out_dir}` and `$IN/$INPUT/$OUT/$OUTPUT/$OUTDIR` |
| `PGDECK_QUIET=1` | suppress non-essential warnings on stderr (same as `--quiet`) |
| `PGDECK_*` | no tokens or secrets are read by the tools |

## Common recovery patterns

- **Plan validation error** → `deckctl.py plan-autofix plan.json --manifest work/source/source_manifest.json --template T --write`, then `validate-plan`, then `pipeline`.
- **Missing template discovery** → `extract-source` lists `candidate_templates`; pass `--template` explicitly.
- **Renderer unavailable** → `doctor` prints capabilities and resources hints; if still unusable, deliver PPTX + audit and set `status: partial` with the exact limitation.
- **Fonts missing** → install CJK fonts or choose a theme with available fonts; `glyph_missing`/`font_substitution_suspected` are reported rather than silently ignored.
- **Scanned PDF** → if `tesseract` exists, extraction records `ocr_pages` and a warning; verify OCR text before citing it.
