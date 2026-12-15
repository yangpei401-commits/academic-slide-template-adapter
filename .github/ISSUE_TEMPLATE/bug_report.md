---
name: Bug report
about: Report a wrong audit result, build failure, renderer problem or contract issue
labels: bug
---

## Summary

One sentence describing what went wrong.

## Environment

- pgdeck version (`deckctl.py --version`):
- Python / OS:
- PPTX renderer available? (`office-renderer`, LibreOffice, custom command, none):
- Poppler tools (`pdftotext`, `pdftoppm`, `pdfinfo`, `pdffonts`, `pdfimages`) / PyMuPDF / pypdf / fontTools:

## Command(s) run

```bash
# paste the exact commands (remove tokens and private paths)
```

## Expected vs actual

- Expected:
- Actual (`audit_report.json` issue codes, `render_report.json` status, `result.json.contract_fill`, error text):

## Minimal synthetic reproduction

Do **not** attach confidential papers, real templates or credentials. Reduce to a synthetic 2–3 slide plan/template description or the output of `deckctl.py selftest --work /tmp/pgdeck_selftest`.
