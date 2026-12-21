"""Plan pre-flight validation for deck_plan.json (no third-party deps)."""
from __future__ import annotations

import os
import re

KNOWN_KINDS = {
    "cover", "agenda", "claim", "method", "results", "figure", "table", "chart",
    "metrics", "limitations", "conclusion", "reference", "section", "two_col",
    "content", "quote",
}
CHART_TYPES = {"column", "bar", "line", "pie", "scatter"}


def _is_num(x):
    return isinstance(x, (int, float)) and not isinstance(x, bool)


def _check_bullets(items, where, errors, warnings):
    if items is None:
        return
    if not isinstance(items, list):
        errors.append(f"{where}: bullets must be a list")
        return
    for i, b in enumerate(items):
        if isinstance(b, str):
            if not b.strip():
                warnings.append(f"{where}.bullets[{i}]: empty string")
            continue
        if isinstance(b, dict):
            if not isinstance(b.get("text"), str) or not b.get("text", "").strip():
                errors.append(f"{where}.bullets[{i}]: object needs non-empty 'text'")
            lvl = b.get("level", 0)
            if not isinstance(lvl, int) or lvl < 0 or lvl > 4:
                warnings.append(f"{where}.bullets[{i}]: level should be integer 0..4")
            continue
        errors.append(f"{where}.bullets[{i}]: must be string or object")


def _check_figure(fig, pose, base_dir, errors, warnings):
    if not isinstance(fig, dict):
        errors.append(f"{pose}: figure must be an object")
        return
    p = fig.get("path")
    if not isinstance(p, str) or not p.strip():
        errors.append(f"{pose}: figure.path is required")
    else:
        cand = p if os.path.isabs(p) else os.path.normpath(os.path.join(base_dir, p))
        if not os.path.exists(cand):
            errors.append(f"{pose}: figure file not found: {p}")
    if fig.get("mode") not in (None, "contain", "cover"):
        errors.append(f"{pose}: figure.mode must be 'contain' or 'cover'")
    f = fig.get("focal")
    if f is not None:
        if not (isinstance(f, list) and len(f) == 2 and all(_is_num(v) and 0 <= v <= 1 for v in f)):
            errors.append(f"{pose}: figure.focal must be [x,y] in 0..1")
    c = fig.get("crop")
    if c is not None:
        if not (isinstance(c, list) and len(c) == 4 and all(_is_num(v) and 0 <= v <= 1 for v in c)):
            errors.append(f"{pose}: figure.crop must be [l,t,r,b] fractions in 0..1")


def _check_table(tab, pose, errors, warnings):
    if not isinstance(tab, dict):
        errors.append(f"{pose}: table must be an object")
        return
    cols = tab.get("columns")
    rows = tab.get("rows")
    if not isinstance(cols, list) or not cols:
        errors.append(f"{pose}: table.columns must be a non-empty list")
    elif not all(isinstance(c, (str, int, float)) for c in cols):
        errors.append(f"{pose}: table.columns must contain strings")
    if not isinstance(rows, list):
        errors.append(f"{pose}: table.rows must be a list")
    elif rows and isinstance(cols, list):
        for i, r in enumerate(rows):
            if not isinstance(r, list):
                errors.append(f"{pose}: table.rows[{i}] must be a list")
            elif len(r) != len(cols):
                warnings.append(f"{pose}: table.rows[{i}] has {len(r)} cells, header has {len(cols)}")
    if tab.get("col_widths") is not None:
        cw = tab.get("col_widths")
        if not (isinstance(cw, list) and all(_is_num(x) and x > 0 for x in cw)):
            errors.append(f"{pose}: table.col_widths must be positive numbers")
        elif isinstance(cols, list) and len(cw) != len(cols):
            warnings.append(f"{pose}: table.col_widths length != columns length (ignored)")


def _check_chart(ch, pose, errors, warnings):
    if not isinstance(ch, dict):
        errors.append(f"{pose}: chart must be an object")
        return
    ct = (ch.get("type") or "column").lower()
    if ct not in CHART_TYPES:
        errors.append(f"{pose}: chart.type must be one of {sorted(CHART_TYPES)}")
    series = ch.get("series")
    if not isinstance(series, list) or not series:
        errors.append(f"{pose}: chart.series must be a non-empty list")
        return
    for i, s in enumerate(series):
        if not isinstance(s, dict):
            errors.append(f"{pose}: chart.series[{i}] must be an object")
            continue
        vals = s.get("values")
        if not isinstance(vals, list) or not vals or not all(_is_num(v) for v in vals):
            errors.append(f"{pose}: chart.series[{i}].values must be a non-empty list of numbers")
        if ct == "scatter":
            xs = s.get("x_values") or ch.get("x_values")
            if not isinstance(xs, list) or (isinstance(vals, list) and len(xs) != len(vals)):
                errors.append(f"{pose}: scatter chart.series[{i}] needs x_values with the same length as values")
    if ct != "scatter":
        cats = ch.get("categories")
        if not isinstance(cats, list) or not cats:
            warnings.append(f"{pose}: chart.categories missing (categories will be empty)")
        elif isinstance(series[0], dict) and isinstance(series[0].get("values"), list) and len(cats) != len(series[0]["values"]):
            warnings.append(f"{pose}: chart.categories length != series values length")


def _check_evidence(ev, where, errors, warnings):
    if ev is None:
        return
    if not isinstance(ev, list):
        errors.append(f"{where}: evidence must be a list")
        return
    for i, e in enumerate(ev):
        if isinstance(e, str):
            if not e.strip():
                errors.append(f"{where}.evidence[{i}]: empty anchor")
            continue
        if isinstance(e, dict):
            if not isinstance(e.get("anchor"), str) or not e.get("anchor", "").strip():
                errors.append(f"{where}.evidence[{i}]: anchor is required")
            if e.get("quote") is not None and not isinstance(e.get("quote"), str):
                errors.append(f"{where}.evidence[{i}]: quote must be a string")
            continue
        errors.append(f"{where}.evidence[{i}]: must be string or object")


def validate_plan(plan, template_report=None, plan_path=None) -> dict:
    errors, warnings = [], []
    base_dir = os.path.dirname(os.path.abspath(plan_path)) if plan_path else os.getcwd()
    if not isinstance(plan, dict):
        return {"ok": False, "errors": ["plan must be a JSON object"], "warnings": [], "stats": {}}
    if not str(plan.get("schema_version") or "").strip():
        warnings.append("schema_version missing (expected '1.1')")
    meta = plan.get("meta")
    if meta is not None and not isinstance(meta, dict):
        errors.append("meta must be an object")
        meta = {}
    meta = meta or {}
    slides = plan.get("slides")
    if not isinstance(slides, list) or not slides:
        errors.append("slides must be a non-empty list")
        slides = []

    layout_names = set()
    if template_report:
        layout_names = {l.get("name") for l in template_report.get("layouts", [])}
    seen_ids = set()
    kinds = {}
    for i, s in enumerate(slides, start=1):
        where = f"slides[{i}]"
        if not isinstance(s, dict):
            errors.append(f"{where}: must be an object")
            continue
        kind = s.get("kind")
        if not isinstance(kind, str) or not kind.strip():
            errors.append(f"{where}: kind is required (e.g. cover/claim/figure/table/conclusion)")
            kind = "content"
        elif kind not in KNOWN_KINDS:
            warnings.append(f"{where}: unknown kind {kind!r} (allowed: {sorted(KNOWN_KINDS)})")
        kinds[kind] = kinds.get(kind, 0) + 1
        sid = s.get("id")
        if not isinstance(sid, str) or not sid.strip():
            warnings.append(f"{where}: id missing (will default to S{i:02d})")
        elif sid in seen_ids:
            warnings.append(f"{where}: duplicate slide id {sid!r}")
        else:
            seen_ids.add(sid)
        if "title" in s and s["title"] is not None and not isinstance(s["title"], str):
            errors.append(f"{where}: title must be a string")
        if kind not in ("cover", "section") and not (isinstance(s.get("title"), str) and s["title"].strip()):
            warnings.append(f"{where}: content slide has no title")
        ln = s.get("layout_name")
        if ln is not None:
            if not isinstance(ln, str) or not ln.strip():
                errors.append(f"{where}: layout_name must be a non-empty string")
            elif layout_names and ln not in layout_names:
                errors.append(f"{where}: layout_name {ln!r} not found in template layouts: {sorted(layout_names)}")
        lh = s.get("layout_hint")
        if lh is not None and not (isinstance(lh, str) or (isinstance(lh, list) and all(isinstance(x, str) for x in lh))):
            errors.append(f"{where}: layout_hint must be a string or list of strings")
        _check_bullets(s.get("bullets"), where, errors, warnings)
        if s.get("columns") is not None:
            cols = s.get("columns")
            if not (isinstance(cols, list) and len(cols) == 2 and all(isinstance(c, dict) for c in cols)):
                errors.append(f"{where}: columns must be a list of exactly 2 objects with bullets")
            else:
                for ci, c in enumerate(cols):
                    _check_bullets(c.get("bullets"), f"{where}.columns[{ci}]", errors, warnings)
        if s.get("figure") is not None:
            _check_figure(s.get("figure"), where, base_dir, errors, warnings)
        if s.get("figures") is not None:
            figs = s.get("figures")
            if not isinstance(figs, list) or not figs:
                errors.append(f"{where}: figures must be a non-empty list of figure objects")
            else:
                if len(figs) > 6:
                    warnings.append(f"{where}: figures has {len(figs)} items; only the first 6 are placed")
                for fi, fg in enumerate(figs[:6]):
                    _check_figure(fg, f"{where}.figures[{fi}]", base_dir, errors, warnings)
                gl = s.get("figure_grid") or s.get("figures_layout")
                if gl is not None:
                    ok_gl = isinstance(gl, (str, int)) or (isinstance(gl, list) and len(gl) == 2 and all(isinstance(x, int) for x in gl))
                    if not ok_gl:
                        warnings.append(f"{where}: figure_grid should be 'row'/'grid'/cols x rows or [cols, rows]")
        if s.get("table") is not None:
            _check_table(s.get("table"), where, errors, warnings)
        if s.get("chart") is not None:
            _check_chart(s.get("chart"), where, errors, warnings)
        if s.get("metrics") is not None:
            ms = s.get("metrics")
            if not isinstance(ms, list) or not ms or len(ms) > 4:
                errors.append(f"{where}: metrics must be a list of 1..4 objects")
            else:
                for mi, m in enumerate(ms):
                    if not isinstance(m, dict) or not str(m.get("value", "")).strip() or not str(m.get("label", "")).strip():
                        errors.append(f"{where}.metrics[{mi}]: needs non-empty value and label")
        _check_evidence(s.get("evidence"), where, errors, warnings)
        if kind not in ("cover", "section") and not (s.get("notes") or "").strip():
            warnings.append(f"{where}: notes missing on content slide (speaker notes box will be empty)")
        if kind not in ("cover", "section") and not s.get("evidence"):
            warnings.append(f"{where}: no evidence anchors on content slide")
        dn = s.get("derived_numbers")
        if dn is not None and not isinstance(dn, list):
            errors.append(f"{where}: derived_numbers must be a list")
        if s.get("timing_s") is not None and not _is_num(s.get("timing_s")):
            errors.append(f"{where}: timing_s must be a number")

    target = meta.get("slide_count_target")
    if target is not None:
        if not isinstance(target, int) or isinstance(target, bool) or target < 1:
            errors.append("meta.slide_count_target must be a positive integer")
        elif slides and len(slides) != target:
            errors.append(f"slide_count_target={target} but plan has {len(slides)} slides")
    return {
        "ok": not errors,
        "errors": errors,
        "warnings": warnings,
        "stats": {"slides": len(slides), "kinds": kinds},
    }


def format_report(rep: dict) -> str:
    lines = []
    for e in rep.get("errors", []):
        lines.append("ERROR   " + e)
    for w in rep.get("warnings", []):
        lines.append("WARNING " + w)
    lines.append(f"plan validation: {'OK' if rep.get('ok') else 'FAILED'} "
                 f"({len(rep.get('errors', []))} errors, {len(rep.get('warnings', []))} warnings, "
                 f"{rep.get('stats', {}).get('slides', 0)} slides)")
    return "\n".join(lines)
