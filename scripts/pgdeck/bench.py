"""Synthetic baseline-vs-pgdeck benchmark (explicitly synthetic; not a platform score)."""
from __future__ import annotations

import os
import sys
import time

from . import audit, build, render as render_mod, selftest
from .util import ensure_dir, now_iso, read_json, write_json


def _make_baseline(template_path: str, plan: dict, out_path: str):
    """A deliberately naive python-pptx baseline: default template, text boxes, stretched image, no notes."""
    from pptx import Presentation
    from pptx.util import Inches, Pt, Emu
    prs = Presentation()  # default 10x7.5in template, ignores the supplied template on purpose
    blank = prs.slide_layouts[6]
    for sp in plan.get("slides", []):
        slide = prs.slides.add_slide(blank)
        title = sp.get("title") or ""
        if title:
            tb = slide.shapes.add_textbox(Inches(0.5), Inches(0.35), Inches(9.0), Inches(0.8))
            tf = tb.text_frame; tf.text = title
            for p in tf.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(24); r.font.bold = True
        body = []
        for b in sp.get("bullets") or []:
            body.append(b if isinstance(b, str) else str((b or {}).get("text", "")))
        for col in sp.get("columns") or []:
            if isinstance(col, dict):
                body.append(str(col.get("heading") or "") + ": " + "; ".join(
                    x if isinstance(x, str) else str(x.get("text", "")) for x in (col.get("bullets") or [])))
        if sp.get("metrics"):
            body.append(" | ".join(f"{m.get('value')} {m.get('label')}" for m in sp["metrics"] if isinstance(m, dict)))
        if body:
            tb = slide.shapes.add_textbox(Inches(0.6), Inches(1.3), Inches(8.9), Inches(4.8))
            tf = tb.text_frame; tf.word_wrap = True
            for i, line in enumerate(body):
                p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                p.text = line
                for r in p.runs:
                    r.font.size = Pt(14)
        fig = sp.get("figure") or ((sp.get("figures") or [None])[0] if isinstance(sp.get("figures"), list) and sp.get("figures") else None)
        if isinstance(fig, dict) and fig.get("path") and os.path.exists(fig["path"]):
            # deliberately stretch to a fixed box (no aspect preservation)
            slide.shapes.add_picture(fig["path"], Inches(0.7), Inches(2.0), Inches(7.2), Inches(3.2))
            if fig.get("caption"):
                cb = slide.shapes.add_textbox(Inches(0.7), Inches(5.35), Inches(8.6), Inches(0.5))
                cb.text_frame.text = str(fig["caption"])
        tab = sp.get("table")
        if isinstance(tab, dict) and tab.get("columns"):
            cols = tab.get("columns") or []
            rows = tab.get("rows") or []
            shape = slide.shapes.add_table(len(rows) + 1, len(cols), Inches(0.6), Inches(1.4), Inches(8.8), Inches(3.8))
            table = shape.table
            for ci, c in enumerate(cols):
                table.cell(0, ci).text = str(c)
            for ri, row in enumerate(rows):
                for ci, c in enumerate(row[:len(cols)]):
                    table.cell(ri + 1, ci).text = str(c)
                    for p in table.cell(ri + 1, ci).text_frame.paragraphs:
                        for r in p.runs:
                            r.font.size = Pt(11)
        ch = sp.get("chart")
        if isinstance(ch, dict) and ch.get("series"):
            from pptx.chart.data import CategoryChartData
            from pptx.enum.chart import XL_CHART_TYPE
            cd = CategoryChartData()
            cats = ch.get("categories") or []
            if cats:
                cd.categories = [str(x) for x in cats]
            for s in ch["series"]:
                cd.add_series(str(s.get("name") or "Series"), [float(v) for v in (s.get("values") or [])])
            slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.5), Inches(8.6), Inches(4.2), cd)
        # no speaker notes, no footer, no template placeholders: this is the point of the baseline
    prs.save(out_path)


def _slide_issue_counts(arep: dict) -> dict:
    by_slide = {}
    for i in arep.get("issues", []):
        s = i.get("slide")
        if s:
            by_slide[s] = by_slide.get(s, 0) + 1
    return by_slide


def _aspect_errors(pptx_path: str):
    """Max relative aspect error of pictures vs their source image (independent of audit)."""
    from pptx import Presentation
    from PIL import Image
    if not os.path.exists(pptx_path):
        return None
    prs = Presentation(pptx_path)
    worst = 0.0
    for slide in prs.slides:
        for sh in slide.shapes:
            try:
                if hasattr(sh, "image") and sh.width and sh.height:
                    im = sh.image
                    # python-pptx Image has size (px)
                    iw, ih = im.size
                    if not iw or not ih:
                        continue
                    disp = (sh.width / sh.height) / (iw / ih)
                    worst = max(worst, abs(disp - 1.0) * 100.0)
            except Exception:
                pass
    return round(worst, 2)


def run_benchmark(work_dir: str, quick: bool = False) -> dict:
    t0 = time.time()
    work = ensure_dir(os.path.abspath(work_dir))
    inp = ensure_dir(os.path.join(work, "input"))
    wdir = ensure_dir(os.path.join(work, "work"))
    template = os.path.join(inp, "synthetic_template.pptx")
    fig = os.path.join(inp, "figure_1.png")
    chart_fig = os.path.join(inp, "figure_2.png")
    selftest._make_template(template)
    selftest._make_figure(fig)
    selftest._make_chart_figure(chart_fig)
    plan_path = os.path.join(wdir, "deck_plan.json")
    plan = selftest._make_plan(template, fig, chart_fig, plan_path)
    plan["meta"]["slide_count_target"] = len(plan["slides"])
    write_json(plan_path, plan)
    src_manifest = selftest._make_source(work)
    case_path = selftest._make_case(work)
    out_dir = ensure_dir(os.path.join(work, "out"))

    # baseline
    base_pptx = os.path.join(wdir, "baseline.pptx")
    t_b = time.time(); _make_baseline(template, plan, base_pptx); base_build_s = round(time.time() - t_b, 2)
    base_audit = audit.audit_deck(base_pptx, template, plan_path, src_manifest, wdir)
    # pgdeck
    pg_pptx = os.path.join(wdir, "deck.pptx")
    t_p = time.time(); pg_brep = build.build_deck(plan_path, template, pg_pptx, wdir); pg_build_s = round(time.time() - t_p, 2)
    pg_audit = audit.audit_deck(pg_pptx, template, plan_path, src_manifest, wdir)

    mock_ok = False
    base_render = pg_render = None
    if not quick:
        try:
            import matplotlib  # noqa: F401
            mock = os.path.join(wdir, "mock_render.py")
            with open(mock, "w", encoding="utf-8") as f:
                f.write(selftest.MOCK_RENDERER)
            rcmd = f'"{sys.executable}" -B "{mock}" {{in}} {{out}}'
            base_pdf = os.path.join(work, "baseline.pdf"); base_prev = os.path.join(work, "baseline_previews")
            pg_pdf = os.path.join(work, "deck.pdf"); pg_prev = os.path.join(work, "deck_previews")
            base_render = render_mod.render_deck(base_pptx, base_pdf, base_prev, work, renderer_cmd=rcmd)
            pg_render = render_mod.render_deck(pg_pptx, pg_pdf, pg_prev, work, renderer_cmd=rcmd)
            mock_ok = True
        except Exception as e:
            mock_ok = False
            base_render = pg_render = {"status": "unavailable", "error": str(e)}

    def metrics(brep, arep, rrep, build_s, pptx_path):
        comp = arep.get("template_compliance", {})
        ev = arep.get("evidence", {})
        rsum = (rrep or {}).get("summary") or {}
        return {
            "build_s": build_s,
            "audit_overall": arep.get("overall"),
            "audit_counts": arep.get("counts", {}),
            "rework_pages": len(_slide_issue_counts(arep)),
            "layout_usage": comp.get("layout_usage"),
            "placeholder_inheritance_pct": comp.get("placeholder_inheritance_pct"),
            "table_placeholder_linked": comp.get("table_placeholder_linked"),
            "chart_placeholder_linked": comp.get("chart_placeholder_linked"),
            "image_aspect_error_max_pct": _aspect_errors(pptx_path),
            "evidence_anchors_verified": ev.get("anchors_verified"),
            "evidence_anchors_total": ev.get("anchors_total"),
            "numeric_tokens_checked": ev.get("numeric_tokens_checked"),
            "numeric_tokens_unmatched": ev.get("numeric_tokens_unmatched"),
            "render_status": (rrep or {}).get("status"),
            "render_pages": (rrep or {}).get("pages"),
            "min_text_coverage": rsum.get("min_text_coverage"),
            "pdf_valid": bool(rsum.get("pdf_valid")) if rrep else False,
        }

    base_m = metrics(None, base_audit, base_render, base_build_s, base_pptx)
    pg_m = metrics(pg_brep, pg_audit, pg_render, pg_build_s, pg_pptx)
    # Small ablation matrix: inject one fault at a time and verify the corresponding audit check fires.
    ablation = []
    try:
        import copy as _copy
        from pptx import Presentation
        bad_pptx = os.path.join(wdir, "ablation_stretched.pptx")
        aprs = Presentation(pg_pptx)
        for sl in aprs.slides:
            done = False
            for sh in sl.shapes:
                if hasattr(sh, "image") and sh.width:
                    sh.width = int(sh.width * 1.35)
                    done = True
                    break
            if done:
                break
        aprs.save(bad_pptx)
        a1 = audit.audit_deck(bad_pptx, template, plan_path, src_manifest, wdir)
        ablation.append({"check": "image_distorted", "detected": any(i["code"] == "image_distorted" for i in a1.get("issues", []))})
    except Exception as e:
        ablation.append({"check": "image_distorted", "detected": False, "note": str(e)})
    try:
        from .util import write_json as _wj
        cplan = _copy.deepcopy(plan)
        for sl in cplan.get("slides", []):
            if isinstance(sl.get("chart"), dict) and sl["chart"].get("series"):
                sl["chart"]["series"][0]["values"] = [991, 992, 993, 994]
        cpp = os.path.join(wdir, "ablation_chart_plan.json")
        _wj(cpp, cplan)
        a2 = audit.audit_deck(pg_pptx, template, cpp, src_manifest, wdir)
        ablation.append({"check": "chart_data_mismatch", "detected": any(i["code"] == "chart_data_mismatch" for i in a2.get("issues", []))})
        dplan = _copy.deepcopy(plan)
        dplan["_draft"] = True
        dpp = os.path.join(wdir, "ablation_draft_plan.json")
        _wj(dpp, dplan)
        a3 = audit.audit_deck(pg_pptx, template, dpp, src_manifest, wdir)
        ablation.append({"check": "plan_is_draft", "detected": any(i["code"] == "plan_is_draft" for i in a3.get("issues", []))})
        npptx = os.path.join(wdir, "ablation_no_notes.pptx")
        nprs = Presentation(pg_pptx)
        for sl in nprs.slides:
            try:
                if sl.has_notes_slide:
                    sl.notes_slide.notes_text_frame.text = ""
            except Exception:
                pass
        nprs.save(npptx)
        a4 = audit.audit_deck(npptx, template, plan_path, src_manifest, wdir)
        ablation.append({"check": "notes_missing", "detected": any(i["code"] == "notes_missing" for i in a4.get("issues", []))})
    except Exception as e:
        ablation.append({"check": "ablation_setup", "detected": False, "note": str(e)})
    rep = {
        "schema_version": "pgdeck-benchmark/1.0",
        "generated_at": now_iso(),
        "synthetic": True,
        "disclaimer": ("Synthetic local comparison only (naive python-pptx baseline vs pgdeck on the same generated template/plan/source). "
                       "It is NOT a platform score, NOT the official fixed cases, and NOT a substitute for the organizer's comparison."),
        "template": template,
        "plan": plan_path,
        "baseline": base_m,
        "pgdeck": pg_m,
        "ablation": ablation,
        "delta": {
            "audit_fails_reduction": (base_m["audit_counts"].get("fail", 0) or 0) - (pg_m["audit_counts"].get("fail", 0) or 0),
            "audit_warns_reduction": (base_m["audit_counts"].get("warn", 0) or 0) - (pg_m["audit_counts"].get("warn", 0) or 0),
            "rework_pages_reduction": base_m["rework_pages"] - pg_m["rework_pages"],
            "placeholder_inheritance_gain_pct": round((pg_m["placeholder_inheritance_pct"] or 0) - (base_m["placeholder_inheritance_pct"] or 0), 2),
            "image_aspect_error_reduction_pct": round((base_m["image_aspect_error_max_pct"] or 0) - (pg_m["image_aspect_error_max_pct"] or 0), 2),
        },
        "mock_render": mock_ok,
        "elapsed_s": round(time.time() - t0, 2),
        "ok": bool(pg_audit.get("overall") != "fail" and (pg_audit.get("counts", {}).get("fail", 0) == 0)),
    }
    write_json(os.path.join(work, "benchmark.json"), rep)
    md = ["# Synthetic baseline vs pgdeck benchmark", "",
          f"> {rep['disclaimer']}", "",
          "| metric | naive baseline | pgdeck |", "|---|---|---|"]
    for k in ("audit_overall", "rework_pages", "placeholder_inheritance_pct", "table_placeholder_linked",
              "chart_placeholder_linked", "image_aspect_error_max_pct", "evidence_anchors_verified",
              "numeric_tokens_unmatched", "render_status", "min_text_coverage", "build_s"):
        md.append(f"| {k} | {base_m.get(k)} | {pg_m.get(k)} |")
    md += ["", "**Audit counts (baseline):** " + str(base_m.get("audit_counts")) + "  ",
           "**Audit counts (pgdeck):** " + str(pg_m.get("audit_counts")) + "  ",
           "**Delta:** " + str(rep["delta"]) + "  ",
           "**Ablation (one injected fault at a time):** " + "; ".join(
               f"{x.get('check')}={'detected' if x.get('detected') else 'MISSED'}" for x in ablation), ""]
    with open(os.path.join(work, "benchmark.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(md) + "\n")
    rep["report_json"] = os.path.join(work, "benchmark.json")
    rep["report_md"] = os.path.join(work, "benchmark.md")
    return rep
