"""Synthetic end-to-end self-test for pgdeck.

Generates a tiny template, source with page markers, figure, and plans entirely
inside the given work directory; runs build -> audit -> render (mock if possible)
-> finalize -> verify-output, plus fault-injection and inplace-fix checks.
No external data or network is used. All technical claims are produced here.
"""
from __future__ import annotations

import copy
import json
import os
import re
import sys
import time
from typing import Any

from . import audit, build, draft, finalize, ooxml, plan as plan_mod, render as render_mod, textfit
from .util import ensure_dir, now_iso, read_json, write_json

MOCK_RENDERER = r'''
import os, sys
from pptx import Presentation
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages
from matplotlib import font_manager as fm

def pick_font():
    for name in ("Microsoft YaHei", "SimHei", "Noto Sans CJK SC", "Noto Sans CJK JP", "WenQuanYi Zen Hei", "DejaVu Sans"):
        try:
            p = fm.findfont(fm.FontProperties(family=name), fallback_to_default=False)
            if p and os.path.exists(p):
                return p
        except Exception:
            continue
    return None

def main():
    pptx, out = sys.argv[1], sys.argv[2]
    prs = Presentation(pptx)
    fp = pick_font()
    prop = fm.FontProperties(fname=fp) if fp else None
    with PdfPages(out) as pdf:
        for i, slide in enumerate(prs.slides, start=1):
            fig = plt.figure(figsize=(13.333, 7.5), dpi=80)
            ax = fig.add_axes([0, 0, 1, 1]); ax.axis("off")
            y = 0.94
            for sh in slide.shapes:
                txt = ""
                try:
                    if sh.has_text_frame and sh.text_frame.text.strip():
                        txt = sh.text_frame.text
                except Exception:
                    pass
                try:
                    if sh.has_table:
                        txt = "\n".join(" | ".join(c.text for c in row.cells) for row in sh.table.rows)
                except Exception:
                    pass
                try:
                    if sh.has_chart:
                        ch = sh.chart
                        parts = []
                        if ch.has_title:
                            parts.append(ch.chart_title.text_frame.text)
                        for plot in ch.plots:
                            parts.append(" ".join(str(c) for c in plot.categories))
                            for s in plot.series:
                                parts.append(str(s.name) + " " + " ".join(str(v) for v in s.values))
                        txt = "\n".join(parts)
                except Exception:
                    pass
                if not txt.strip():
                    continue
                for line in txt.splitlines():
                    if not line.strip():
                        continue
                    ax.text(0.04, y, line[:160], fontsize=13, va="top", ha="left", fontproperties=prop)
                    y -= 0.072
                    if y < 0.05:
                        break
                if y < 0.05:
                    break
            fig.savefig(pdf, format="pdf")
            plt.close(fig)

if __name__ == "__main__":
    main()
'''


def _make_template(path: str):
    from pptx import Presentation
    from pptx.util import Inches
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    # add one existing sample slide so clear-template-slides is exercised
    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.title.text = "Template sample"
    prs.save(path)


def _layout_names(path: str):
    from pptx import Presentation
    prs = Presentation(path)
    return [l.name for l in prs.slide_layouts]


def _pick_layout(path: str, *cands):
    from pptx import Presentation
    prs = Presentation(path)
    names = [l.name for l in prs.slide_layouts]
    for c in cands:
        for n in names:
            if c.lower() in n.lower():
                return n
    return names[0]


def _make_figure(path: str):
    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        fig, ax = plt.subplots(figsize=(6.0, 4.0), dpi=200)
        ax.bar(["Control", "Treated"], [62, 78], color=["#8FAADC", "#2E75B6"])
        ax.set_ylabel("Response (%)")
        ax.set_title("Synthetic response")
        fig.tight_layout()
        fig.savefig(path, dpi=200)
        plt.close(fig)
    except Exception:
        from PIL import Image, ImageDraw
        im = Image.new("RGB", (1200, 800), "white")
        d = ImageDraw.Draw(im)
        d.rectangle([120, 180, 360, 640], fill="#8FAADC")
        d.rectangle([480, 120, 720, 640], fill="#2E75B6")
        im.save(path)


def _make_chart_figure(path: str):
    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        fig, ax = plt.subplots(figsize=(6.0, 4.0), dpi=200)
        ax.plot([1, 2, 3, 4], [12.5, 14.0, 15.5, 16.2], marker="o", color="#2E75B6")
        ax.set_xlabel("Day"); ax.set_ylabel("Score")
        fig.tight_layout(); fig.savefig(path, dpi=200); plt.close(fig)
    except Exception:
        _make_figure(path)


def _make_plan(template_path: str, fig_path: str, chart_fig: str, plan_path: str):
    l_cover = _pick_layout(template_path, "Title Slide", "Title")
    l_content = _pick_layout(template_path, "Title and Content", "Content")
    l_fig = _pick_layout(template_path, "Title and Content", "Content")
    l_two = _pick_layout(template_path, "Two Content", "Title and Content")
    slides = [
        {
            "id": "S01", "kind": "cover", "layout_name": l_cover,
            "title": "Synthetic study of response dynamics",
            "subtitle": "A controlled template-faithfulness self-test",
            "author": "pgdeck selftest", "affiliation": "Local synthetic run", "date": None,
            "notes": "This cover exists only inside the synthetic self-test.",
            "evidence": [{"anchor": "p.1", "claim": "title", "type": "text"}],
        },
        {
            "id": "S02", "kind": "claim", "layout_name": l_content,
            "title": "Response improved after treatment",
            "bullets": [
                {"text": "Treated response reached 78% at day 14", "level": 0},
                {"text": "Accuracy improved by 12.5% over the baseline", "level": 0},
                {"text": "Effect persisted through day 28", "level": 1},
            ],
            "notes": "State the headline number (78%) and the relative gain (12.5%).",
            "evidence": [
                {"anchor": "p.1", "claim": "response and accuracy numbers", "type": "text",
                 "quote": "Accuracy improved by 12.5% over the baseline."},
            ],
        },
        {
            "id": "S03", "kind": "figure", "layout_name": l_fig,
            "title": "Treated group shows higher response",
            "figure": {"path": fig_path, "mode": "contain",
                       "caption": "Figure 1. Response rises to 78% at day 14.",
                       "source_ref": "p.1, Figure 1", "alt": "Bar chart comparing control 62% and treated 78%"},
            "notes": "Walk through control vs treated bars.",
            "evidence": [{"anchor": "p.1, Figure 1", "claim": "bar values", "type": "figure"}],
        },
        {
            "id": "S04", "kind": "table", "layout_name": l_content,
            "title": "Summary metrics across groups",
            "table": {
                "columns": ["Group", "Day 14 response", "Gain"],
                "rows": [["Control", "62%", "baseline"], ["Treated", "78%", "+12.5%"], ["Follow-up", "76%", "+11.0%"]],
                "caption": "Table 1. Group-level response at day 14.", "source_ref": "p.2, Table 1",
                "alt": "Table of group responses at day 14",
            },
            "derived_numbers": ["76%", "+11.0%"],
            "notes": "Compare the table rows with the figure.",
            "evidence": [{"anchor": "p.2, Table 1", "claim": "group table", "type": "table"}],
        },
        {
            "id": "S05", "kind": "chart", "layout_name": l_content,
            "title": "Score improves monotonically",
            "chart": {
                "type": "column", "title": "Score by day",
                "categories": ["Day 7", "Day 14", "Day 21", "Day 28"],
                "series": [{"name": "Score", "values": [12.5, 14.0, 15.5, 16.2]}],
                "caption": "Figure 2. Ablation score by day.", "source_ref": "p.2, Figure 2",
            },
            "notes": "Mention the monotonic trend.",
            "evidence": [{"anchor": "p.2, Figure 2", "claim": "trend", "type": "figure"}],
        },
        {
            "id": "S06", "kind": "conclusion", "layout_name": l_two,
            "title": "Limitations and next steps",
            "columns": [
                {"heading": "Limitations", "bullets": ["Single synthetic dataset", "No external cohort"]},
                {"heading": "Next steps", "bullets": ["Replicate in an independent cohort", "Report uncertainty intervals"]},
            ],
            "notes": "Acknowledge the synthetic nature.",
            "evidence": [{"anchor": "p.2", "claim": "limitations", "type": "text"}],
        },
    ]
    plan = {
        "schema_version": "1.0",
        "case_id": "synthetic-selftest-001",
        "meta": {"title": "Synthetic study of response dynamics", "subtitle": "Self-test",
                 "language": "en", "duration_min": 6, "slide_count_target": len(slides),
                 "footer": "pgdeck selftest (synthetic)", "page_numbers": True},
        "slides": slides,
    }
    write_json(plan_path, plan)
    return plan


def _make_source(work: str):
    src_dir = ensure_dir(os.path.join(work, "source"))
    text_path = os.path.join(src_dir, "source_text.md")
    text = (
        "<!-- page: 1 -->\n"
        "Synthetic study of response dynamics\n"
        "Figure 1. Response rises to 78% at day 14.\n"
        "Accuracy improved by 12.5% over the baseline.\n"
        "Treated response reached 78% at day 14 and persisted through day 28.\n"
        "<!-- page: 2 -->\n"
        "Table 1. Group-level response at day 14 (Control 62%, Treated 78%).\n"
        "Figure 2. Ablation score by day (12.5, 14.0, 15.5, 16.2).\n"
        "Limitations: single synthetic dataset, no external cohort.\n"
    )
    with open(text_path, "w", encoding="utf-8") as f:
        f.write(text)
    manifest = {
        "schema_version": "pgdeck-source/1.1-selftest",
        "input_dir": src_dir,
        "source_text_md": text_path,
        "files": [],
        "documents": [{"rel": "synthetic_paper.md", "pages": 2, "kind": "md", "sha256": "selftest"}],
        "figures": [
            {"source": "synthetic_paper.md", "label": "Figure", "kind": "figure", "number": "1", "page": 1,
             "text": "Figure 1. Response rises to 78% at day 14."},
            {"source": "synthetic_paper.md", "label": "Figure", "kind": "figure", "number": "2", "page": 2,
             "text": "Figure 2. Ablation score by day (12.5, 14.0, 15.5, 16.2)."},
        ],
        "tables": [
            {"source": "synthetic_paper.md", "label": "Table", "kind": "table", "number": "1", "page": 2,
             "text": "Table 1. Group-level response at day 14 (Control 62%, Treated 78%)."},
        ],
        "images": [], "figure_assets": [], "warnings": [],
    }
    mpath = os.path.join(src_dir, "source_manifest.json")
    write_json(mpath, manifest)
    return mpath


def _make_case(work: str):
    case = {
        "case_id": "synthetic-selftest-001",
        "output_contract": {
            "case_id": "<case_id>",
            "status": "<status>",
            "summary": "<summary>",
            "deck_path": "<path to deck.pptx>",
            "artifacts": {
                "presentation": "output/deck.pptx",
                "evidence_map": "output/page_evidence_map.json",
                "speaker_notes": "output/speaker_notes.md",
                "audit_report": "<path to audit report>",
                "template_report": "output/template_report.json",
            },
            "checks": {"render_status": "<render status>", "slide_count_target": "<slide_count_target>",
                       "plain_field": "kept-as-is"},
            "limitations": [],
        },
    }
    p = os.path.join(work, "case.json")
    write_json(p, case)
    return p


def _distort_and_break(pptx_in: str, pptx_out: str):
    """Fault injection: negative body font + missing font, distorted picture, missing notes."""
    from pptx import Presentation
    from pptx.util import Pt
    from pptx.oxml.ns import qn
    prs = Presentation(pptx_in)
    for si, slide in enumerate(prs.slides, start=1):
        if si == 2:
            for sh in slide.shapes:
                if sh.has_text_frame and sh.text_frame.text.strip() and not sh.is_placeholder:
                    for p in sh.text_frame.paragraphs:
                        for r in p.runs:
                            r.font.size = Pt(7)
                            rPr = r._r.get_or_add_rPr()
                            for tag in ("a:latin", "a:ea"):
                                el = rPr.find(qn(tag))
                                if el is None:
                                    el = rPr.makeelement(qn(tag), {})
                                    rPr.append(el)
                                el.set("typeface", "MissingFontXYZ")
        if si == 2:
            try:
                slide.notes_slide.notes_text_frame.text = ""
            except Exception:
                pass
            # title size outlier vs other slides sharing the same layout
            for sh in slide.shapes:
                if sh.is_placeholder:
                    try:
                        if sh.placeholder_format.type is not None and "TITLE" in str(sh.placeholder_format.type).upper():
                            for p in sh.text_frame.paragraphs:
                                for r in p.runs:
                                    r.font.size = Pt(24)
                    except Exception:
                        pass
        # squeeze table row heights so in-place table fitting has work to do
        for sh in slide.shapes:
            try:
                if sh.has_table:
                    for row in sh.table.rows:
                        row.height = int(0.22 * 914400)
                    sh.height = int(0.22 * 914400 * len(sh.table.rows))
            except Exception:
                pass
        if si >= 3:
            for sh in slide.shapes:
                if hasattr(sh, "image"):
                    sh.width = int(sh.width * 1.6)
                    break
    prs.save(pptx_out)


def run_selftest(work_dir: str, keep: bool = False, quick: bool = False, full: bool = False) -> dict:
    t0 = time.time()
    work = ensure_dir(os.path.abspath(work_dir))
    checks = []

    def check(name, ok, detail=""):
        checks.append({"name": name, "ok": bool(ok), "detail": str(detail)[:400]})

    try:
        from pptx import Presentation  # noqa: F401
    except Exception as e:
        return {"ok": False, "checks": [{"name": "python-pptx available", "ok": False, "detail": str(e)}],
                "elapsed_s": round(time.time() - t0, 2), "synthetic": True}

    input_dir = ensure_dir(os.path.join(work, "input"))
    wdir = ensure_dir(os.path.join(work, "work"))
    out_dir = ensure_dir(os.path.join(work, "out"))
    out_list = ensure_dir(os.path.join(work, "out_list"))
    inplace_dir = ensure_dir(os.path.join(work, "inplace"))

    template = os.path.join(input_dir, "synthetic_template.pptx")
    fig = os.path.join(input_dir, "figure_1.png")
    chart_fig = os.path.join(input_dir, "figure_2.png")
    _make_template(template)
    _make_figure(fig)
    _make_chart_figure(chart_fig)
    check("synthetic template + figures generated", os.path.exists(template) and os.path.exists(fig), template)

    plan_path = os.path.join(wdir, "deck_plan.json")
    plan = _make_plan(template, fig, chart_fig, plan_path)
    src_manifest = _make_source(work)
    case_path = _make_case(work)

    vrep = plan_mod.validate_plan(plan, template_report=ooxml.inspect_template(template), plan_path=plan_path)
    check("validate-plan accepts good plan", vrep["ok"], f"errors={vrep['errors'][:3]}")
    bad = copy.deepcopy(plan)
    bad["meta"]["slide_count_target"] = 9
    bad["slides"][2]["figure"]["path"] = "missing_figure.png"
    bad["slides"][0]["layout_name"] = "No Such Layout"
    bad["slides"][3]["table"]["rows"][0] = ["only-one"]
    vbad = plan_mod.validate_plan(bad, template_report=ooxml.inspect_template(template), plan_path=plan_path)
    check("validate-plan rejects broken plan", (not vbad["ok"]) and len(vbad["errors"]) >= 3,
          f"errors={len(vbad['errors'])}")

    tpl_rep = ooxml.inspect_template(template)
    write_json(os.path.join(wdir, "template_report.json"), tpl_rep)
    with open(os.path.join(wdir, "template_brief.md"), "w", encoding="utf-8") as f:
        f.write(ooxml.template_brief_markdown(tpl_rep))

    pptx = os.path.join(wdir, "deck.pptx")
    b_rep = build.build_deck(plan_path, template, pptx, wdir)
    check("build produces target slide count", b_rep["slide_count"] == plan["meta"]["slide_count_target"],
          f"slides={b_rep['slide_count']}")
    check("build reopens deck", bool(b_rep["reopen_check"].get("ok")), b_rep["reopen_check"])
    check("table/chart placeholder-linked", b_rep["summary"].get("placeholder_linked_exhibits", 0) >= 2,
          b_rep["summary"])
    # inspect XML for p:ph on graphicFrames
    gph = 0
    try:
        prs = Presentation(pptx)
        for slide in prs.slides:
            for sh in slide.shapes:
                xml = ooxml.etree.tostring(sh._element, encoding="unicode")
                if "graphicFrame" in xml and ("<p:ph " in xml or "<p:ph/>" in xml):
                    gph += 1
    except Exception:
        pass
    check("graphicFrame carries p:ph in OOXML", gph >= 2, f"graphicFrame placeholders={gph}")

    a_rep = audit.audit_deck(pptx, template, plan_path, src_manifest, wdir)
    check("audit passes built deck (0 fail)", a_rep["counts"]["fail"] == 0,
          f"counts={a_rep['counts']} issues={[i['code'] for i in a_rep['issues']][:6]}")
    ev = a_rep["evidence"]
    check("evidence anchors all verified", ev["anchors_total"] > 0 and ev["anchors_verified"] == ev["anchors_total"], ev)
    check("page-scoped evidence checks active", bool(ev.get("page_scoped_checks")) and ev.get("source_pages_parsed", 0) == 2, ev)
    check("audit counts table/chart placeholders",
          a_rep["template_compliance"].get("table_placeholder_linked", 0) >= 1
          and a_rep["template_compliance"].get("chart_placeholder_linked", 0) >= 1,
          {k: a_rep["template_compliance"].get(k) for k in ("table_placeholder_linked", "chart_placeholder_linked")})

    # render: mock renderer via matplotlib when available
    r_rep = None
    if not quick:
        mock = os.path.join(wdir, "mock_render.py")
        with open(mock, "w", encoding="utf-8") as f:
            f.write(MOCK_RENDERER)
        try:
            import matplotlib  # noqa: F401
            has_mpl = True
        except Exception:
            has_mpl = False
        if has_mpl:
            pdf = os.path.join(wdir, "deck.pdf")
            previews = os.path.join(wdir, "previews")
            rcmd = f'"{sys.executable}" "{mock}" {{in}} {{out}}'
            r_rep = render_mod.render_deck(pptx, pdf, previews, wdir, renderer_cmd=rcmd, mock_preview=True)
            check("mock render produces valid pdf + previews",
                  r_rep["status"] in ("ok", "warn") and r_rep.get("pages") == b_rep["slide_count"]
                  and (r_rep.get("previews") or {}).get("count") == b_rep["slide_count"],
                  f"status={r_rep['status']} pages={r_rep.get('pages')} previews={(r_rep.get('previews') or {}).get('count')} "
                  f"issues={[i['code'] for i in r_rep.get('issues', [])][:5]}")
        else:
            check("mock render skipped (matplotlib unavailable)", True, "render assertions skipped")
    else:
        check("render check skipped (--quick)", True, "quick mode")

    # finalize with nested dict contract
    res = finalize.finalize(case_path, plan_path, pptx,
                            os.path.join(wdir, "deck.pdf") if os.path.exists(os.path.join(wdir, "deck.pdf")) else None,
                            os.path.join(wdir, "previews") if os.path.isdir(os.path.join(wdir, "previews")) else None,
                            wdir, out_dir)
    cf = res.get("contract_fill") or {}
    check("nested contract placeholders filled", cf.get("fields_filled", 0) >= 4 and not cf.get("unresolved"),
          {"filled": cf.get("fields_filled"), "unresolved": cf.get("unresolved"), "paths": cf.get("filled_paths")})
    check("nested contract values mapped", res.get("checks", {}).get("slide_count_target") == b_rep["slide_count"]
          and str(res.get("deck_path", "")).endswith("deck.pptx")
          and res.get("checks", {}).get("plain_field") == "kept-as-is"
          and res.get("artifacts", {}).get("audit_report") in (None, "audit_report.json"),
          {"deck_path": res.get("deck_path"), "checks": res.get("checks"), "artifacts": res.get("artifacts")})
    ver = finalize.verify_output(out_dir, case_path)
    check("verify-output passes nested contract", ver["ok"], f"failures={ver['failures']} warnings={ver['warnings'][:4]}")

    # list-type contract
    case_list = os.path.join(work, "case_list.json")
    write_json(case_list, {"case_id": "synthetic-selftest-list",
                           "output_contract": ["output/deck.pptx", "output/page_evidence_map.md", "status", "limitations"]})
    finalize.finalize(case_list, plan_path, pptx, None, None, wdir, out_list)
    ver_list = finalize.verify_output(out_list, case_list)
    check("list-type contract satisfied", ver_list["ok"], f"failures={ver_list['failures']}")

    # inplace: defective deck
    defective = os.path.join(inplace_dir, "defective.pptx")
    fixed = os.path.join(inplace_dir, "fixed.pptx")
    _distort_and_break(pptx, defective)
    a_def = audit.audit_deck(defective, template, plan_path, src_manifest, inplace_dir)
    codes = {i["code"] for i in a_def["issues"]}
    check("fault injection detected by audit",
          a_def["counts"]["fail"] > 0 and ({"body_too_small", "text_overflow", "image_distorted", "notes_missing", "placeholder_geometry_override"} & codes) != set(),
          f"fails={a_def['counts']['fail']} codes={sorted(codes)[:10]}")
    ip_rep = build.inplace_fix(defective, fixed, template, None, inplace_dir)
    a_fix = audit.audit_deck(fixed, template, None, src_manifest, inplace_dir)
    kinds = {c["kind"] for c in ip_rep.get("change_log", [])}
    check("inplace changes applied", bool(kinds & {"font_fallback_to_theme", "grow_text_to_readable", "normalize_title_size", "fix_picture_aspect", "resize_table_rows"}), sorted(kinds))
    check("inplace fixed deck has 0 audit fails", a_fix["counts"]["fail"] == 0,
          f"fails={a_fix['counts']['fail']} codes={sorted({i['code'] for i in a_fix['issues'] if i['level'] == 'fail'})}")

    # overlap detection synthetic slide
    overlap_ok = False
    try:
        prs = Presentation(pptx)
        slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
        from pptx.util import Inches
        tb1 = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
        tb1.text_frame.text = "Overlapping text box one"
        tb2 = slide.shapes.add_textbox(Inches(3), Inches(1.2), Inches(4), Inches(1))
        tb2.text_frame.text = "Overlapping text box two"
        ov_path = os.path.join(inplace_dir, "overlap.pptx")
        prs.save(ov_path)
        a_ov = audit.audit_deck(ov_path, None, None, None, inplace_dir)
        overlap_ok = any(i["code"] == "shape_overlap" for i in a_ov["issues"])
    except Exception as e:
        check("overlap fixture error", True, str(e))
    check("shape_overlap warning detected", overlap_ok, "")

    # ---------- optional extended checks (--full) ----------
    if full:
        from . import draft as draft_mod
        try:
            lint = draft_mod.template_lint(tpl_rep)
            check("template-lint runs on synthetic template", "issues" in lint and lint.get("stats", {}).get("layouts", 0) >= 1,
                  f"issues={len(lint.get('issues', []))}")
        except Exception as e:
            check("template-lint runs on synthetic template", False, str(e))
        try:
            fw = os.path.join(work, "full_work")
            ensure_dir(fw)
            draft_plan = os.path.join(fw, "draft_plan.json")
            src_man_obj = read_json(src_manifest)
            dr = draft_mod.draft_plan(input_dir, draft_plan, fw, manifest=src_man_obj,
                                      template_path=template, case_path=case_path)
            vd = plan_mod.validate_plan(read_json(draft_plan), template_report=tpl_rep, plan_path=draft_plan)
            check("draft-plan generates a valid plan", os.path.exists(draft_plan) and vd["ok"] and dr.get("slides", 0) >= 3,
                  f"errors={vd['errors'][:3]}")
        except Exception as e:
            check("draft-plan generates a valid plan", False, str(e))
        try:
            # multi-figure grid build
            mp = copy.deepcopy(plan)
            mp["slides"][2].pop("figure", None)
            mp["slides"][2]["figures"] = [
                {"path": fig, "caption": "Figure 1. Response rises to 78% at day 14.", "source_ref": "p.1, Figure 1", "alt": "bar"},
                {"path": chart_fig, "caption": "Figure 2. Ablation score by day.", "source_ref": "p.2, Figure 2", "alt": "line"},
            ]
            mp["slides"][2]["figure_grid"] = [2, 1]
            mp_path = os.path.join(fw, "multi_plan.json")
            write_json(mp_path, mp)
            mb = build.build_deck(mp_path, template, os.path.join(fw, "multi.pptx"), fw)
            figs = mb["slides"][2]["fills"].get("figures", {})
            check("multi-figure grid places 2+ figures", (figs.get("grid") or {}).get("count") == 2
                  and len([p for p in figs.get("placements", []) if p.get("path")]) == 2, figs.get("grid"))
        except Exception as e:
            check("multi-figure grid places 2+ figures", False, str(e))
        try:
            # unrenderable vector figure is skipped gracefully, not fatal
            svgp = os.path.join(input_dir, "vector_unrenderable.svg")
            with open(svgp, "w", encoding="utf-8") as f:
                f.write('<svg xmlns="http://www.w3.org/2000/svg" width="100" height="80"><rect width="100" height="80" fill="#2E75B6"/></svg>')
            vp = copy.deepcopy(plan)
            vp["slides"][2]["figure"]["path"] = svgp
            vpp = os.path.join(fw, "vector_plan.json")
            write_json(vpp, vp)
            vb = build.build_deck(vpp, template, os.path.join(fw, "vector.pptx"), fw)
            warns = " ".join(vb["slides"][2].get("warnings", []))
            check("vector figure without converter degrades gracefully",
                  os.path.exists(os.path.join(fw, "vector.pptx")) and ("vector figure" in warns or not any(
                      c["kind"] == "figure" for c in vb["change_log"])), warns[:120])
        except Exception as e:
            check("vector figure without converter degrades gracefully", False, str(e))
        try:
            # chart data mismatch is flagged by audit
            cplan = copy.deepcopy(plan)
            cplan["slides"][4]["chart"]["series"][0]["values"] = [991, 992, 993, 994]
            cpp = os.path.join(fw, "chart_mismatch_plan.json")
            write_json(cpp, cplan)
            build.build_deck(cpp, template, os.path.join(fw, "chart_mismatch.pptx"), fw)
            ca = audit.audit_deck(os.path.join(fw, "chart_mismatch.pptx"), template, cpp, src_manifest, fw)
            check("chart_data_mismatch detected", any(i["code"] == "chart_data_mismatch" for i in ca["issues"]),
                  sorted({i["code"] for i in ca["issues"]}))
        except Exception as e:
            check("chart_data_mismatch detected", False, str(e))
        try:
            # Chinese keys + nested list-of-dict + absolute /app/output path contract
            ccase = os.path.join(fw, "case_cn.json")
            write_json(ccase, {"case_id": "synthetic-cn-001", "output_contract": {
                "案例编号": "<case_id>", "状态": "<status>", "幻灯片数量": "<int>", "演示文稿路径": "<path to deck.pptx>",
                "文件清单": [{"名称": "演示", "路径": "/app/output/deck.pptx"}],
                "检查": {"页数": "<slide_count_target>", "字面量": "kept-as-is"}}})
            cfo = os.path.join(fw, "out_cn")
            cres = finalize.finalize(ccase, plan_path, pptx, os.path.join(wdir, "deck.pdf") if os.path.exists(os.path.join(wdir, "deck.pdf")) else None,
                                     os.path.join(wdir, "previews") if os.path.isdir(os.path.join(wdir, "previews")) else None, wdir, cfo)
            cv = finalize.verify_output(cfo, ccase)
            check("Chinese/nested/absolute contract filled and verified",
                  cv["ok"] and not (cres.get("contract_fill") or {}).get("unresolved")
                  and cres.get("案例编号") == "synthetic-cn-001" and isinstance(cres.get("幻灯片数量"), int),
                  f"unresolved={(cres.get('contract_fill') or {}).get('unresolved')} failures={cv['failures'][:2]}")
        except Exception as e:
            check("Chinese/nested/absolute contract filled and verified", False, str(e))
        try:
            # non-ASCII output path
            nadir = ensure_dir(os.path.join(fw, "非ASCII 路径", "输出"))
            nb = build.build_deck(plan_path, template, os.path.join(nadir, "演示 deck.pptx"), nadir)
            check("non-ASCII output path works", os.path.exists(os.path.join(nadir, "演示 deck.pptx")) and nb["slide_count"] == 6, "")
        except Exception as e:
            check("non-ASCII output path works", False, str(e))
        try:
            import ast
            bad = []
            sdir = os.path.dirname(os.path.abspath(__file__))
            for fn in sorted(os.listdir(sdir)):
                if fn.endswith(".py"):
                    try:
                        ast.parse(open(os.path.join(sdir, fn), encoding="utf-8").read(), feature_version=(3, 9))
                    except SyntaxError as e:
                        bad.append(f"{fn}:{e.lineno}")
            check("scripts parse with Python 3.9 syntax", not bad, str(bad))
        except Exception as e:
            check("scripts parse with Python 3.9 syntax", False, str(e))
        try:
            # CJK kinsoku: closing punctuation must not start a wrapped line
            lines = textfit.wrap_text("模板化演示，测试句子。第二句话！", 72.0, 18.0)
            bad_start = [ln for ln in lines if ln[:1] in "，。！？、；：）》」』】"]
            check("CJK kinsoku wrapping avoids line-leading punctuation", not bad_start and len(lines) >= 2,
                  f"lines={lines}")
        except Exception as e:
            check("CJK kinsoku wrapping avoids line-leading punctuation", False, str(e))
        try:
            # Chinese numeral constraints + audience parsing
            ctx = draft.parse_task_constraints(None, "请制作一份共八页、五分钟的组会汇报，受众：实验室组会。")
            check("Chinese numeral task constraints parsed",
                  ctx.get("slide_count_target") == 8 and ctx.get("duration_min") == 5.0
                  and ctx.get("audience") == "实验室组会",
                  f"slide_count={ctx.get('slide_count_target')} duration={ctx.get('duration_min')} audience={ctx.get('audience')}")
        except Exception as e:
            check("Chinese numeral task constraints parsed", False, str(e))
        try:
            # extension-driven contract inference + executive summary fields
            ecase = os.path.join(fw, "case_ext.json")
            write_json(ecase, {"case_id": "synthetic-ext-001", "output_contract": {
                "自定义演示": "<presentation.pptx>", "报告文件": "<audit.json>",
                "执行摘要": "<executive_summary>", "主要限制": "<list>"}})
            eo = os.path.join(fw, "out_ext")
            eres = finalize.finalize(ecase, plan_path, pptx, os.path.join(wdir, "deck.pdf") if os.path.exists(os.path.join(wdir, "deck.pdf")) else None,
                                     os.path.join(wdir, "previews") if os.path.isdir(os.path.join(wdir, "previews")) else None, wdir, eo)
            check("extension-based contract inference + executive summary",
                  eres.get("schema_version") == "pgdeck-result/1.3"
                  and eres.get("自定义演示") == eres.get("pptx")
                  and str(eres.get("报告文件", "")).endswith("audit_report.json")
                  and isinstance(eres.get("执行摘要"), dict)
                  and isinstance(eres.get("主要限制"), list)
                  and not (eres.get("contract_fill") or {}).get("unresolved"),
                  f"fill={(eres.get('contract_fill') or {}).get('unresolved')} pptx_field={eres.get('自定义演示')!r}")
        except Exception as e:
            check("extension-based contract inference + executive summary", False, str(e))
        try:
            # failed renderer path is reported as failed (not unavailable) with a structured issue
            bad = render_mod.render_deck(pptx, os.path.join(fw, "bad.pdf"), os.path.join(fw, "bad_prev"), fw,
                                         renderer_cmd=f'"{sys.executable}" -c "import sys; sys.exit(7)" {{in}} {{out}}')
            check("failed renderer reports failed status",
                  bad.get("status") == "failed" and any(i.get("code") == "pdf_export_failed" for i in bad.get("issues", [])),
                  f"status={bad.get('status')} issues={[i.get('code') for i in bad.get('issues', [])]}")
        except Exception as e:
            check("failed renderer reports failed status", False, str(e))
        try:
            # preview statistics fields present from the mock render (when matplotlib available)
            stats = [s for s in (r_rep or {}).get("slides", []) if "preview_ink_ratio" in s]
            check("preview visual statistics recorded",
                  (r_rep or {}).get("summary", {}).get("visual_checks", {}).get("preview_stats") is True and bool(stats),
                  f"stats={stats[:1]}")
        except Exception as e:
            check("preview visual statistics recorded", False, str(e))

    rep = {
        "ok": all(c["ok"] for c in checks),
        "synthetic": True,
        "generated_at": now_iso(),
        "work_dir": work,
        "elapsed_s": round(time.time() - t0, 2),
        "checks": checks,
        "artifacts": {
            "template": template, "plan": plan_path, "deck": pptx,
            "audit_report": os.path.join(wdir, "audit_report.json"),
            "result": os.path.join(out_dir, "result.json"),
            "selftest_report": os.path.join(work, "selftest_report.json"),
        },
        "summary": {
            "checks": len(checks), "passed": sum(1 for c in checks if c["ok"]),
            "build": b_rep.get("summary"), "audit_counts": a_rep.get("counts"),
            "render_status": (r_rep or {}).get("status") if r_rep else "skipped",
            "inplace_changes": len(ip_rep.get("change_log", [])),
            "note": "All fixtures are synthetic and generated locally; results are not benchmark scores.",
        },
    }
    write_json(os.path.join(work, "selftest_report.json"), rep)
    md = ["# pgdeck self-test (synthetic)", "",
          f"- OK: **{rep['ok']}** | checks: {rep['summary']['passed']}/{rep['summary']['checks']} | elapsed: {rep['elapsed_s']}s",
          f"- Work dir: `{work}`", ""]
    for c in checks:
        md.append(f"- [{'PASS' if c['ok'] else 'FAIL'}] {c['name']}" + (f" — {c['detail']}" if not c["ok"] else ""))
    with open(os.path.join(work, "selftest_report.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(md) + "\n")
    if not keep:
        # keep reports & outputs; nothing temporary to delete in this synthetic folder
        pass
    return rep
