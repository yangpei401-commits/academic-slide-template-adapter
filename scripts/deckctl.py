#!/usr/bin/env python3
"""deckctl - command line entry for the pgdeck toolkit.

Typical evaluation-container flow:
  python3 /skills/weekly-skill/scripts/deckctl.py doctor --work /app/work
  python3 /skills/weekly-skill/scripts/deckctl.py extract-source /input --out /app/work/source
  python3 /skills/weekly-skill/scripts/deckctl.py inspect-template <template.pptx> --out /app/work
  python3 /skills/weekly-skill/scripts/deckctl.py build /app/work/deck_plan.json --template <template.pptx> --out /app/work/deck.pptx --work /app/work
  python3 /skills/weekly-skill/scripts/deckctl.py audit /app/work/deck.pptx --template <template.pptx> --plan /app/work/deck_plan.json --source-manifest /app/work/source/source_manifest.json --work /app/work
  python3 /skills/weekly-skill/scripts/deckctl.py render /app/work/deck.pptx --pdf-out /app/work/deck.pdf --previews-dir /app/work/previews --work /app/work
  python3 /skills/weekly-skill/scripts/deckctl.py finalize --case /input/case.json --plan /app/work/deck_plan.json /app/work/deck.pptx --pdf /app/work/deck.pdf --previews-dir /app/work/previews --work /app/work --out /app/output
  python3 /skills/weekly-skill/scripts/deckctl.py verify-output /app/output --case /input/case.json
"""
from __future__ import annotations

import argparse
import glob
import json
import os
import platform
import re
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

from pgdeck import __version__  # noqa: E402
from pgdeck.util import append_jsonl, die, ensure_dir, now_iso, print_json, read_json, write_json  # noqa: E402


def _log(work_dir, cmd, args_summary, summary=None, elapsed=None, ok=True):
    if not work_dir:
        return
    try:
        ensure_dir(work_dir)
        append_jsonl(os.path.join(work_dir, "run_log.jsonl"), {
            "ts": now_iso(), "command": cmd, "args": args_summary, "ok": ok,
            "elapsed_s": round(elapsed, 2) if elapsed is not None else None, "summary": summary,
        })
    except Exception:
        pass


def _redact(d):
    out = {}
    for k, v in d.items():
        if k in ("token", "password", "api_key") or (isinstance(v, str) and v.startswith("asp_")):
            out[k] = "<redacted>"
        else:
            out[k] = v
    return out


def cmd_doctor(a):
    from pgdeck import render as rnd
    from pgdeck import ooxml  # noqa: F401
    caps = rnd.detect_capabilities(a.resources_yaml)
    try:
        import pptx
        pptx_ver = getattr(pptx, "__version__", "unknown")
    except Exception:
        pptx_ver = None
    info = {
        "ok": True,
        "skill": "academic-slide-template-adapter",
        "pgdeck_version": __version__,
        "python": sys.version.split()[0],
        "platform": platform.platform(),
        "python_pptx": pptx_ver,
        "capabilities": caps,
        "advice": [],
    }
    if pptx_ver is None:
        info["advice"].append("python-pptx missing: run `python3 -m pip install python-pptx lxml pillow` or use the runtime scientific-python tool.")
    if not any(k in caps["binaries"] for k in ("office-renderer", "soffice", "libreoffice", "unoconv", "pptx2pdf")):
        info["advice"].append("No PPTX->PDF renderer on PATH. Check environment/resources.yaml for the office-renderer entry and pass --renderer-cmd \"<cmd> {in} {out}\" or set PGDECK_RENDERER_CMD.")
    info["advice"].append("Render checks accept PGDECK_RENDERER_CMD=<cmd with {in}/{out}/{outdir}> as an alternative to --renderer-cmd.")
    if not any(k in caps["binaries"] for k in ("pdftoppm", "pdftocairo")):
        info["advice"].append("pdftoppm/pdftocairo not found; PNG previews need the runtime pdf-render-tool or PyMuPDF.")
    print_json(info)
    _log(a.work, "doctor", {}, {"pptx": pptx_ver, "bins": list(caps["binaries"])}, 0.0)


def cmd_inspect_template(a):
    from pgdeck import ooxml
    t0 = time.time()
    rep = ooxml.inspect_template(a.template)
    ensure_dir(a.out)
    write_json(os.path.join(a.out, "template_report.json"), rep)
    md = ooxml.template_markdown(rep)
    with open(os.path.join(a.out, "template_report.md"), "w", encoding="utf-8") as f:
        f.write(md)
    brief_md_text = ooxml.template_brief_markdown(rep)
    with open(os.path.join(a.out, "template_brief.md"), "w", encoding="utf-8") as f:
        f.write(brief_md_text)
    brief = {
        "slide_size": rep["slide_size"], "aspect": rep["slide_size"].get("aspect"),
        "layout_count": rep["layout_count"], "existing_slides": len(rep["existing_slides"]),
        "theme_fonts": {k: {kk: vv for kk, vv in v.items() if kk in ("latin", "ea")}
                        for k, v in rep.get("theme", {}).get("fonts", {}).items()},
        "theme_colors": rep.get("theme", {}).get("colors"),
        "layouts": [{"name": l["name"], "type": l["type"],
                     "placeholders": [s for s in ls["placeholders"]]}
                    for l, ls in zip(rep["layouts"], rep["layouts_summary"])],
        "brief_md": os.path.join(a.out, "template_brief.md"),
    }
    write_json(os.path.join(a.out, "template_brief.json"), brief)
    if a.brief:
        summary = {"ok": True, "brief": True, "template": os.path.abspath(a.template), **brief,
                   "out": os.path.join(a.out, "template_report.json"), "brief_md_path": brief["brief_md"],
                   "hint": "Full report in template_report.json/.md; use layout names exactly as shown above."}
    else:
        summary = {"ok": True, "template": os.path.abspath(a.template),
                   "slide_size": rep["slide_size"], "layouts": rep["layout_count"],
                   "masters": rep["master_count"], "existing_slides": len(rep["existing_slides"]),
                   "theme_colors": rep.get("theme", {}).get("colors"),
                   "theme_fonts": {k: {kk: vv for kk, vv in v.items() if kk in ("latin", "ea")} for k, v in rep.get("theme", {}).get("fonts", {}).items()},
                   "out": os.path.join(a.out, "template_report.json"),
                   "brief_md": os.path.join(a.out, "template_brief.md"),
                   "layouts_summary": rep.get("layouts_summary")}
    print_json(summary)
    _log(a.work or a.out, "inspect-template", {"template": a.template, "brief": bool(a.brief)},
         {"layouts": rep["layout_count"]}, time.time() - t0)


def cmd_extract_source(a):
    from pgdeck import extract
    t0 = time.time()
    man = extract.extract_source(a.input_dir, a.out, render_pages=not a.no_render)
    summary = {
        "ok": True, "out": os.path.abspath(a.out),
        "documents": [{"rel": d["rel"], "pages": d.get("pages"), "chars": d.get("char_count")} for d in man["documents"]],
        "figures_captions": len(man["figures"]), "table_captions": len(man["tables"]),
        "images": len(man["images"]), "page_renders": len(man.get("page_renders", [])),
        "figure_assets": len(man.get("figure_assets", [])),
        "candidate_templates": man["candidate_templates"], "candidate_decks": man["candidate_decks"],
        "warnings": man["warnings"][:8],
        "manifest": os.path.join(a.out, "source_manifest.json"),
    }
    print_json(summary)
    _log(a.work, "extract-source", {"input_dir": a.input_dir, "out": a.out},
         {"docs": len(man["documents"]), "figs": len(man["figures"])}, time.time() - t0)


def cmd_extract_deck(a):
    from pgdeck import extract
    t0 = time.time()
    rep = extract.extract_deck(a.deck, a.out, render=bool(getattr(a, "render", False)))
    summary = {"ok": True, "out": os.path.abspath(a.out), "slides": rep["slide_count"],
               "slide_size": rep["slide_size_in"],
               "complex_shapes": rep.get("complex_shape_count", 0),
               "complex_types": sorted({c["type"] for c in rep.get("complex_shapes", [])}),
               "rendered": {k: (rep.get("rendered") or {}).get(k) for k in ("requested", "status", "pages")},
               "figure_assets": sum(len(s.get("figures", [])) for s in rep.get("slides", [])),
               "files": ["starting_deck.json", "starting_plan_skeleton.json", "starting_deck.md"]}
    print_json(summary)
    _log(a.work or a.out, "extract-deck", {"deck": a.deck, "render": bool(getattr(a, "render", False))},
         {"slides": rep["slide_count"], "complex": rep.get("complex_shape_count", 0)}, time.time() - t0)


def cmd_build(a):
    from pgdeck import build
    t0 = time.time()
    rep = build.build_deck(a.plan, a.template, a.out, a.work, options={"clear_template_slides": not a.keep_template_slides})
    summary = {"ok": bool(rep["reopen_check"].get("ok")), "out": rep["out_path"], "slides": rep["slide_count"],
               "target": rep.get("slide_count_target"), "summary": rep["summary"],
               "warnings": rep["plan_warnings"] + [w for s in rep["slides"] for w in s["warnings"]],
               "report": os.path.join(a.work, "build_report.json")}
    print_json(summary)
    _log(a.work, "build", {"plan": a.plan, "template": a.template, "out": a.out}, rep["summary"], time.time() - t0)


def cmd_inplace(a):
    from pgdeck import build
    t0 = time.time()
    rep = build.inplace_fix(a.deck, a.out, a.template, a.plan, a.work)
    summary = {"ok": True, "out": rep["out_path"], "slides": rep["slide_count"], "summary": rep["summary"],
               "warnings": [w for s in rep["slides"] for w in s["warnings"]], "report": os.path.join(a.work, "build_report.json")}
    print_json(summary)
    _log(a.work, "inplace", {"deck": a.deck, "out": a.out}, rep["summary"], time.time() - t0)


def cmd_audit(a):
    from pgdeck import audit
    t0 = time.time()
    rep = audit.audit_deck(a.pptx, a.template, a.plan, a.source_manifest, a.work)
    summary = {"ok": rep["overall"] != "fail", "overall": rep["overall"], "counts": rep["counts"],
               "template_compliance": {k: rep["template_compliance"].get(k) for k in
                                       ("slide_count", "placeholder_shapes", "placeholder_inheritance_pct", "layout_usage",
                                        "pictures", "tables", "charts", "table_placeholder_linked", "chart_placeholder_linked",
                                        "text_overlap_warnings", "glyph_check")},
               "evidence": rep["evidence"],
               "top_issues": [{"slide": i.get("slide"), "level": i["level"], "code": i["code"], "message": i["message"]} for i in rep["issues"][:12]],
               "report": os.path.join(a.work, "audit_report.json")}
    print_json(summary)
    _log(a.work, "audit", {"pptx": a.pptx, "template": a.template, "plan": a.plan}, {"overall": rep["overall"], "counts": rep["counts"]}, time.time() - t0)


def cmd_render(a):
    from pgdeck import render as rnd
    t0 = time.time()
    rep = rnd.render_deck(a.pptx, a.pdf_out, a.previews_dir, a.work, renderer_cmd=a.renderer_cmd,
                          dpi=a.dpi, resources_yaml=a.resources_yaml)
    summary = {"ok": rep["status"] in ("ok", "warn"), "status": rep["status"], "pdf": rep["pdf_path"],
               "pages": rep["pages"], "page_count_match": rep["page_count_match"], "renderer": rep["renderer"],
               "summary": rep.get("summary"), "previews": (rep.get("previews") or {}).get("count"),
               "issues": rep["issues"][:10], "report": os.path.join(a.work, "render_report.json")}
    print_json(summary)
    _log(a.work, "render", {"pptx": a.pptx, "pdf_out": a.pdf_out}, {"status": rep["status"], "pages": rep["pages"]}, time.time() - t0)


def cmd_finalize(a):
    from pgdeck import finalize
    t0 = time.time()
    res = finalize.finalize(a.case, a.plan, a.pptx, a.pdf, a.previews_dir, a.work, a.out)
    summary = {"ok": res.get("status") != "failed", "status": res.get("status"), "case_id": res.get("case_id"),
               "out": os.path.abspath(a.out), "summary": res.get("summary"),
               "limitations": res.get("limitations"), "deliverables": res.get("deliverables"),
               "contract_file_mapping": res.get("contract_file_mapping"),
               "result_json": os.path.join(os.path.abspath(a.out), "result.json")}
    print_json(summary)
    _log(a.work, "finalize", {"case": a.case, "out": a.out}, {"status": res.get("status")}, time.time() - t0)


def cmd_verify_output(a):
    from pgdeck import finalize
    rep = finalize.verify_output(a.out_dir, a.case)
    lines = [f"{'PASS' if c['ok'] else 'FAIL'}  {c['name']}" + (f"  [{c['detail']}]" if c["detail"] else "") for c in rep["checks"]]
    print_json({"ok": rep["ok"], "status": rep.get("status"), "failures": rep["failures"], "warnings": rep["warnings"], "checks": rep["checks"]})
    if not rep["ok"]:
        # useful human output on stderr too
        for l in lines:
            if l.startswith("FAIL"):
                print(l, file=sys.stderr)
        raise SystemExit(1)


def cmd_verify_skill(a):
    from pgdeck import finalize
    rep = finalize.verify_skill(a.skill_dir)
    print_json({k: rep[k] for k in ("ok", "file_count", "total_bytes", "largest", "failures", "warnings")})
    if not rep["ok"]:
        print(json.dumps({"failed_checks": [c for c in rep["checks"] if not c["ok"]]}, ensure_ascii=False, indent=2), file=sys.stderr)
        raise SystemExit(1)


def cmd_validate_plan(a):
    from pgdeck import ooxml, plan as plan_mod
    t0 = time.time()
    plan = read_json(a.plan)
    if plan is None:
        die(f"Plan not found or invalid JSON: {a.plan}", 2)
    tpl_rep = None
    if a.template:
        tpl_rep = read_json(a.template_report) if a.template_report else None
        if tpl_rep is None:
            tpl_rep = ooxml.inspect_template(a.template)
    rep = plan_mod.validate_plan(plan, template_report=tpl_rep, plan_path=a.plan)
    if a.out:
        ensure_dir(a.out)
        write_json(os.path.join(a.out, "plan_validation.json"), rep)
    for e in rep["errors"]:
        print("ERROR   " + e, file=sys.stderr)
    for w in rep["warnings"]:
        print("WARNING " + w)
    print(f"plan validation: {'OK' if rep['ok'] else 'FAILED'} ({len(rep['errors'])} errors, "
          f"{len(rep['warnings'])} warnings, {rep['stats'].get('slides', 0)} slides)")
    if a.json:
        print_json(rep)
    _log(a.work, "validate-plan", {"plan": a.plan, "template": a.template}, rep["stats"], time.time() - t0, ok=rep["ok"])
    if not rep["ok"]:
        raise SystemExit(1)


def cmd_selftest(a):
    from pgdeck import selftest
    rep = selftest.run_selftest(a.work, keep=bool(a.keep), quick=bool(a.quick))
    print_json(rep)
    _log(a.work, "selftest", {"work": a.work, "quick": bool(a.quick)},
         {"ok": rep.get("ok"), "checks": len(rep.get("checks", []))}, rep.get("elapsed_s"))
    if not rep.get("ok"):
        for c in rep.get("checks", []):
            if not c.get("ok"):
                print(f"FAIL  {c.get('name')}: {c.get('detail')}", file=sys.stderr)
        raise SystemExit(1)


def cmd_pipeline(a):
    """One-shot: extract (if needed) -> inspect template -> build -> audit -> render -> finalize -> verify."""
    from pgdeck import audit, build, extract, finalize, ooxml, render as rnd
    t0 = time.time()
    work = ensure_dir(a.work_dir)
    out = ensure_dir(a.out_dir)
    input_dir = a.input_dir
    case_path = a.case or os.path.join(input_dir, "case.json")
    src_manifest_path = os.path.join(work, "source", "source_manifest.json")
    if not a.skip_extract or not os.path.exists(src_manifest_path):
        man = extract.extract_source(input_dir, os.path.join(work, "source"))
    else:
        man = read_json(src_manifest_path) or {}
    template = a.template
    if not template and os.path.exists(case_path):
        case_obj = read_json(case_path) or {}
        for key in ("template", "template_path", "template_file"):
            tv = case_obj.get(key)
            if isinstance(tv, str) and tv.strip():
                cand = tv.strip()
                if not os.path.isabs(cand):
                    c1 = os.path.join(input_dir, cand)
                    c2 = os.path.join(os.path.dirname(os.path.abspath(case_path)), cand)
                    cand = c1 if os.path.exists(c1) else (c2 if os.path.exists(c2) else cand)
                if os.path.exists(cand):
                    template = cand
                    break
    if not template:
        cands = man.get("candidate_templates") or []
        if not cands:
            cands = [f for f in glob.glob(os.path.join(input_dir, "**", "*.pptx"), recursive=True)
                     + glob.glob(os.path.join(input_dir, "**", "*.potx"), recursive=True)
                     if not any(k in os.path.basename(f).lower() for k in ("starting", "draft", "deck_old"))]
        if not cands:
            die("No template .pptx/.potx found in input; pass --template PATH explicitly.", 2)
        template = cands[0]
    tpl_rep = ooxml.inspect_template(template)
    write_json(os.path.join(work, "template_report.json"), tpl_rep)
    with open(os.path.join(work, "template_report.md"), "w", encoding="utf-8") as f:
        f.write(ooxml.template_markdown(tpl_rep))
    with open(os.path.join(work, "template_brief.md"), "w", encoding="utf-8") as f:
        f.write(ooxml.template_brief_markdown(tpl_rep))
    plan = a.plan or os.path.join(work, "deck_plan.json")
    if not os.path.exists(plan):
        die(f"Plan not found: {plan}. Write the content plan first (see references/plan-schema.md).", 2)
    pptx = os.path.join(work, "deck.pptx")
    b_rep = build.build_deck(plan, template, pptx, work)
    a_rep = audit.audit_deck(pptx, template, plan, src_manifest_path, work)
    pdf = os.path.join(work, "deck.pdf")
    previews = os.path.join(work, "previews")
    r_rep = rnd.render_deck(pptx, pdf, previews, work, renderer_cmd=a.renderer_cmd, dpi=a.dpi,
                            resources_yaml=a.resources_yaml)
    res = finalize.finalize(case_path if os.path.exists(case_path) else None, plan, pptx,
                            pdf if os.path.exists(pdf) else None, previews, work, out)
    ver = finalize.verify_output(out, case_path if os.path.exists(case_path) else None)
    summary = {
        "ok": bool(ver["ok"]) and res.get("status") != "failed",
        "status": res.get("status"), "case_id": res.get("case_id"),
        "slides": b_rep.get("slide_count"), "audit_overall": a_rep.get("overall"), "audit_counts": a_rep.get("counts"),
        "render_status": r_rep.get("status"), "render_pages": r_rep.get("pages"),
        "verify_ok": ver["ok"], "verify_failures": ver["failures"],
        "contract_unresolved": ((res.get("contract_fill") or {}).get("unresolved") or [])[:8],
        "limitations": res.get("limitations"), "out_dir": os.path.abspath(out),
        "elapsed_s": round(time.time() - t0, 2),
    }
    print_json(summary)
    _log(work, "pipeline", {"input": input_dir, "template": template, "plan": plan, "out": out},
         {"status": res.get("status"), "audit": a_rep.get("overall"), "render": r_rep.get("status")}, time.time() - t0)


def build_parser():
    p = argparse.ArgumentParser(prog="deckctl.py", description="pgdeck: template-faithful academic slide adaptation toolkit")
    p.add_argument("--version", action="version", version=f"pgdeck {__version__}")
    sub = p.add_subparsers(dest="cmd", required=True)

    d = sub.add_parser("doctor", help="report runtime capabilities (python-pptx, renderers, pdf tools, fonts)")
    d.add_argument("--work", default=None)
    d.add_argument("--resources-yaml", default=None)
    d.set_defaults(func=cmd_doctor)

    s = sub.add_parser("inspect-template", help="inspect masters/layouts/placeholders/theme of a .pptx/.potx template")
    s.add_argument("template")
    s.add_argument("--out", required=True)
    s.add_argument("--brief", action="store_true", help="print only the compact layout/theme brief (still writes full reports)")
    s.add_argument("--work", default=None)
    s.set_defaults(func=cmd_inspect_template)

    s = sub.add_parser("extract-source", help="extract text/captions/page renders/image assets from input materials")
    s.add_argument("input_dir")
    s.add_argument("--out", required=True)
    s.add_argument("--no-render", action="store_true")
    s.add_argument("--work", default=None)
    s.set_defaults(func=cmd_extract_source)

    s = sub.add_parser("extract-deck", help="extract a starting deck into structured JSON + plan skeleton + assets")
    s.add_argument("deck")
    s.add_argument("--out", required=True)
    s.add_argument("--render", action="store_true", help="also render starting deck pages to PNG (controlled image fallback for complex shapes)")
    s.add_argument("--work", default=None)
    s.set_defaults(func=cmd_extract_deck)

    s = sub.add_parser("validate-plan", help="pre-flight validate deck_plan.json (schema, figure paths, layout names, evidence, target count)")
    s.add_argument("plan")
    s.add_argument("--template", default=None)
    s.add_argument("--template-report", default=None)
    s.add_argument("--out", default=None)
    s.add_argument("--json", action="store_true")
    s.add_argument("--work", default=None)
    s.set_defaults(func=cmd_validate_plan)

    s = sub.add_parser("selftest", help="synthetic end-to-end self-test (build -> audit -> inplace -> finalize -> verify)")
    s.add_argument("--work", required=True)
    s.add_argument("--quick", action="store_true", help="skip render/PDF assertions when no renderer mock is needed")
    s.add_argument("--keep", action="store_true", help="keep generated synthetic files (default: keep reports, remove temp copies)")
    s.set_defaults(func=cmd_selftest)

    s = sub.add_parser("build", help="build a template-faithful deck from deck_plan.json")
    s.add_argument("plan")
    s.add_argument("--template", required=True)
    s.add_argument("--out", required=True)
    s.add_argument("--work", required=True)
    s.add_argument("--keep-template-slides", action="store_true")
    s.set_defaults(func=cmd_build)

    s = sub.add_parser("inplace", help="conservative in-place fixes on a starting deck already using the template")
    s.add_argument("deck")
    s.add_argument("--out", required=True)
    s.add_argument("--template", default=None)
    s.add_argument("--plan", default=None)
    s.add_argument("--work", required=True)
    s.set_defaults(func=cmd_inplace)

    s = sub.add_parser("audit", help="audit template inheritance, fit, images, fonts, evidence anchors and numbers")
    s.add_argument("pptx")
    s.add_argument("--template", default=None)
    s.add_argument("--plan", default=None)
    s.add_argument("--source-manifest", default=None)
    s.add_argument("--work", required=True)
    s.set_defaults(func=cmd_audit)

    s = sub.add_parser("render", help="export pptx to pdf + png previews and verify rendered content")
    s.add_argument("pptx")
    s.add_argument("--pdf-out", required=True)
    s.add_argument("--previews-dir", required=True)
    s.add_argument("--work", required=True)
    s.add_argument("--renderer-cmd", default=None,
                   help="custom template command with {in}, {out}, {outdir} placeholders")
    s.add_argument("--dpi", type=int, default=110)
    s.add_argument("--resources-yaml", default=None)
    s.set_defaults(func=cmd_render)

    s = sub.add_parser("finalize", help="assemble result.json, evidence map, notes and copy deliverables")
    s.add_argument("pptx")
    s.add_argument("--case", default=None)
    s.add_argument("--plan", default=None)
    s.add_argument("--pdf", default=None)
    s.add_argument("--previews-dir", default=None)
    s.add_argument("--work", required=True)
    s.add_argument("--out", required=True)
    s.set_defaults(func=cmd_finalize)

    s = sub.add_parser("verify-output", help="verify the output package against result.json / output_contract")
    s.add_argument("out_dir")
    s.add_argument("--case", default=None)
    s.set_defaults(func=cmd_verify_output)

    s = sub.add_parser("verify-skill", help="verify skill package constraints (text only, <=50 files, sizes, frontmatter)")
    s.add_argument("skill_dir")
    s.set_defaults(func=cmd_verify_skill)

    s = sub.add_parser("pipeline", help="run extract -> inspect -> build -> audit -> render -> finalize -> verify")
    s.add_argument("--input-dir", default="/input")
    s.add_argument("--template", default=None)
    s.add_argument("--plan", default=None)
    s.add_argument("--case", default=None)
    s.add_argument("--work-dir", default="/app/work")
    s.add_argument("--out-dir", default="/app/output")
    s.add_argument("--renderer-cmd", default=None)
    s.add_argument("--resources-yaml", default=None)
    s.add_argument("--dpi", type=int, default=110)
    s.add_argument("--skip-extract", action="store_true")
    s.set_defaults(func=cmd_pipeline)
    return p


def main(argv=None):
    p = build_parser()
    a = p.parse_args(argv)
    a.func(a)


if __name__ == "__main__":
    main()
