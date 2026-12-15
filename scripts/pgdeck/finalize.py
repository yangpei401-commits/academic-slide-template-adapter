"""Finalize deliverables: result.json, page evidence map, speaker notes, logs, and self-checks."""
from __future__ import annotations

import copy
import json
import os
import re
import shutil
import zipfile
from typing import Any

from .util import (die, ensure_dir, now_iso, read_json, sha256_file, write_json)

try:
    from pptx import Presentation
    HAS_PPTX = True
except Exception:  # pragma: no cover
    HAS_PPTX = False

ARTIFACT_KEYWORDS = [
    ("pptx", ["pptx", "presentation", "deck", "slides", "演示", "幻灯片"]),
    ("pdf", ["pdf"]),
    ("evidence_map", ["evidence", "证据", "evidence_map", "mapping"]),
    ("speaker_notes", ["note", "notes", "script", "讲稿", "备注"]),
    ("template_report", ["template_report", "template"]),
    ("audit_report", ["audit", "consistency", "check_report"]),
    ("render_report", ["render", "export"]),
    ("change_log", ["change", "变更"]),
    ("previews", ["preview", "png", "render_png"]),
    ("result", ["result.json", "result"]),
]


def _load_jsonl(path):
    out = []
    if not os.path.exists(path):
        return out
    with open(path, "r", encoding="utf-8", errors="replace") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            try:
                out.append(json.loads(line))
            except Exception:
                out.append({"raw": line})
    return out


def _evidence_map(plan, audit, case_id):
    audit_slides = {s["slide"]: s for s in (audit or {}).get("slides", [])}
    out_slides = []
    for i, sp in enumerate((plan or {}).get("slides", []), start=1):
        asl = audit_slides.get(i, {})
        aud_ev = asl.get("evidence", [])
        ev_out = []
        for j, e in enumerate(sp.get("evidence") or []):
            e2 = e if isinstance(e, dict) else {"anchor": str(e), "claim": "", "type": "text"}
            ver = aud_ev[j] if j < len(aud_ev) else None
            ev_out.append({
                "anchor": e2.get("anchor", ""), "claim": e2.get("claim", ""), "type": e2.get("type", "text"),
                "quote": e2.get("quote"),
                "verified": ver.get("verified") if ver else None,
                "verification_notes": ver.get("notes") if ver else None,
                "quote_verified": ver.get("quote_verified") if ver else None,
            })
        fig = sp.get("figure") or {}
        tab = sp.get("table") or {}
        ch = sp.get("chart") or {}
        out_slides.append({
            "slide": i, "slide_id": sp.get("id") or f"S{i:02d}", "kind": sp.get("kind"),
            "title": sp.get("title"), "claim": sp.get("claim") or sp.get("title"),
            "layout_used": asl.get("layout_name"),
            "exhibits": {
                "figure": ({"caption": fig.get("caption"), "source_ref": fig.get("source_ref"), "path": fig.get("path")} if fig else None),
                "table": ({"caption": tab.get("caption"), "source_ref": tab.get("source_ref")} if tab else None),
                "chart": ({"caption": ch.get("caption"), "source_ref": ch.get("source_ref"), "title": ch.get("title")} if ch else None),
            },
            "evidence": ev_out,
            "notes_excerpt": (sp.get("notes") or "")[:300],
            "uncertainty": sp.get("uncertainty"),
            "audit_issues": [x for x in (asl.get("issues") or [])],
        })
    return {
        "schema_version": "pgdeck-evidence-map/1.0",
        "generated_at": now_iso(),
        "case_id": case_id,
        "note": "Every slide points to page/figure/table anchors in the provided source material; verified flags come from audit_report.json.",
        "slides": out_slides,
    }


def _evidence_map_md(emap):
    lines = ["# Page-level evidence map", "", f"- case_id: `{emap.get('case_id')}`", ""]
    for s in emap["slides"]:
        lines.append(f"## Slide {s['slide']} · {s['slide_id']} · {s.get('kind') or ''} — {s.get('title') or ''}")
        lines.append("")
        if s.get("layout_used"):
            lines.append(f"- Layout: {s['layout_used']}")
        ex = s.get("exhibits") or {}
        for k in ("figure", "table", "chart"):
            if ex.get(k):
                lines.append(f"- {k.capitalize()}: {ex[k].get('caption') or '(no caption)'} — source: {ex[k].get('source_ref') or '(none)'}")
        if s.get("evidence"):
            lines.append("- Evidence:")
            for e in s["evidence"]:
                flag = "OK" if e.get("verified") else ("UNVERIFIED" if e.get("verified") is False else "?")
                lines.append(f"  - [{flag}] {e.get('anchor')} — {e.get('claim')}" + (f" (quote: {'OK' if e.get('quote_verified') else 'NOT FOUND'})" if e.get("quote") else ""))
        if s.get("uncertainty"):
            lines.append(f"- Uncertainty: {s['uncertainty']}")
        if s.get("audit_issues"):
            codes = sorted({i["code"] for i in s["audit_issues"]})
            lines.append(f"- Audit issues: {', '.join(codes)}")
        lines.append("")
    return "\n".join(lines) + "\n"


def _speaker_notes(plan):
    meta = (plan or {}).get("meta") or {}
    slides = (plan or {}).get("slides") or []
    duration = meta.get("duration_min")
    weights = []
    for s in slides:
        k = s.get("kind") or "content"
        weights.append({"cover": 0.5, "section": 0.5, "agenda": 0.7, "reference": 0.5}.get(k, 1.0))
    fixed = {}
    for i, s in enumerate(slides):
        if s.get("timing_s"):
            try:
                fixed[i] = float(s["timing_s"])
            except Exception:
                pass
    alloc = {}
    if duration:
        total_s = float(duration) * 60.0
        remaining = max(0.0, total_s - sum(fixed.values()))
        w_rem = sum(w for i, w in enumerate(weights) if i not in fixed) or 1.0
        for i, w in enumerate(weights):
            alloc[i] = fixed[i] if i in fixed else round(remaining * w / w_rem, 1)
    lines = ["# Speaker notes (讲稿)", ""]
    if meta.get("title"):
        lines.append(f"**Title:** {meta['title']}")
    if duration:
        lines.append(f"**Target duration:** {duration} min — suggested timings sum to {round(sum(alloc.values()))} s")
    if meta.get("audience"):
        lines.append(f"**Audience:** {meta['audience']}")
    lines.append("")
    for i, s in enumerate(slides):
        sid = s.get("id") or f"S{i+1:02d}"
        t = alloc.get(i)
        lines.append(f"## {sid} — {s.get('title') or s.get('kind')}" + (f" ({int(round(t))} s suggested)" if t else ""))
        if s.get("notes"):
            lines.append("")
            lines.append(s["notes"].strip())
        if s.get("evidence"):
            lines.append("")
            lines.append("**Source anchors:** " + "; ".join(
                (e.get("anchor", str(e)) if isinstance(e, dict) else str(e)) for e in s["evidence"]))
        if s.get("uncertainty"):
            lines.append("")
            lines.append(f"**Uncertainty to state:** {s['uncertainty']}")
        lines.append("")
    return "\n".join(lines) + "\n"


def _guess_artifact(path_or_name: str):
    low = (path_or_name or "").lower()
    for kind, kws in ARTIFACT_KEYWORDS:
        if any(k in low for k in kws):
            return kind
    ext = os.path.splitext(low)[1]
    return {".pptx": "pptx", ".pdf": "pdf", ".json": "result", ".md": "speaker_notes", ".png": "previews"}.get(ext)


def _iter_contract_paths(contract):
    """Yield (key, path_string) for file-like contract entries."""
    if isinstance(contract, dict):
        for k, v in contract.items():
            if isinstance(v, str) and re.search(r"\.(pptx|pdf|png|json|md|csv|txt)$", v.strip(), re.I) or (
                    isinstance(v, str) and "/" in v and "." in v.split("/")[-1]):
                yield k, v.strip()
            elif isinstance(v, list):
                for item in v:
                    if isinstance(item, str) and ("." in item and len(item) < 160):
                        yield k, item.strip()
    elif isinstance(contract, list):
        for item in contract:
            if isinstance(item, str) and ("." in item and len(item) < 160):
                yield None, item.strip()


def finalize(case_path: str | None, plan_path: str | None, pptx_path: str, pdf_path: str | None,
             previews_dir: str | None, work_dir: str, out_dir: str) -> dict:
    ensure_dir(out_dir)
    case = read_json(case_path) if case_path else None
    plan = read_json(plan_path) if plan_path else None
    audit = read_json(os.path.join(work_dir, "audit_report.json"))
    render = read_json(os.path.join(work_dir, "render_report.json"))
    build = read_json(os.path.join(work_dir, "build_report.json"))
    tpl_rep = read_json(os.path.join(work_dir, "template_report.json"))
    src_manifest = read_json(os.path.join(work_dir, "source_manifest.json")) or read_json(
        os.path.join(work_dir, "source", "source_manifest.json"))

    case_id = None
    if case:
        case_id = case.get("case_id") or case.get("caseId") or case.get("id")
    if not case_id and plan:
        case_id = plan.get("case_id")
    if not case_id:
        case_id = os.path.splitext(os.path.basename(pptx_path or "case"))[0]
    output_contract = (case or {}).get("output_contract")
    meta = (plan or {}).get("meta") or {}

    # ---------- copy core artifacts ----------
    deliverables = {}
    tgt_pptx = os.path.join(out_dir, "deck.pptx")
    if os.path.abspath(pptx_path) != os.path.abspath(tgt_pptx):
        shutil.copyfile(pptx_path, tgt_pptx)
    deliverables["pptx"] = "deck.pptx"
    deck_ok = False
    slide_count = None
    if HAS_PPTX:
        try:
            p = Presentation(tgt_pptx)
            slide_count = len(p.slides)
            deck_ok = True
        except Exception:
            deck_ok = False
    if pdf_path and os.path.exists(pdf_path):
        tgt_pdf = os.path.join(out_dir, "deck.pdf")
        if os.path.abspath(pdf_path) != os.path.abspath(tgt_pdf):
            shutil.copyfile(pdf_path, tgt_pdf)
        deliverables["pdf"] = "deck.pdf"
    # previews
    preview_files = []
    if previews_dir and os.path.isdir(previews_dir):
        pdir = ensure_dir(os.path.join(out_dir, "previews"))
        for fn in sorted(os.listdir(previews_dir)):
            if fn.lower().endswith(".png"):
                shutil.copyfile(os.path.join(previews_dir, fn), os.path.join(pdir, fn))
                preview_files.append(f"previews/{fn}")
        if preview_files:
            deliverables["previews"] = preview_files
    # evidence map / notes
    emap = _evidence_map(plan, audit, case_id)
    write_json(os.path.join(out_dir, "page_evidence_map.json"), emap)
    with open(os.path.join(out_dir, "page_evidence_map.md"), "w", encoding="utf-8") as f:
        f.write(_evidence_map_md(emap))
    deliverables["page_evidence_map"] = "page_evidence_map.json"
    deliverables["page_evidence_map_md"] = "page_evidence_map.md"
    if plan:
        with open(os.path.join(out_dir, "speaker_notes.md"), "w", encoding="utf-8") as f:
            f.write(_speaker_notes(plan))
        deliverables["speaker_notes"] = "speaker_notes.md"
    # reports
    for name in ["template_report.json", "template_report.md", "audit_report.json", "audit_report.md",
                 "render_report.json", "render_report.md", "build_report.json", "build_report.md",
                 "source_manifest.json", "source_manifest.md", "starting_deck.json", "starting_deck.md"]:
        src = os.path.join(work_dir, name)
        if not os.path.exists(src):
            alt = os.path.join(work_dir, "source", name)
            src = alt if os.path.exists(alt) else src
        if os.path.exists(src):
            shutil.copyfile(src, os.path.join(out_dir, name))
    if os.path.exists(os.path.join(out_dir, "template_report.json")):
        deliverables["template_report"] = "template_report.json"
    if os.path.exists(os.path.join(out_dir, "audit_report.json")):
        deliverables["audit_report"] = "audit_report.json"
    if os.path.exists(os.path.join(out_dir, "render_report.json")):
        deliverables["render_report"] = "render_report.json"
    # change log
    changes = _load_jsonl(os.path.join(work_dir, "change_log.jsonl"))
    change_log = {
        "schema_version": "pgdeck-changelog/1.0",
        "generated_at": now_iso(),
        "entries": changes,
        "summary": {"runs": len(changes), "total_changes": sum(len(e.get("changes", [])) for e in changes if isinstance(e, dict))},
    }
    write_json(os.path.join(out_dir, "change_log.json"), change_log)
    deliverables["change_log"] = "change_log.json"
    # run log copy
    run_log_src = os.path.join(work_dir, "run_log.jsonl")
    if os.path.exists(run_log_src):
        shutil.copyfile(run_log_src, os.path.join(out_dir, "run_log.jsonl"))
        deliverables["run_log"] = "run_log.jsonl"

    # ---------- status ----------
    audit_fails = (audit or {}).get("counts", {}).get("fail", 0)
    audit_warns = (audit or {}).get("counts", {}).get("warn", 0)
    r_status = (render or {}).get("status")
    r_fails = sum(1 for i in (render or {}).get("issues", []) if i.get("level") == "fail")
    r_warns = sum(1 for i in (render or {}).get("issues", []) if i.get("level") == "warn")
    page_match = (render or {}).get("page_count_match")
    if not deck_ok:
        status = "failed"
    elif (audit is None or audit_fails > 0 or r_fails > 0 or r_status in ("failed", "unavailable", None)
          or page_match is False):
        status = "partial"
    else:
        status = "success"
    limitations = []
    uncertainty = []
    if audit is None:
        limitations.append("audit_report.json missing: template/overflow/evidence checks not run")
    if audit:
        if audit_fails:
            limitations.append(f"audit reported {audit_fails} failed check(s): {sorted({i['code'] for i in audit.get('issues', []) if i.get('level') == 'fail'})}")
        for s in audit.get("slides", []):
            for i in s.get("issues", []):
                if i["level"] == "fail":
                    limitations.append(f"slide {s['slide']}: {i['code']} — {i['message']}")
    if render is None:
        limitations.append("render_report.json missing: PDF/PNG export not performed")
    elif r_status in ("unavailable", "failed"):
        limitations.append(f"render status={r_status}: PDF preview/verification unavailable ({[i['message'] for i in render.get('issues', [])][:1]})")
    elif r_status == "warn":
        limitations.append(f"render finished with {r_warns} warning(s): {sorted({i['code'] for i in render.get('issues', []) if i.get('level') == 'warn'})}")
    if audit:
        ev = audit.get("evidence", {})
        if ev.get("anchors_total") and ev.get("anchors_verified", 0) < ev.get("anchors_total"):
            limitations.append(f"evidence anchors verified {ev.get('anchors_verified')}/{ev.get('anchors_total')}")
        if ev.get("numeric_tokens_unmatched"):
            limitations.append(f"{ev.get('numeric_tokens_unmatched')} numeric token(s) in slides were not found verbatim in the source text; see audit_report.json")
    if plan:
        for i, s in enumerate(plan.get("slides", []), start=1):
            if s.get("uncertainty"):
                uncertainty.append({"slide": i, "slide_id": s.get("id") or f"S{i:02d}", "text": s["uncertainty"]})
        warnings = []
        if meta.get("slide_count_target") is not None and slide_count is not None and int(meta["slide_count_target"]) != slide_count:
            limitations.append(f"slide count {slide_count} != target {meta['slide_count_target']}")
        for s in plan.get("slides", []):
            if s.get("kind") not in ("cover", "section") and not s.get("evidence"):
                limitations.append(f"slide {s.get('id')} has no evidence anchor")
    if not src_manifest:
        limitations.append("source_manifest missing: source anchoring could not be verified")
    # dedupe
    limitations = list(dict.fromkeys(limitations))

    # sources
    sources = []
    if src_manifest:
        for d in src_manifest.get("documents", []):
            sources.append({"type": "document", "file": d.get("rel"), "sha256": d.get("sha256"), "pages": d.get("pages"),
                            "text_method": d.get("text_method") or d.get("kind")})
        for f in src_manifest.get("files", []):
            if f.get("ext") in (".pptx", ".potx"):
                sources.append({"type": "template_or_deck", "file": f.get("rel"), "sha256": f.get("sha256")})
    if tpl_rep:
        sources.append({"type": "template", "file": os.path.basename(tpl_rep.get("source_path", "")), "sha256": tpl_rep.get("sha256")})
    if build:
        sources.append({"type": "plan", "sha256": build.get("plan_sha256")})
        sources.append({"type": "output_deck", "sha256": build.get("out_sha256")})

    summary_text = f"{slide_count or '?'} slides; status={status}; audit_fails={audit_fails}; audit_warns={audit_warns}; render={r_status}"
    result = {}
    if isinstance(output_contract, dict):
        result = copy.deepcopy(output_contract)
    elif isinstance(output_contract, list):
        result["output_contract"] = copy.deepcopy(output_contract)

    # map standard names into any contract keys that use common aliases
    alias_values = {
        "status": status, "case_id": case_id, "summary": summary_text,
        "deliverables": deliverables, "artifacts": deliverables, "outputs": deliverables, "output_files": deliverables,
        "pptx": deliverables.get("pptx"), "deck": deliverables.get("pptx"), "presentation": deliverables.get("pptx"),
        "pdf": deliverables.get("pdf"),
        "evidence_map": deliverables.get("page_evidence_map"), "page_evidence_map": deliverables.get("page_evidence_map"),
        "speaker_notes": deliverables.get("speaker_notes"), "notes": deliverables.get("speaker_notes"),
        "slide_count": slide_count, "slide_count_target": meta.get("slide_count_target"),
        "sources": sources, "uncertainty": uncertainty, "limitations": limitations,
        "change_log": deliverables.get("change_log"), "render_check": (render or {}).get("summary"),
        "template_compliance": (audit or {}).get("template_compliance"),
        "evidence_verification": (audit or {}).get("evidence"),
    }
    for k in list(result.keys()):
        lk = str(k).strip().lower().replace("-", "_")
        if isinstance(result[k], str) and result[k].strip().startswith("<") and result[k].strip().endswith(">"):
            # template placeholder from an example contract
            if lk in alias_values and alias_values[lk] is not None:
                result[k] = alias_values[lk]
        elif lk in alias_values and result[k] in (None, "", [], {}):
            result[k] = alias_values[lk]
    # top-level standard fields (overlay, preserving contract-only keys)
    result.update({
        "schema_version": "pgdeck-result/1.0",
        "case_id": case_id,
        "status": status,
        "summary": summary_text,
        "slide_count": slide_count,
        "slide_count_target": meta.get("slide_count_target"),
        "pptx": deliverables.get("pptx"),
        "pdf": deliverables.get("pdf"),
        "previews": deliverables.get("previews", []),
        "page_evidence_map": deliverables.get("page_evidence_map"),
        "speaker_notes": deliverables.get("speaker_notes"),
        "deliverables": deliverables,
        "template_compliance": {
            **(audit or {}).get("template_compliance", {}),
            "audit_overall": (audit or {}).get("overall"),
            "audit_counts": (audit or {}).get("counts"),
        },
        "evidence_verification": (audit or {}).get("evidence"),
        "render_check": {
            "status": r_status,
            "pages": (render or {}).get("pages"),
            "page_count_match": page_match,
            "summary": (render or {}).get("summary"),
            "fonts": (render or {}).get("fonts"),
            "non_embedded_fonts": (render or {}).get("non_embedded_fonts"),
            "theme_fonts_not_matched_in_pdf": (render or {}).get("theme_fonts_not_matched_in_pdf"),
            "pdf_sha256": (render or {}).get("pdf_sha256"),
        },
        "sources": sources,
        "uncertainty": uncertainty,
        "limitations": limitations,
        "change_log": deliverables.get("change_log"),
        "run_log": deliverables.get("run_log"),
        "output_contract_preserved": output_contract is not None,
    })

    # ---------- honor file paths specified by output_contract ----------
    contract_map = []
    def artifact_source(kind):
        if kind == "pptx": return tgt_pptx, "deck.pptx"
        if kind == "pdf": return (os.path.join(out_dir, "deck.pdf") if os.path.exists(os.path.join(out_dir, "deck.pdf")) else None), "deck.pdf"
        if kind == "evidence_map":
            # pick json vs md by extension at target time
            return None, "page_evidence_map.json"
        if kind == "speaker_notes": return os.path.join(out_dir, "speaker_notes.md"), "speaker_notes.md"
        if kind == "template_report": return os.path.join(out_dir, "template_report.json"), "template_report.json"
        if kind == "audit_report": return os.path.join(out_dir, "audit_report.json"), "audit_report.json"
        if kind == "render_report": return os.path.join(out_dir, "render_report.json"), "render_report.json"
        if kind == "change_log": return os.path.join(out_dir, "change_log.json"), "change_log.json"
        if kind == "result": return None, "result.json"
        return None, None

    for key, target in _iter_contract_paths(output_contract):
        if not target:
            continue
        target_rel = target.lstrip("/\\").replace("\\", "/")
        if target_rel.startswith("output/"):
            target_rel = target_rel[len("output/"):]
        # skip absolute-looking system paths outside the output package
        if re.match(r"^[A-Za-z]:/", target_rel):
            continue
        kind = _guess_artifact(target_rel) or (_guess_artifact(key or "") if key else None)
        if kind == "previews":
            if preview_files:
                pdir = ensure_dir(os.path.dirname(os.path.join(out_dir, target_rel)))
                for pf in preview_files:
                    shutil.copyfile(os.path.join(out_dir, pf), os.path.join(pdir, os.path.basename(pf)))
                contract_map.append({"contract": target, "satisfied_by": "previews/", "key": key})
            continue
        if kind == "evidence_map" and target_rel.lower().endswith(".md"):
            src = os.path.join(out_dir, "page_evidence_map.md")
        else:
            src, _ = artifact_source(kind) if kind else (None, None)
        if not src or not os.path.exists(src):
            continue
        dst = os.path.join(out_dir, target_rel)
        if os.path.abspath(src) == os.path.abspath(dst):
            contract_map.append({"contract": target, "satisfied_by": os.path.basename(src), "key": key})
            continue
        ensure_dir(os.path.dirname(dst))
        try:
            shutil.copyfile(src, dst)
            contract_map.append({"contract": target, "satisfied_by": os.path.basename(src), "key": key})
            if kind and kind not in deliverables:
                deliverables[kind] = target_rel
        except Exception as e:
            contract_map.append({"contract": target, "error": str(e), "key": key})
    result["deliverables"] = deliverables
    result["contract_file_mapping"] = contract_map
    write_json(os.path.join(out_dir, "result.json"), result)
    return result


def verify_output(out_dir: str, case_path: str | None = None) -> dict:
    checks = []
    failures = []
    warnings = []

    def check(name, ok, detail=""):
        checks.append({"name": name, "ok": bool(ok), "detail": detail})
        if not ok:
            failures.append(f"{name}: {detail}" if detail else name)

    res_path = os.path.join(out_dir, "result.json")
    check("result.json exists", os.path.exists(res_path), res_path)
    result = read_json(res_path) if os.path.exists(res_path) else None
    if result is None:
        return {"ok": False, "checks": checks, "failures": failures, "warnings": warnings}
    check("case_id present", bool(result.get("case_id")), str(result.get("case_id")))
    for key in ("status", "deliverables", "template_compliance", "evidence_verification", "render_check", "sources", "limitations"):
        check(f"result field {key}", key in result)
    check("status valid", result.get("status") in ("success", "partial", "failed"), str(result.get("status")))
    # output contract
    case = read_json(case_path) if case_path else None
    contract = (case or {}).get("output_contract")
    if isinstance(contract, dict):
        missing = [k for k in contract.keys() if k not in result]
        check("all output_contract keys preserved in result.json", not missing, f"missing={missing}")
        contract_paths = list(_iter_contract_paths(contract))
    elif isinstance(contract, list):
        missing = []
        for item in contract:
            if isinstance(item, str) and "." in item and "/" in item:
                p = item.lstrip("/").replace("\\", "/")
                if p.startswith("output/"):
                    p = p[len("output/"):]
                if not os.path.exists(os.path.join(out_dir, p)):
                    missing.append(item)
            elif isinstance(item, str) and item in ("status", "deliverables", "page_evidence_map", "sources", "uncertainty", "limitations"):
                if item not in result:
                    missing.append(item)
        check("output_contract items satisfied", not missing, f"missing={missing}")
        contract_paths = list(_iter_contract_paths(contract))
    else:
        contract_paths = []
    for k, p in contract_paths:
        pr = p.lstrip("/").replace("\\", "/")
        if pr.startswith("output/"):
            pr = pr[len("output/"):]
        if re.search(r"\.(pptx|pdf|png|json|md|csv|txt)$", pr, re.I) and not re.match(r"^[A-Za-z]:/", pr):
            if not os.path.exists(os.path.join(out_dir, pr)):
                warnings.append(f"contract path not found (may be descriptive): {p}")
    # deliverables
    deliv = result.get("deliverables") or {}
    for k, v in deliv.items():
        if isinstance(v, str):
            check(f"deliverable {k} exists", os.path.exists(os.path.join(out_dir, v)), v)
        elif isinstance(v, list):
            ok = all(os.path.exists(os.path.join(out_dir, x)) for x in v)
            check(f"deliverable {k} files exist ({len(v)})", ok, v[:2])
    # pptx opens
    pptx_rel = deliv.get("pptx") or result.get("pptx")
    if pptx_rel:
        p = os.path.join(out_dir, pptx_rel)
        ok = False
        detail = ""
        if HAS_PPTX and os.path.exists(p):
            try:
                prs = Presentation(p)
                ok = len(prs.slides) > 0
                detail = f"slides={len(prs.slides)}"
                if result.get("slide_count") is not None and len(prs.slides) != result["slide_count"]:
                    ok = False; detail += " != result.slide_count"
            except Exception as e:
                detail = str(e)
        check("pptx opens and slide count matches", ok, detail)
    else:
        check("pptx deliverable present", False, "missing")
    # audit / render summaries
    check("audit has no failures", int(((result.get("template_compliance") or {}).get("audit_counts") or {}).get("fail", 0)) == 0,
          str((result.get("template_compliance") or {}).get("audit_counts")))
    rs = (result.get("render_check") or {}).get("status")
    if rs != "ok":
        warnings.append(f"render status is {rs}")
    previews = result.get("previews") or []
    if previews:
        check("preview pngs exist", all(os.path.exists(os.path.join(out_dir, x)) for x in previews), f"{len(previews)} png")
    else:
        warnings.append("no preview PNGs listed in result.json")
    ok = not failures
    return {"ok": ok, "checks": checks, "failures": failures, "warnings": warnings, "status": result.get("status")}


ALLOWED_TEXT_EXT = {".md", ".txt", ".py", ".json", ".yaml", ".yml", ".toml", ".ini", ".cfg", ".sh", ".csv", ".tsv"}
FORBIDDEN_EXT = {".pptx", ".ppt", ".potx", ".docx", ".doc", ".pdf", ".png", ".jpg", ".jpeg", ".gif", ".xlsx", ".zip", ".bin", ".woff", ".ttf", ".otf"}


def verify_skill(skill_dir: str, max_files: int = 50, max_each_kb: int = 500, max_total_kb: int = 2048) -> dict:
    checks, failures, warnings = [], [], []

    def check(name, ok, detail=""):
        checks.append({"name": name, "ok": bool(ok), "detail": detail})
        if not ok:
            failures.append(f"{name}: {detail}" if detail else name)

    files = []
    total = 0
    for root, dirs, fns in os.walk(skill_dir):
        for fn in sorted(fns):
            fp = os.path.join(root, fn)
            rel = os.path.relpath(fp, skill_dir).replace("\\", "/")
            is_link = os.path.islink(fp)
            size = os.path.getsize(fp) if not is_link else 0
            ext = os.path.splitext(fn)[1].lower()
            files.append({"path": rel, "size": size, "ext": ext, "symlink": is_link})
            total += size
            if is_link:
                failures.append(f"symlink not allowed: {rel}")
            if ext in FORBIDDEN_EXT or ext not in ALLOWED_TEXT_EXT:
                failures.append(f"non-text/binary file in skill package: {rel}")
            if size > max_each_kb * 1024:
                failures.append(f"file exceeds {max_each_kb}KB: {rel} ({size} bytes)")
            if ext in ALLOWED_TEXT_EXT:
                try:
                    open(fp, "r", encoding="utf-8").read()
                except Exception as e:
                    failures.append(f"not valid UTF-8 text: {rel} ({e})")
    check(f"file count <= {max_files}", len(files) <= max_files, str(len(files)))
    check(f"total size <= {max_total_kb}KB", total <= max_total_kb * 1024, f"{total} bytes")
    skill_md = os.path.join(skill_dir, "SKILL.md")
    check("SKILL.md exists", os.path.exists(skill_md))
    if os.path.exists(skill_md):
        txt = open(skill_md, "r", encoding="utf-8").read()
        m = re.match(r"^---\s*\n(.*?)\n---\s*\n", txt, re.S)
        check("SKILL.md YAML frontmatter", bool(m))
        if m:
            fm = m.group(1)
            has_name = bool(re.search(r"(?m)^name:\s*\S+", fm))
            has_desc = bool(re.search(r"(?m)^description:\s*\S+", fm))
            check("frontmatter name", has_name)
            check("frontmatter description", has_desc)
        # only check path-like references that appear inside backticks and have a real file extension
        spans = re.findall(r"`([^`]+)`", txt)
        refs = []
        for sp in spans:
            refs += re.findall(r"(?:scripts|references|templates)/[A-Za-z0-9_./\-]+\.(?:py|md|json|txt|yaml|yml)", sp)
        missing = sorted({r.rstrip(".,);:`\"'") for r in refs if not os.path.exists(os.path.join(skill_dir, r.rstrip(".,);:`\"'")))})
        check("referenced skill paths exist", not missing, f"missing={missing}")
        for d in ("scripts", "references", "templates"):
            if re.search(rf"(?<![A-Za-z0-9_]){d}/", txt):
                check(f"{d}/ directory exists", os.path.isdir(os.path.join(skill_dir, d)))
    sub_md = os.path.join(skill_dir, "SUBMISSION.md")
    if os.path.exists(sub_md):
        st = open(sub_md, "r", encoding="utf-8").read()
        check("SUBMISSION.md covers 好任务/好作品/好效果", all(k in st for k in ("好任务", "好作品", "好效果")))
    else:
        warnings.append("SUBMISSION.md not present")
    gh = os.path.join(skill_dir, "GITHUB_URL.txt")
    if os.path.exists(gh):
        lines = [l.strip() for l in open(gh, encoding="utf-8").read().splitlines() if l.strip()]
        check("GITHUB_URL.txt first line is a URL", bool(lines) and lines[0].startswith("http"))
    return {"ok": not failures, "file_count": len(files), "total_bytes": total,
            "largest": sorted(files, key=lambda f: -f["size"])[:5], "checks": checks, "failures": failures,
            "warnings": warnings, "files": files}
