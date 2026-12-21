"""Task-context parsing, draft plan generation, plan auto-repair and template lint.

All heuristics here are deliberately conservative: generated plans are *drafts*
(marked ``_draft: true``), content is taken from the extracted source text or
captions, and missing science is left as explicit TODO text instead of invented
numbers. The agent is expected to review and refine the draft.
"""
from __future__ import annotations

import os
import re
import shutil
from typing import Any

from .util import ensure_dir, read_json, write_json

ENTITY_RE = re.compile(r"([A-Z][A-Za-z0-9\-]+(?:\s+[A-Z][A-Za-z0-9\-]+){0,4}(?:,\s*[A-Z][a-z]+)?)")

_CN_DIGITS = {"零": 0, "〇": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5,
              "六": 6, "七": 7, "八": 8, "九": 9}


def _cn_to_int(text: str):
    """Parse simple Chinese numerals up to 99 (八, 十二, 二十, 二十四). Returns None if not numeric."""
    s = (text or "").strip()
    if not s:
        return None
    if s.isdigit():
        return int(s)
    if "十" in s:
        left, right = s.split("十", 1)
        tens = _CN_DIGITS.get(left, 1) if left else 1
        ones = _CN_DIGITS.get(right, 0) if right else 0
        if left and left not in _CN_DIGITS:
            return None
        if right and right not in _CN_DIGITS:
            return None
        return tens * 10 + ones
    if len(s) == 1 and s in _CN_DIGITS:
        return _CN_DIGITS[s]
    return None


def parse_task_constraints(case: dict | None, task_text: str = "") -> dict:
    """Merge explicit case.json fields with constraints mentioned in task.md."""
    case = case if isinstance(case, dict) else {}
    out: dict[str, Any] = {"sources": {}}

    def pick(*keys):
        for k in keys:
            if k in case and case[k] not in (None, "", [], {}):
                return case[k], f"case.json:{k}"
        return None, None

    v, src = pick("case_id", "id")
    if v:
        out["case_id"], out["sources"]["case_id"] = str(v), src
    v, src = pick("title", "deck_title", "name")
    if v:
        out["title"], out["sources"]["title"] = str(v), src
    v, src = pick("audience", "target_audience")
    if v:
        out["audience"], out["sources"]["audience"] = str(v), src
    v, src = pick("duration_min", "duration_minutes", "minutes", "duration")
    if v is not None:
        try:
            out["duration_min"], out["sources"]["duration_min"] = float(v), src
        except Exception:
            pass
    v, src = pick("slide_count", "slide_count_target", "slides", "num_slides")
    if v is not None:
        try:
            out["slide_count_target"], out["sources"]["slide_count_target"] = int(v), src
        except Exception:
            pass
    v, src = pick("language", "lang", "locale")
    if v:
        out["language"], out["sources"]["language"] = str(v), src
    v, src = pick("template", "template_path", "template_pptx", "template_file")
    if v:
        out["template"], out["sources"]["template"] = str(v), src
    v, src = pick("starting_deck", "deck", "starting_pptx", "starting_deck_path")
    if v:
        out["starting_deck"], out["sources"]["starting_deck"] = str(v), src
    v, src = pick("output_contract", "contract")
    if v is not None:
        out["output_contract"], out["sources"]["output_contract"] = v, src

    t = task_text or ""
    if not out.get("slide_count_target"):
        m = re.search(r"(?:固定|共|总计|总页数|slide\s*count|slides?|页数|pages?)[^\d\n]{0,12}(\d{1,2}|[一二两三四五六七八九十]{1,3})\s*(?:页|p\b|slides?)", t, re.I)
        if not m:
            m = re.search(r"(\d{1,2}|[一二两三四五六七八九十]{1,3})\s*(?:页|slides?)\s*(?:PPT|演示|汇报|固定|以内|左右)?", t, re.I)
        if m:
            n = _cn_to_int(m.group(1))
            if n is not None and 3 <= n <= 40:
                out["slide_count_target"] = n
                out["sources"]["slide_count_target"] = "task.md"
    if not out.get("duration_min"):
        m = re.search(r"(\d{1,2}(?:\.\d)?|[一二两三四五六七八九十]{1,3})\s*(?:分钟|min(?:ute)?s?)", t, re.I)
        if m:
            raw = m.group(1)
            try:
                val = float(raw)
            except ValueError:
                val = float(_cn_to_int(raw) or 0)
            if val > 0:
                out["duration_min"] = val
                out["sources"]["duration_min"] = "task.md"
    if not out.get("audience"):
        m = re.search(r"(?:受众|audience)\s*[:：]\s*([^\n,，;；。.!?！？]{2,40})", t, re.I)
        if m:
            out["audience"] = m.group(1).strip()
            out["sources"]["audience"] = "task.md"
    if not out.get("language"):
        cjk = len(re.findall(r"[\u4e00-\u9fff]", t))
        out["language"] = "zh" if cjk > max(20, len(t) * 0.05) else "en"
        out["sources"]["language"] = "task.md:heuristic"
    return out


def _read_task_text(input_dir: str) -> str:
    for name in ("task.md", "README.md", "prompt.md"):
        p = os.path.join(input_dir, name)
        if os.path.exists(p):
            try:
                return open(p, "r", encoding="utf-8-sig", errors="replace").read()
            except Exception:
                pass
    return ""


def _first_sentence(text: str, maxlen: int = 180) -> str:
    s = re.sub(r"\s+", " ", text or "").strip()
    if not s:
        return ""
    m = re.match(r"(.{20,%d}?[.!?。！？])(?:\s|$)" % maxlen, s)
    return (m.group(1) if m else s[:maxlen]).strip()


def _headings(pages: list[str]) -> list[dict]:
    """Find short heading-like lines with page numbers."""
    out = []
    for pno, page in enumerate(pages, start=1):
        for ln in page.splitlines():
            s = ln.strip()
            if 3 <= len(s) <= 80 and not re.search(r"^\d+\s*$", s):
                if re.match(r"^(\d+(\.\d+)*\.?\s+[A-Z\u4e00-\u9fff]|Abstract|Introduction|Background|Methods?|Results?|Discussion|Conclusion|Limitations?|References|摘要|引言|方法|结果|讨论|结论|局限)", s):
                    out.append({"page": pno, "text": s})
            if len(out) >= 40:
                return out
    return out


def _choose_template(input_dir: str, case: dict | None):
    case = case if isinstance(case, dict) else {}
    for k in ("template", "template_path", "template_pptx", "template_file"):
        v = case.get(k)
        if isinstance(v, str) and v.strip():
            cand = v if os.path.isabs(v) else os.path.join(input_dir, v)
            if os.path.exists(cand):
                return cand
    found = []
    for dp, dn, fn in os.walk(input_dir):
        dn[:] = [d for d in dn if not d.startswith(".") and d not in ("__pycache__", "__MACOSX")]
        for f in sorted(fn):
            if f.lower().endswith((".pptx", ".potx", ".pptm", ".potm")):
                fp = os.path.join(dp, f)
                low = f.lower()
                if "template" in low or "模板" in low or low.endswith((".potx", ".potm")):
                    found.insert(0, fp)
                else:
                    found.append(fp)
    return found[0] if found else None


def _choose_starting_deck(input_dir: str, case: dict | None, template_path: str | None):
    case = case if isinstance(case, dict) else {}
    for k in ("starting_deck", "deck", "starting_pptx", "starting_deck_path"):
        v = case.get(k)
        if isinstance(v, str) and v.strip():
            cand = v if os.path.isabs(v) else os.path.join(input_dir, v)
            if os.path.exists(cand):
                return cand
    for dp, dn, fn in os.walk(input_dir):
        dn[:] = [d for d in dn if not d.startswith(".") and d not in ("__pycache__", "__MACOSX")]
        for f in sorted(fn):
            if f.lower().endswith((".pptx", ".pptm")) and "template" not in f.lower() and "模板" not in f.lower():
                fp = os.path.join(dp, f)
                if template_path and os.path.abspath(fp) == os.path.abspath(template_path):
                    continue
                return fp
    return None


def _bullets_from_page(page_text: str, limit: int = 4, max_chars: int = 140) -> list[str]:
    lines = [re.sub(r"\s+", " ", l).strip() for l in (page_text or "").splitlines()]
    cand = [l for l in lines if 30 <= len(l) <= max_chars and not l.startswith(("<!--", "#", "|"))]
    if not cand:
        cand = [l for l in lines if 12 <= len(l) <= max_chars]
    return cand[:limit]


def _caption_anchor(c: dict) -> str:
    page = c.get("page") or 1
    label = (c.get("label") or ("Figure" if c.get("kind") == "figure" else "Table")).strip()
    if label.lower().startswith("fig"):
        label = "Fig."
    elif label.lower().startswith("tab"):
        label = "Table"
    num = c.get("number") or ""
    return f"p.{page} {label} {num}".strip()


def draft_plan(input_dir: str, out_plan: str, work_dir: str, manifest: dict | None = None,
               template_path: str | None = None, case_path: str | None = None,
               slide_count: int | None = None, language: str | None = None) -> dict:
    """Create a conservative draft deck_plan.json from extracted material.

    Returns {"plan_path", "plan", "notes", "warnings"}. All slides carry `_draft: true`.
    """
    ensure_dir(work_dir)
    ensure_dir(os.path.dirname(os.path.abspath(out_plan)))
    manifest = manifest or {}
    case = read_json(case_path) if case_path else None
    task_text = _read_task_text(input_dir)
    ctx = parse_task_constraints(case, task_text)
    template_path = template_path or ctx.get("template") or _choose_template(input_dir, case)
    if ctx.get("template") and not os.path.exists(str(ctx["template"])) and template_path:
        pass
    docs_meta = []
    # manifest structure from extract_source
    for d in manifest.get("documents", []) or []:
        docs_meta.append(d)
    figures = manifest.get("figures", []) or []
    tables = manifest.get("tables", []) or []
    asset_dir = os.path.join(work_dir, "assets")
    ensure_dir(asset_dir)

    # source pages from source_text.md
    src_text_path = manifest.get("source_text_md") or os.path.join(os.path.dirname(out_plan), "source", "source_text.md")
    pages = []
    if src_text_path and os.path.exists(src_text_path):
        raw = open(src_text_path, "r", encoding="utf-8-sig", errors="replace").read()
        parts = re.split(r"<!--\s*page:\s*(\d+)\s*-->", raw)
        if len(parts) > 2:
            for i in range(1, len(parts), 2):
                pages.append(parts[i + 1] if i + 1 < len(parts) else "")
        else:
            pages = [raw]
    if not pages and docs_meta and docs_meta[0].get("first_page_head"):
        pages = ["\n".join(docs_meta[0]["first_page_head"])]

    title = ctx.get("title") or "Research presentation"
    first_doc = docs_meta[0] if docs_meta else {}
    head = (first_doc.get("first_page_head") or [])[:4]
    if not ctx.get("title") and head:
        cand = head[0]
        if 8 <= len(cand) <= 140:
            title = cand
    if not ctx.get("title"):
        for d in docs_meta:
            base = os.path.splitext(os.path.basename(d.get("rel", "")))[0]
            if base:
                title = base.replace("_", " ").replace("-", " ").strip()
                break

    lang = language or ctx.get("language") or "zh" if re.search(r"[\u4e00-\u9fff]", title) else (language or ctx.get("language") or "en")
    if lang not in ("zh", "en"):
        lang = "zh" if str(lang).lower().startswith("zh") else "en"

    target = slide_count or ctx.get("slide_count_target") or 0
    if not target:
        n_fig = len([f for f in figures if f.get("image_candidates") or f.get("path")]) or len(figures)
        n_tab = len(tables)
        target = 6 + min(3, n_fig) + min(2, n_tab)
        target = max(6, min(12, target))

    headings = _headings(pages)
    abstract = ""
    for pg in pages[:2]:
        m = re.search(r"(?is)(abstract|摘要)\s*[:：.]?\s*(.{60,1200}?)(?:\n\s*\n|\n(?:1[\.\s]|Introduction|引言))", pg)
        if m:
            abstract = m.group(2)
            break
    if not abstract and pages:
        abstract = " ".join(_bullets_from_page(pages[0], limit=5, max_chars=220))[:700]

    # copy figure/table candidates into work assets so the plan is relocatable
    def materialize(c, idx):
        cands = c.get("image_candidates") or []
        if not cands:
            return None
        p = cands[0].get("path")
        if not p or not os.path.exists(p):
            return None
        ext = os.path.splitext(p)[1] or ".png"
        dst = os.path.join(asset_dir, f"draft_{c.get('kind', 'figure')}_{idx}{ext}")
        try:
            shutil.copyfile(p, dst)
            return os.path.relpath(dst, os.path.dirname(os.path.abspath(out_plan))).replace("\\", "/")
        except Exception:
            return p

    slides: list[dict] = []
    # 1 cover
    slides.append({
        "id": "S01", "kind": "cover", "title": title,
        "subtitle": ctx.get("audience") or "",
        "notes": "Draft opening: state the paper topic, why the audience should care, and the one-sentence takeaway. Review before presenting.",
        "evidence": [{"anchor": "p.1", "claim": "title and topic from the first page", "type": "text"}],
        "_draft": True,
    })

    def add_slide(kind, s_title, bullets=None, **extra):
        ev = extra.get("evidence") or []
        anchor = ""
        try:
            anchor = ev[0].get("anchor", "") if ev and isinstance(ev[0], dict) else ""
        except Exception:
            anchor = ""
        notes_snip = ""
        for b in (bullets or []):
            t = b.get("text", b) if isinstance(b, dict) else str(b)
            t = re.sub(r"\s+", " ", str(t)).strip()
            if len(t) >= 24 and not re.match(r"(?i)^\s*(draft|todo|placeholder)", t):
                notes_snip = t[:180]
                break
        notes_line = (f"口播草稿（源自 {anchor or 'source'}）：{notes_snip} 请核对原文后改为自然讲稿，并补足与上一页的衔接。"
                      if notes_snip else "Draft notes: explain this slide's claim and how it follows from the previous slide. Replace with a verified spoken script.")
        slides.append({
            "id": f"S{len(slides)+1:02d}", "kind": kind, "title": s_title,
            "bullets": bullets or [], "notes": notes_line,
            "evidence": extra.pop("evidence", []), "_draft": True, **extra,
        })

    # figure/table/chart candidates (bounded by target)
    fig_entries = []
    for i, c in enumerate(figures[:6], start=1):
        p = materialize(c, i)
        if p:
            fig_entries.append((c, p))
    tab_entries = [t for t in tables if t.get("rows")][:3]

    # narrative slides from headings/abstract/pages
    if abstract:
        add_slide("claim", f"Main claim: {title[:70]}",
                  _bullets_from_page(abstract, limit=4, max_chars=150) or [abstract[:150]],
                  evidence=[{"anchor": "p.1 Abstract", "claim": "draft claim extracted from abstract", "type": "text"}])
    if headings:
        for h in headings[:4]:
            if len(slides) >= target - 2 - min(2, len(fig_entries)) - min(2, len(tab_entries)):
                break
            if re.match(r"(?i)(references|参考文献|acknowledg)", h["text"]):
                continue
            page_text = pages[h["page"] - 1] if h["page"] - 1 < len(pages) else ""
            add_slide("content", h["text"][:80], _bullets_from_page(page_text, limit=3, max_chars=130),
                      evidence=[{"anchor": f"p.{h['page']}", "claim": "section heading and surrounding text", "type": "text"}])
    for c, p in fig_entries[:2]:
        cap = c.get("text") or f"Figure {c.get('number', '')}"
        add_slide("figure", cap[:90],
                  figure={"path": p, "caption": cap[:180], "source_ref": _caption_anchor(c),
                          "mode": "contain", "alt": cap[:180]},
                  evidence=[{"anchor": _caption_anchor(c), "claim": "figure caption from source", "type": "figure"}])
    for t in tab_entries[:1]:
        rows = t.get("rows") or []
        header = t.get("header") or (rows[0] if rows else [])
        body = rows[1:] if t.get("header") else rows
        if header and body:
            add_slide("table", (t.get("text") or "Source table")[:90],
                      table={"columns": [str(x) for x in header[:8]],
                             "rows": [[str(x) for x in r[:8]] for r in body[:8]],
                             "caption": (t.get("text") or "")[:160], "source_ref": _caption_anchor(t)},
                      evidence=[{"anchor": _caption_anchor(t), "claim": "table rows/columns from source text heuristic (verify against PDF)", "type": "table"}])
    if tab_entries and len(slides) < target - 1:
        t = tab_entries[0]
        rows = t.get("rows") or []
        header = t.get("header") or (rows[0] if rows else [])
        body = rows[1:] if t.get("header") else rows
        # only build a chart draft if numeric columns are unambiguous
        if header and body and len(header) >= 2:
            try:
                cats = [str(r[0]) for r in body[:8]]
                series = []
                for ci in range(1, min(len(header), 4)):
                    vals = []
                    for r in body[:8]:
                        if ci < len(r):
                            v = float(re.sub(r"[^0-9.\-]", "", str(r[ci])))
                            vals.append(v)
                        else:
                            raise ValueError
                    if len(vals) == len(cats) and vals:
                        series.append({"name": str(header[ci]), "values": vals})
                if series:
                    add_slide("chart", (t.get("text") or "Data chart")[:90],
                              chart={"type": "column", "categories": cats, "series": series,
                                     "caption": (t.get("text") or "")[:160], "source_ref": _caption_anchor(t)},
                              evidence=[{"anchor": _caption_anchor(t), "claim": "numeric table columns parsed by heuristic; verify chart values", "type": "data"}])
            except Exception:
                pass

    # conclusion / limitations / reference
    if len(slides) < target:
        add_slide("limitations", "Limitations and uncertainty",
                  ["Draft: list limitations stated in the source; if none are explicit, state the study's scope and what cannot be concluded."],
                  evidence=[{"anchor": "p.1", "claim": "scope/limitations placeholder", "type": "text"}])
    if len(slides) < target:
        add_slide("conclusion", f"Conclusion: {title[:70]}",
                  ["Draft: restate the main finding, its evidence page, and the next step for the audience."],
                  evidence=[{"anchor": "p.1", "claim": "conclusion placeholder", "type": "text"}])
    if len(slides) < target:
        ref = first_doc.get("first_page_head") or []
        add_slide("reference", "Reference",
                  [(" / ".join(ref[:3])[:200] if ref else "Full citation from the source material (DOI/arXiv if present).")],
                  evidence=[{"anchor": "p.1", "claim": "source citation", "type": "text"}])

    # trim or pad to exact target
    while len(slides) > target and len(slides) > 1:
        # remove last non-cover, non-reference first; else last
        idx = next((i for i in range(len(slides) - 1, 0, -1) if slides[i].get("kind") not in ("cover", "reference")), len(slides) - 1)
        slides.pop(idx)
    pad_i = 0
    while len(slides) < target:
        pad_i += 1
        page_i = min(len(pages), 1 + (pad_i % max(1, len(pages))))
        pg = pages[page_i - 1] if page_i - 1 < len(pages) else ""
        add_slide("content", f"Key point {len(slides)+1}",
                  _bullets_from_page(pg, limit=3, max_chars=130) or ["Draft: add the key point and its source anchor."],
                  evidence=[{"anchor": f"p.{page_i}", "claim": "draft point from source page", "type": "text"}])
    for i, s in enumerate(slides, start=1):
        s["id"] = f"S{i:02d}"

    plan = {
        "schema_version": "1.2",
        "_draft": True,
        "_note": "Generated draft from extract-source; review every claim/number/quote against the source before presenting. Draft bullets are extracted lines or explicit placeholders.",
        "case_id": ctx.get("case_id") or (case or {}).get("case_id") or "case",
        "meta": {
            "title": title,
            "subtitle": ctx.get("audience") or "",
            "language": lang,
            "audience": ctx.get("audience") or "",
            "duration_min": ctx.get("duration_min") or max(3, round(target * 0.75)),
            "slide_count_target": target,
            "footer": title[:60],
            "page_numbers": True,
            "cover_no_footer": True,
        },
        "slides": slides,
    }
    if template_path:
        try:
            from . import ooxml
            trep = ooxml.inspect_template(template_path) if hasattr(ooxml, "inspect_template") else None
        except Exception:
            trep = None
    write_json(out_plan, plan)
    return {
        "ok": True, "plan_path": out_plan, "plan": plan,
        "slides": len(slides), "template": template_path,
        "constraints": ctx,
        "notes": ["draft slides are marked _draft and contain extracted lines/placeholders; review before build",
                  "table rows and chart values from PDF layout heuristics must be verified against the PDF"],
    }


def autofix_plan(plan: dict, manifest: dict | None = None, template_report: dict | None = None,
                 plan_path: str | None = None, adjust_target: bool = False) -> dict:
    """Repair common plan omissions without inventing science.

    Fills ids, alt text, figure captions/source_ref from manifest, evidence anchors
    for exhibit slides, notes placeholders (explicitly marked), and optionally
    reconciles slide_count_target to the actual slide count.
    """
    fixes, warnings, errors = [], [], []
    if not isinstance(plan, dict):
        return {"ok": False, "errors": ["plan is not an object"], "warnings": [], "fixes": []}
    manifest = manifest or {}
    figs = manifest.get("figures", []) or []
    tabs = manifest.get("tables", []) or []
    slides = plan.get("slides") or []
    meta = plan.setdefault("meta", {}) if isinstance(plan.get("meta"), dict) or "meta" not in plan else plan.get("meta") or {}

    def find_caption(kind, sources=None):
        pool = tabs if kind == "table" else figs
        if sources:
            for c in pool:
                src = str(c.get("source") or "")
                if any(s and (s in src or src.endswith(os.path.basename(s))) for s in sources if s):
                    return c
        return pool[0] if pool else None

    for i, s in enumerate(slides, start=1):
        if not isinstance(s, dict):
            continue
        if not str(s.get("id") or "").strip():
            s["id"] = f"S{i:02d}"
            fixes.append(f"slides[{i}].id -> {s['id']}")
        kind = s.get("kind") or "content"
        if not s.get("kind"):
            s["kind"] = kind
            fixes.append(f"slides[{i}].kind -> content")
        if kind not in ("cover", "section") and not (isinstance(s.get("title"), str) and s["title"].strip()):
            s["title"] = "Draft title — replace with the slide's takeaway"
            fixes.append(f"slides[{i}].title placeholder added (review required)")
        # exhibits: caption/source_ref/alt from manifest
        fig = s.get("figure") if isinstance(s.get("figure"), dict) else None
        figs_list = s.get("figures") if isinstance(s.get("figures"), list) else None
        if fig or figs_list:
            for j, f in enumerate(([fig] if fig else []) + (figs_list or [])):
                if not isinstance(f, dict):
                    continue
                c = find_caption("figure")
                if not f.get("caption") and c:
                    f["caption"] = (c.get("text") or "")[:180]
                    fixes.append(f"slides[{i}].figure.caption filled from manifest caption")
                if not f.get("source_ref") and c:
                    f["source_ref"] = _caption_anchor(c)
                    fixes.append(f"slides[{i}].figure.source_ref filled -> {f['source_ref']}")
                if not f.get("alt") and (f.get("caption") or c):
                    f["alt"] = (f.get("caption") or c.get("text") or "")[:180]
                    fixes.append(f"slides[{i}].figure.alt filled")
        for ex_kind in ("table", "chart"):
            ex = s.get(ex_kind)
            if isinstance(ex, dict):
                c = find_caption(ex_kind)
                if not ex.get("caption") and c:
                    ex["caption"] = (c.get("text") or "")[:160]
                    fixes.append(f"slides[{i}].{ex_kind}.caption filled from manifest")
                if not ex.get("source_ref") and c:
                    ex["source_ref"] = _caption_anchor(c)
                    fixes.append(f"slides[{i}].{ex_kind}.source_ref filled -> {ex['source_ref']}")
                if not ex.get("alt") and (ex.get("caption") or ex.get("title") or c):
                    ex["alt"] = (ex.get("caption") or ex.get("title") or (c or {}).get("text") or "")[:180]
                    fixes.append(f"slides[{i}].{ex_kind}.alt filled")
        # evidence anchors: use exhibit caption or a page anchor when missing
        ev = s.get("evidence")
        if kind not in ("cover", "section") and (not isinstance(ev, list) or not ev):
            anchor = None
            for ex_kind in ("figure", "table", "chart"):
                ex = s.get(ex_kind)
                if isinstance(ex, dict) and ex.get("source_ref"):
                    anchor = ex["source_ref"]
                    break
            if not anchor and (s.get("bullets") or s.get("columns")):
                anchor = "p.1"
            if anchor:
                s["evidence"] = [{"anchor": anchor, "claim": "auto-filled anchor (verify against source)", "type": "text"}]
                fixes.append(f"slides[{i}].evidence auto-filled -> {anchor}")
        if kind not in ("cover", "section") and not str(s.get("notes") or "").strip():
            s["notes"] = ("Draft speaker notes: explain this slide's claim, its source anchor, and the transition to the next "
                          "slide. Replace before presenting.")
            fixes.append(f"slides[{i}].notes placeholder added (review required)")
    target = meta.get("slide_count_target")
    if adjust_target and target is not None and slides and int(target) != len(slides):
        meta["slide_count_target"] = len(slides)
        fixes.append(f"meta.slide_count_target adjusted {target} -> {len(slides)}")
    plan["schema_version"] = plan.get("schema_version") or "1.2"
    return {"ok": True, "errors": errors, "warnings": warnings, "fixes": fixes, "fix_count": len(fixes)}


def template_lint(report: dict) -> dict:
    """Check a template report for common template-authoring problems."""
    issues = []
    if not isinstance(report, dict):
        return {"ok": False, "issues": [{"level": "error", "code": "no_report", "message": "template report missing"}]}
    layouts = report.get("layouts", []) or []
    theme = report.get("theme", {}) or {}
    fonts = theme.get("fonts", {}) or {}
    colors = theme.get("colors", {}) or {}
    if not layouts:
        issues.append({"level": "error", "code": "no_layouts", "message": "template has no slide layouts that python-pptx/OOXML can read"})
    if len(layouts) < 2:
        issues.append({"level": "warn", "code": "few_layouts", "message": f"only {len(layouts)} layout(s); content slides will fall back to safe rectangles"})
    no_content = []
    no_title = []
    no_pic = []
    no_caption = []
    duplicates = {}
    idx_dupes = []
    for l in layouts:
        name = l.get("name") or "?"
        phs = l.get("placeholders", []) or []
        types = {str(p.get("type") or "").upper() for p in phs}
        names_lower = {str(p.get("type") or "").lower() for p in phs}
        if not any(t in types for t in ("TITLE", "CTR_TITLE")):
            no_title.append(name)
        if not any(t in types for t in ("BODY", "OBJECT", "TABLE", "CHART", "PIC", "PICTURE", "OBJ")) and not any("body" in x or "obj" in x for x in names_lower):
            no_content.append(name)
        if not any(t in types for t in ("PIC", "PICTURE")) and not any("pic" in x for x in names_lower):
            no_pic.append(name)
        if not any(t in types for t in ("BODY", "OBJECT")) and not any("body" in x or "obj" in x for x in names_lower):
            no_caption.append(name)
        seen_idx = {}
        for p in phs:
            idx = p.get("idx")
            seen_idx[idx] = seen_idx.get(idx, 0) + 1
        for idx, cnt in seen_idx.items():
            if idx is not None and cnt > 1:
                idx_dupes.append({"layout": name, "idx": idx, "count": cnt})
    if no_title:
        issues.append({"level": "warn", "code": "layouts_without_title", "message": f"layouts without a TITLE placeholder: {no_title[:8]}"})
    if no_content:
        issues.append({"level": "warn", "code": "layouts_without_content", "message": f"layouts without a content/body/object placeholder: {no_content[:8]}"})
    if no_pic:
        issues.append({"level": "info", "code": "no_picture_placeholder", "message": "no PIC placeholder in any layout; figure slides will use contain-fit picture shapes"})
    if idx_dupes:
        issues.append({"level": "warn", "code": "duplicate_placeholder_idx", "message": f"duplicate placeholder idx inside layouts: {idx_dupes[:8]}"})
    if not fonts.get("major", {}).get("latin") and not fonts.get("minor", {}).get("latin"):
        issues.append({"level": "warn", "code": "no_theme_fonts", "message": "theme has no major/minor latin fonts; template defaults will be used"})
    if not fonts.get("minor", {}).get("ea"):
        issues.append({"level": "info", "code": "no_ea_font", "message": "theme minor font has no East Asian (ea) slot; CJK runs rely on the renderer's fallback font"})
    if len(colors) < 6:
        issues.append({"level": "warn", "code": "sparse_theme_colors", "message": f"theme color scheme has only {len(colors)} entries"})
    ss = report.get("slide_size", {}) or {}
    if ss and ss.get("width_in") and ss.get("height_in"):
        w, h = ss.get("width_in"), ss.get("height_in")
        if abs(w / h - 16 / 9) > 0.05 and abs(w / h - 4 / 3) > 0.05:
            issues.append({"level": "info", "code": "unusual_aspect", "message": f"slide aspect {w}x{h} in is not 16:9 or 4:3; proportional margins will be used"})
    # latent footer / slide number presence (best effort; report may carry `latent` placeholders)
    latent = set()
    for l in layouts:
        for p in l.get("placeholders", []) or []:
            if p.get("latent"):
                latent.add(str(p.get("type") or "").lower())
    if "ftr" not in latent and "sldnum" not in latent:
        issues.append({"level": "info", "code": "no_latent_footer_number", "message": "layouts do not expose latent footer/slide-number placeholders; footer defaults will be used"})
    errs = [i for i in issues if i["level"] == "error"]
    return {"ok": not errs, "issues": issues,
            "stats": {"layouts": len(layouts), "masters": report.get("master_count") or len(report.get("masters", [])),
                      "theme_colors": len(colors), "layouts_without_title": len(no_title),
                      "layouts_without_content": len(no_content)}}
