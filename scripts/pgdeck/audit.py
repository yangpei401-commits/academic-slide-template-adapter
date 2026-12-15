"""Independent audit of a built/adapted deck.

Checks template inheritance, placeholder linkage, text fit, font/contrast
safety, image distortion/PPI, slide bounds, notes, footer/page numbers and
evidence anchors / numeric claims against the extracted source manifest.
"""
from __future__ import annotations

import os
import re
from typing import Any

from lxml import etree

from . import ooxml, textfit
from .util import (die, emu_to_in, emu_to_pt, ensure_dir, norm_ws, read_json, sha256_file, write_json)

try:
    from pptx import Presentation
    from pptx.oxml.ns import qn
    HAS_PPTX = True
except Exception as _e:  # pragma: no cover
    HAS_PPTX = False
    _PPTX_ERR = str(_e)

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
EMU_IN = 914400.0

CAPTION_LEAD_RE = re.compile(
    r"^\s*(?P<label>Extended\s+Data\s+Fig(?:ure)?\.?|Supplementary\s+Fig(?:ure)?\.?|Figure|Fig\.?|Table|Tab\.?|图|表)"
    r"\s*(?P<num>[0-9]+[A-Za-z]?)", re.IGNORECASE)
NUM_RE = re.compile(r"(?<![\w.])[-+]?\d[\d,]*(?:\.\d+)?%?")
ANCHOR_PAGE_RE = re.compile(r"(?:pp?\.?\s*|page\s*|第\s*)(\d+)", re.IGNORECASE)
ANCHOR_FIG_RE = re.compile(r"(?:Fig(?:ure)?s?\.?\s*|图\s*)([0-9]+[A-Za-z]?)", re.IGNORECASE)
ANCHOR_TAB_RE = re.compile(r"(?:Table|Tab\.?|表)\s*([0-9]+[A-Za-z]?)", re.IGNORECASE)


def _ph_type(shape):
    try:
        if shape.is_placeholder:
            t = str(shape.placeholder_format.type)
            return (t.split("(")[0] if "(" in t else t).split(".")[-1].strip()
    except Exception:
        pass
    return None


def _rel_lum(hexstr):
    try:
        r, g, b = int(hexstr[0:2], 16) / 255.0, int(hexstr[2:4], 16) / 255.0, int(hexstr[4:6], 16) / 255.0
    except Exception:
        return 0.0
    f = lambda c: c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b)


def _contrast(h1, h2):
    l1, l2 = _rel_lum(h1) + 0.05, _rel_lum(h2) + 0.05
    return round(max(l1, l2) / min(l1, l2), 3)


def _scheme_hex(theme: dict, token: str):
    colors = (theme or {}).get("colors", {})
    t = (token or "").strip()
    alias = {"tx1": "dk1", "tx2": "dk2", "bg1": "lt1", "bg2": "lt2"}
    return colors.get(alias.get(t, t))


def _color_of_run(run, theme: dict):
    """Return hex color if explicitly set on run (srgbClr or schemeClr), else None."""
    try:
        rPr = run._r.rPr
        if rPr is None:
            return None
        sf = rPr.find(qn("a:solidFill"))
        if sf is None:
            return None
        srgb = sf.find(qn("a:srgbClr"))
        if srgb is not None:
            return (srgb.get("val") or "").upper() or None
        sc = sf.find(qn("a:schemeClr"))
        if sc is not None:
            return _scheme_hex(theme, sc.get("val", ""))
    except Exception:
        pass
    return None


def _slide_bg_hex(slide, theme):
    try:
        bg = slide._element.find(qn("p:cSld")).find(qn("p:bg"))
        if bg is not None:
            srgb = bg.find(".//" + qn("a:srgbClr"))
            if srgb is not None:
                return (srgb.get("val") or "").upper()
            sc = bg.find(".//" + qn("a:schemeClr"))
            if sc is not None:
                return _scheme_hex(theme, sc.get("val", ""))
    except Exception:
        pass
    return theme.get("colors", {}).get("lt1", "FFFFFF")


def _layout_defaults_map(deck_report: dict):
    """(layout_part, ph_idx) -> {sizes, insets}; plus per-layout master styles."""
    out = {}
    for m in deck_report.get("masters", []):
        for l in m.get("layouts", []):
            part = l["part"].lstrip("/")
            for p in l.get("placeholders", []):
                out[(part, p.get("idx"))] = p
    return out


def _master_styles_for_layout(deck_report: dict, layout_part: str):
    for m in deck_report.get("masters", []):
        for l in m.get("layouts", []):
            if l["part"].lstrip("/") == layout_part.lstrip("/"):
                return m.get("tx_styles_pt") or {}
    return {}


def _resolve_para(para, shape, ph_t, layout_part, layout_ph_map, master_styles, default_style, theme):
    sizes = []
    bolds = []
    colors = []
    for run in para.runs:
        if not (run.text or "").strip():
            continue
        sz = None
        if run.font.size is not None:
            sz = float(run.font.size.pt)
        elif para._p.pPr is not None:
            dr = para._p.pPr.find(qn("a:defRPr"))
            if dr is not None and dr.get("sz"):
                sz = float(dr.get("sz")) / 100.0
        if sz is None:
            lvl = int(para.level or 0) + 1
            ph_info = None
            if shape.is_placeholder:
                ph_info = layout_ph_map.get((layout_part, shape.placeholder_format.idx))
            if ph_info and (ph_info.get("default_sizes_pt") or {}).get(lvl):
                sz = float(ph_info["default_sizes_pt"][lvl])
            elif ph_info and (ph_info.get("default_sizes_pt") or {}).get(1):
                sz = float(ph_info["default_sizes_pt"][1])
            elif ph_t in ("TITLE", "CENTER_TITLE", "VERTICAL_TITLE"):
                sz = float((master_styles.get("titleStyle") or {}).get(lvl) or default_style.get(lvl) or 32)
            elif ph_t in ("SUBTITLE",):
                sz = float((master_styles.get("bodyStyle") or {}).get(lvl) or default_style.get(lvl) or 20)
            else:
                sz = float((master_styles.get("bodyStyle") or {}).get(lvl) or default_style.get(lvl) or 18)
        sizes.append(sz)
        bolds.append(bool(run.font.bold))
        c = _color_of_run(run, theme)
        if c:
            colors.append(c)
    txt = "".join(r.text for r in para.runs) or (para.text or "")
    size = max(sizes) if sizes else 18.0
    return {"text": txt, "size_pt": size, "bold": any(bolds), "level": int(para.level or 0),
            "colors": colors, "runs": [(r.text, s) for r, s in zip([x for x in para.runs if (x.text or "").strip()], sizes)]}


def _shape_insets(shape, ph_info):
    ins = {"l": 7.2, "t": 3.6, "r": 7.2, "b": 3.6}
    explicit = {}
    try:
        bodyPr = shape.text_frame._txBody.bodyPr
        for k, attr in (("l", "lIns"), ("t", "tIns"), ("r", "rIns"), ("b", "bIns")):
            v = bodyPr.get(attr)
            if v is not None:
                ins[k] = round(int(v) / 12700.0, 2)
                explicit[k] = True
    except Exception:
        pass
    if ph_info and ph_info.get("insets_emu"):
        for k in ins:
            if k not in explicit:
                ins[k] = round(ph_info["insets_emu"].get(k + "Ins", int(ins[k] * 12700)) / 12700.0, 2)
    return ins


def _norm_num(tok: str):
    t = tok.strip().replace(",", "")
    if t.endswith("%"):
        return t
    return t


def _extract_slide_text(slide, plan_slide):
    texts = []
    for sh in slide.shapes:
        if getattr(sh, "has_text_frame", False) and sh.has_text_frame and sh.text_frame.text.strip():
            texts.append(sh.text_frame.text)
        if getattr(sh, "has_table", False) and sh.has_table:
            for row in sh.table.rows:
                for c in row.cells:
                    if c.text.strip():
                        texts.append(c.text)
    # plan-level captions/metrics are visible even if layout differs
    if plan_slide:
        texts.append(str(plan_slide.get("title") or ""))
        for b in plan_slide.get("bullets") or []:
            texts.append(str(b.get("text", b) if isinstance(b, dict) else b))
        for m in plan_slide.get("metrics") or []:
            texts.append(f"{m.get('value', '')} {m.get('label', '')}")
        for k in ("figure", "table", "chart"):
            obj = plan_slide.get(k) or {}
            if isinstance(obj, dict):
                texts.append(str(obj.get("caption") or ""))
    return "\n".join(texts)


def audit_deck(pptx_path: str, template_path: str | None = None, plan_path: str | None = None,
               source_manifest_path: str | None = None, work_dir: str | None = None) -> dict:
    if not HAS_PPTX:
        die(f"python-pptx is required for audit: {_PPTX_ERR}", 3)
    if not os.path.exists(pptx_path):
        die(f"Deck not found: {pptx_path}", 2)
    work_dir = work_dir or os.path.dirname(os.path.abspath(pptx_path))
    ensure_dir(work_dir)
    prs = Presentation(pptx_path)
    deck_rep = ooxml.inspect_template(pptx_path)
    tpl_rep = ooxml.inspect_template(template_path) if template_path and os.path.exists(template_path) else None
    theme = deck_rep.get("theme") or {}
    layout_ph_map = _layout_defaults_map(deck_rep)
    default_style = deck_rep.get("default_text_style_pt") or {}
    plan = read_json(plan_path) if plan_path else None
    plan_slides = (plan or {}).get("slides") or []
    meta = (plan or {}).get("meta") or {}
    manifest = read_json(source_manifest_path) if source_manifest_path else None

    sw, sh = prs.slide_width, prs.slide_height
    sw_in, sh_in = sw / EMU_IN, sh / EMU_IN
    findings = []  # global
    slide_reports = []
    layout_usage = {}
    title_sizes = []
    footer_texts = {}
    slide_numbers_present = 0
    totals = {"slides_with_placeholder_shapes": 0, "placeholder_shapes": 0, "pictures": 0, "tables": 0, "charts": 0}

    def add(rep, level, code, msg, **extra):
        rep["issues"].append({"level": level, "code": code, "message": msg, **extra})

    # ---------- global template compliance ----------
    if tpl_rep:
        if (tpl_rep["slide_size"].get("cx_emu"), tpl_rep["slide_size"].get("cy_emu")) != (sw, sh):
            findings.append({"level": "fail", "code": "slide_size_mismatch",
                             "message": f"Deck slide size {sw_in}x{sh_in}in differs from template", "slide": None})
        tcols = (tpl_rep.get("theme") or {}).get("colors") or {}
        dcols = theme.get("colors") or {}
        col_diff = {k: (tcols.get(k), dcols.get(k)) for k in set(tcols) | set(dcols) if tcols.get(k) != dcols.get(k)}
        if col_diff:
            findings.append({"level": "warn", "code": "theme_color_diff", "message": f"Theme colors differ from template: {list(col_diff)[:4]}", "slide": None})
        tpl_layout_parts = {l["part"].lstrip("/") for l in tpl_rep.get("layouts", [])}
        tpl_layout_names = {l["name"] for l in tpl_rep.get("layouts", [])}
        tpl_master_parts = {m["part"].lstrip("/") for m in tpl_rep.get("masters", [])}

    # ---------- evidence setup ----------
    src_text = ""
    if manifest:
        stp = manifest.get("source_text_md")
        if stp and os.path.exists(stp):
            try:
                src_text = open(stp, "r", encoding="utf-8", errors="replace").read()
            except Exception:
                src_text = ""
        manifest_pages = 0
        for d in manifest.get("documents", []):
            manifest_pages = max(manifest_pages, int(d.get("pages") or 0))
        src_norm = re.sub(r"\s+", "", src_text).lower()
        src_nums = set(_norm_num(x) for x in NUM_RE.findall(src_text))
    else:
        manifest_pages = 0
        src_norm = ""
        src_nums = set()
    caps = []
    if manifest:
        caps = (manifest.get("figures") or []) + (manifest.get("tables") or [])

    # ---------- per-slide checks ----------
    for si, slide in enumerate(prs.slides, start=1):
        ps = plan_slides[si - 1] if si - 1 < len(plan_slides) else {}
        rep = {"slide": si, "slide_id": ps.get("id") or f"S{si:02d}", "kind": ps.get("kind"),
               "layout_name": None, "layout_part": None, "issues": [], "metrics": {},
               "evidence": [], "pictures": [], "fonts_used": [], "title_size_pt": None}
        add(rep, None, "", "") if False else None
        layout = slide.slide_layout
        layout_part = str(layout.part.partname).lstrip("/")
        rep["layout_name"] = layout.name
        rep["layout_part"] = layout_part
        layout_usage[layout.name] = layout_usage.get(layout.name, 0) + 1
        # --- template compliance per slide ---
        if tpl_rep:
            if layout_part not in tpl_layout_parts:
                add(rep, "fail", "layout_not_from_template",
                    f"Slide layout part {layout_part} is not a layout of the supplied template")
            if layout.name not in tpl_layout_names:
                add(rep, "warn", "layout_name_not_in_template", f"Layout name {layout.name!r} not found in template")
        cSld_layout = layout._element
        layout_ph = {}
        for sp in cSld_layout.findall(f".//{{{NS_P}}}sp"):
            ph = sp.find(f"./{{{NS_P}}}nvSpPr/{{{NS_P}}}nvPr/{{{NS_P}}}ph")
            if ph is not None:
                idx = int(ph.get("idx", "0")) if str(ph.get("idx", "0")).isdigit() else ph.get("idx")
                layout_ph[(idx, ph.get("type", "obj"))] = sp
                layout_ph[("idx", idx)] = sp
        ph_linked = 0
        title_geom = None
        # collect picture info for cross-checking placeholders
        slide_picture_count = 0
        for shape in slide.shapes:
            ph_t = _ph_type(shape)
            # --- slide-number field anywhere in the shape (before any text skip) ---
            try:
                xml = etree.tostring(shape._element, encoding="unicode")
                if 'type="slidenum"' in xml:
                    slide_numbers_present += 1
            except Exception:
                pass
            # --- placeholder linkage & inheritance ---
            if shape.is_placeholder:
                totals["placeholder_shapes"] += 1
                ph_linked += 1
                idx = shape.placeholder_format.idx
                sp_el = shape._element
                ph_el = sp_el.find(f"./{{{NS_P}}}nvSpPr/{{{NS_P}}}nvPr/{{{NS_P}}}ph")
                if ph_el is None:
                    ph_el = sp_el.find(f"./{{{NS_P}}}nvPicPr/{{{NS_P}}}nvPr/{{{NS_P}}}ph")
                ph_type_xml = ph_el.get("type", "obj") if ph_el is not None else "obj"
                if (idx, ph_type_xml) not in layout_ph and ("idx", idx) not in layout_ph:
                    add(rep, "warn", "placeholder_idx_not_in_layout",
                        f"Placeholder idx={idx} type={ph_type_xml} not found on layout {layout.name!r}")
                # explicit xfrm drift (works for p:sp and p:pic placeholders)
                xfrm = None
                try:
                    spPr = sp_el.find(qn("p:spPr"))
                    if spPr is not None:
                        xfrm = spPr.find(qn("a:xfrm"))
                except Exception:
                    xfrm = None
                if xfrm is not None:
                    lsp = layout_ph.get((idx, ph_type_xml))
                    if lsp is None:
                        lsp = layout_ph.get(("idx", idx))
                    if lsp is not None:
                        lx = lsp.find(qn("p:spPr"))
                        lx = lx.find(qn("a:xfrm")) if lx is not None else None
                        if lx is not None:
                            try:
                                lo = lx.find(qn("a:off")); le = lx.find(qn("a:ext"))
                                eo = xfrm.find(qn("a:off")); ee = xfrm.find(qn("a:ext"))
                                dl = abs(int(eo.get("x")) - int(lo.get("x"))) / EMU_IN
                                dt = abs(int(eo.get("y")) - int(lo.get("y"))) / EMU_IN
                                dw = abs(int(ee.get("cx")) - int(le.get("cx"))) / EMU_IN
                                dh = abs(int(ee.get("cy")) - int(le.get("cy"))) / EMU_IN
                                if max(dl, dt, dw, dh) > 0.02:
                                    add(rep, "warn", "placeholder_geometry_override",
                                        f"Placeholder idx={idx} overrides layout geometry by {max(dl,dt,dw,dh):.2f} in",
                                        delta_in=[round(dl, 3), round(dt, 3), round(dw, 3), round(dh, 3)])
                            except Exception:
                                pass
            # --- bounds ---
            try:
                l, t, w, h = shape.left, shape.top, shape.width, shape.height
                if None not in (l, t, w, h) and w > 0 and h > 0:
                    if l < -0.02 * EMU_IN or t < -0.02 * EMU_IN or l + w > sw + 0.02 * EMU_IN or t + h > sh + 0.02 * EMU_IN:
                        add(rep, "fail", "shape_out_of_bounds", f"Shape {shape.name!r} extends beyond the slide",
                            bounds_in=[round(l / EMU_IN, 2), round(t / EMU_IN, 2), round(w / EMU_IN, 2), round(h / EMU_IN, 2)])
            except Exception:
                pass
            # --- text frames ---
            if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
                tf = shape.text_frame
                full_text = tf.text or ""
                if not full_text.strip():
                    continue
                if ph_t in ("FOOTER", "DATE", "SLIDE_NUMBER"):
                    continue
                # skip our footer/page-number textboxes at very bottom with tiny text
                try:
                    if not shape.is_placeholder and t is not None and (t / EMU_IN) > 0.88 * sh_in and h is not None and h / EMU_IN < 0.45 and len(full_text.strip()) < 80:
                        if re.fullmatch(r"\d+\s*", full_text.strip()):
                            pass
                        footer_texts.setdefault(full_text.strip(), []).append(si)
                        continue
                except Exception:
                    pass
                if re.search(r"Click to add|单击此处|Lorem ipsum", full_text):
                    add(rep, "fail", "empty_placeholder_prompt", f"Placeholder prompt text remains in {shape.name!r}")
                ph_info = layout_ph_map.get((layout_part, shape.placeholder_format.idx)) if shape.is_placeholder else None
                master_styles = _master_styles_for_layout(deck_rep, layout_part)
                paras = []
                for para in tf.paragraphs:
                    if not (para.text or "").strip():
                        continue
                    rp = _resolve_para(para, shape, ph_t, layout_part, layout_ph_map, master_styles, default_style, theme)
                    if rp["text"].strip():
                        paras.append(rp)
                if not paras:
                    continue
                ins = _shape_insets(shape, ph_info)
                specs = []
                for p in paras:
                    specs.append({"text": p["text"], "size_pt": p["size_pt"], "bold": p["bold"], "level": p["level"],
                                  "space_before_pt": 0.0,
                                  "space_after_pt": 0.0 if shape.is_placeholder else round(p["size_pt"] * 0.3, 1),
                                  "line_spacing": 1.0 if shape.is_placeholder else 1.05,
                                  "indent_pt": (12.0 + 16.0 * p["level"] if p["level"] > 0 else 0.0)})
                est = textfit.estimate_paragraphs(specs, emu_to_pt(shape.width), emu_to_pt(shape.height), ins, None, None)
                # NOTE: audit measurement uses heuristic metrics (no font paths) -> tolerant threshold
                is_title = ph_t in ("TITLE", "CENTER_TITLE", "VERTICAL_TITLE")
                size_list = [p["size_pt"] for p in paras]
                max_sz, min_sz = max(size_list), min(size_list)
                rep["metrics"].setdefault("text_frames", []).append({
                    "name": shape.name, "role": "title" if is_title else "body",
                    "size_pt": round(max_sz, 1), "min_pt": round(min_sz, 1),
                    "overflow_ratio": est["overflow_ratio"],
                    "required_pt": est["required_pt"], "available_pt": est["available_pt"],
                    "placeholder": bool(shape.is_placeholder),
                })
                if is_title:
                    title_sizes.append((si, round(max_sz, 1), layout.name))
                    rep["title_size_pt"] = round(max_sz, 1)
                    try:
                        title_geom = (round(shape.left / EMU_IN, 3), round(shape.top / EMU_IN, 3), round(shape.width / EMU_IN, 3))
                    except Exception:
                        pass
                    if max_sz < 20:
                        add(rep, "fail", "title_too_small", f"Title font {max_sz:.1f}pt < 20pt on {shape.name!r}")
                is_caption = bool(re.match(
                    r"^\s*(Extended\s+Data\s+Fig(?:ure)?\.?|Supplementary\s+Fig(?:ure)?\.?|Figure|Fig\.?|Table|Tab\.?|图|表)\b",
                    full_text.strip(), re.IGNORECASE))
                if not is_title:
                    if is_caption:
                        if max_sz < 9:
                            add(rep, "fail", "caption_too_small", f"Caption font {max_sz:.1f}pt < 9pt on {shape.name!r}")
                        elif max_sz < 10:
                            add(rep, "warn", "caption_small", f"Caption font {max_sz:.1f}pt < 10pt on {shape.name!r}")
                    else:
                        if max_sz < 11:
                            add(rep, "fail", "body_too_small", f"Body text {max_sz:.1f}pt < 11pt on {shape.name!r}")
                        elif max_sz < 13.5:
                            add(rep, "warn", "body_below_14pt", f"Body text {max_sz:.1f}pt < 14pt on {shape.name!r}")
                # overflow: tolerance 8% because audit uses heuristic metrics
                if est["overflow_ratio"] > 1.08:
                    add(rep, "fail", "text_overflow",
                        f"Estimated text overflow x{est['overflow_ratio']} in {shape.name!r} ({est['required_pt']}pt > {est['available_pt']}pt at {max_sz:.1f}pt)",
                        overflow_ratio=est["overflow_ratio"])
                elif est["overflow_ratio"] > 1.0:
                    add(rep, "warn", "text_tight_fit", f"Text tight in {shape.name!r} (ratio {est['overflow_ratio']})")
                # contrast & explicit fonts
                bg = _slide_bg_hex(slide, theme)
                for p in paras:
                    for c in p["colors"]:
                        cr = _contrast(c, bg)
                        min_req = 3.0 if p["size_pt"] >= 18 else 4.5
                        if cr < min_req:
                            add(rep, "warn", "low_contrast", f"Contrast {cr} below {min_req} for color #{c} in {shape.name!r}")
                # collect explicit typefaces
                try:
                    rPrs = shape._element.findall(".//" + qn("a:rPr")) + shape._element.findall(".//" + qn("a:defRPr"))
                    for rPr in rPrs:
                        for tag in ("a:latin", "a:ea"):
                            el = rPr.find(qn(tag))
                            if el is not None and el.get("typeface"):
                                rep["fonts_used"].append(el.get("typeface"))
                except Exception:
                    pass
            # --- pictures ---
            is_pic = False
            try:
                is_pic = hasattr(shape, "image") and ("PICTURE" in str(getattr(shape, "shape_type", "")) or shape.is_placeholder)
            except Exception:
                is_pic = False
            if is_pic:
                try:
                    img = shape.image
                    iw, ih = img.size
                    l = float(shape.crop_left or 0); r = float(shape.crop_right or 0)
                    tcr = float(shape.crop_top or 0); b = float(shape.crop_bottom or 0)
                    if l + r >= 0.999 or tcr + b >= 0.999 or min(l, r, tcr, b) < 0:
                        add(rep, "fail", "invalid_crop", f"Invalid crop values on picture {shape.name!r}")
                    vis_w = iw * max(1e-3, 1 - l - r)
                    vis_h = ih * max(1e-3, 1 - tcr - b)
                    src_ratio = vis_w / vis_h
                    disp_w_in, disp_h_in = shape.width / EMU_IN, shape.height / EMU_IN
                    if disp_w_in <= 0.01 or disp_h_in <= 0.01:
                        add(rep, "fail", "image_invalid_dimensions", f"Picture {shape.name!r} has non-positive displayed size")
                        continue
                    disp_ratio = disp_w_in / disp_h_in
                    distortion = abs(disp_ratio / src_ratio - 1.0)
                    ppi = vis_w / disp_w_in if disp_w_in > 0 else 0
                    ext = (img.ext or "").lower()
                    vector = ext in ("wmf", "emf", "svg")
                    pinfo = {"name": shape.name, "ext": ext, "px": [iw, ih], "displayed_in": [round(disp_w_in, 3), round(disp_h_in, 3)],
                             "crop": [round(l, 3), round(tcr, 3), round(r, 3), round(b, 3)],
                             "aspect_distortion_pct": round(distortion * 100, 2), "effective_ppi": round(ppi, 1) if not vector else None,
                             "placeholder": bool(shape.is_placeholder)}
                    rep["pictures"].append(pinfo)
                    slide_picture_count += 1
                    totals["pictures"] += 1
                    if distortion > 0.015:
                        add(rep, "fail", "image_distorted", f"Picture {shape.name!r} aspect distortion {distortion*100:.2f}% > 1.5%", **pinfo)
                    if not vector:
                        if ppi < 72:
                            add(rep, "fail", "image_low_ppi", f"Picture {shape.name!r} effective {ppi:.0f} PPI < 72", **pinfo)
                        elif ppi < 100:
                            add(rep, "warn", "image_low_ppi", f"Picture {shape.name!r} effective {ppi:.0f} PPI < 100", **pinfo)
                except Exception as e:
                    add(rep, "warn", "picture_check_error", f"Could not inspect picture {shape.name!r}: {e}")
            # --- tables ---
            if getattr(shape, "has_table", False) and shape.has_table:
                totals["tables"] += 1
                tbl = shape.table
                avail_h_pt = (sh_in - shape.top / EMU_IN - 0.35) * 72.0
                req_h = 0.0
                min_font = 99.0
                for ri, row in enumerate(tbl.rows):
                    row_h = 0.0
                    for ci, cell in enumerate(row.cells):
                        col_w_pt = tbl.columns[ci].width / 12700.0
                        cell_fs = []
                        for p in cell.text_frame.paragraphs:
                            for run in p.runs:
                                if run.text.strip():
                                    cell_fs.append(float(run.font.size.pt) if run.font.size is not None else 14.0)
                        fs = max(cell_fs) if cell_fs else 14.0
                        min_font = min(min_font, fs)
                        lines = textfit.wrap_text(cell.text, max(20, col_w_pt - 10), fs, None, None)
                        row_h = max(row_h, len(lines) * textfit.line_height_pt(fs) * 1.08 + 10)
                    req_h += row_h
                rep["metrics"]["table"] = {"rows": len(tbl.rows), "cols": len(tbl.columns), "min_font_pt": min_font,
                                           "estimated_height_pt": round(req_h, 1), "available_height_pt": round(avail_h_pt, 1)}
                if req_h > avail_h_pt * 1.05:
                    add(rep, "fail", "table_overflow", f"Table estimated height {req_h:.0f}pt exceeds available {avail_h_pt:.0f}pt")
                if min_font < 10:
                    add(rep, "warn", "table_font_small", f"Table font {min_font:.1f}pt < 10pt")
            # --- charts ---
            if getattr(shape, "has_chart", False) and shape.has_chart:
                totals["charts"] += 1
        if ph_linked:
            totals["slides_with_placeholder_shapes"] += 1
        rep["placeholder_linked_shapes"] = ph_linked

        # --- notes check ---
        has_notes = False
        try:
            if slide.has_notes_slide:
                has_notes = bool((slide.notes_slide.notes_text_frame.text or "").strip())
        except Exception:
            has_notes = False
        rep["has_notes"] = has_notes
        plan_has_notes = bool((ps.get("notes") or "").strip()) or bool(ps.get("evidence"))
        if not has_notes:
            if plan_has_notes:
                add(rep, "fail", "notes_missing", "Speaker notes planned but missing on slide")
            elif ps.get("kind") not in ("cover", "section"):
                add(rep, "warn", "notes_missing", "No speaker notes on content slide")

        # --- evidence verification ---
        if manifest is not None or ps:
            ev_list = ps.get("evidence") or []
            derived = {_norm_num(str(d.get("value", d) if isinstance(d, dict) else d)) for d in (ps.get("derived_numbers") or [])}
            for ev in ev_list:
                if isinstance(ev, str):
                    ev = {"anchor": ev, "claim": "", "type": "text"}
                anchor = str(ev.get("anchor") or "")
                item = {"anchor": anchor, "claim": ev.get("claim", ""), "type": ev.get("type", "text"),
                        "page": None, "labels": [], "verified": True, "notes": []}
                mpage = ANCHOR_PAGE_RE.search(anchor)
                if mpage:
                    item["page"] = int(mpage.group(1))
                    if manifest_pages and not (1 <= item["page"] <= manifest_pages):
                        item["verified"] = False
                        item["notes"].append(f"page {item['page']} outside 1..{manifest_pages}")
                figs = ANCHOR_FIG_RE.findall(anchor)
                tabs = ANCHOR_TAB_RE.findall(anchor)
                for num in figs:
                    item["labels"].append(("figure", num))
                for num in tabs:
                    item["labels"].append(("table", num))
                if manifest is not None and item["labels"]:
                    if caps:
                        for kind, num in item["labels"]:
                            matches = [c for c in caps if c.get("kind") == kind and str(c.get("number")).lower() == num.lower()]
                            if not matches:
                                item["verified"] = False
                                item["notes"].append(f"{kind} {num} not found in extracted captions")
                            else:
                                if item["page"] and not any(int(c.get("page", -1)) == item["page"] for c in matches):
                                    item["verified"] = False
                                    item["notes"].append(f"{kind} {num} found on page(s) {[c.get('page') for c in matches]}, not p.{item['page']}")
                    else:
                        item["notes"].append("caption index unavailable in manifest; label unchecked")
                if ev.get("quote"):
                    q = re.sub(r"\s+", "", str(ev["quote"])).lower()
                    if src_norm and q in src_norm:
                        item["quote_verified"] = True
                    else:
                        item["quote_verified"] = False
                        item["verified"] = False
                        item["notes"].append("quote not found verbatim in source text")
                if not item["verified"]:
                    add(rep, "fail", "evidence_unverified", f"Evidence anchor failed: {anchor} ({'; '.join(item['notes'])})",
                        anchor=anchor)
                elif item["notes"]:
                    add(rep, "warn", "evidence_partial", f"Evidence anchor partial: {anchor} ({'; '.join(item['notes'])})")
                rep["evidence"].append(item)

            # numeric claims
            slide_text = _extract_slide_text(slide, ps)
            anchor_text = " ".join(str(e.get("anchor", e) if isinstance(e, dict) else e) for e in ev_list)
            toks = []
            for t in NUM_RE.findall(slide_text):
                nt = _norm_num(t)
                if nt in anchor_text or nt in derived:
                    continue
                # skip tiny single digits and bare 1-2 digit slide numbers unless percent/decimal
                core = nt.rstrip("%")
                if "." not in core and "%" not in nt and len(core.lstrip("+-")) < 2:
                    continue
                if nt not in toks:
                    toks.append(nt)
            unmatched = []
            for nt in toks:
                if not src_norm:
                    unmatched.append(nt)
                    continue
                variants = {nt, nt.lstrip("+-"), nt.rstrip("%"), nt.lstrip("+-").rstrip("%")}
                if nt in src_nums or any(v and (v in src_nums or v in src_norm) for v in variants):
                    continue
                if nt in derived:
                    continue
                unmatched.append(nt)
            rep["metrics"]["numeric_claims"] = {"checked": len(toks) - len(unmatched), "unmatched": unmatched}
            if unmatched:
                add(rep, "warn", "numeric_claims_unverified",
                    f"{len(unmatched)} numeric token(s) not found in source text: {unmatched[:8]}")
        slide_reports.append(rep)

    # ---------- cross-slide consistency ----------
    # title sizes (compare only slides sharing the same layout; layouts may define different title scales)
    if title_sizes:
        by_layout = {}
        for s, v, lname in title_sizes:
            by_layout.setdefault(lname, []).append((s, v))
        outliers_all = []
        for lname, items in by_layout.items():
            if len(items) < 2:
                continue
            vals = [v for _, v in items]
            mode = max(set(vals), key=vals.count)
            outliers_all += [(s, v, lname) for s, v in items if abs(v - mode) > 6]
        if outliers_all:
            findings.append({"level": "warn", "code": "title_size_outliers",
                             "message": f"Title sizes within a layout deviate >6pt from the layout mode: {outliers_all}", "slide": None})
    # footer text consistency
    distinct_footers = [t for t in footer_texts.keys() if t and not re.fullmatch(r"\d+", t)]
    if len(set(distinct_footers)) > 1:
        findings.append({"level": "warn", "code": "footer_inconsistent",
                         "message": f"Multiple footer texts found: {list(set(distinct_footers))[:4]}", "slide": None})
    # slide numbers
    non_cover = sum(1 for s in plan_slides if (s.get("kind") not in ("cover",))) if plan_slides else max(0, len(prs.slides) - 1)
    if meta.get("page_numbers", True) and slide_numbers_present == 0:
        findings.append({"level": "warn", "code": "page_numbers_missing", "message": "No slide-number fields found in deck", "slide": None})
    elif non_cover and slide_numbers_present < non_cover - 1:
        findings.append({"level": "warn", "code": "page_numbers_partial",
                         "message": f"Slide-number fields on {slide_numbers_present} shapes; expected about {non_cover} slides", "slide": None})

    # ---------- slide count ----------
    if meta.get("slide_count_target") is not None:
        tgt = int(meta["slide_count_target"])
        if len(prs.slides) != tgt:
            findings.append({"level": "fail", "code": "slide_count_mismatch",
                             "message": f"Deck has {len(prs.slides)} slides; target is {tgt}", "slide": None})

    # ---------- fonts installed ----------
    all_fonts = sorted({f for s in slide_reports for f in s["fonts_used"] if f and not f.startswith("+")})
    theme_fonts = set()
    for w in ("major", "minor"):
        for k in ("latin", "ea"):
            v = (theme.get("fonts", {}).get(w, {}) or {}).get(k)
            if v:
                theme_fonts.add(textfit._norm_name(v))
        for v in ((theme.get("fonts", {}).get(w, {}) or {}).get("scripts") or {}).values():
            theme_fonts.add(textfit._norm_name(v))
    fidx = textfit.FontIndex()
    missing_fonts = []
    for f in all_fonts:
        if textfit._norm_name(f) in theme_fonts:
            continue
        if not fidx.has_family(f):
            missing_fonts.append(f)
    if missing_fonts:
        findings.append({"level": "warn", "code": "explicit_font_not_installed",
                         "message": f"Explicit fonts not found locally and not in theme: {missing_fonts}", "slide": None})

    # ---------- per-slide findings & summary ----------
    all_issues = list(findings)
    for s in slide_reports:
        for it in s["issues"]:
            all_issues.append({**it, "slide": s["slide"]})
    fails = [i for i in all_issues if i["level"] == "fail"]
    warns = [i for i in all_issues if i["level"] == "warn"]
    by_code = {}
    for i in all_issues:
        by_code[i["code"]] = by_code.get(i["code"], 0) + 1
    ev_all = [e for s in slide_reports for e in s["evidence"]]
    anchors_verified = sum(1 for e in ev_all if e["verified"])
    num_checked = sum(s["metrics"].get("numeric_claims", {}).get("checked", 0) for s in slide_reports)
    num_unmatched = sum(len(s["metrics"].get("numeric_claims", {}).get("unmatched", [])) for s in slide_reports)
    overall = "fail" if fails else ("warn" if warns else "pass")
    compliance = {
        "template_path": template_path,
        "template_sha256": sha256_file(template_path) if template_path and os.path.exists(template_path) else None,
        "deck_sha256": sha256_file(pptx_path),
        "slide_count": len(prs.slides),
        "slide_size_in": {"width": sw_in, "height": sh_in},
        "layout_usage": layout_usage,
        "placeholder_shapes": totals["placeholder_shapes"],
        "slides_with_placeholder_shapes": totals["slides_with_placeholder_shapes"],
        "placeholder_inheritance_pct": round(100.0 * totals["slides_with_placeholder_shapes"] / max(1, len(prs.slides)), 1),
        "theme_fonts": theme.get("fonts"),
        "theme_colors": theme.get("colors"),
        "pictures": totals["pictures"], "tables": totals["tables"], "charts": totals["charts"],
        "slide_numbers_present": slide_numbers_present,
        "title_sizes_pt": title_sizes,
    }
    report = {
        "schema_version": "pgdeck-audit/1.0",
        "deck_path": os.path.abspath(pptx_path),
        "overall": overall,
        "counts": {"fail": len(fails), "warn": len(warns), "issues": len(all_issues), "by_code": by_code},
        "template_compliance": compliance,
        "evidence": {
            "anchors_total": len(ev_all), "anchors_verified": anchors_verified,
            "numeric_tokens_checked": num_checked, "numeric_tokens_unmatched": num_unmatched,
            "manifest_used": bool(manifest), "manifest_pages": manifest_pages,
        },
        "findings": findings,
        "issues": all_issues,
        "slides": slide_reports,
    }
    write_json(os.path.join(work_dir, "audit_report.json"), report)
    # markdown
    md = ["# Audit report", "",
          f"- Deck: `{os.path.abspath(pptx_path)}`",
          f"- Overall: **{overall.upper()}** — {len(fails)} fail, {len(warns)} warn",
          f"- Template compliance: placeholder-linked slides {compliance['slides_with_placeholder_shapes']}/{compliance['slide_count']} "
          f"({compliance['placeholder_inheritance_pct']}%); layouts used: {layout_usage}",
          f"- Evidence: anchors verified {anchors_verified}/{len(ev_all)}; numeric tokens checked {num_checked}, unmatched {num_unmatched}",
          ""]
    if all_issues:
        md.append("## Issues")
        md.append("")
        md.append("| Level | Slide | Code | Message |")
        md.append("|---|---|---|---|")
        for i in all_issues:
            msg = str(i["message"]).replace("|", "\\|")
            md.append(f"| {i['level'].upper()} | {i.get('slide') or '-'} | {i['code']} | {msg} |")
        md.append("")
    md.append("## Per-slide summary")
    md.append("")
    md.append("| # | id | kind | layout | placeholders | notes | title pt | issues |")
    md.append("|---|---|---|---|---|---|---|---|")
    for s in slide_reports:
        nf = sum(1 for i in s["issues"] if i["level"] == "fail")
        nw = sum(1 for i in s["issues"] if i["level"] == "warn")
        md.append(f"| {s['slide']} | {s['slide_id']} | {s.get('kind') or ''} | {s['layout_name']} | {s['placeholder_linked_shapes']} | "
                  f"{'yes' if s['has_notes'] else 'no'} | {s.get('title_size_pt') or '-'} | {nf}F/{nw}W |")
    with open(os.path.join(work_dir, "audit_report.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(md) + "\n")
    return report
