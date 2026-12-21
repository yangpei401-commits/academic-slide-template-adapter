"""Template-faithful deck builder (requires python-pptx).

Design goals:
  * Every slide is added through a layout of the supplied template, so
    slide -> layout -> master -> theme inheritance is real and verifiable.
  * Placeholders are filled in place (title/body/subtitle/picture); when a
    placeholder is missing, a documented fallback uses the layout geometry or
    a safe content rectangle and is recorded in build_report.json.
  * Text is fitted with an explicit font-size ladder down to a readable floor;
    unresolved overflow is reported, never hidden by microscopic fonts.
  * Pictures are never stretched: either contain-fit or cropped to fill.
"""
from __future__ import annotations

import copy
import os
import re
import shutil
import tempfile
import zipfile
from typing import Any

from . import ooxml, textfit
from .util import (append_jsonl, die, emu_to_in, emu_to_pt, ensure_dir, in_to_emu, make_temp_dir, now_iso, pt_to_emu,
                   read_json, run_cmd, sha256_file, sha256_text, slugify, which, write_json)

try:
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData, XyChartData
    from pptx.dml.color import RGBColor
    from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_TICK_MARK
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
    from pptx.oxml import parse_xml
    from pptx.oxml.ns import qn
    from pptx.oxml.shapes.picture import CT_Picture
    from pptx.util import Emu, Inches, Pt
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    from pptx.shapes.placeholder import PicturePlaceholder
    HAS_PPTX = True
except Exception as _e:  # pragma: no cover
    HAS_PPTX = False
    _PPTX_IMPORT_ERROR = str(_e)

from lxml import etree

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"

KIND_SYNONYMS = {
    "cover": ["title slide", "封面", "标题幻灯片", "cover", "opening", "首页"],
    "agenda": ["agenda", "outline", "contents", "toc", "目录", "提纲", "outline"],
    "section": ["section header", "section", "divider", "章节", "节标题", "过渡", "分节"],
    "figure": ["picture with caption", "picture", "caption", "image", "figure", "图片", "图表", "图文"],
    "table": ["table", "表格", "content", "正文", "内容"],
    "chart": ["chart", "图表", "content", "正文"],
    "two_col": ["two content", "comparison", "两栏", "并列", "对比", "比较"],
    "content": ["title and content", "content", "正文", "内容", "bullet", "项目符号", "文字"],
    "claim": ["title and content", "content", "正文", "内容", "statement"],
    "method": ["title and content", "content", "正文", "内容"],
    "results": ["title and content", "content", "正文", "内容"],
    "limitations": ["title and content", "content", "正文", "内容"],
    "conclusion": ["title and content", "content", "正文", "内容", "title slide", "标题幻灯片"],
    "reference": ["reference", "references", "bibliography", "参考文献", "content", "正文"],
    "quote": ["quote", "statement", "引用", "强调", "content"],
}
TYPE_PREF = {
    "cover": {"title": 40, "obj": 0, "twoObj": 0},
    "section": {"secHead": 60, "title": 10},
    "figure": {"picTx": 80, "objTx": 20, "obj": 10, "twoObj": 20},
    "agenda": {"obj": 20, "twoObj": 10},
    "two_col": {"twoObj": 60, "twoTx": 30},
    "content": {"obj": 30, "twoObj": 10},
    "table": {"obj": 20}, "chart": {"obj": 20},
    "reference": {"obj": 20},
}


def _require_pptx():
    if not HAS_PPTX:
        die(f"python-pptx is not importable ({_PPTX_IMPORT_ERROR if '_PPTX_IMPORT_ERROR' in globals() else 'missing'}). "
            f"Install with: python3 -m pip install python-pptx (or use the runtime scientific-python tool).", 3)


def _ph_type(shape) -> str | None:
    try:
        if shape.is_placeholder:
            t = str(shape.placeholder_format.type)
            if "(" in t:
                t = t.split("(")[0]
            return t.split(".")[-1].strip()
    except Exception:
        pass
    return None


def _theme_to_rgb(hexstr: str):
    try:
        return RGBColor.from_string((hexstr or "000000").upper())
    except Exception:
        return RGBColor(0, 0, 0)


def _resolve_scheme_hex(theme: dict, scheme: str):
    colors = (theme or {}).get("colors", {})
    s = (scheme or "").lower()
    alias = {"tx1": "dk1", "tx2": "dk2", "bg1": "lt1", "bg2": "lt2", "tx1": "dk1"}
    s = alias.get(s, s)
    return colors.get(s)


def _rel_lum(hexstr: str):
    try:
        r, g, b = int(hexstr[0:2], 16) / 255.0, int(hexstr[2:4], 16) / 255.0, int(hexstr[4:6], 16) / 255.0
    except Exception:
        return 0.0
    def f(c):
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b)


def contrast_ratio(hex1: str, hex2: str) -> float:
    l1, l2 = _rel_lum(hex1) + 0.05, _rel_lum(hex2) + 0.05
    hi, lo = max(l1, l2), min(l1, l2)
    return round(hi / lo, 3)


def _best_text_hex(bg_hex: str, theme: dict) -> str:
    dk = (theme or {}).get("colors", {}).get("dk1", "000000")
    w = contrast_ratio("FFFFFF", bg_hex)
    b = contrast_ratio(dk, bg_hex)
    return "FFFFFF" if w >= b else dk


def _set_run_color(run, color: str, theme: dict):
    """color: '#RRGGBB' or theme scheme token (accent1, tx1, dk2, ...)."""
    if not color:
        return
    c = str(color).strip()
    if c.startswith("#"):
        run.font.color.rgb = _theme_to_rgb(c[1:])
        return
    if c.upper().startswith("RGB(") or re.fullmatch(r"[0-9A-Fa-f]{6}", c):
        run.font.color.rgb = _theme_to_rgb(c[-6:])
        return
    # theme scheme color
    rPr = run._r.get_or_add_rPr()
    for el in rPr.findall(qn("a:solidFill")):
        rPr.remove(el)
    fill = parse_xml(f'<a:solidFill xmlns:a="{NS_A}"><a:schemeClr val="{c}"/></a:solidFill>')
    rPr.insert(0, fill)


def _set_run_scheme(run, scheme: str, alpha: int | None = None):
    """Set a run color by theme scheme token (accent1/tx1/lt1/dk2...), keeping theme linkage."""
    rPr = run._r.get_or_add_rPr()
    for el in rPr.findall(qn("a:solidFill")):
        rPr.remove(el)
    a = f'<a:alpha val="{int(alpha)}"/>' if alpha else ""
    rPr.insert(0, parse_xml(f'<a:solidFill xmlns:a="{NS_A}"><a:schemeClr val="{scheme}">{a}</a:schemeClr></a:solidFill>'))


def _set_sp_fill(shape, scheme: str | None = None, rgb: str | None = None, alpha: int | None = None):
    spPr = shape._element.spPr
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:pattFill", "a:blipFill", "a:grpFill"):
        for el in spPr.findall(qn(tag)):
            spPr.remove(el)
    if rgb:
        fill = parse_xml(f'<a:solidFill xmlns:a="{NS_A}"><a:srgbClr val="{rgb.lstrip("#").upper()}"/></a:solidFill>')
    elif scheme:
        a = f'<a:alpha val="{int(alpha)}"/>' if alpha else ""
        fill = parse_xml(f'<a:solidFill xmlns:a="{NS_A}"><a:schemeClr val="{scheme}">{a}</a:schemeClr></a:solidFill>')
    else:
        return
    geom = None
    for tag in ("a:prstGeom", "a:custGeom"):
        g = spPr.find(qn(tag))
        if g is not None:
            geom = g
            break
    if geom is not None:
        geom.addnext(fill)
    else:
        spPr.insert(0, fill)


def _set_sp_line(shape, scheme: str | None = None, rgb: str | None = None, width_pt: float = 1.0):
    spPr = shape._element.spPr
    for el in spPr.findall(qn("a:ln")):
        spPr.remove(el)
    if rgb:
        fill = f'<a:solidFill><a:srgbClr val="{rgb.lstrip("#").upper()}"/></a:solidFill>'
    elif scheme:
        fill = f'<a:solidFill><a:schemeClr val="{scheme}"/></a:solidFill>'
    else:
        return
    ln = parse_xml(
        f'<a:ln xmlns:a="{NS_A}" w="{int(width_pt * 12700)}">{fill}<a:prstDash val="solid"/></a:ln>')
    fill_el = None
    for tag in ("a:solidFill", "a:noFill", "a:gradFill", "a:pattFill", "a:blipFill", "a:grpFill"):
        el = spPr.find(qn(tag))
        if el is not None:
            fill_el = el
            break
    if fill_el is not None:
        fill_el.addnext(ln)
    else:
        geom = spPr.find(qn("a:prstGeom"))
        if geom is not None:
            geom.addnext(ln)
        else:
            spPr.append(ln)


def _set_cell_fill(cell, scheme: str | None = None, rgb: str | None = None):
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:pattFill", "a:blipFill", "a:grpFill"):
        for el in tcPr.findall(qn(tag)):
            tcPr.remove(el)
    if rgb:
        fill = parse_xml(f'<a:solidFill xmlns:a="{NS_A}"><a:srgbClr val="{rgb.lstrip("#").upper()}"/></a:solidFill>')
    elif scheme:
        fill = parse_xml(f'<a:solidFill xmlns:a="{NS_A}"><a:schemeClr val="{scheme}"/></a:solidFill>')
    else:
        return
    tcPr.append(fill)


def _parse_emphasis(text: str):
    parts = (text or "").split("**")
    return [(seg, i % 2 == 1) for i, seg in enumerate(parts) if seg != ""]


def _ph_groups(slide):
    groups = {"title": [], "subtitle": [], "body": [], "picture": [], "other": []}
    for ph in slide.placeholders:
        t = _ph_type(ph)
        rec = {"shape": ph, "idx": ph.placeholder_format.idx, "type": t, "name": ph.name}
        if t in ("TITLE", "CENTER_TITLE", "VERTICAL_TITLE"):
            groups["title"].append(rec)
        elif t == "SUBTITLE":
            groups["subtitle"].append(rec)
        elif t == "PICTURE":
            groups["picture"].append(rec)
        elif t in ("BODY", "OBJECT", "VERTICAL_BODY", "VERTICAL_OBJECT", "CHART", "TABLE", "MOVIE", "MEDIA_CLIP"):
            groups["body"].append(rec)
        else:
            groups["other"].append(rec)
    for k in ("body",):
        groups[k].sort(key=lambda r: (r["shape"].left, r["shape"].top))
    return groups


def _remove_shape(shape):
    el = shape._element
    parent = el.getparent()
    if parent is not None:
        parent.remove(el)


def _set_alt_text(shape, alt: str | None):
    """Write alt text (descr) onto sp/pic/graphicFrame/cxnSp cNvPr."""
    if not alt:
        return False
    try:
        el = shape._element
        for tag in ("p:nvPicPr", "p:nvGraphicFramePr", "p:nvSpPr", "p:nvCxnSpPr", "p:nvGrpSpPr"):
            nv = el.find(qn(tag))
            if nv is None:
                continue
            cNvPr = nv.find(qn("p:cNvPr"))
            if cNvPr is not None:
                cNvPr.set("descr", str(alt)[:512])
                return True
    except Exception:
        pass
    return False


def _xml_ph(shape):
    """Return (idx, type, element) for an XML placeholder on sp/pic/graphicFrame, else None."""
    try:
        el = shape._element
        for tag in ("p:nvSpPr", "p:nvPicPr", "p:nvGraphicFramePr"):
            nv = el.find(qn(tag))
            if nv is None:
                continue
            ph = nv.find(qn("p:nvPr"))
            ph = ph.find(qn("p:ph")) if ph is not None else None
            if ph is not None:
                return (ph.get("idx"), ph.get("type", "obj"), ph)
    except Exception:
        pass
    return None


def _link_graphic_frame_to_placeholder(gf, ph) -> int | None:
    """Attach <p:ph idx=.../> to a table/chart graphicFrame so it stays layout-linked.

    The original placeholder is removed afterwards; the graphicFrame takes over its
    placeholder identity (ph idx/type, shape name). Returns the linked idx or None.
    """
    try:
        src = ph._element.find(f"./{{{NS_P}}}nvSpPr/{{{NS_P}}}nvPr/{{{NS_P}}}ph")
        if src is None:
            return None
        nv = gf._element.find(qn("p:nvGraphicFramePr"))
        if nv is None:
            return None
        nvPr = nv.find(qn("p:nvPr"))
        if nvPr is None:
            nvPr = etree.SubElement(nv, qn("p:nvPr"))
        for old in nvPr.findall(qn("p:ph")):
            nvPr.remove(old)
        ph_new = etree.SubElement(nvPr, qn("p:ph"))
        if src.get("idx") is not None:
            ph_new.set("idx", src.get("idx"))
        if src.get("type") is not None:
            ph_new.set("type", src.get("type"))
        c_ph = ph._element.find(f"./{{{NS_P}}}nvSpPr/{{{NS_P}}}cNvPr")
        c_gf = nv.find(qn("p:cNvPr"))
        if c_ph is not None and c_gf is not None:
            c_gf.set("name", c_ph.get("name") or c_gf.get("name") or "Content Placeholder")
        idx = src.get("idx")
        return int(idx) if idx is not None and str(idx).isdigit() else 0
    except Exception:
        return None


def _layout_report_map(template_report: dict):
    return {l["part"].lstrip("/"): l for l in template_report.get("layouts", [])}


def _master_for_layout(template_report: dict, layout_part: str):
    for m in template_report.get("masters", []):
        for l in m.get("layouts", []):
            if l["part"].lstrip("/") == layout_part:
                return m, l
    return {}, {}


def _layout_type_name(layout):
    try:
        return str(layout._element.get("type", "") or "")
    except Exception:
        return ""


def _choose_layout(prs, template_report: dict, plan: dict, slide_plan: dict):
    kind = slide_plan.get("kind") or "content"
    exact = slide_plan.get("layout_name")
    hint = slide_plan.get("layout_hint")
    hints = []
    if isinstance(hint, str):
        hints = [hint]
    elif isinstance(hint, list):
        hints = [str(h) for h in hint]
    hints += KIND_SYNONYMS.get(kind, KIND_SYNONYMS["content"])
    hints_norm = [textfit._norm_name(h) if hasattr(textfit, "_norm_name") else re.sub(r"[^a-z0-9\u4e00-\u9fff]+", "", str(h).lower()) for h in hints]
    report_by_part = _layout_report_map(template_report)
    candidates = []
    for order, layout in enumerate(prs.slide_layouts):
        name = layout.name or ""
        part = str(layout.part.partname).lstrip("/")
        rl = report_by_part.get(part)
        ltype = (rl or {}).get("type") or _layout_type_name(layout)
        nn = re.sub(r"[^a-z0-9\u4e00-\u9fff]+", "", name.lower())
        # placeholder types available on the layout (python-pptx, non-latent)
        ph_types = []
        try:
            for p in layout.placeholders:
                ph_types.append(_ph_type(p))
        except Exception:
            pass
        n_body = sum(1 for t in ph_types if t in ("BODY", "OBJECT", "VERTICAL_BODY", "VERTICAL_OBJECT"))
        n_pic = sum(1 for t in ph_types if t == "PICTURE")
        n_title = sum(1 for t in ph_types if t in ("TITLE", "CENTER_TITLE", "VERTICAL_TITLE"))
        n_sub = sum(1 for t in ph_types if t == "SUBTITLE")
        score = 0
        reasons = []
        if exact and (name == exact or re.sub(r"[^a-z0-9\u4e00-\u9fff]+", "", name.lower()) == re.sub(r"[^a-z0-9\u4e00-\u9fff]+", "", str(exact).lower())):
            score += 1000
            reasons.append("exact layout_name")
        for hi, hnorm in enumerate(hints_norm):
            if not hnorm:
                continue
            bonus = 300 if hi == 0 and hint else 120
            if hnorm == nn:
                score += bonus + 20
                reasons.append(f"hint exact '{hints[hi]}'")
                break
            if hnorm and (hnorm in nn or (len(nn) > 3 and nn in hnorm)):
                score += bonus
                reasons.append(f"hint '{hints[hi]}'")
                break
        score += TYPE_PREF.get(kind, {}).get(ltype, 0)
        if kind == "cover":
            if n_title and n_sub:
                score += 80
            if n_body:
                score -= 20
        elif kind == "section":
            score += 40 if (n_title and (n_body or n_sub)) else -40
        else:
            if n_body:
                score += 60
            else:
                score -= 250
            if n_title:
                score += 40
            if "vertical" in name.lower():
                score -= 120
            if n_pic and kind == "figure":
                score += 90
            if kind == "figure" and n_body == 0 and n_pic == 1:
                score += 20
            if kind == "two_col" and n_body >= 2:
                score += 80
            if kind == "agenda" and n_body >= 1:
                score += 10
            if kind in ("content", "claim", "method", "results", "limitations", "conclusion", "reference") and n_body >= 2:
                score += 15
        if ltype == "blank" and kind != "blank":
            score -= 400
        candidates.append({
            "name": name, "part": part, "type": ltype, "score": score,
            "placeholders": ph_types, "reasons": reasons, "order": order,
        })
    candidates.sort(key=lambda c: (-c["score"], c["order"]))
    best = candidates[0]
    layout = prs.slide_layouts[best["order"]]
    return layout, best, candidates[:5]


def _base_sizes(template_report: dict, layout_part: str, slide_w_in: float, kind: str):
    master, rl = _master_for_layout(template_report, layout_part)
    ss = template_report.get("slide_size", {})
    wide = slide_w_in >= 11.0
    default_title = 32 if wide else 40
    default_body = 20 if wide else 24
    ts = (master or {}).get("tx_styles_pt", {})
    title = None
    body = None
    if rl:
        for p in rl.get("placeholders", []):
            ds = p.get("default_sizes_pt") or {}
            sz = ds.get(1) or ds.get("1")
            if not sz:
                continue
            if p["type"] in ("title", "ctrTitle") and title is None:
                title = sz
            if p["type"] in ("body", "obj") and body is None:
                body = sz
    ts_title = (ts.get("titleStyle") or {})
    ts_body = (ts.get("bodyStyle") or {})
    title = title or ts_title.get(1) or ts_title.get("1") or default_title
    body = body or ts_body.get(1) or ts_body.get("1") or default_body
    return float(title), float(body)


def _insets_pt(shape, layout_rl: dict | None, ph_idx=None):
    ins = {"l": 7.2, "t": 3.6, "r": 7.2, "b": 3.6}  # 0.1in / 0.05in defaults
    try:
        bodyPr = shape.text_frame._txBody.bodyPr
        for k, attr in (("l", "lIns"), ("t", "tIns"), ("r", "rIns"), ("b", "bIns")):
            v = bodyPr.get(attr)
            if v is not None:
                ins[k] = round(int(v) / 12700.0, 2)
    except Exception:
        pass
    if layout_rl and ph_idx is not None:
        for p in layout_rl.get("placeholders", []):
            if p.get("idx") == ph_idx and p.get("insets_emu"):
                for k in ins:
                    # only override if slide shape did not set explicit attr
                    try:
                        bodyPr = shape.text_frame._txBody.bodyPr
                        attr = {"l": "lIns", "t": "tIns", "r": "rIns", "b": "bIns"}[k]
                        if bodyPr.get(attr) is None:
                            ins[k] = round(p["insets_emu"][k + "Ins"] / 12700.0, 2)
                    except Exception:
                        pass
    return ins


def _paras_spec(items, default_emphasis=False, suffix_source=None):
    """Normalise plan bullets/columns into paragraph dicts."""
    out = []
    for it in items or []:
        if isinstance(it, str):
            out.append({"text": it, "level": 0, "emphasis": default_emphasis})
        elif isinstance(it, dict):
            out.append({
                "text": str(it.get("text", "")), "level": int(it.get("level", 0) or 0),
                "emphasis": bool(it.get("emphasis", it.get("bold", False))),
                "color": it.get("color"),
                "space_after_pt": it.get("space_after_pt"),
            })
    return out


def _fit_and_write(tf, paras_spec, base_pt, floor_pt, box_w_emu, box_h_emu, insets_pt,
                   latin_path, ea_path, template_mode: bool, theme: dict, min_lines_for_spacing=True):
    if not paras_spec:
        return {"size_pt": None, "overflow": False, "required_pt": 0.0, "available_pt": 0.0, "tries": []}
    box_w_pt, box_h_pt = emu_to_pt(box_w_emu), emu_to_pt(box_h_emu)

    def build(size):
        out = []
        for p in paras_spec:
            lvl = int(p.get("level", 0) or 0)
            s = size if lvl == 0 else max(int(round(floor_pt)), int(round(size - 2 * lvl)))
            sa = p.get("space_after_pt")
            if sa is None:
                sa = 0.0 if template_mode else round(s * 0.30, 1)
            out.append({
                "text": p.get("text", "").replace("**", ""), "size_pt": s,
                "bold": bool(p.get("emphasis")), "level": lvl,
                "space_before_pt": 0.0, "space_after_pt": sa,
                "line_spacing": 1.0 if template_mode else 1.05,
                "indent_pt": (12.0 + 16.0 * lvl if lvl > 0 else 0.0),
            })
        return out

    fit = textfit.choose_fit(build, base_pt, floor_pt, box_w_pt, box_h_pt, insets_pt, latin_path, ea_path)
    chosen = fit["size_pt"]
    tf.word_wrap = True
    try:
        tf.auto_size = MSO_AUTO_SIZE.NONE
    except Exception:
        pass
    tf.clear()
    first = True
    for p in paras_spec:
        para = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        lvl = int(p.get("level", 0) or 0)
        para.level = lvl
        size = chosen if lvl == 0 else max(int(round(floor_pt)), chosen - 2 * lvl)
        if not template_mode:
            para.space_after = Pt(round(size * 0.30, 1))
            para.line_spacing = 1.05
        elif p.get("space_after_pt") is not None:
            para.space_after = Pt(p["space_after_pt"])
        for seg, bold_mark in _parse_emphasis(p.get("text", "")):
            run = para.add_run()
            run.text = seg
            run.font.size = Pt(size)
            if bold_mark or p.get("emphasis"):
                run.font.bold = True
            if p.get("color"):
                _set_run_color(run, p["color"], theme)
    return fit


def _fill_text_placeholder(rec, paras_spec, base_pt, floor_pt, insets, latin_path, ea_path, theme, template_mode=True):
    shape = rec["shape"]
    fit = _fit_and_write(shape.text_frame, paras_spec, base_pt, floor_pt, shape.width, shape.height,
                         insets, latin_path, ea_path, template_mode, theme)
    return fit


def _content_rect(prs, slide, groups, plan_meta, reserve_footer=True):
    sw, sh = prs.slide_width, prs.slide_height
    sw_in, sh_in = emu_to_in(sw), emu_to_in(sh)
    margin_x = int((0.55 if sw_in >= 11.0 else 0.45) * 914400)
    title_bottom = int(0.95 * 914400)
    t = groups.get("_title_shape")
    if t is None and groups.get("title"):
        t = groups["title"][0]["shape"]
    if t is None:
        t = groups.get("_title_textbox")
    if t is not None:
        try:
            title_bottom = max(title_bottom, int(t.top + t.height + (0.14 * 914400)))
        except Exception:
            pass
    footer_reserve = int((0.55 if reserve_footer else 0.25) * 914400)
    top = min(title_bottom, int(sh * 0.42))
    left = margin_x
    width = sw - 2 * margin_x
    height = sh - top - footer_reserve
    if height < int(0.8 * 914400):
        top = int(0.9 * 914400)
        height = max(int(0.8 * 914400), sh - top - footer_reserve)
    return {"left": left, "top": top, "width": width, "height": height}


def _rect_in(rect: dict):
    return rect["left"] / 914400.0, rect["top"] / 914400.0, rect["width"] / 914400.0, rect["height"] / 914400.0


def _intersect_rect(a, b):
    l = max(a["left"], b["left"])
    t = max(a["top"], b["top"])
    r = min(a["left"] + a["width"], b["left"] + b["width"])
    bt = min(a["top"] + a["height"], b["top"] + b["height"])
    return {"left": l, "top": t, "width": max(0, r - l), "height": max(0, bt - t)}


def _split_columns(rect, left_frac=0.40, gap_in=0.22):
    gap = int(gap_in * 914400)
    lw = int(rect["width"] * left_frac)
    left = {"left": rect["left"], "top": rect["top"], "width": lw, "height": rect["height"]}
    right = {"left": rect["left"] + lw + gap, "top": rect["top"],
             "width": rect["width"] - lw - gap, "height": rect["height"]}
    return left, right


def _add_textbox(slide, rect, paras_spec, base_pt, floor_pt, latin_path, ea_path, theme,
                 align=None, anchor=None, grow_bottom=None, insets=None):
    tb = slide.shapes.add_textbox(Emu(rect["left"]), Emu(rect["top"]), Emu(rect["width"]), Emu(rect["height"]))
    tf = tb.text_frame
    if insets:
        tf.margin_left = Pt(insets["l"]); tf.margin_top = Pt(insets["t"])
        tf.margin_right = Pt(insets["r"]); tf.margin_bottom = Pt(insets["b"])
    if anchor is not None:
        try:
            tf.vertical_anchor = anchor
        except Exception:
            pass
    if align is not None:
        for p in tf.paragraphs:
            p.alignment = align
    rec = {"shape": tb, "idx": None, "type": "TEXTBOX", "name": tb.name}
    # write with sensible spacing
    fit = _fit_and_write(tf, paras_spec, base_pt, floor_pt, tb.width, tb.height,
                         insets or {"l": 7.2, "t": 3.6, "r": 7.2, "b": 3.6},
                         latin_path, ea_path, False, theme)
    expanded_in = 0.0
    if fit.get("overflow") and grow_bottom:
        need_emu = int((fit["estimate"]["required_pt"] - fit["estimate"]["available_pt"]) * 12700 * 1.04)
        max_add = max(0, grow_bottom - (rect["top"] + rect["height"]))
        add = min(need_emu, max_add)
        if add > 0:
            tb.height = Emu(rect["height"] + add)
            expanded_in = round(add / 914400.0, 3)
            fit2 = _fit_and_write(tf, paras_spec, base_pt, floor_pt, tb.width, tb.height,
                                  insets or {"l": 7.2, "t": 3.6, "r": 7.2, "b": 3.6},
                                  latin_path, ea_path, False, theme)
            fit2["expanded_in"] = expanded_in
            fit = fit2
    if align is not None:
        for p in tf.paragraphs:
            p.alignment = align
    fit["shape_name"] = tb.name
    return tb, fit


def _compute_cover_crop(img_w: int, img_h: int, box_w: int, box_h: int, focal=(0.5, 0.5)):
    if not img_w or not img_h or not box_w or not box_h:
        return {"left": 0.0, "top": 0.0, "right": 0.0, "bottom": 0.0}
    box_ratio = box_w / box_h
    img_ratio = img_w / img_h
    fx = min(max(float(focal[0]), 0.0), 1.0)
    fy = min(max(float(focal[1]), 0.0), 1.0)
    if img_ratio > box_ratio:
        visible = box_ratio / img_ratio
        total = 1.0 - visible
        left = total * fx
        return {"left": round(left, 5), "top": 0.0, "right": round(total - left, 5), "bottom": 0.0}
    visible = img_ratio / box_ratio
    total = 1.0 - visible
    top = total * fy
    return {"left": 0.0, "top": round(top, 5), "right": 0.0, "bottom": round(total - top, 5)}


_ASSET_CACHE = {}
_ASSET_CACHE_DIR = None


def _asset_cache_dir():
    global _ASSET_CACHE_DIR
    if not _ASSET_CACHE_DIR:
        import tempfile
        _ASSET_CACHE_DIR = make_temp_dir("pgdeck_assets_")
    return _ASSET_CACHE_DIR


def _prepare_image(path: str):
    """Normalise/convert an image for python-pptx; returns (path, info).

    Handles SVG/EMF/WMF/PDF through available converters (cairosvg, inkscape,
    LibreOffice/soffice, ImageMagick, pdftoppm) and converts CMYK/huge raster
    images to RGB PNG. Returns the original path when no conversion is needed
    or possible; never raises.
    """
    if not path or not os.path.exists(path):
        return path, {}
    if path in _ASSET_CACHE:
        return _ASSET_CACHE[path]
    ext = os.path.splitext(path)[1].lower()
    cache = _asset_cache_dir()
    base = re.sub(r"[^\w.\-]+", "_", os.path.splitext(os.path.basename(path))[0])[:50]
    out = os.path.join(cache, base + ".png")
    info = {}
    try:
        if ext in (".svg", ".emf", ".wmf", ".pdf"):
            ok = False
            if ext == ".svg":
                try:
                    import cairosvg  # type: ignore
                    cairosvg.svg2png(url=path, write_to=out, output_width=1600)
                    ok = os.path.exists(out) and os.path.getsize(out) > 200
                    if ok:
                        info = {"converted_from": ext, "tool": "cairosvg"}
                except Exception:
                    pass
            if not ok and ext == ".pdf" and which("pdftoppm"):
                r = run_cmd(["pdftoppm", "-png", "-r", "200", "-singlefile", path, os.path.splitext(out)[0]], timeout=120)
                ok = r["returncode"] == 0 and os.path.exists(out)
                if ok:
                    info = {"converted_from": ext, "tool": "pdftoppm"}
            if not ok and which("inkscape"):
                r = run_cmd(["inkscape", path, "--export-type=png", "--export-filename=" + out], timeout=180)
                ok = r["returncode"] == 0 and os.path.exists(out)
                if ok:
                    info = {"converted_from": ext, "tool": "inkscape"}
            if not ok:
                soff = which("soffice") or which("libreoffice")
                if soff:
                    import tempfile
                    td = make_temp_dir("pgdeck_conv_")
                    r = run_cmd([soff, "--headless", "--norestore", "--convert-to", "png", "--outdir", td, path], timeout=180)
                    cands = [f for f in os.listdir(td) if f.lower().endswith(".png")]
                    if r["returncode"] == 0 and cands:
                        shutil.copyfile(os.path.join(td, cands[0]), out)
                        ok = os.path.exists(out)
                        if ok:
                            info = {"converted_from": ext, "tool": os.path.basename(soff)}
            if not ok and which("magick"):
                r = run_cmd(["magick", path, out], timeout=180)
                ok = r["returncode"] == 0 and os.path.exists(out)
                if ok:
                    info = {"converted_from": ext, "tool": "magick"}
            if not ok and ext == ".svg" and which("rsvg-convert"):
                r = run_cmd(["rsvg-convert", "-o", out, path], timeout=120)
                ok = r["returncode"] == 0 and os.path.exists(out)
                if ok:
                    info = {"converted_from": ext, "tool": "rsvg-convert"}
            if ok:
                _ASSET_CACHE[path] = (out, info)
                return out, info
        else:
            try:
                from PIL import Image
                with Image.open(path) as im:
                    w, h = im.size
                    bad_mode = im.mode in ("CMYK", "YCbCr", "LAB", "I;16", "F", "1")
                    huge = max(w, h) > 4500 or (w * h) > 12_000_000
                    if bad_mode or huge or ext in (".tif", ".tiff", ".bmp"):
                        im2 = im.convert("RGB")
                        if huge:
                            scale = min(1.0, 4000.0 / max(w, h))
                            im2 = im2.resize((max(1, int(w * scale)), max(1, int(h * scale))), Image.LANCZOS)
                        im2.save(out, "PNG")
                        info = {"converted_from": ext, "tool": "pillow", "reason": "mode" if bad_mode else "size"}
                        _ASSET_CACHE[path] = (out, info)
                        return out, info
            except Exception:
                pass
    except Exception as e:
        info = {"conversion_error": f"{type(e).__name__}: {e}"}
    _ASSET_CACHE[path] = (path, info)
    return path, info


def _image_px(path: str):
    try:
        from PIL import Image
        with Image.open(path) as im:
            return im.width, im.height
    except Exception:
        return None, None


def _vector_unconverted(orig_path: str, new_path: str) -> bool:
    """True when a vector source could not be rasterised and python-pptx cannot embed it directly."""
    ext = os.path.splitext(str(orig_path or ""))[1].lower()
    return ext in (".svg", ".emf", ".wmf") and os.path.abspath(str(new_path)) == os.path.abspath(str(orig_path))


def _fill_image_placeholder(ph, img_path: str, focal=None, extra_crop=None):
    """Turn any placeholder (PICTURE/OBJECT/BODY) into a placeholder-linked p:pic.

    The p:pic keeps <p:ph idx=...> and has no a:xfrm, so geometry inherits from
    the layout placeholder. Source pixels are cropped to the placeholder aspect
    ratio (never stretched).
    """
    image_part, rId = ph.part.get_or_add_image_part(img_path)
    desc, image_size = image_part.desc, image_part._px_size
    box_w, box_h = ph.width, ph.height
    shape_id, shape_name, parent = ph.shape_id, ph.name, ph._parent
    pic_el = CT_Picture.new_ph_pic(shape_id, shape_name, desc, rId)
    pic_el.crop_to_fit(image_size, (box_w, box_h))
    ph._replace_placeholder_with(pic_el)
    pic = PicturePlaceholder(pic_el, parent) if _ph_type_from_pic(pic_el) == "PICTURE" else None
    if pic is None:
        # generic shape wrapper around the same element
        from pptx.shapes.autoshape import Shape
        from pptx.shapes.picture import Picture
        pic = Picture(pic_el, parent)
    # override crop with focal if requested
    if focal is not None or extra_crop is not None:
        iw = image_size[0] or 1
        ih = image_size[1] or 1
        crop = _compute_cover_crop(iw, ih, box_w, box_h, focal or (0.5, 0.5))
        if extra_crop:
            l, t, r, b = [float(x) for x in extra_crop]
            # apply as a fraction of the remaining visible source
            l2 = crop["left"] + (1 - crop["left"] - crop["right"]) * l
            r2 = crop["right"] + (1 - crop["left"] - crop["right"]) * r
            t2 = crop["top"] + (1 - crop["top"] - crop["bottom"]) * t
            b2 = crop["bottom"] + (1 - crop["top"] - crop["bottom"]) * b
            crop = {"left": l2, "top": t2, "right": r2, "bottom": b2}
        pic_el.crop_left = crop["left"]; pic_el.crop_top = crop["top"]
        pic_el.crop_right = crop["right"]; pic_el.crop_bottom = crop["bottom"]
    return pic


def _ph_type_from_pic(pic_el):
    try:
        ph = pic_el.find(".//" + qn("p:ph"))
        t = ph.get("type", "obj") if ph is not None else None
        inv = {"pic": "PICTURE", "obj": "OBJECT", "body": "BODY", "title": "TITLE"}
        return inv.get(t, t)
    except Exception:
        return None


def _add_picture_shape(slide, rect, img_path, mode="contain", focal=(0.5, 0.5), extra_crop=None):
    iw, ih = _image_px(img_path)
    if not iw or not ih:
        # let python-pptx try (e.g., SVG/WMF); fallback contain with rect extents
        iw, ih = rect["width"], rect["height"]
    if mode == "cover":
        crop = _compute_cover_crop(iw, ih, rect["width"], rect["height"], focal)
        if extra_crop:
            l, t, r, b = [float(x) for x in extra_crop]
            base_l, base_r = crop["left"], crop["right"]
            base_t, base_b = crop["top"], crop["bottom"]
            vw, vh = 1 - base_l - base_r, 1 - base_t - base_b
            crop = {"left": base_l + vw * l, "right": base_r + vw * r,
                    "top": base_t + vh * t, "bottom": base_b + vh * b}
        pic = slide.shapes.add_picture(img_path, Emu(rect["left"]), Emu(rect["top"]), Emu(rect["width"]), Emu(rect["height"]))
        pic.crop_left = crop["left"]; pic.crop_top = crop["top"]
        pic.crop_right = crop["right"]; pic.crop_bottom = crop["bottom"]
        return pic, crop
    # contain
    box_ratio = rect["width"] / rect["height"]
    img_ratio = iw / ih
    if img_ratio >= box_ratio:
        w = rect["width"]; h = int(round(w / img_ratio))
    else:
        h = rect["height"]; w = int(round(h * img_ratio))
    left = rect["left"] + (rect["width"] - w) // 2
    top = rect["top"] + (rect["height"] - h) // 2
    pic = slide.shapes.add_picture(img_path, Emu(left), Emu(top), Emu(w), Emu(h))
    if extra_crop:
        l, t, r, b = [float(x) for x in extra_crop]
        pic.crop_left = l; pic.crop_top = t; pic.crop_right = r; pic.crop_bottom = b
    return pic, {"left": 0.0, "top": 0.0, "right": 0.0, "bottom": 0.0}


def _caption_text(caption: str | None, source_ref: str | None):
    cap = (caption or "").strip()
    src = (source_ref or "").strip()
    if src and src not in cap:
        if cap:
            return f"{cap}  [{src}]"
        return f"[{src}]"
    return cap


def _add_caption(slide, rect, text, latin_path, ea_path, theme, align=None):
    if not text:
        return None, None
    paras = [{"text": text, "level": 0, "emphasis": False, "color": "tx1"}]
    tb, fit = _add_textbox(slide, rect, paras, 11.0, 9.0, latin_path, ea_path, theme, align=align, anchor=MSO_ANCHOR.TOP)
    # gray theme colour with alpha via tx1 scheme (kept theme-driven)
    try:
        for p in tb.text_frame.paragraphs:
            for r in p.runs:
                rPr = r._r.get_or_add_rPr()
                for el in rPr.findall(qn("a:solidFill")):
                    rPr.remove(el)
                rPr.insert(0, parse_xml(
                    f'<a:solidFill xmlns:a="{NS_A}"><a:schemeClr val="tx1"><a:alpha val="70000"/></a:schemeClr></a:solidFill>'))
    except Exception:
        pass
    return tb, fit


def _add_table(slide, rect, spec, theme, latin_path, ea_path, reserve_caption=True):
    columns = [str(c) for c in (spec.get("columns") or [])]
    rows = [[str(c) for c in r] for r in (spec.get("rows") or [])]
    if not columns and rows:
        columns = rows[0]
        rows = rows[1:]
    if not columns:
        return None, {"error": "empty table spec"}
    n_rows = 1 + len(rows)
    n_cols = len(columns)
    cap_text = _caption_text(spec.get("caption"), spec.get("source_ref"))
    cap_h = int(0.36 * 914400) if (cap_text and reserve_caption) else 0
    cap_gap = int(0.06 * 914400) if cap_h else 0
    trect = {"left": rect["left"], "top": rect["top"], "width": rect["width"], "height": rect["height"] - cap_h - cap_gap}
    if trect["height"] < int(0.5 * 914400):
        trect["height"] = int(0.5 * 914400)
    # column weights
    weights = spec.get("col_widths")
    if not weights or len(weights) != n_cols:
        weights = []
        for ci in range(n_cols):
            texts = [columns[ci]] + [r[ci] if ci < len(r) else "" for r in rows]
            mlen = max((len(t) for t in texts), default=4)
            weights.append(max(6.0, min(42.0, float(mlen))))
    wsum = sum(weights) or 1.0
    col_w = [max(0.5, rect["width"] * w / wsum) for w in weights]
    col_w[-1] = rect["width"] - sum(col_w[:-1])
    avail_h_pt = emu_to_pt(trect["height"])
    base = float(spec.get("font_size") or 14.0)
    ladder = textfit.fit_ladder(base, 10.0, factor=0.9)
    cell_inset = 0.06 * 914400
    chosen = None
    for fs in ladder:
        row_heights = []
        ok = True
        for ri in range(n_rows):
            rh = 0.0
            for ci in range(n_cols):
                txt = columns[ci] if ri == 0 else (rows[ri - 1][ci] if ci < len(rows[ri - 1]) else "")
                inner_w_pt = emu_to_pt(max(100, col_w[ci] - 2 * cell_inset))
                lines = textfit.wrap_text(txt, inner_w_pt, fs, latin_path, ea_path, bold=(ri == 0))
                lh = textfit.line_height_pt(fs, latin_path, ea_path)
                rh = max(rh, len(lines) * lh * 1.06)
            rh_pt = max(rh + 2 * 4.5 + 4.0, fs * 1.5)
            row_heights.append(rh_pt)
        total_pt = sum(row_heights)
        chosen = {"size_pt": fs, "row_heights_pt": row_heights, "total_pt": total_pt,
                  "overflow": total_pt > avail_h_pt}
        if not chosen["overflow"]:
            break
    fs = chosen["size_pt"]
    if chosen["overflow"]:
        # compress row heights to available space proportionally (never below 0.28in)
        avail = avail_h_pt
        scale = avail / chosen["total_pt"]
        row_heights = [max(20.0, rh * scale) for rh in chosen["row_heights_pt"]]
        total_fit_pt = sum(row_heights)
        if total_fit_pt > avail:
            row_heights = [max(18.0, rh * (avail / total_fit_pt)) for rh in row_heights]
    else:
        row_heights = chosen["row_heights_pt"]
    gf = slide.shapes.add_table(n_rows, n_cols, Emu(trect["left"]), Emu(trect["top"]),
                                Emu(trect["width"]), Emu(int(sum(row_heights) * 12700)))
    table = gf.table
    for ci, w in enumerate(col_w):
        table.columns[ci].width = Emu(int(w))
    for ri, h in enumerate(row_heights):
        table.rows[ri].height = Emu(int(h * 12700))
    accent_hex = theme.get("colors", {}).get("accent1", "4472C4")
    dk_hex = theme.get("colors", {}).get("dk1", "000000")
    header_scheme = "lt1" if contrast_ratio("FFFFFF", accent_hex) >= contrast_ratio(dk_hex, accent_hex) else "dk1"
    for ri in range(n_rows):
        for ci in range(n_cols):
            cell = table.cell(ri, ci)
            cell.margin_left = Emu(int(cell_inset)); cell.margin_right = Emu(int(cell_inset))
            cell.margin_top = Emu(int(0.035 * 914400)); cell.margin_bottom = Emu(int(0.035 * 914400))
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            txt = columns[ci] if ri == 0 else (rows[ri - 1][ci] if ci < len(rows[ri - 1]) else "")
            tf = cell.text_frame
            tf.word_wrap = True
            tf.clear()
            p = tf.paragraphs[0]
            run = p.add_run()
            run.text = txt
            run.font.size = Pt(fs)
            if ri == 0:
                run.font.bold = True
                _set_cell_fill(cell, scheme="accent1")
                _set_run_scheme(run, header_scheme)
            else:
                if spec.get("zebra", True) and ri % 2 == 0:
                    _set_cell_fill(cell, scheme="lt2")
    # caption
    if cap_text:
        crect = {"left": trect["left"], "top": trect["top"] + int(sum(row_heights) * 12700) + cap_gap,
                 "width": rect["width"], "height": cap_h}
        crect["top"] = min(crect["top"], rect["top"] + rect["height"] - cap_h)
        _add_caption(slide, crect, cap_text, latin_path, ea_path, theme)
    return gf, {"rows": n_rows, "cols": n_cols, "font_size_pt": fs, "row_heights_pt": [round(x, 1) for x in row_heights],
                "overflow": bool(chosen["overflow"]), "tries": ladder}


def _add_chart(slide, rect, spec, theme, latin_path, ea_path):
    ctype = (spec.get("type") or "column").lower()
    type_map = {
        "column": XL_CHART_TYPE.COLUMN_CLUSTERED, "bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "line": XL_CHART_TYPE.LINE_MARKERS, "pie": XL_CHART_TYPE.PIE,
        "scatter": XL_CHART_TYPE.XY_SCATTER,
    }
    cap_text = _caption_text(spec.get("caption"), spec.get("source_ref"))
    cap_h = int(0.36 * 914400) if cap_text else 0
    cap_gap = int(0.06 * 914400) if cap_h else 0
    crect = {"left": rect["left"], "top": rect["top"], "width": rect["width"], "height": rect["height"] - cap_h - cap_gap}
    if ctype == "scatter":
        data = XyChartData()
        for s in spec.get("series", []):
            ser = data.add_series(str(s.get("name", "")))
            vals = s.get("values") or []
            xs = s.get("x_values") or spec.get("x_values") or list(range(1, len(vals) + 1))
            for x, y in zip(xs, vals):
                ser.add_data_point(float(x), float(y))
    else:
        data = CategoryChartData()
        data.categories = [str(c) for c in (spec.get("categories") or [])]
        for s in spec.get("series", []):
            data.add_series(str(s.get("name", "")), [float(v) if v is not None else 0 for v in (s.get("values") or [])])
    gf = slide.shapes.add_chart(type_map.get(ctype, XL_CHART_TYPE.COLUMN_CLUSTERED),
                                Emu(crect["left"]), Emu(crect["top"]), Emu(crect["width"]), Emu(crect["height"]), data)
    chart = gf.chart
    chart.font.size = Pt(11)
    try:
        minor = ((theme or {}).get("fonts", {}).get("minor", {}) or {}).get("latin")
        if minor:
            chart.font.name = minor
    except Exception:
        pass
    if spec.get("title"):
        chart.has_title = True
        chart.chart_title.text_frame.text = str(spec["title"])
        for p in chart.chart_title.text_frame.paragraphs:
            for r in p.runs:
                r.font.size = Pt(12); r.font.bold = True
    else:
        chart.has_title = False
    try:
        if len(spec.get("series", [])) > 1 and ctype != "pie":
            chart.has_legend = True
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
        else:
            chart.has_legend = False
    except Exception:
        pass
    try:
        cat_ax = chart.category_axis
        if spec.get("x_axis"):
            cat_ax.has_title = True
            cat_ax.axis_title.text_frame.text = str(spec["x_axis"])
        if ctype != "pie":
            val_ax = chart.value_axis
            if spec.get("y_axis"):
                val_ax.has_title = True
                val_ax.axis_title.text_frame.text = str(spec["y_axis"])
            val_ax.has_major_gridlines = True
    except Exception:
        pass
    if cap_text:
        crect2 = {"left": crect["left"], "top": crect["top"] + crect["height"] + cap_gap,
                  "width": rect["width"], "height": cap_h}
        _add_caption(slide, crect2, cap_text, latin_path, ea_path, theme)
    return gf, {"type": ctype, "title": spec.get("title"), "series_count": len(spec.get("series", []))}


def _add_metrics(slide, rect, metrics, theme, latin_path, ea_path):
    n = max(1, min(4, len(metrics)))
    gap = int(0.18 * 914400)
    card_w = int((rect["width"] - gap * (n - 1)) / n)
    card_h = min(int(1.65 * 914400), rect["height"])
    accent_hex = theme.get("colors", {}).get("accent1", "4472C4")
    lt2 = theme.get("colors", {}).get("lt2", "F2F2F2")
    value_scheme = "accent1" if contrast_ratio(accent_hex, lt2) >= 3.0 else "dk2"
    for i, m in enumerate(metrics[:n]):
        left = rect["left"] + i * (card_w + gap)
        shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Emu(left), Emu(rect["top"]), Emu(card_w), Emu(card_h))
        shp.adjustments[0] = 0.08 if len(shp.adjustments) else shp.adjustments[0]
        _set_sp_fill(shp, scheme="lt2")
        _set_sp_line(shp, scheme="accent1", width_pt=1.25)
        shp.shadow.inherit = False
        tf = shp.text_frame
        tf.word_wrap = True
        tf.margin_left = Pt(8); tf.margin_right = Pt(8); tf.margin_top = Pt(6); tf.margin_bottom = Pt(6)
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.clear()
        p1 = tf.paragraphs[0]
        p1.alignment = PP_ALIGN.CENTER
        r1 = p1.add_run(); r1.text = str(m.get("value", ""))
        r1.font.size = Pt(30); r1.font.bold = True
        _set_run_scheme(r1, value_scheme)
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run(); r2.text = str(m.get("label", ""))
        r2.font.size = Pt(12)
        _set_run_scheme(r2, "tx1")
    # source refs caption
    refs = []
    for m in metrics[:n]:
        r = m.get("source_ref")
        if r and r not in refs:
            refs.append(r)
    return card_h, ("; ".join(refs) if refs else "")


def _resolve_sizes(template_report, layout_part, slide_w_in, kind, slide_plan):
    title, body = _base_sizes(template_report, layout_part, slide_w_in, kind)
    floors = {"title": 20.0, "body": 14.0, "caption": 9.0, "subtitle": 12.0, "reference": 11.0, "cover_title": 24.0}
    return title, body, floors


def _layout_latent_geometry(layout, ph_type: str):
    """Find latent footer / slide-number placeholder geometry in the layout XML (EMU)."""
    try:
        root = layout._element
        for sp in root.findall(f".//{{{NS_P}}}sp"):
            ph = sp.find(f"./{{{NS_P}}}nvSpPr/{{{NS_P}}}nvPr/{{{NS_P}}}ph")
            if ph is None or ph.get("type") != ph_type:
                continue
            xfrm = sp.find(f"./{{{NS_P}}}spPr/{{{NS_A}}}xfrm")
            if xfrm is None:
                continue
            off = xfrm.find(f"{{{NS_A}}}off"); ext = xfrm.find(f"{{{NS_A}}}ext")
            if off is not None and ext is not None:
                return {"left": int(off.get("x", 0)), "top": int(off.get("y", 0)),
                        "width": int(ext.get("cx", 0)), "height": int(ext.get("cy", 0))}
    except Exception:
        pass
    return None


def _add_footer_slidenum(prs, slide, layout, footer_text: str, slide_no: int, add_number=True):
    sw, sh = prs.slide_width, prs.slide_height
    sw_in = sw / 914400.0
    margin = int((0.55 if sw_in >= 11 else 0.45) * 914400)
    made = {}
    # footer
    if footer_text:
        g = _layout_latent_geometry(layout, "ftr") or {
            "left": margin, "top": sh - int(0.42 * 914400), "width": sw - 2 * margin, "height": int(0.28 * 914400)}
        if g["width"] < 100000:
            g["width"] = sw - 2 * margin
        tb = slide.shapes.add_textbox(Emu(g["left"]), Emu(g["top"]), Emu(g["width"]), Emu(max(g["height"], 200000)))
        tf = tb.text_frame
        tf.word_wrap = False
        tf.margin_left = 0; tf.margin_right = 0; tf.margin_top = 0; tf.margin_bottom = 0
        tf.clear()
        p = tf.paragraphs[0]
        r = p.add_run(); r.text = footer_text
        r.font.size = Pt(9)
        rPr = r._r.get_or_add_rPr()
        for el in rPr.findall(qn("a:solidFill")):
            rPr.remove(el)
        rPr.insert(0, parse_xml(
            f'<a:solidFill xmlns:a="{NS_A}"><a:schemeClr val="tx1"><a:alpha val="60000"/></a:schemeClr></a:solidFill>'))
        made["footer"] = {"left_in": round(g["left"] / 914400, 3), "top_in": round(g["top"] / 914400, 3),
                          "width_in": round(g["width"] / 914400, 3), "height_in": round(max(g["height"], 200000) / 914400, 3),
                          "inherit_geometry": _layout_latent_geometry(layout, "ftr") is not None}
    if add_number:
        g = _layout_latent_geometry(layout, "sldNum") or {
            "left": sw - margin - int(0.8 * 914400), "top": sh - int(0.42 * 914400),
            "width": int(0.8 * 914400), "height": int(0.28 * 914400)}
        if g["width"] < 200000:
            g["width"] = int(0.8 * 914400)
        tb = slide.shapes.add_textbox(Emu(g["left"]), Emu(g["top"]), Emu(g["width"]), Emu(max(g["height"], 200000)))
        tf = tb.text_frame
        tf.word_wrap = False
        tf.margin_left = 0; tf.margin_right = 0; tf.margin_top = 0; tf.margin_bottom = 0
        tf.clear()
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.RIGHT
        fld = parse_xml(
            f'<a:fld xmlns:a="{NS_A}" id="{{{__import__("uuid").uuid4()}}}" type="slidenum">'
            f'<a:rPr lang="en-US" sz="900"><a:solidFill><a:schemeClr val="tx1"><a:alpha val="60000"/></a:schemeClr></a:solidFill></a:rPr>'
            f'<a:t>{slide_no}</a:t></a:fld>')
        p._p.append(fld)
        made["slidenum"] = {"left_in": round(g["left"] / 914400, 3), "top_in": round(g["top"] / 914400, 3),
                            "width_in": round(g["width"] / 914400, 3), "height_in": round(max(g["height"], 200000) / 914400, 3),
                            "inherit_geometry": _layout_latent_geometry(layout, "sldNum") is not None}
    return made


def _compose_notes(slide_plan: dict):
    parts = []
    notes = (slide_plan.get("notes") or "").strip()
    if notes:
        parts.append(notes)
    ev = slide_plan.get("evidence") or []
    if ev:
        lines = ["[Evidence / 证据定位]"]
        for e in ev:
            if isinstance(e, dict):
                lines.append(f"- {e.get('anchor', '?')}: {e.get('claim', '')}".strip())
            else:
                lines.append(f"- {e}")
        parts.append("\n".join(lines))
    unc = (slide_plan.get("uncertainty") or "").strip()
    if unc:
        parts.append(f"[Uncertainty / 不确定性]\n{unc}")
    return "\n\n".join(parts)


def _validate_plan(plan: dict):
    warns = []
    if not isinstance(plan, dict):
        die("Plan must be a JSON object", 2)
    slides = plan.get("slides")
    if not isinstance(slides, list) or not slides:
        die("Plan has no slides[]", 2)
    meta = plan.get("meta") or {}
    target = meta.get("slide_count_target")
    if target is not None and int(target) != len(slides):
        warns.append(f"slide_count_target={target} but plan has {len(slides)} slides")
    for i, s in enumerate(slides, 1):
        if not s.get("kind"):
            warns.append(f"slide {i} missing kind (default content)")
        if s.get("kind") != "cover" and not s.get("title"):
            warns.append(f"slide {i} has no title")
        if s.get("kind") not in ("cover", "section") and not s.get("evidence"):
            warns.append(f"slide {i} has no evidence anchors")
        if s.get("kind") not in ("cover", "section", "reference") and not s.get("notes"):
            warns.append(f"slide {i} has no speaker notes")
    return warns


def _prepare_template_copy(template_path: str, work_dir: str):
    """Return a .pptx path usable by python-pptx (converts .potx content type if needed)."""
    if not ooxml.is_potx(template_path):
        return template_path
    ensure_dir(work_dir)
    out = os.path.join(work_dir, "_template_as_pptx.pptx")
    with zipfile.ZipFile(template_path) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                txt = data.decode("utf-8")
                txt = txt.replace(ooxml.POTX_CONTENT_TYPE, ooxml.PPTX_CONTENT_TYPE)
                data = txt.encode("utf-8")
            zout.writestr(item, data)
    return out


def _remove_existing_slides(prs):
    removed = 0
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst):
        rId = sldId.get(qn("r:id"))
        try:
            prs.part.drop_rel(rId)
        except Exception:
            pass
        sldIdLst.remove(sldId)
        removed += 1
    return removed


def _theme_font_paths(theme: dict, bold=False):
    idx = textfit.FontIndex()
    major = (theme.get("fonts", {}).get("major", {}) or {})
    minor = (theme.get("fonts", {}).get("minor", {}) or {})
    latin_name = major.get("latin") or minor.get("latin")
    ea_name = minor.get("ea") or major.get("ea")
    # Many themes leave ea empty and rely on script-specific fonts (e.g. Hans)
    scripts = (minor.get("scripts") or {})
    ea_hint = scripts.get("Hans") or scripts.get("Hant") or ea_name
    latin_path, ea_path = textfit.style_paths(latin_name, ea_hint, idx, bold=bold)
    return latin_path, ea_path, {"latin": latin_name, "ea": ea_hint}


def _apply_run_language(prs, lang: str | None):
    """Set a:rPr lang/altLang on runs lacking them so Office picks CJK vs Latin fonts correctly."""
    code = "zh-CN" if str(lang or "").lower().startswith("zh") else ("en-US" if str(lang or "").lower().startswith("en") else None)
    if not code:
        return
    alt = "en-US" if code.startswith("zh") else code
    try:
        for slide in prs.slides:
            for el in slide._element.iter(qn("a:rPr")):
                if not el.get("lang"):
                    el.set("lang", code)
                if not el.get("altLang"):
                    el.set("altLang", alt)
            if slide.has_notes_slide:
                for el in slide.notes_slide._element.iter(qn("a:rPr")):
                    if not el.get("lang"):
                        el.set("lang", code)
    except Exception:
        pass


def _resolve_fig_path(fpath, plan_path):
    if fpath and not os.path.isabs(fpath):
        cand = os.path.normpath(os.path.join(os.path.dirname(os.path.abspath(plan_path)), fpath))
        if os.path.exists(cand):
            return cand
    return fpath


def _add_figure_grid(slide, rect, figs, grid_spec, plan_path, theme, latin_path, ea_path):
    """Place 2..6 figures in a grid inside rect, each contained with its own caption band."""
    n = min(len(figs), 6)
    cols, rows = None, None
    if isinstance(grid_spec, list) and len(grid_spec) == 2:
        cols, rows = int(grid_spec[0]), int(grid_spec[1])
    elif isinstance(grid_spec, str):
        g = grid_spec.lower().strip()
        if g in ("row", "1xn") or g.startswith("row"):
            cols, rows = n, 1
        elif "x" in g:
            try:
                a, b = g.split("x", 1)
                cols, rows = int(a), int(b)
            except Exception:
                cols = rows = None
    if not cols or cols < 1:
        cols = n if n <= 2 else (2 if n <= 4 else 3)
    rows = rows or max(1, (n + cols - 1) // cols)
    gap = int(0.12 * 914400)
    cw = (rect["width"] - gap * (cols - 1)) // cols
    ch = (rect["height"] - gap * (rows - 1)) // rows
    placements = []
    for i, fg in enumerate(figs[:n]):
        r, c = divmod(i, cols)
        cell = {"left": rect["left"] + c * (cw + gap), "top": rect["top"] + r * (ch + gap), "width": cw, "height": ch}
        fp = _resolve_fig_path(fg.get("path"), plan_path)
        if not fp or not os.path.exists(fp):
            placements.append({"index": i, "error": f"figure file not found: {fg.get('path')}"})
            continue
        orig_fp = fp
        fp, conv = _prepare_image(fp)
        if _vector_unconverted(orig_fp, fp):
            placements.append({"index": i, "error": f"vector figure could not be rasterised (no SVG/EMF converter): {fg.get('path')}"})
            continue
        cap_text = _caption_text(fg.get("caption"), fg.get("source_ref"))
        cap_h = int(0.32 * 914400) if cap_text else 0
        img_rect = dict(cell)
        if cap_h:
            img_rect["height"] = max(int(0.4 * 914400), cell["height"] - cap_h - int(0.04 * 914400))
        mode = (fg.get("mode") or "contain").lower()
        pic, crop = _add_picture_shape(slide, img_rect, fp, mode=mode, focal=fg.get("focal") or (0.5, 0.5),
                                       extra_crop=fg.get("crop"))
        _set_alt_text(pic, fg.get("alt") or ("Figure" + (": " + fg.get("caption") if fg.get("caption") else "")))
        iw, ih = _image_px(fp)
        if cap_text:
            crect = {"left": cell["left"], "top": cell["top"] + cell["height"] - cap_h, "width": cell["width"], "height": cap_h}
            _add_caption(slide, crect, cap_text, latin_path, ea_path, theme)
        placements.append({"index": i, "path": os.path.basename(fp), "mode": mode, "px": [iw, ih],
                           "box_in": [round(img_rect["width"] / 914400, 3), round(img_rect["height"] / 914400, 3)],
                           "converted": conv or None, "caption": cap_text[:100] if cap_text else ""})
    return placements, {"cols": cols, "rows": rows, "count": n}


def build_deck(plan_path: str, template_path: str, out_path: str, work_dir: str, options=None) -> dict:
    from . import plan as plan_mod
    _require_pptx()
    options = options or {}
    plan = read_json(plan_path)
    if plan is None:
        die(f"Plan not found: {plan_path}", 2, err_code="E_NOT_FOUND")
    vrep = plan_mod.validate_plan(plan, plan_path=plan_path)
    if not vrep["ok"]:
        die("Plan validation failed:\n" + plan_mod.format_report(vrep), 2, err_code="E_PLAN_INVALID")
    warns = _validate_plan(plan) + [f"plan: {w}" for w in vrep["warnings"]]
    ensure_dir(work_dir)
    ensure_dir(os.path.dirname(os.path.abspath(out_path)))
    template_report_path = os.path.join(os.path.dirname(os.path.abspath(template_path)), "_unused")
    # template report: reuse if present in work dir, else compute
    report_path = os.path.join(work_dir, "template_report.json")
    template_report = read_json(report_path) or ooxml.inspect_template(template_path)
    write_json(report_path, template_report)
    tpl_pptx = _prepare_template_copy(template_path, work_dir)
    prs = Presentation(tpl_pptx)
    removed = _remove_existing_slides(prs) if options.get("clear_template_slides", True) else 0
    theme = template_report.get("theme") or {}
    sw_in = prs.slide_width / 914400.0
    latin_path, ea_path, font_names = _theme_font_paths(theme)
    meta = plan.get("meta") or {}
    change_log = []
    slides_report = []
    layout_map = {l["part"].lstrip("/"): l for l in template_report.get("layouts", [])}

    slides = plan.get("slides") or []
    for si, sp in enumerate(slides, start=1):
        sid = sp.get("id") or f"S{si:02d}"
        kind = sp.get("kind") or "content"
        layout, choice, candidates = _choose_layout(prs, template_report, plan, sp)
        layout_part = str(layout.part.partname).lstrip("/")
        rl = layout_map.get(layout_part)
        slide = prs.slides.add_slide(layout)
        groups = _ph_groups(slide)
        title_base, body_base, floors = _resolve_sizes(template_report, layout_part, sw_in, kind, sp)
        rec = {
            "slide": si, "slide_id": sid, "kind": kind,
            "layout_name": layout.name, "layout_part": layout_part,
            "layout_match_score": choice["score"], "layout_match_reasons": choice["reasons"],
            "layout_candidates": [{"name": c["name"], "score": c["score"]} for c in candidates],
            "fills": {}, "changes": [], "warnings": [],
        }
        slide_changes = []

        def add_change(kind_c, detail):
            slide_changes.append({"slide": si, "kind": kind_c, **detail})

        # ---------- title ----------
        title_text = sp.get("title")
        if kind == "cover" and not title_text:
            title_text = meta.get("title") or ""
        title_fit = None
        if title_text:
            if groups["title"]:
                trec = groups["title"][0]
                ins = _insets_pt(trec["shape"], rl, trec["idx"])
                floor = floors["cover_title"] if kind == "cover" else floors["title"]
                fit = _fill_text_placeholder(trec, [{"text": title_text, "level": 0, "emphasis": False}],
                                             title_base, floor, ins, latin_path, ea_path, theme, True)
                title_fit = {"placeholder": True, "placeholder_idx": trec["idx"], "base_pt": round(title_base, 1),
                             "chosen_pt": fit["size_pt"], "overflow": fit["overflow"],
                             "required_pt": fit["estimate"]["required_pt"], "available_pt": fit["estimate"]["available_pt"]}
                rec["fills"]["title"] = title_fit
                if fit["size_pt"] != round(title_base) or fit["overflow"]:
                    add_change("title_fit", {"from_pt": round(title_base, 1), "to_pt": fit["size_pt"], "overflow": fit["overflow"]})
                groups["_title_shape"] = trec["shape"]
                groups["title"] = groups["title"][1:]
            else:
                rect = {"left": int(0.55 * 914400) if sw_in >= 11 else int(0.45 * 914400),
                        "top": int(0.32 * 914400), "width": prs.slide_width - int(1.0 * 914400),
                        "height": int(0.9 * 914400)}
                tb, fit = _add_textbox(slide, rect, [{"text": title_text, "level": 0, "emphasis": False}],
                                       title_base, floors["title"], latin_path, ea_path, theme)
                title_fit = {"placeholder": False, "fallback": "no title placeholder; added title textbox", "chosen_pt": fit["size_pt"],
                             "overflow": fit["overflow"], "required_pt": fit["estimate"]["required_pt"],
                             "available_pt": fit["estimate"]["available_pt"]}
                rec["fills"]["title"] = title_fit
                rec["warnings"].append("no title placeholder in chosen layout; title placed in fallback textbox")
                add_change("placeholder_fallback", {"role": "title", "reason": "layout has no title placeholder"})
                groups["_title_textbox"] = tb

        # ---------- cover subtitle / metadata ----------
        if kind == "cover":
            lines = []
            if sp.get("subtitle"):
                lines.append(str(sp["subtitle"]))
            for key in ("author", "affiliation", "date"):
                val = sp.get(key) or meta.get(key)
                if val:
                    lines.append(str(val))
            if lines:
                paras = [{"text": t, "level": 0, "emphasis": False} for t in lines]
                sub_floor = floors["subtitle"]
                if groups["subtitle"]:
                    srec = groups["subtitle"][0]
                    ins = _insets_pt(srec["shape"], rl, srec["idx"])
                    fit = _fill_text_placeholder(srec, paras, min(body_base, 22.0), sub_floor, ins, latin_path, ea_path, theme, True)
                    rec["fills"]["subtitle"] = {"placeholder": True, "placeholder_idx": srec["idx"], "chosen_pt": fit["size_pt"],
                                                "overflow": fit["overflow"], "required_pt": fit["estimate"]["required_pt"],
                                                "available_pt": fit["estimate"]["available_pt"]}
                    groups["subtitle"] = []
                elif groups["body"]:
                    brec = groups["body"][0]
                    ins = _insets_pt(brec["shape"], rl, brec["idx"])
                    fit = _fill_text_placeholder(brec, paras, min(body_base, 20.0), sub_floor, ins, latin_path, ea_path, theme, True)
                    rec["fills"]["subtitle"] = {"placeholder": True, "placeholder_type": "body", "chosen_pt": fit["size_pt"],
                                                "overflow": fit["overflow"], "required_pt": fit["estimate"]["required_pt"],
                                                "available_pt": fit["estimate"]["available_pt"]}
                    groups["body"] = groups["body"][1:]
                else:
                    # textbox in lower half of the slide
                    rect = {"left": int(0.7 * 914400), "top": int(prs.slide_height * 0.52),
                            "width": prs.slide_width - int(1.4 * 914400), "height": int(prs.slide_height * 0.28)}
                    tb, fit = _add_textbox(slide, rect, paras, 18.0, sub_floor, latin_path, ea_path, theme,
                                           align=PP_ALIGN.CENTER)
                    rec["fills"]["subtitle"] = {"placeholder": False, "fallback": "textbox", "chosen_pt": fit["size_pt"],
                                                "overflow": fit["overflow"]}
                    rec["warnings"].append("cover subtitle placed in fallback textbox")
                    add_change("placeholder_fallback", {"role": "subtitle", "reason": "no subtitle/body placeholder"})

        # ---------- main content ----------
        bullets = _paras_spec(sp.get("bullets"))
        columns = sp.get("columns")
        figure = sp.get("figure")
        multi_figures = sp.get("figures") if isinstance(sp.get("figures"), list) else None
        if multi_figures and not figure:
            figure = multi_figures[0]
        table = sp.get("table")
        chart = sp.get("chart")
        metrics = sp.get("metrics")
        content = _content_rect(prs, slide, groups, meta, reserve_footer=bool(meta.get("page_numbers", True) or meta.get("footer")))
        content_bottom = content["top"] + content["height"]
        body_floor = floors["body"]
        if kind == "reference":
            body_floor = floors["reference"]

        def write_bullets_to_placeholder(brec, paras, base, floor, template_mode=True):
            ins = _insets_pt(brec["shape"], rl, brec["idx"])
            fit = _fill_text_placeholder(brec, paras, base, floor, ins, latin_path, ea_path, theme, template_mode)
            return fit

        used_body = []
        exhibit_placed = False

        # --- columns (two content placeholders or textboxes) ---
        if columns:
            cols = columns[:2] if isinstance(columns, list) else []
            if len(cols) == 2 and len(groups["body"]) >= 2 and not figure and not table and not chart:
                for ci, col in enumerate(cols):
                    brec = groups["body"][ci]
                    cparas = []
                    if col.get("heading"):
                        cparas.append({"text": f"**{col['heading']}**", "level": 0, "emphasis": True})
                    cparas += _paras_spec(col.get("bullets"))
                    fit = write_bullets_to_placeholder(brec, cparas, min(body_base, 24.0), body_floor, True)
                    rec["fills"][f"column_{ci+1}"] = {"placeholder": True, "placeholder_idx": brec["idx"],
                                                      "chosen_pt": fit["size_pt"], "overflow": fit["overflow"],
                                                      "required_pt": fit["estimate"]["required_pt"], "available_pt": fit["estimate"]["available_pt"]}
                    used_body.append(ci)
                exhibit_placed = True
            else:
                if len(cols) == 2:
                    left_rect, right_rect = _split_columns(content, 0.5, 0.25)
                    for ci, (col, rect) in enumerate(zip(cols, (left_rect, right_rect))):
                        cparas = []
                        if col.get("heading"):
                            cparas.append({"text": f"**{col['heading']}**", "level": 0, "emphasis": True})
                        cparas += _paras_spec(col.get("bullets"))
                        tb, fit = _add_textbox(slide, rect, cparas, min(body_base, 22.0), body_floor, latin_path, ea_path,
                                               theme, grow_bottom=content_bottom)
                        rec["fills"][f"column_{ci+1}"] = {"placeholder": False, "fallback": "textbox", "chosen_pt": fit["size_pt"],
                                                          "overflow": fit["overflow"], "required_pt": fit["estimate"]["required_pt"],
                                                          "available_pt": fit["estimate"]["available_pt"]}
                        if fit["overflow"]:
                            rec["warnings"].append(f"column {ci+1} still overflows at {fit['size_pt']}pt floor")
                    exhibit_placed = True
                    if groups["body"]:
                        add_change("placeholder_fallback", {"role": "columns", "reason": "used textboxes; layout body placeholders not used"})

        # --- metrics cards ---
        if metrics and not exhibit_placed:
            mrect = {"left": content["left"], "top": content["top"], "width": content["width"],
                     "height": min(content["height"], int(1.7 * 914400))}
            card_h, mrefs = _add_metrics(slide, mrect, metrics, theme, latin_path, ea_path)
            rec["fills"]["metrics"] = {"cards": len(metrics[:4]), "height_in": round(card_h / 914400, 3), "source_refs": mrefs}
            remaining = {"left": content["left"], "top": mrect["top"] + card_h + int(0.18 * 914400),
                         "width": content["width"], "height": max(0, content["top"] + content["height"] - (mrect["top"] + card_h + int(0.18 * 914400)))}
            if remaining["height"] < int(0.4 * 914400):
                remaining = None
            if bullets and remaining:
                had_body = bool(groups["body"])
                tb, fit = _add_textbox(slide, remaining, bullets, min(body_base, 20.0), body_floor, latin_path, ea_path,
                                       theme, grow_bottom=content_bottom)
                rec["fills"]["bullets"] = {"placeholder": False, "fallback": "textbox below metrics", "chosen_pt": fit["size_pt"],
                                           "overflow": fit["overflow"], "required_pt": fit["estimate"]["required_pt"],
                                           "available_pt": fit["estimate"]["available_pt"]}
                if fit["overflow"]:
                    rec["warnings"].append("bullets below metrics overflow at floor")
                if had_body:
                    add_change("placeholder_fallback", {"role": "bullets",
                                                        "reason": "metrics cards occupy the top content band; bullets placed in textbox below to avoid overlap"})
                exhibit_placed = True
            elif not bullets:
                exhibit_placed = True

        # --- multi-figure grid ---
        if multi_figures and len(multi_figures) > 1 and not exhibit_placed:
            grid_rect = content
            grid_source = "content_rect"
            # Prefer geometry inherited from a picture placeholder when the layout provides one;
            # the grid itself cannot keep one p:ph per picture, but its position/insets stay layout-faithful.
            try:
                if groups.get("picture"):
                    psh = groups["picture"][0]["shape"]
                    pr = {"left": int(psh.left), "top": int(psh.top), "width": int(psh.width), "height": int(psh.height)}
                    if pr["width"] > int(1.0 * 914400) and pr["height"] > int(0.8 * 914400):
                        grid_rect = pr
                        grid_source = "picture_placeholder"
            except Exception:
                grid_rect, grid_source = content, "content_rect"
            for grp in ("body", "picture"):
                for brec in groups.get(grp, []):
                    try:
                        _remove_shape(brec["shape"])
                    except Exception:
                        pass
                groups[grp] = []
            placements, ginfo = _add_figure_grid(slide, grid_rect, multi_figures, sp.get("figure_grid") or sp.get("figures_layout"),
                                                 plan_path, theme, latin_path, ea_path)
            ginfo["geometry_source"] = grid_source
            rec["fills"]["figures"] = {"grid": ginfo, "placements": placements, "geometry_source": grid_source}
            add_change("multi_figure_grid", ginfo)
            if grid_source != "picture_placeholder":
                add_change("placeholder_fallback", {"role": "figures", "reason": "multi-figure grid uses the content rectangle (no picture placeholder geometry)"})
            # slide-level caption if explicitly provided
            if sp.get("caption"):
                cap_text = _caption_text(sp.get("caption"), sp.get("source_ref"))
                crect = {"left": content["left"], "top": content["top"] + content["height"] - int(0.34 * 914400),
                         "width": content["width"], "height": int(0.34 * 914400)}
                _add_caption(slide, crect, cap_text, latin_path, ea_path, theme)
            exhibit_placed = True

        # --- figure ---
        if figure and not exhibit_placed:
            fpath = _resolve_fig_path(figure.get("path"), plan_path)
            if not fpath or not os.path.exists(fpath):
                rec["warnings"].append(f"figure file not found: {figure.get('path')}")
            else:
                orig_fpath = fpath
                fpath, conv_info = _prepare_image(fpath)
                if _vector_unconverted(orig_fpath, fpath):
                    rec["warnings"].append(
                        f"vector figure could not be rasterised (install cairosvg/inkscape/LibreOffice/ImageMagick) and was skipped: {figure.get('path')}")
                    add_change("figure_skipped", {"role": "figure", "reason": "vector image unconverted", "path": os.path.basename(orig_fpath)})
                    figure = None
            if figure and figure.get("path") and fpath and os.path.exists(fpath):
                if conv_info.get("converted_from"):
                    add_change("asset_converted", {"from": conv_info.get("converted_from"), "tool": conv_info.get("tool")})
                mode = (figure.get("mode") or ("cover" if groups["picture"] else "contain")).lower()
                focal = figure.get("focal") or (0.5, 0.5)
                extra_crop = figure.get("crop")
                cap_text = _caption_text(figure.get("caption"), figure.get("source_ref"))
                cap_h = int(0.42 * 914400) if cap_text else 0
                cap_gap = int(0.06 * 914400) if cap_h else 0
                fig_fit = {}
                if groups["picture"] and mode == "cover":
                    prec = groups["picture"][0]
                    ph = prec["shape"]
                    box_w, box_h = ph.width, ph.height
                    box_rect = {"left": ph.left, "top": ph.top, "width": ph.width, "height": ph.height}
                    pic = _fill_image_placeholder(ph, fpath, focal=focal, extra_crop=extra_crop)
                    iw, ih = _image_px(fpath)
                    fig_fit = {"placeholder": True, "placeholder_idx": prec["idx"], "placeholder_type": "PICTURE",
                               "mode": "cover", "inherits_geometry": True, "px": [iw, ih],
                               "box_in": [round(box_w / 914400, 3), round(box_h / 914400, 3)]}
                    groups["picture"] = []
                    display_rect = box_rect
                elif groups["picture"] and mode != "cover":
                    # contain requested: remove picture placeholder and add contain picture inside its rect
                    prec = groups["picture"][0]
                    ph = prec["shape"]
                    box = {"left": ph.left, "top": ph.top, "width": ph.width, "height": ph.height}
                    _remove_shape(ph)
                    groups["picture"] = []
                    add_change("placeholder_fallback", {"role": "figure", "reason": "contain mode; picture placeholder removed"})
                    iw, ih = _image_px(fpath)
                    if cap_h:
                        box["height"] = max(int(0.6 * 914400), box["height"] - cap_h - cap_gap)
                    pic, crop = _add_picture_shape(slide, box, fpath, mode="contain", extra_crop=extra_crop)
                    fig_fit = {"placeholder": False, "fallback": "contain picture in placeholder geometry", "mode": "contain",
                               "px": [iw, ih], "box_in": [round(box["width"] / 914400, 3), round(box["height"] / 914400, 3)]}
                    display_rect = box
                else:
                    # choose rect: if bullets present -> side-by-side; else use body placeholder geometry or content rect
                    if bullets and groups["body"]:
                        brec = groups["body"][0]
                        ph = brec["shape"]
                        # if the layout has two content placeholders, put bullets left, image right inheriting right placeholder
                        if len(groups["body"]) >= 2:
                            # bullets left placeholder
                            fit = write_bullets_to_placeholder(brec, bullets, min(body_base, 22.0), body_floor, True)
                            rec["fills"]["bullets"] = {"placeholder": True, "placeholder_idx": brec["idx"], "chosen_pt": fit["size_pt"],
                                                       "overflow": fit["overflow"], "required_pt": fit["estimate"]["required_pt"],
                                                       "available_pt": fit["estimate"]["available_pt"]}
                            brec2 = groups["body"][1]
                            ph2 = brec2["shape"]
                            box = {"left": ph2.left, "top": ph2.top, "width": ph2.width, "height": ph2.height}
                            if cap_h:
                                # use picture inside upper part of the placeholder rect (no ph inheritance)
                                box["height"] = max(int(0.6 * 914400), box["height"] - cap_h - cap_gap)
                            _remove_shape(ph2)
                            iw, ih = _image_px(fpath)
                            pic, crop = _add_picture_shape(slide, box, fpath, mode=mode, focal=focal, extra_crop=extra_crop)
                            fig_fit = {"placeholder": False, "fallback": "second content placeholder geometry", "mode": mode,
                                       "px": [iw, ih], "box_in": [round(box["width"] / 914400, 3), round(box["height"] / 914400, 3)]}
                            add_change("placeholder_fallback", {"role": "figure", "reason": "picture drawn in second content placeholder geometry"})
                            display_rect = box
                            used_body += [0, 1]
                            groups["body"] = []
                            exhibit_placed = True
                        else:
                            left_rect, right_rect = _split_columns(content, 0.38, 0.22)
                            _remove_shape(ph)
                            groups["body"] = groups["body"][1:]
                            tb, fit = _add_textbox(slide, left_rect, bullets, min(body_base, 22.0), body_floor,
                                                   latin_path, ea_path, theme, grow_bottom=content_bottom)
                            rec["fills"]["bullets"] = {"placeholder": False, "fallback": "textbox beside figure",
                                                       "chosen_pt": fit["size_pt"], "overflow": fit["overflow"],
                                                       "required_pt": fit["estimate"]["required_pt"],
                                                       "available_pt": fit["estimate"]["available_pt"]}
                            if fit["overflow"]:
                                rec["warnings"].append("bullets beside figure overflow at floor")
                            add_change("placeholder_fallback", {"role": "bullets",
                                                                "reason": "single content placeholder spans full width; textbox used beside figure to avoid overlap"})
                            box = dict(right_rect)
                            if cap_h:
                                box["height"] = max(int(0.6 * 914400), box["height"] - cap_h - cap_gap)
                            iw, ih = _image_px(fpath)
                            pic, crop = _add_picture_shape(slide, box, fpath, mode=mode, focal=focal, extra_crop=extra_crop)
                            fig_fit = {"placeholder": False, "fallback": "side-by-side textbox + picture", "mode": mode,
                                       "px": [iw, ih], "box_in": [round(box["width"] / 914400, 3), round(box["height"] / 914400, 3)]}
                            display_rect = box
                    else:
                        # no bullets: prefer picture placeholder already handled; else use body placeholder geometry or content rect
                        box = dict(content)
                        if groups["body"]:
                            brec = groups["body"][0]
                            ph = brec["shape"]
                            box = {"left": ph.left, "top": ph.top, "width": ph.width, "height": ph.height}
                            if mode == "contain" and cap_h:
                                # contain semantics + caption band below: replace placeholder with contained picture
                                box["height"] = max(int(0.6 * 914400), box["height"] - cap_h - cap_gap)
                                _remove_shape(ph)
                                groups["body"] = groups["body"][1:]
                                pic, crop = _add_picture_shape(slide, box, fpath, mode="contain", focal=focal, extra_crop=extra_crop)
                                fig_fit = {"placeholder": False, "fallback": "contain picture in placeholder geometry (caption band reserved)",
                                           "mode": "contain", "px": list(_image_px(fpath)),
                                           "box_in": [round(box["width"] / 914400, 3), round(box["height"] / 914400, 3)]}
                                add_change("placeholder_fallback", {"role": "figure",
                                                                    "reason": "contain mode reserves caption band; placeholder replaced"})
                                display_rect = box
                            else:
                              try:
                                pic = _fill_image_placeholder(ph, fpath, focal=focal if mode == "cover" else None, extra_crop=extra_crop)
                                iw, ih = _image_px(fpath)
                                fig_fit = {"placeholder": True, "placeholder_idx": brec["idx"], "placeholder_type": brec["type"],
                                           "mode": mode, "inherits_geometry": True, "px": [iw, ih],
                                           "box_in": [round(box["width"] / 914400, 3), round(box["height"] / 914400, 3)]}
                                groups["body"] = groups["body"][1:]
                                display_rect = box
                                pic = None
                              except Exception as e:
                                rec["warnings"].append(f"placeholder picture failed ({e}); using geometry fallback")
                                _remove_shape(ph)
                                groups["body"] = groups["body"][1:]
                                add_change("placeholder_fallback", {"role": "figure", "reason": f"placeholder picture failed: {e}"})
                                if cap_h:
                                    box["height"] = max(int(0.6 * 914400), box["height"] - cap_h - cap_gap)
                                pic, crop = _add_picture_shape(slide, box, fpath, mode=mode, focal=focal, extra_crop=extra_crop)
                                fig_fit = {"placeholder": False, "fallback": "content placeholder geometry", "mode": mode,
                                           "px": list(_image_px(fpath)), "box_in": [round(box["width"] / 914400, 3), round(box["height"] / 914400, 3)]}
                                display_rect = box
                        else:
                            if cap_h:
                                box["height"] = max(int(0.6 * 914400), box["height"] - cap_h - cap_gap)
                            pic, crop = _add_picture_shape(slide, box, fpath, mode=mode, focal=focal, extra_crop=extra_crop)
                            fig_fit = {"placeholder": False, "fallback": "content rect", "mode": mode,
                                       "px": list(_image_px(fpath)), "box_in": [round(box["width"] / 914400, 3), round(box["height"] / 914400, 3)]}
                            display_rect = box
                # caption placement (runs for every figure branch)
                if cap_text:
                    placed_cap = False
                    if kind == "figure" and groups["body"]:
                        brec = groups["body"][0]
                        try:
                            ins = _insets_pt(brec["shape"], rl, brec["idx"])
                            fit = _fill_text_placeholder(brec, [{"text": cap_text, "level": 0, "emphasis": False}],
                                                         14.0, 9.0, ins, latin_path, ea_path, theme, True)
                            rec["fills"]["caption"] = {"placeholder": True, "placeholder_idx": brec["idx"], "chosen_pt": fit["size_pt"],
                                                       "overflow": fit["overflow"]}
                            groups["body"] = groups["body"][1:]
                            placed_cap = True
                            add_change("caption", {"text": cap_text[:120]})
                        except Exception:
                            placed_cap = False
                    if not placed_cap:
                        crect = {"left": display_rect["left"], "top": display_rect["top"] + display_rect["height"] + cap_gap,
                                 "width": display_rect["width"], "height": cap_h}
                        if crect["top"] + crect["height"] > content_bottom + int(0.05 * 914400):
                            crect["top"] = max(content["top"], content_bottom - cap_h)
                        _add_caption(slide, crect, cap_text, latin_path, ea_path, theme)
                        rec["fills"]["caption"] = {"placeholder": False, "fallback": "textbox", "text": cap_text[:120]}
                rec["fills"]["figure"] = fig_fit
                add_change("figure", {"path": os.path.basename(fpath), **{k: v for k, v in fig_fit.items() if k in ("mode", "placeholder", "inherits_geometry")}})
                # accessibility alt text on the figure picture(s) of this slide
                try:
                    f_alt = figure.get("alt") or ("Figure" + (": " + figure.get("caption") if figure.get("caption") else ""))
                    for sh in slide.shapes:
                        if hasattr(sh, "image"):
                            _set_alt_text(sh, f_alt)
                except Exception:
                    pass
                exhibit_placed = True

        # --- table ---
        if table and not exhibit_placed:
            box = dict(content)
            link_ph = None
            if bullets and groups["body"]:
                brec = groups["body"][0]
                if len(groups["body"]) >= 2:
                    fit = write_bullets_to_placeholder(brec, bullets, min(body_base, 22.0), body_floor, True)
                    rec["fills"]["bullets"] = {"placeholder": True, "placeholder_idx": brec["idx"], "chosen_pt": fit["size_pt"],
                                               "overflow": fit["overflow"], "required_pt": fit["estimate"]["required_pt"],
                                               "available_pt": fit["estimate"]["available_pt"]}
                    ph2 = groups["body"][1]["shape"]
                    box = {"left": ph2.left, "top": ph2.top, "width": ph2.width, "height": ph2.height}
                    link_ph = ph2
                    _remove_shape(ph2)
                    groups["body"] = []
                else:
                    ph = brec["shape"]
                    left_rect, right_rect = _split_columns(content, 0.36, 0.22)
                    _remove_shape(ph)
                    groups["body"] = groups["body"][1:]
                    tb, fit = _add_textbox(slide, left_rect, bullets, min(body_base, 22.0), body_floor,
                                           latin_path, ea_path, theme, grow_bottom=content_bottom)
                    rec["fills"]["bullets"] = {"placeholder": False, "fallback": "textbox beside table",
                                               "chosen_pt": fit["size_pt"], "overflow": fit["overflow"],
                                               "required_pt": fit["estimate"]["required_pt"],
                                               "available_pt": fit["estimate"]["available_pt"]}
                    if fit["overflow"]:
                        rec["warnings"].append("bullets beside table overflow at floor")
                    add_change("placeholder_fallback", {"role": "bullets",
                                                        "reason": "single content placeholder spans full width; textbox used beside table to avoid overlap"})
                    box = right_rect
            elif groups["body"]:
                brec = groups["body"][0]
                ph = brec["shape"]
                box = {"left": ph.left, "top": ph.top, "width": ph.width, "height": ph.height}
                link_ph = ph
                _remove_shape(ph)
                groups["body"] = groups["body"][1:]
            gf, tinfo = _add_table(slide, box, table, theme, latin_path, ea_path)
            if gf is not None:
                linked_idx = _link_graphic_frame_to_placeholder(gf, link_ph) if link_ph is not None else None
                if linked_idx is not None:
                    tinfo["placeholder"] = True
                    tinfo["placeholder_idx"] = linked_idx
                    add_change("placeholder_linked_exhibit", {"role": "table", "placeholder_idx": linked_idx})
                elif link_ph is not None:
                    add_change("placeholder_fallback", {"role": "table", "reason": "table placed in content placeholder geometry"})
                _set_alt_text(gf, table.get("alt") or ("Table" + (": " + table.get("caption") if table.get("caption") else "")))
            rec["fills"]["table"] = tinfo
            if tinfo.get("overflow"):
                rec["warnings"].append(f"table may overflow at floor font {tinfo.get('font_size_pt')}pt")
            add_change("table", {"rows": tinfo.get("rows"), "cols": tinfo.get("cols"), "font_pt": tinfo.get("font_size_pt")})
            exhibit_placed = True

        # --- chart ---
        if chart and not exhibit_placed:
            box = dict(content)
            link_ph = None
            if bullets and groups["body"]:
                brec = groups["body"][0]
                if len(groups["body"]) >= 2:
                    fit = write_bullets_to_placeholder(brec, bullets, min(body_base, 22.0), body_floor, True)
                    rec["fills"]["bullets"] = {"placeholder": True, "placeholder_idx": brec["idx"], "chosen_pt": fit["size_pt"],
                                               "overflow": fit["overflow"], "required_pt": fit["estimate"]["required_pt"],
                                               "available_pt": fit["estimate"]["available_pt"]}
                    ph2 = groups["body"][1]["shape"]
                    box = {"left": ph2.left, "top": ph2.top, "width": ph2.width, "height": ph2.height}
                    link_ph = ph2
                    _remove_shape(ph2)
                    groups["body"] = []
                else:
                    ph = brec["shape"]
                    left_rect, right_rect = _split_columns(content, 0.36, 0.22)
                    _remove_shape(ph)
                    groups["body"] = groups["body"][1:]
                    tb, fit = _add_textbox(slide, left_rect, bullets, min(body_base, 22.0), body_floor,
                                           latin_path, ea_path, theme, grow_bottom=content_bottom)
                    rec["fills"]["bullets"] = {"placeholder": False, "fallback": "textbox beside chart",
                                               "chosen_pt": fit["size_pt"], "overflow": fit["overflow"],
                                               "required_pt": fit["estimate"]["required_pt"],
                                               "available_pt": fit["estimate"]["available_pt"]}
                    if fit["overflow"]:
                        rec["warnings"].append("bullets beside chart overflow at floor")
                    add_change("placeholder_fallback", {"role": "bullets",
                                                        "reason": "single content placeholder spans full width; textbox used beside chart to avoid overlap"})
                    box = right_rect
            elif groups["body"]:
                brec = groups["body"][0]
                ph = brec["shape"]
                box = {"left": ph.left, "top": ph.top, "width": ph.width, "height": ph.height}
                link_ph = ph
                _remove_shape(ph)
                groups["body"] = groups["body"][1:]
            try:
                gf, cinfo = _add_chart(slide, box, chart, theme, latin_path, ea_path)
                linked_idx = _link_graphic_frame_to_placeholder(gf, link_ph) if link_ph is not None else None
                if linked_idx is not None:
                    cinfo["placeholder"] = True
                    cinfo["placeholder_idx"] = linked_idx
                    add_change("placeholder_linked_exhibit", {"role": "chart", "placeholder_idx": linked_idx})
                elif link_ph is not None:
                    add_change("placeholder_fallback", {"role": "chart", "reason": "chart placed in content placeholder geometry"})
                _set_alt_text(gf, chart.get("alt") or ("Chart" + (": " + (chart.get("title") or chart.get("caption")) if (chart.get("title") or chart.get("caption")) else "")))
                rec["fills"]["chart"] = cinfo
                add_change("chart", cinfo)
            except Exception as e:
                rec["warnings"].append(f"chart failed: {type(e).__name__}: {e}")
                add_change("chart_failed", {"error": str(e)})
                # fallback 1: render with matplotlib to PNG; fallback 2: native table
                fb_ok = False
                try:
                    import matplotlib
                    matplotlib.use("Agg")
                    import matplotlib.pyplot as plt
                    w = max(2.0, box["width"] / 914400.0)
                    h = max(1.5, box["height"] / 914400.0)
                    capex = _caption_text(chart.get("caption"), chart.get("source_ref"))
                    if capex:
                        h = max(1.2, h - 0.42)
                    fig, ax = plt.subplots(figsize=(w, h), dpi=150)
                    cats = chart.get("categories") or []
                    series = chart.get("series") or []
                    ctype = (chart.get("type") or "column").lower()
                    import numpy as np
                    for si, s in enumerate(series):
                        vals = [float(v) for v in (s.get("values") or [])]
                        xs = s.get("x_values") or chart.get("x_values") or list(range(len(vals)))
                        lab = str(s.get("name") or f"Series {si+1}")
                        if ctype == "pie":
                            ax.pie(vals, labels=[str(c) for c in cats[:len(vals)]], autopct="%1.0f%%")
                        elif ctype == "scatter":
                            ax.scatter([float(x) for x in xs], vals, label=lab)
                        elif ctype == "line":
                            ax.plot(range(len(vals)), vals, marker="o", label=lab)
                        elif ctype == "bar":
                            ax.barh(range(len(vals)), vals, label=lab)
                        else:
                            ax.bar(range(len(vals)), vals, label=lab)
                    if ctype not in ("pie", "scatter") and cats:
                        ax.set_xticks(range(len(cats)))
                        ax.set_xticklabels([str(c) for c in cats], fontsize=8)
                    if ctype != "pie":
                        if chart.get("title"):
                            ax.set_title(str(chart.get("title")), fontsize=11)
                        if chart.get("x_axis"):
                            ax.set_xlabel(str(chart.get("x_axis")), fontsize=9)
                        if chart.get("y_axis"):
                            ax.set_ylabel(str(chart.get("y_axis")), fontsize=9)
                        if len(series) > 1:
                            ax.legend(fontsize=8)
                        ax.tick_params(labelsize=8)
                        ax.grid(True, alpha=0.25)
                    fig.tight_layout()
                    out_png = os.path.join(_asset_cache_dir(), f"chart_fallback_{abs(hash(str(chart))) % 100000}.png")
                    fig.savefig(out_png, dpi=150)
                    plt.close(fig)
                    pic, _crop = _add_picture_shape(slide, box, out_png, mode="contain")
                    _set_alt_text(pic, chart.get("alt") or ("Chart" + (": " + (chart.get("title") or chart.get("caption") or ""))))
                    cinfo = {"fallback": "matplotlib_png", "error": str(e)}
                    rec["fills"]["chart"] = cinfo
                    add_change("chart_fallback", {"role": "chart", "method": "matplotlib_png"})
                    fb_ok = True
                except Exception as e2:
                    rec["warnings"].append(f"chart matplotlib fallback failed: {type(e2).__name__}: {e2}")
                if not fb_ok:
                    try:
                        cats = chart.get("categories") or []
                        srs = chart.get("series") or []
                        cols = ["Category"] + [str(s.get("name") or f"Series {i+1}") for i, s in enumerate(srs)]
                        n = max([len(cats)] + [len(s.get("values") or []) for s in srs]) if (cats or srs) else 0
                        rows = []
                        for i in range(n):
                            row = [str(cats[i]) if i < len(cats) else str(i + 1)]
                            for s in srs:
                                vals = s.get("values") or []
                                row.append(str(vals[i]) if i < len(vals) else "")
                            rows.append(row)
                        tab_spec = {"columns": cols, "rows": rows, "caption": chart.get("caption"), "source_ref": chart.get("source_ref")}
                        gf, tinfo = _add_table(slide, box, tab_spec, theme, latin_path, ea_path)
                        if gf is not None:
                            _set_alt_text(gf, chart.get("alt") or ("Chart data: " + (chart.get("title") or chart.get("caption") or "")))
                            rec["fills"]["chart"] = {"fallback": "native_table", "error": str(e), "rows": tinfo.get("rows")}
                            add_change("chart_fallback", {"role": "chart", "method": "native_table"})
                            fb_ok = True
                    except Exception as e3:
                        rec["warnings"].append(f"chart table fallback failed: {type(e3).__name__}: {e3}")
                if not fb_ok:
                    rec["fills"]["chart"] = {"error": str(e), "fallback": "failed"}
            exhibit_placed = True

        # --- plain bullets (still not placed) ---
        if bullets and not exhibit_placed:
            if groups["body"]:
                brec = groups["body"][0]
                fit = write_bullets_to_placeholder(brec, bullets, body_base, body_floor, True)
                rec["fills"]["bullets"] = {"placeholder": True, "placeholder_idx": brec["idx"], "chosen_pt": fit["size_pt"],
                                           "overflow": fit["overflow"], "required_pt": fit["estimate"]["required_pt"],
                                           "available_pt": fit["estimate"]["available_pt"]}
                groups["body"] = groups["body"][1:]
                if fit["overflow"]:
                    rec["warnings"].append(f"bullets overflow at {fit['size_pt']}pt floor: required {fit['estimate']['required_pt']}pt > available {fit['estimate']['available_pt']}pt")
                    add_change("text_overflow", {"role": "bullets", "chosen_pt": fit["size_pt"],
                                                 "required_pt": fit["estimate"]["required_pt"],
                                                 "available_pt": fit["estimate"]["available_pt"]})
                if fit["size_pt"] != round(body_base):
                    add_change("body_fit", {"from_pt": round(body_base, 1), "to_pt": fit["size_pt"]})
            else:
                tb, fit = _add_textbox(slide, content, bullets, body_base, body_floor, latin_path, ea_path, theme,
                                       grow_bottom=content_bottom)
                rec["fills"]["bullets"] = {"placeholder": False, "fallback": "textbox", "chosen_pt": fit["size_pt"],
                                           "overflow": fit["overflow"], "required_pt": fit["estimate"]["required_pt"],
                                           "available_pt": fit["estimate"]["available_pt"]}
                if fit["overflow"]:
                    rec["warnings"].append("bullets overflow at floor (textbox)")
                add_change("placeholder_fallback", {"role": "bullets", "reason": "layout has no body placeholder; textbox used"})
                exhibit_placed = True

        # --- section subtitle ---
        if kind == "section" and sp.get("subtitle") and groups["subtitle"]:
            srec = groups["subtitle"][0]
            ins = _insets_pt(srec["shape"], rl, srec["idx"])
            fit = _fill_text_placeholder(srec, _paras_spec([sp["subtitle"]]), min(body_base, 22.0), floors["subtitle"],
                                         ins, latin_path, ea_path, theme, True)
            rec["fills"]["subtitle"] = {"placeholder": True, "placeholder_idx": srec["idx"], "chosen_pt": fit["size_pt"],
                                        "overflow": fit["overflow"]}
            groups["subtitle"] = []

        # --- remove unused empty placeholders (avoid edit-mode prompts) ---
        removed_ph = []
        for k in ("title", "subtitle", "body", "picture"):
            for rec_ph in groups.get(k, []):
                shp = rec_ph["shape"]
                keep = False
                # if placeholder has non-empty text, keep
                try:
                    if shp.has_text_frame and shp.text_frame.text.strip():
                        keep = True
                except Exception:
                    pass
                if not keep:
                    removed_ph.append({"idx": rec_ph["idx"], "type": rec_ph["type"], "name": rec_ph["name"]})
                    _remove_shape(shp)
        if removed_ph:
            rec["removed_placeholders"] = removed_ph
            add_change("remove_empty_placeholders", {"placeholders": removed_ph})

        # --- notes ---
        notes_text = _compose_notes(sp)
        if notes_text:
            slide.notes_slide.notes_text_frame.text = notes_text
            rec["fills"]["notes"] = {"chars": len(notes_text)}
        else:
            rec["warnings"].append("no speaker notes in plan for this slide")

        rec["changes"] = slide_changes
        change_log += slide_changes
        slides_report.append(rec)

    # ---------- footer + slide number on every non-cover slide (if not overridden by layout placeholders) ----------
    footer_text = meta.get("footer") or ""
    pagenums = meta.get("page_numbers", True)
    footer_log = []
    for si, slide in enumerate(prs.slides, start=1):
        sid = slides[si - 1].get("id") if si - 1 < len(slides) else None
        kind = (slides[si - 1].get("kind") if si - 1 < len(slides) else "content")
        if kind == "cover" and meta.get("cover_no_footer", True):
            continue
        if slides[si - 1].get("no_footer") if si - 1 < len(slides) else False:
            continue
        layout = slide.slide_layout
        made = _add_footer_slidenum(prs, slide, layout, footer_text, si, add_number=bool(pagenums))
        if made:
            footer_log.append({"slide": si, "slide_id": sid, **made})
            change_log.append({"slide": si, "kind": "footer_slidenum", **made})
    if not pagenums and not footer_text:
        footer_log.append({"note": "page_numbers disabled and no footer text"})

    # ---------- save ----------
    _apply_run_language(prs, meta.get("language"))
    prs.save(out_path)
    # verify it re-opens
    try:
        chk = Presentation(out_path)
        reopen = {"ok": True, "slides": len(chk.slides), "masters": len(chk.slide_masters), "layouts": sum(len(m.slide_layouts) for m in chk.slide_masters)}
    except Exception as e:
        reopen = {"ok": False, "error": str(e)}
    plan_hash = sha256_text(open(plan_path, "r", encoding="utf-8-sig").read())
    report = {
        "schema_version": "pgdeck-build/1.0",
        "built_at": now_iso(),
        "plan_path": plan_path,
        "plan_sha256": plan_hash,
        "template_path": template_path,
        "template_sha256": sha256_file(template_path),
        "out_path": os.path.abspath(out_path),
        "out_sha256": sha256_file(out_path) if os.path.exists(out_path) else None,
        "slide_count": len(slides),
        "slide_count_target": meta.get("slide_count_target"),
        "removed_template_slides": removed,
        "theme_fonts_resolved": font_names,
        "font_paths": {"latin": latin_path, "ea": ea_path},
        "plan_warnings": warns,
        "plan_validation": {"ok": vrep["ok"], "errors": vrep["errors"], "warnings": vrep["warnings"], "stats": vrep["stats"]},
        "slides": slides_report,
        "footer_page_numbers": footer_log,
        "change_count": len(change_log),
        "change_log": change_log,
        "reopen_check": reopen,
        "summary": {
            "placeholder_linked_fills": sum(1 for s in slides_report for k, v in s["fills"].items()
                                            if isinstance(v, dict) and v.get("placeholder")),
            "placeholder_linked_exhibits": sum(1 for c in change_log if c["kind"] == "placeholder_linked_exhibit"),
            "fallbacks": sum(1 for c in change_log if c["kind"] == "placeholder_fallback"),
            "overflows": sum(1 for s in slides_report for w in s["warnings"] if "overflow" in w.lower()),
            "warnings": sum(len(s["warnings"]) for s in slides_report) + len(warns),
        },
    }
    write_json(os.path.join(work_dir, "build_report.json"), report)
    # append to cumulative change log
    append_jsonl(os.path.join(work_dir, "change_log.jsonl"), {
        "ts": now_iso(), "mode": "build", "plan_sha256": plan_hash, "out": os.path.abspath(out_path),
        "changes": change_log, "warnings": [w for s in slides_report for w in s["warnings"]] + warns,
    })
    # markdown summary
    md = ["# Build report", "",
          f"- Output: `{os.path.abspath(out_path)}` ({report['slide_count']} slides)",
          f"- Template: `{template_path}`",
          f"- Summary: {report['summary']}", ""]
    for s in slides_report:
        md.append(f"## Slide {s['slide']} {s.get('slide_id')} — {s['kind']} — layout: {s['layout_name']!r} (score {s['layout_match_score']})")
        if s["fills"]:
            for k, v in s["fills"].items():
                if isinstance(v, dict):
                    bits = []
                    for kk in ("placeholder", "placeholder_idx", "chosen_pt", "mode", "overflow"):
                        if kk in v:
                            bits.append(f"{kk}={v[kk]}")
                    md.append(f"- {k}: " + ", ".join(bits))
        for w in s["warnings"]:
            md.append(f"- WARN: {w}")
        md.append("")
    with open(os.path.join(work_dir, "build_report.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(md) + "\n")
    return report


# ----------------------------------------------------------------------------------
# In-place normalization of a starting deck that already uses the target template
# ----------------------------------------------------------------------------------

def _shape_insets_pt_simple(shape):
    ins = {"l": 7.2, "t": 3.6, "r": 7.2, "b": 3.6}
    try:
        bodyPr = shape.text_frame._txBody.bodyPr
        for k, attr in (("l", "lIns"), ("t", "tIns"), ("r", "rIns"), ("b", "bIns")):
            v = bodyPr.get(attr)
            if v is not None:
                ins[k] = round(int(v) / 12700.0, 2)
    except Exception:
        pass
    return ins


def _resolved_run_size_pt(run, para, shape, default_pt=18.0):  # noqa: F811
    if run.font.size is not None:
        return float(run.font.size.pt)
    try:
        pPr = para._p.pPr
        if pPr is not None:
            dr = pPr.find(qn("a:defRPr"))
            if dr is not None and dr.get("sz"):
                return float(dr.get("sz")) / 100.0
    except Exception:
        pass
    return default_pt


def _set_run_size(run, pt):
    run.font.size = Pt(pt)


def _table_cell_size(cell, para, default_pt):
    sizes = []
    for p in cell.text_frame.paragraphs:
        for r in p.runs:
            if r.text.strip() and r.font.size is not None:
                sizes.append(float(r.font.size.pt))
            elif r.text.strip():
                try:
                    pPr = p._p.pPr
                    if pPr is not None:
                        dr = pPr.find(qn("a:defRPr"))
                        if dr is not None and dr.get("sz"):
                            sizes.append(float(dr.get("sz")) / 100.0)
                except Exception:
                    pass
    return max(sizes) if sizes else default_pt


def _table_measure(tbl, size_map, latin_path, ea_path):
    """Estimate required total height (pt) of a table given per-cell font sizes."""
    row_heights = []
    for ri, row in enumerate(tbl.rows):
        need = 0.0
        for ci, cell in enumerate(row.cells):
            fs = size_map.get((ri, ci), 12.0)
            col_w_pt = tbl.columns[ci].width / 12700.0 if ci < len(tbl.columns) else 120.0
            avail_w = max(12.0, col_w_pt - 14.4)
            lines = textfit.wrap_text(cell.text or "", avail_w, fs, latin_path, ea_path, bold=(ri == 0))
            lh = textfit.line_height_pt(fs, latin_path, ea_path)
            need = max(need, len(lines) * lh + 8.0)
        row_heights.append(max(0.30 * 72.0, need))
    return row_heights


def _fix_table_inplace(gf, slide_height, latin_path, ea_path, floor=10.0):
    """Fit a native table inside the slide: grow rows if space allows, else shrink fonts."""
    out = {"changes": [], "warnings": []}
    try:
        tbl = gf.table
        n_rows, n_cols = len(tbl.rows), len(tbl.columns)
    except Exception:
        return out
    cur = {}
    for ri, row in enumerate(tbl.rows):
        for ci, cell in enumerate(row.cells):
            cur[(ri, ci)] = _table_cell_size(cell, None, 14.0 if ri == 0 else 12.0)
    max_h_pt = max(36.0, (slide_height - gf.top) / 12700.0 - 0.15 * 72.0)
    req = sum(_table_measure(tbl, cur, latin_path, ea_path))
    cur_h_pt = gf.height / 12700.0
    if req <= max_h_pt:
        if req > cur_h_pt * 1.02:
            new_rows = _table_measure(tbl, cur, latin_path, ea_path)
            for ri, h in enumerate(new_rows):
                tbl.rows[ri].height = int(max(h, tbl.rows[ri].height / 12700.0) * 12700)
            gf.height = int(sum(r.height / 12700.0 for r in tbl.rows) * 12700)
            out["changes"].append({"kind": "resize_table_rows", "shape": gf.name,
                                   "from_height_in": round(cur_h_pt / 72.0, 3),
                                   "to_height_in": round(gf.height / 914400.0, 3)})
        return out
    # shrink font ladder
    max_cur = max(cur.values()) or 12.0
    chosen = None
    f = 1.0
    while f >= max(0.55, floor / max_cur) - 1e-6:
        sizes = {k: max(floor, float(int(round(v * f)))) for k, v in cur.items()}
        rh = _table_measure(tbl, sizes, latin_path, ea_path)
        chosen = (f, sizes, rh)
        if sum(rh) <= max_h_pt:
            break
        f -= 0.05
    f, sizes, rh = chosen
    for ri, row in enumerate(tbl.rows):
        for ci, cell in enumerate(row.cells):
            fs = sizes.get((ri, ci))
            if not fs:
                continue
            for p in cell.text_frame.paragraphs:
                for r in p.runs:
                    if r.text.strip():
                        r.font.size = Pt(fs)
        row.height = int(max(row.height / 12700.0, rh[ri]) * 12700)
    gf.height = int(min(max_h_pt, sum(r.height / 12700.0 for r in tbl.rows)) * 12700)
    fits = sum(rh) <= max_h_pt + 0.5
    out["changes"].append({"kind": "shrink_table_to_fit", "shape": gf.name,
                           "scale": round(f, 2), "min_font_pt": round(min(sizes.values()), 1),
                           "row_heights_in": [round(r.height / 914400.0, 3) for r in tbl.rows],
                           "overflow_after": not fits})
    if not fits:
        out["warnings"].append(f"table {gf.name!r} still overflows at {floor:.0f}pt floor")
    return out


def _restore_placeholder_xfrm(ph):
    """Remove an explicit a:xfrm on a slide placeholder so it inherits layout geometry."""
    try:
        spPr = ph._element.spPr
        xfrm = spPr.find(qn("a:xfrm"))
        if xfrm is not None:
            # compare to layout placeholder geometry through resolved properties
            lph = None
            try:
                lph = ph._base_placeholder
            except Exception:
                pass
            if lph is not None:
                dl = abs((ph.left or 0) - (lph.left or 0))
                dt = abs((ph.top or 0) - (lph.top or 0))
                dw = abs((ph.width or 0) - (lph.width or 0))
                dh = abs((ph.height or 0) - (lph.height or 0))
                if max(dl, dt, dw, dh) > 9144:  # > 0.01 in
                    spPr.remove(xfrm)
                    return {"restored": True, "delta_in": [round(dl / 914400, 3), round(dt / 914400, 3),
                                                           round(dw / 914400, 3), round(dh / 914400, 3)]}
    except Exception:
        pass
    return None


def inplace_fix(deck_path: str, out_path: str, template_path: str | None, plan_path: str | None,
                work_dir: str, options=None):
    """Conservative fixes on an existing deck that already uses the target template."""
    _require_pptx()
    options = options or {}
    ensure_dir(work_dir)
    ensure_dir(os.path.dirname(os.path.abspath(out_path)))
    prs = Presentation(deck_path)
    template_report = None
    theme = {}
    if template_path:
        template_report = ooxml.inspect_template(template_path)
        theme = template_report.get("theme") or {}
    else:
        try:
            theme_part = prs.slide_masters[0].part.part_related_by(RT.THEME)
            theme = ooxml.parse_theme(theme_part.blob)
        except Exception:
            theme = {}
    latin_path, ea_path, font_names = _theme_font_paths(theme or {})
    font_index = textfit.FontIndex()
    theme_families = set()
    for w in ("major", "minor"):
        for k in ("latin", "ea"):
            v = (theme or {}).get("fonts", {}).get(w, {}).get(k)
            if v:
                theme_families.add(textfit._norm_name(v))
        for v in ((theme or {}).get("fonts", {}).get(w, {}).get("scripts") or {}).values():
            theme_families.add(textfit._norm_name(v))
    plan = read_json(plan_path) if plan_path else None
    plan_slides = (plan or {}).get("slides") or []
    changes = []
    title_records = []  # deck-wide, grouped by layout after all slides are processed
    report_slides = []
    sw, sh = prs.slide_width, prs.slide_height
    for si, slide in enumerate(prs.slides, start=1):
        srec = {"slide": si, "changes": [], "warnings": []}
        layout = slide.slide_layout
        # 1) placeholders: restore explicit geometry drift
        for ph in list(slide.placeholders):
            r = _restore_placeholder_xfrm(ph)
            if r:
                srec["changes"].append({"kind": "restore_layout_geometry", "shape": ph.name, **r})
        # 1b) clamp any shape that extends beyond the slide
        for shape in list(slide.shapes):
            try:
                l, t, w, h = shape.left, shape.top, shape.width, shape.height
                if None in (l, t, w, h) or w <= 0 or h <= 0:
                    continue
                nw, nh = min(w, sw), min(h, sh)
                nl, nt = max(0, min(l, sw - nw)), max(0, min(t, sh - nh))
                if nw != w or nh != h or nl != l or nt != t:
                    shape.left, shape.top, shape.width, shape.height = int(nl), int(nt), int(nw), int(nh)
                    srec["changes"].append({"kind": "clamp_shape_to_slide", "shape": shape.name,
                                            "from_in": [round(x / 914400, 2) for x in (l, t, w, h)],
                                            "to_in": [round(x / 914400, 2) for x in (nl, nt, nw, nh)]})
            except Exception:
                pass
        # 2) text frames: font normalization + fit
        for shape in list(slide.shapes):
            if shape.is_placeholder:
                t = _ph_type(shape) or ""
                if t in ("FOOTER", "DATE", "SLIDE_NUMBER"):
                    continue
            if not getattr(shape, "has_text_frame", False) or not shape.has_text_frame:
                continue
            tf = shape.text_frame
            if not (tf.text or "").strip():
                # 3) remove empty placeholders
                if shape.is_placeholder:
                    _remove_shape(shape)
                    srec["changes"].append({"kind": "remove_empty_placeholder", "shape": shape.name})
                continue
            # normalize missing-font runs to theme (remove explicit typefaces)
            for para in tf.paragraphs:
                for run in para.runs:
                    rPr = run._r.rPr
                    if rPr is None:
                        continue
                    for tag in ("a:latin", "a:ea", "a:cs"):
                        el = rPr.find(qn(tag))
                        if el is None:
                            continue
                        face = el.get("typeface", "")
                        if not face or face.startswith("+"):
                            continue
                        if textfit._norm_name(face) in theme_families:
                            continue
                        if font_index.has_family(face):
                            continue
                        rPr.remove(el)
                        srec["changes"].append({"kind": "font_fallback_to_theme", "shape": shape.name, "missing_font": face})
            # resolve sizes & estimate
            is_title = shape.is_placeholder and (_ph_type(shape) in ("TITLE", "CENTER_TITLE"))
            base_default = 32.0 if is_title else 18.0
            paras_spec = []
            max_size = 0.0
            for para in tf.paragraphs:
                txt = "".join(r.text for r in para.runs) or para.text or ""
                if not txt.strip():
                    continue
                sizes = []
                for run in para.runs:
                    if run.text.strip():
                        sz = _resolved_run_size_pt(run, para, shape, base_default)
                        sizes.append(sz)
                sz = max(sizes) if sizes else base_default
                max_size = max(max_size, sz)
                paras_spec.append({"text": txt, "level": int(para.level or 0), "size_pt": sz,
                                   "bold": any(bool(r.font.bold) for r in para.runs)})
            if not paras_spec:
                continue
            ins = _shape_insets_pt_simple(shape)
            box_w_pt, box_h_pt = emu_to_pt(shape.width), emu_to_pt(shape.height)
            if is_title:
                title_records.append({"shape": shape, "layout": layout.name, "size": max_size, "slide": si,
                                      "box_w": box_w_pt, "box_h": box_h_pt, "ins": ins})
            est = textfit.estimate_paragraphs(paras_spec, box_w_pt, box_h_pt, ins, latin_path, ea_path)
            is_caption = bool(re.match(
                r"^\s*(Extended\s+Data\s+Fig(?:ure)?\.?|Supplementary\s+Fig(?:ure)?\.?|Figure|Fig\.?|Table|Tab\.?|图|表)\b",
                " ".join(p["text"] for p in paras_spec).strip(), re.IGNORECASE))
            # raise unreadably small fonts when the box has room (avoid "shrink to unreadable" decks)
            min_readable = 20.0 if is_title else (10.0 if is_caption else 14.0)
            if max_size < min_readable - 0.1:
                target = min_readable
                while target > max_size + 0.4:
                    scaled = []
                    for p in paras_spec:
                        s2 = target if p["level"] == 0 else max(10.0, target - 2 * p["level"])
                        scaled.append({**p, "size_pt": max(p["size_pt"], s2)})
                    e2 = textfit.estimate_paragraphs(scaled, box_w_pt, box_h_pt, ins, latin_path, ea_path)
                    if e2["overflow_ratio"] <= 1.0:
                        break
                    target -= 1.0
                if target > max_size + 0.4:
                    for para in tf.paragraphs:
                        for run in para.runs:
                            if not run.text.strip():
                                continue
                            cur = _resolved_run_size_pt(run, para, shape, base_default)
                            lvl = int(para.level or 0)
                            tgt = target if lvl == 0 else max(10.0, target - 2 * lvl)
                            if cur < tgt:
                                _set_run_size(run, tgt)
                    srec["changes"].append({"kind": "grow_text_to_readable", "shape": shape.name,
                                            "from_pt": round(max_size, 1), "to_pt": round(target, 1)})
                    max_size = target
                    paras_spec = [{**p, "size_pt": max(p["size_pt"], target if p["level"] == 0 else max(10.0, target - 2 * p["level"]))}
                                  for p in paras_spec]
                    est = textfit.estimate_paragraphs(paras_spec, box_w_pt, box_h_pt, ins, latin_path, ea_path)
                else:
                    srec["warnings"].append(f"shape {shape.name!r} uses {max_size:.1f}pt text; cannot grow to {min_readable:.0f}pt without overflow")
            if est["overflow_ratio"] > 1.0:
                floor = 20.0 if is_title else (9.0 if is_caption else 12.0)
                base = max_size
                ladder = textfit.fit_ladder(base, floor)
                chosen = None
                for fs in ladder:
                    scaled = []
                    for p in paras_spec:
                        s2 = fs if p["level"] == 0 else max(floor, fs - 2 * p["level"])
                        scaled.append({**p, "size_pt": min(p["size_pt"], s2) if p["size_pt"] < fs else s2})
                    e2 = textfit.estimate_paragraphs(scaled, box_w_pt, box_h_pt, ins, latin_path, ea_path)
                    chosen = {"size_pt": fs, "est": e2}
                    if e2["overflow_ratio"] <= 1.0:
                        break
                fs = chosen["size_pt"]
                for para in tf.paragraphs:
                    for run in para.runs:
                        if run.text.strip():
                            cur = _resolved_run_size_pt(run, para, shape, base_default)
                            lvl = int(para.level or 0)
                            target = fs if lvl == 0 else max(floor, fs - 2 * lvl)
                            if cur > target:
                                _set_run_size(run, target)
                srec["changes"].append({"kind": "shrink_text_to_fit", "shape": shape.name, "from_pt": round(max_size, 1),
                                        "to_pt": fs, "overflow_after": chosen["est"]["overflow_ratio"] > 1.0})
                if chosen["est"]["overflow_ratio"] > 1.0:
                    # expand a non-placeholder textbox downward if slide space allows
                    if not shape.is_placeholder:
                        need_emu = int((chosen["est"]["required_pt"] - chosen["est"]["available_pt"]) * 12700 * 1.06)
                        max_add = max(0, sh - int(0.12 * 914400) - (shape.top + shape.height))
                        add = min(need_emu, max_add)
                        if add > 0:
                            shape.height = int(shape.height + add)
                            srec["changes"].append({"kind": "expand_shape_height", "shape": shape.name,
                                                    "added_in": round(add / 914400, 3)})
                            chosen["est"] = textfit.estimate_paragraphs(paras_spec, box_w_pt, emu_to_pt(shape.height), ins, latin_path, ea_path)
                    if chosen["est"]["overflow_ratio"] > 1.0:
                        srec["warnings"].append(f"shape {shape.name!r} still overflows at {fs}pt floor")
            # 4) nothing else (kept for structure)
        # 5) pictures: aspect-ratio correction (non-placeholder pictures only)
        for shape in slide.shapes:
            try:
                is_pic = shape.shape_type is not None and "PICTURE" in str(shape.shape_type) and hasattr(shape, "image")
            except Exception:
                is_pic = False
            if not is_pic:
                continue
            if shape.is_placeholder:
                continue  # uses srcRect crop; verified by audit
            try:
                iw, ih = shape.image.size
                if not iw or not ih:
                    continue
                l = float(shape.crop_left or 0); r = float(shape.crop_right or 0)
                t = float(shape.crop_top or 0); b = float(shape.crop_bottom or 0)
                vis_w = iw * max(1e-3, 1 - l - r)
                vis_h = ih * max(1e-3, 1 - t - b)
                src_ratio = vis_w / vis_h
                disp_ratio = shape.width / shape.height
                err = abs(disp_ratio / src_ratio - 1.0)
                if err > 0.02:
                    new_h = int(round(shape.width / src_ratio))
                    if shape.top + new_h > sh:
                        new_w = int(round(shape.height * src_ratio))
                        if shape.left + new_w <= sw:
                            shape.width = new_w
                            srec["changes"].append({"kind": "fix_picture_aspect", "shape": shape.name, "action": "width",
                                                    "distortion_before": round(err, 4)})
                        else:
                            new_h = max(1000, sh - shape.top)
                            shape.height = new_h
                            srec["changes"].append({"kind": "fix_picture_aspect", "shape": shape.name, "action": "height_clamped",
                                                    "distortion_before": round(err, 4)})
                    else:
                        shape.height = new_h
                        srec["changes"].append({"kind": "fix_picture_aspect", "shape": shape.name, "action": "height",
                                                "distortion_before": round(err, 4)})
            except Exception as e:
                srec["warnings"].append(f"picture aspect check failed for {shape.name}: {e}")
        # 5b) native tables: row-height growth or font compaction to avoid slide overflow
        for shape in list(slide.shapes):
            try:
                if not shape.has_table:
                    continue
            except Exception:
                continue
            tr = _fix_table_inplace(shape, sh, latin_path, ea_path)
            srec["changes"] += tr["changes"]
            srec["warnings"] += tr["warnings"]
        # 6) notes from plan if provided
        if si - 1 < len(plan_slides):
            ps = plan_slides[si - 1]
            notes_text = _compose_notes(ps)
            if notes_text:
                slide.notes_slide.notes_text_frame.text = notes_text
                srec["changes"].append({"kind": "set_notes", "chars": len(notes_text)})
        changes += [{"slide": si, **c} for c in srec["changes"]]
        report_slides.append(srec)
    # 6b) title size consistency across slides sharing the same layout (outliers > 8pt pulled to the mode;
    # matches audit.py title_size_outliers so in-place fixes and audit agree)
    if len(title_records) >= 2:
        by_layout = {}
        for tr in title_records:
            by_layout.setdefault(tr["layout"], []).append(tr)
        for lname, recs in by_layout.items():
            if len(recs) < 2:
                continue
            sizes = [round(r["size"]) for r in recs]
            mode = max(set(sizes), key=sizes.count)
            for tr in recs:
                if abs(tr["size"] - mode) <= 8:
                    continue
                tf = tr["shape"].text_frame
                paras = []
                for para in tf.paragraphs:
                    txt = "".join(r.text for r in para.runs) or para.text or ""
                    if txt.strip():
                        paras.append({"text": txt, "level": int(para.level or 0), "size_pt": float(mode)})
                if not paras:
                    continue
                e2 = textfit.estimate_paragraphs(paras, tr["box_w"], tr["box_h"], tr["ins"], latin_path, ea_path)
                if e2["overflow_ratio"] <= 1.0:
                    for para in tf.paragraphs:
                        for run in para.runs:
                            if run.text.strip():
                                run.font.size = Pt(mode)
                    rec = {"kind": "normalize_title_size", "shape": tr["shape"].name,
                           "layout": lname, "from_pt": round(tr["size"], 1), "to_pt": mode}
                    changes.append({"slide": tr["slide"], **rec})
                    report_slides[tr["slide"] - 1]["changes"].append(rec)
                else:
                    report_slides[tr["slide"] - 1]["warnings"].append(
                        f"title {tr['shape'].name!r} is {tr['size']:.0f}pt vs mode {mode}pt but cannot be resized without overflow")
    # 7) ensure footer/page numbers exist on non-cover slides
    meta = (plan or {}).get("meta") or {}
    pagenums = meta.get("page_numbers", True)
    footer_text = meta.get("footer") or ""
    for si, slide in enumerate(prs.slides, start=1):
        has_num = False
        try:
            has_num = any("slidenum" in etree.tostring(sh._element, encoding="unicode") for sh in slide.shapes)
        except Exception:
            pass
        if not has_num and pagenums and si > 1:
            made = _add_footer_slidenum(prs, slide, slide.slide_layout, footer_text, si, add_number=True)
            if made:
                changes.append({"slide": si, "kind": "footer_slidenum_added", **made})
                report_slides[si - 1]["changes"].append({"kind": "footer_slidenum_added", **made})
    _apply_run_language(prs, meta.get("language"))
    prs.save(out_path)
    report = {
        "schema_version": "pgdeck-build/1.0",
        "mode": "inplace",
        "built_at": now_iso(),
        "source_deck": deck_path, "source_sha256": sha256_file(deck_path),
        "template_path": template_path,
        "out_path": os.path.abspath(out_path), "out_sha256": sha256_file(out_path),
        "slide_count": len(prs.slides),
        "theme_fonts_resolved": font_names,
        "slides": report_slides,
        "change_count": len(changes),
        "change_log": changes,
        "summary": {
            "changes": len(changes),
            "warnings": sum(len(s["warnings"]) for s in report_slides),
            "overflow_warnings": sum(1 for s in report_slides for w in s["warnings"] if "overflow" in w.lower()),
        },
    }
    write_json(os.path.join(work_dir, "build_report.json"), report)
    append_jsonl(os.path.join(work_dir, "change_log.jsonl"), {
        "ts": now_iso(), "mode": "inplace", "source": deck_path, "out": os.path.abspath(out_path), "changes": changes,
    })
    return report
