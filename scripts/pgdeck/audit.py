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
            ds = ph_info.get("default_sizes_pt") or {} if ph_info else {}
            if ds.get(lvl) or ds.get(str(lvl)):
                sz = float(ds.get(lvl) or ds.get(str(lvl)))
            elif ds.get(1) or ds.get("1"):
                sz = float(ds.get(1) or ds.get("1"))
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
    t = tok.strip().replace(",", "").replace("−", "-").replace("–", "-").replace("—", "-")
    if t.startswith("."):
        t = "0" + t
    elif t.startswith("-.") or t.startswith("+."):
        t = t[0] + "0" + t[1:]
    if t.endswith("%"):
        return t
    return t


def _xml_ph_info(shape):
    """(idx, type, element) for sp/pic/graphicFrame XML placeholders; None otherwise."""
    try:
        el = shape._element
        for tag in ("p:nvSpPr", "p:nvPicPr", "p:nvGraphicFramePr"):
            nv = el.find(qn(tag))
            if nv is None:
                continue
            nvPr = nv.find(qn("p:nvPr"))
            ph = nvPr.find(qn("p:ph")) if nvPr is not None else None
            if ph is not None:
                raw_idx = ph.get("idx", "0")
                idx = int(raw_idx) if str(raw_idx).isdigit() else raw_idx
                return idx, ph.get("type", "obj"), ph
    except Exception:
        pass
    return None


def _xfrm_of(el):
    try:
        spPr = el.find(qn("p:spPr"))
        x = spPr.find(qn("a:xfrm")) if spPr is not None else None
        if x is None:
            x = el.find(qn("p:xfrm"))
        return x
    except Exception:
        return None


def _quote_norm(s: str) -> str:
    import unicodedata
    t = unicodedata.normalize("NFKC", str(s or "")).lower()
    # dehyphenate line-break/soft hyphenation before stripping punctuation
    t = t.replace("\u00ad", "")
    t = re.sub(r"(?<=\w)[-‐‑‒–—]\s*\n\s*(?=\w)", "", t)
    t = re.sub(r"[\s\u00a0\u200b\u3000]+", "", t)
    t = re.sub(r"[\"'“”‘’`´\-–—_,.;:!?()\[\]{}<>/\\|、。，；：！？（）【】《》「」『』〔〕…·~～]", "", t)
    return t


def _parse_source_pages(src_text: str):
    """Return {page_no: raw_text} from '<!-- page: N -->' markers."""
    out = {}
    if not src_text:
        return out
    parts = re.split(r"<!--\s*page:\s*(\d+)\s*-->", src_text)
    # parts = [pre, num, text, num, text, ...]
    for i in range(1, len(parts) - 1, 2):
        try:
            pno = int(parts[i])
        except Exception:
            continue
        out[pno] = parts[i + 1] if i + 1 < len(parts) else ""
    return out


def _shape_bbox(shape):
    try:
        l, t, w, h = shape.left, shape.top, shape.width, shape.height
        if None in (l, t, w, h) or w <= 0 or h <= 0:
            return None
        return (float(l), float(t), float(w), float(h))
    except Exception:
        return None


def _overlap_ratio(a, b):
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    ix = max(0.0, min(ax + aw, bx + bw) - max(ax, bx))
    iy = max(0.0, min(ay + ah, by + bh) - max(ay, by))
    inter = ix * iy
    if inter <= 0:
        return 0.0, 0.0
    min_area = max(1.0, min(aw * ah, bw * bh))
    return inter / min_area, inter / (aw * ah + bw * bh - inter)


def _caption_text_check(txt: str) -> bool:
    return bool(CAPTION_LEAD_RE.match(" ".join((txt or "").split()[:4])))


def _chart_text(slide) -> str:
    """Text + numeric data of native charts (series values, categories, title)."""
    out = []
    for sh in slide.shapes:
        try:
            if getattr(sh, "has_chart", False) and sh.has_chart:
                ch = sh.chart
                if getattr(ch, "has_title", False) and ch.has_title:
                    out.append(ch.chart_title.text_frame.text)
                for plot in ch.plots:
                    try:
                        out.append(" ".join(str(c) for c in plot.categories))
                    except Exception:
                        pass
                    for s in plot.series:
                        try:
                            out.append(str(s.name))
                            out.append(" ".join(str(v) for v in s.values))
                            xv = getattr(s, "values", None)
                        except Exception:
                            pass
        except Exception:
            continue
    return "\n".join(x for x in out if x)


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
        try:
            if getattr(sh, "has_chart", False) and sh.has_chart:
                ch = sh.chart
                if getattr(ch, "has_title", False) and ch.has_title:
                    texts.append(ch.chart_title.text_frame.text)
                for plot in ch.plots:
                    try:
                        texts.append(" ".join(str(c) for c in plot.categories))
                    except Exception:
                        pass
                    for s in plot.series:
                        try:
                            texts.append(str(s.name) + " " + " ".join(str(v) for v in s.values))
                        except Exception:
                            pass
        except Exception:
            pass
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
        for f in plan_slide.get("figures") or []:
            if isinstance(f, dict):
                texts.append(str(f.get("caption") or ""))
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
    # Resolve the same theme font files used by build so fit audits use identical metrics.
    latin_path = ea_path = None
    try:
        fidx_t = textfit.FontIndex()
        tf_ = theme.get("fonts") or {}
        major_ = tf_.get("major") or {}; minor_ = tf_.get("minor") or {}
        latin_name = major_.get("latin") or minor_.get("latin")
        scripts_ = minor_.get("scripts") or {}
        ea_hint = scripts_.get("Hans") or scripts_.get("Hant") or minor_.get("ea") or major_.get("ea")
        latin_path, ea_path = textfit.style_paths(latin_name, ea_hint, fidx_t)
    except Exception:
        latin_path = ea_path = None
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
    all_slide_text = []
    totals = {"slides_with_placeholder_shapes": 0, "placeholder_shapes": 0, "pictures": 0, "tables": 0, "charts": 0,
              "table_placeholders": 0, "chart_placeholders": 0}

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
        src_q = _quote_norm(src_text)
        src_nums = set(_norm_num(x) for x in NUM_RE.findall(src_text))
        src_pages_raw = _parse_source_pages(src_text)
        src_pages_q = {p: _quote_norm(t) for p, t in src_pages_raw.items()}
        src_pages_nums = {p: set(_norm_num(x) for x in NUM_RE.findall(t)) for p, t in src_pages_raw.items()}
        src_pages_norm = {p: re.sub(r"\s+", "", t).lower() for p, t in src_pages_raw.items()}
    else:
        manifest_pages = 0
        src_norm = ""
        src_q = ""
        src_nums = set()
        src_pages_raw, src_pages_q, src_pages_nums, src_pages_norm = {}, {}, {}, {}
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
        for sp in cSld_layout.iter():
            if sp.tag not in (f"{{{NS_P}}}sp", f"{{{NS_P}}}pic", f"{{{NS_P}}}graphicFrame"):
                continue
            ph = sp.find(f".//{{{NS_P}}}ph")
            if ph is not None:
                idx = int(ph.get("idx", "0")) if str(ph.get("idx", "0")).isdigit() else ph.get("idx")
                layout_ph[(idx, ph.get("type", "obj"))] = sp
                layout_ph[("idx", idx)] = sp
        ph_linked = 0
        title_geom = None
        boxes = []            # all substantive shape boxes for overlap checks
        exhibit_boxes = []    # pictures / tables / charts
        caption_boxes = []    # caption text shapes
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
            # --- placeholder linkage & inheritance (sp/pic/graphicFrame) ---
            ph_xml = _xml_ph_info(shape)
            is_ph_shape = bool(shape.is_placeholder or ph_xml)
            if is_ph_shape:
                totals["placeholder_shapes"] += 1
                ph_linked += 1
                sp_el = shape._element
                if ph_xml:
                    idx, ph_type_xml, ph_el = ph_xml
                else:
                    idx = shape.placeholder_format.idx
                    ph_el = sp_el.find(f"./{{{NS_P}}}nvSpPr/{{{NS_P}}}nvPr/{{{NS_P}}}ph")
                    if ph_el is None:
                        ph_el = sp_el.find(f"./{{{NS_P}}}nvPicPr/{{{NS_P}}}nvPr/{{{NS_P}}}ph")
                    ph_type_xml = ph_el.get("type", "obj") if ph_el is not None else "obj"
                if (idx, ph_type_xml) not in layout_ph and ("idx", idx) not in layout_ph:
                    add(rep, "warn", "placeholder_idx_not_in_layout",
                        f"Placeholder idx={idx} type={ph_type_xml} not found on layout {layout.name!r}")
                # explicit xfrm drift (works for p:sp, p:pic and p:graphicFrame placeholders)
                xfrm = _xfrm_of(sp_el)
                if xfrm is not None:
                    lsp = layout_ph.get((idx, ph_type_xml))
                    if lsp is None:
                        lsp = layout_ph.get(("idx", idx))
                    if lsp is not None:
                        lx = _xfrm_of(lsp)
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
                est = textfit.estimate_paragraphs(specs, emu_to_pt(shape.width), emu_to_pt(shape.height), ins,
                                                  latin_path, ea_path)
                # NOTE: audit uses the same resolved theme fonts as build when available; without
                # font files the heuristic metrics are more conservative, so a small tolerance remains.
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
                    try:
                        avail_w_t = emu_to_pt(shape.width) - ins["l"] - ins["r"]
                        tlines = len(textfit.wrap_text(full_text, avail_w_t, max_sz, latin_path, ea_path))
                        if tlines >= 2:
                            add(rep, "warn", "title_wraps", f"Title wraps to {tlines} lines in {shape.name!r} at {max_sz:.1f}pt",
                                lines=tlines)
                    except Exception:
                        pass
                    if max_sz < 20:
                        add(rep, "fail", "title_too_small", f"Title font {max_sz:.1f}pt < 20pt on {shape.name!r}")
                is_caption = bool(re.match(
                    r"^\s*(Extended\s+Data\s+Fig(?:ure)?\.?|Supplementary\s+Fig(?:ure)?\.?|Figure|Fig\.?|Table|Tab\.?|图|表)\b",
                    full_text.strip(), re.IGNORECASE))
                bb = _shape_bbox(shape)
                if bb:
                    boxes.append({"kind": "title" if is_title else ("caption" if is_caption else "text"),
                                  "name": shape.name, "bbox": bb})
                    if is_caption:
                        caption_boxes.append({"name": shape.name, "bbox": bb, "placeholder": bool(is_ph_shape)})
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
                    bb = _shape_bbox(shape)
                    if bb:
                        boxes.append({"kind": "picture", "name": shape.name, "bbox": bb})
                        exhibit_boxes.append({"kind": "picture", "name": shape.name, "bbox": bb})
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
                if is_ph_shape:
                    totals["table_placeholders"] += 1
                bb = _shape_bbox(shape)
                if bb:
                    boxes.append({"kind": "table", "name": shape.name, "bbox": bb})
                    exhibit_boxes.append({"kind": "table", "name": shape.name, "bbox": bb})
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
                                           "estimated_height_pt": round(req_h, 1), "available_height_pt": round(avail_h_pt, 1),
                                           "placeholder_linked": bool(is_ph_shape)}
                if req_h > avail_h_pt * 1.05:
                    add(rep, "fail", "table_overflow", f"Table estimated height {req_h:.0f}pt exceeds available {avail_h_pt:.0f}pt")
                if min_font < 10:
                    add(rep, "warn", "table_font_small", f"Table font {min_font:.1f}pt < 10pt")
            # --- charts ---
            if getattr(shape, "has_chart", False) and shape.has_chart:
                totals["charts"] += 1
                if is_ph_shape:
                    totals["chart_placeholders"] += 1
                bb = _shape_bbox(shape)
                if bb:
                    boxes.append({"kind": "chart", "name": shape.name, "bbox": bb})
                    exhibit_boxes.append({"kind": "chart", "name": shape.name, "bbox": bb})
        if ph_linked:
            totals["slides_with_placeholder_shapes"] += 1
        rep["placeholder_linked_shapes"] = ph_linked

        # --- overlaps between substantive shapes (partial overlaps only; text-on-panel containment is fine) ---
        overlaps = []
        min_dim = 0.16 * EMU_IN
        for i in range(len(boxes)):
            for j in range(i + 1, len(boxes)):
                a, b = boxes[i], boxes[j]
                if min(a["bbox"][2], a["bbox"][3], b["bbox"][2], b["bbox"][3]) < min_dim:
                    continue
                ratio_min, ratio_union = _overlap_ratio(a["bbox"], b["bbox"])
                if ratio_min < 0.12 or ratio_min > 0.92:
                    continue
                overlaps.append({"a": a["kind"], "a_name": a["name"], "b": b["kind"], "b_name": b["name"],
                                 "overlap_pct": round(ratio_min * 100, 1), "iou_pct": round(ratio_union * 100, 1)})
        if overlaps:
            rep["metrics"]["overlaps"] = overlaps
            for ov in overlaps[:8]:
                add(rep, "warn", "shape_overlap",
                    f"{ov['a']} {ov['a_name']!r} overlaps {ov['b']} {ov['b_name']!r} by {ov['overlap_pct']}% of the smaller shape",
                    overlap_pct=ov["overlap_pct"])
        # --- caption proximity to its exhibit ---
        if caption_boxes and exhibit_boxes:
            for cb in caption_boxes:
                cx, cy, cw, ch = cb["bbox"]
                best = None
                for eb in exhibit_boxes:
                    ex, ey, ew, eh = eb["bbox"]
                    h_overlap = max(0.0, min(cx + cw, ex + ew) - max(cx, ex))
                    below_gap = (cy - (ey + eh)) / EMU_IN
                    above_gap = (ey - (cy + ch)) / EMU_IN
                    gap = below_gap if below_gap >= -0.05 else above_gap
                    cand = {"kind": eb["kind"], "gap_in": gap, "h_overlap_frac": h_overlap / max(1.0, min(cw, ew))}
                    if best is None or abs(cand["gap_in"]) < abs(best["gap_in"]):
                        best = cand
                if best is None:
                    continue
                gap_limit = 1.6 if cb.get("placeholder") else 0.55  # layout-defined caption placeholders may leave deliberate gaps
                if best["h_overlap_frac"] < 0.2:
                    add(rep, "warn", "caption_detached",
                        f"Caption {cb['name']!r} does not align horizontally with its {best['kind']} (overlap {best['h_overlap_frac']*100:.0f}% of width)")
                elif best["gap_in"] > gap_limit or best["gap_in"] < -0.9:
                    add(rep, "warn", "caption_detached",
                        f"Caption {cb['name']!r} is {abs(best['gap_in']):.2f} in from its {best['kind']}")
        if rep["metrics"].get("overlaps"):
            pass  # kept for structure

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

        # --- evidence verification (page-scoped when source has page markers) ---
        if manifest is not None or ps:
            ev_list = ps.get("evidence") or []
            derived = {_norm_num(str(d.get("value", d) if isinstance(d, dict) else d)) for d in (ps.get("derived_numbers") or [])}
            page_scope_available = bool(src_pages_q)
            for ev in ev_list:
                if isinstance(ev, str):
                    ev = {"anchor": ev, "claim": "", "type": "text"}
                anchor = str(ev.get("anchor") or "")
                item = {"anchor": anchor, "claim": ev.get("claim", ""), "type": ev.get("type", "text"),
                        "page": None, "labels": [], "verified": True, "partial": False,
                        "page_match": None, "quote_verified": None, "notes": []}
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
                                    # label exists but on another page: partial (page mismatch), not a hard failure
                                    item["page_match"] = False
                                    item["partial"] = True
                                    item["notes"].append(f"{kind} {num} found on page(s) {[c.get('page') for c in matches]}, not p.{item['page']}")
                    else:
                        item["notes"].append("caption index unavailable in manifest; label unchecked")
                if ev.get("quote"):
                    q_norm = _quote_norm(ev["quote"])
                    if not q_norm:
                        item["quote_verified"] = None
                    elif item["page"] and item["page"] in src_pages_q:
                        if q_norm in src_pages_q[item["page"]]:
                            item["quote_verified"] = True
                        elif src_q and q_norm in src_q:
                            item["quote_verified"] = True
                            item["page_match"] = False
                            item["partial"] = True
                            item["notes"].append(f"quote not on p.{item['page']} but present elsewhere in document")
                        elif not src_q:
                            item["quote_verified"] = None
                            item["notes"].append("source text unavailable; quote unchecked")
                        else:
                            item["quote_verified"] = False
                            item["verified"] = False
                            item["notes"].append("quote not found in source text (normalized punctuation/whitespace)")
                    elif src_q and q_norm in src_q:
                        item["quote_verified"] = True
                    elif not src_q:
                        item["quote_verified"] = None
                        item["notes"].append("source text unavailable; quote unchecked")
                    else:
                        item["quote_verified"] = False
                        item["verified"] = False
                        item["notes"].append("quote not found in source text (normalized punctuation/whitespace)")
                if not item["verified"]:
                    add(rep, "fail", "evidence_unverified", f"Evidence anchor failed: {anchor} ({'; '.join(item['notes'])})",
                        anchor=anchor)
                elif item["page_match"] is False:
                    add(rep, "warn", "evidence_page_mismatch",
                        f"Evidence anchor page mismatch: {anchor} ({'; '.join(item['notes'])})", anchor=anchor)
                elif item["notes"]:
                    add(rep, "warn", "evidence_partial", f"Evidence anchor partial: {anchor} ({'; '.join(item['notes'])})")
                rep["evidence"].append(item)

            # numeric claims (checked against anchor page(s) first when available)
            slide_text = _extract_slide_text(slide, ps)
            all_slide_text.append(slide_text)
            anchor_text = " ".join(str(e.get("anchor", e) if isinstance(e, dict) else e) for e in ev_list)
            anchor_pages = sorted({e["page"] for e in rep["evidence"] if e.get("page") and e.get("page") in src_pages_q})
            toks = []
            for t in NUM_RE.findall(slide_text):
                nt = _norm_num(t)
                if nt in anchor_text or nt in derived:
                    continue
                core = nt.rstrip("%")
                if "." not in core and "%" not in nt and len(core.lstrip("+-")) < 2:
                    continue
                if nt not in toks:
                    toks.append(nt)

            def _num_in(nt, nums_set, norm_text, raw_text):
                variants = {nt, nt.lstrip("+-"), nt.rstrip("%"), nt.lstrip("+-").rstrip("%")}
                # 0.5 vs .5 and 1.50 vs 1.5 (common PDF/table formatting differences)
                if re.match(r"^[+-]?0\.\d+", nt):
                    variants.add(nt.replace("0.", ".", 1))
                if re.match(r"^[+-]?\d+\.\d+%?$", nt):
                    stripped = nt.rstrip("%").rstrip("0").rstrip(".")
                    variants.add(stripped + ("%" if nt.endswith("%") else ""))
                if nt in nums_set or any(v and v in nums_set for v in variants):
                    return True
                # percent sign may be separated in source PDFs ("12 %") or footnote markers
                if any(v and v.rstrip("%") and (v.rstrip("%") + "%") in norm_text for v in variants):
                    return True
                return False

            unmatched, scoped_out = [], []
            scope_counts = {"anchor_page": 0, "document": 0, "document_only": 0}
            for nt in toks:
                if not src_norm:
                    unmatched.append(nt)
                    continue
                if anchor_pages:
                    on_page = any(_num_in(nt, src_pages_nums.get(p, set()), src_pages_norm.get(p, ""), src_pages_raw.get(p, ""))
                                  for p in anchor_pages)
                    if on_page:
                        scope_counts["anchor_page"] += 1
                        continue
                    if _num_in(nt, src_nums, src_norm, src_text):
                        scope_counts["document_only"] += 1
                        scoped_out.append(nt)
                        continue
                    unmatched.append(nt)
                else:
                    if _num_in(nt, src_nums, src_norm, src_text):
                        scope_counts["document"] += 1
                        continue
                    unmatched.append(nt)
            checked = len(toks) - len(unmatched)
            chart_nums = {_norm_num(t) for t in NUM_RE.findall(_chart_text(slide))}
            chart_missing = [t for t in unmatched if t in chart_nums]
            other_missing = [t for t in unmatched if t not in chart_nums]
            rep["metrics"]["numeric_claims"] = {
                "checked": checked, "unmatched": unmatched, "unmatched_chart": chart_missing,
                "unmatched_text": other_missing, "chart_tokens": sorted(chart_nums),
                "scoped_out": scoped_out,
                "anchor_pages": anchor_pages, "scope_counts": scope_counts,
                "scope_mode": ("anchor_page" if anchor_pages else ("document" if src_norm else "unavailable")),
            }
            if scoped_out:
                add(rep, "warn", "numeric_page_mismatch",
                    f"{len(scoped_out)} numeric token(s) not on cited page(s) {anchor_pages} but present elsewhere in source: {scoped_out[:8]}")
            if chart_missing:
                add(rep, "warn", "chart_data_mismatch",
                    f"{len(chart_missing)} chart series value(s) not found in source text: {chart_missing[:8]}")
            if other_missing:
                add(rep, "warn", "numeric_claims_unverified",
                    f"{len(other_missing)} numeric token(s) not found in source text: {other_missing[:8]}")
        slide_reports.append(rep)

    # ---------- content quality heuristics (plan + visible text) ----------
    content_quality = {"checked": bool(plan_slides), "slide_kinds": {}, "warnings": [], "score_inputs": {}}
    if plan_slides:
        from collections import Counter as _C
        kc = _C([s.get("kind") or "content" for s in plan_slides])
        content_quality["slide_kinds"] = dict(kc)
        if (plan or {}).get("_draft"):
            findings.append({"level": "warn", "code": "plan_is_draft",
                             "message": "deck_plan.json is still marked _draft; review all draft content before delivery", "slide": None})
        if "cover" not in kc:
            findings.append({"level": "warn", "code": "narrative_missing_cover", "message": "No cover slide in plan", "slide": None})
        if not any(k in kc for k in ("conclusion", "reference", "quote")):
            findings.append({"level": "warn", "code": "narrative_missing_conclusion", "message": "No conclusion/reference closing slide in plan", "slide": None})
        if len(plan_slides) >= 8 and not any(k in kc for k in ("method", "results", "claim", "content")):
            findings.append({"level": "warn", "code": "narrative_thin", "message": "Long plan has no method/results/content slides", "slide": None})
        lang = str(meta.get("language") or "").lower()
        dense_slides = 0
        for si, ps in enumerate(plan_slides, start=1):
            kind = ps.get("kind") or "content"
            title = str(ps.get("title") or "")
            if kind not in ("cover", "section"):
                if len(title) > 110:
                    add(slide_reports[si - 1], "warn", "title_too_long", f"Title is {len(title)} chars; aim for one concise action title")
                if re.search(r"(?i)\b(draft|todo|placeholder|tbd|lorem)\b|占位|待补", title):
                    add(slide_reports[si - 1], "warn", "draft_placeholder_left", f"Title looks like a draft placeholder: {title[:60]!r}")
            bl = ps.get("bullets") or []
            bl_text = [str(b.get("text", b) if isinstance(b, dict) else b).strip() for b in bl if (b.get("text", b) if isinstance(b, dict) else b)]
            n_txt = len(bl_text) + sum(len(c.get("bullets") or []) for c in (ps.get("columns") or []) if isinstance(c, dict))
            if n_txt > 6:
                add(slide_reports[si - 1], "warn", "bullet_density_high", f"{n_txt} bullet points on one slide (aim for <= 5-6)")
                dense_slides += 1
            long_b = [b for b in bl_text if len(b) > 220]
            if long_b:
                add(slide_reports[si - 1], "warn", "bullet_too_long", f"{len(long_b)} bullet(s) exceed 220 chars; move detail to speaker notes")
            notes_s = str(ps.get("notes") or "")
            if kind not in ("cover", "section") and notes_s and len(notes_s.strip()) < 40:
                add(slide_reports[si - 1], "warn", "notes_too_short", f"Speaker notes only {len(notes_s.strip())} chars")
            if re.match(r"(?i)^\s*(draft|todo|placeholder|tbd)", notes_s.strip()):
                add(slide_reports[si - 1], "warn", "notes_draft_placeholder", "Speaker notes still contain draft placeholder text")
            vis = _extract_slide_text(prs.slides[si - 1], ps)
            cjk = len(re.findall(r"[\u4e00-\u9fff]", vis))
            latin = len(re.findall(r"[A-Za-z]", vis))
            if lang.startswith("en") and cjk > 0.18 * max(1, cjk + latin):
                add(slide_reports[si - 1], "warn", "language_mismatch", f"meta.language=en but slide has {cjk} CJK chars vs {latin} Latin chars")
            elif lang.startswith("zh") and latin > 0 and cjk == 0:
                add(slide_reports[si - 1], "warn", "language_mismatch", "meta.language=zh but slide contains no CJK characters")
        dur = meta.get("duration_min")
        if isinstance(dur, (int, float)) and dur > 0:
            per = len(plan_slides) / float(dur)
            content_quality["score_inputs"]["slides_per_minute"] = round(per, 2)
            if per > 3.2:
                findings.append({"level": "warn", "code": "timing_dense",
                                 "message": f"{len(plan_slides)} slides in {dur} min ({per:.1f}/min); consider fewer slides or more time", "slide": None})
            elif per < 0.5:
                findings.append({"level": "warn", "code": "timing_sparse",
                                 "message": f"{len(plan_slides)} slides in {dur} min ({per:.1f}/min); talk may be too sparse", "slide": None})
        content_quality["score_inputs"]["dense_slides"] = dense_slides
        content_quality["warnings"] = sorted({x for s in slide_reports for x in []})  # filled below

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
            # A 6-8 pt spread is normal when longer titles use a smaller fit step in the same layout;
            # flag only larger deviations (e.g. a manually shrunk/grown outlier).
            outliers_all += [(s, v, lname) for s, v in items if abs(v - mode) > 8]
        if outliers_all:
            findings.append({"level": "warn", "code": "title_size_outliers",
                             "message": f"Title sizes within a layout deviate >8pt from the layout mode: {outliers_all}", "slide": None})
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

    # ---------- glyph coverage for theme fonts (fontTools) ----------
    glyph_res = {"checked": False, "missing": [], "reason": "no slide text"}
    if all_slide_text:
        font_paths = []
        for w in ("major", "minor"):
            fdict = ((theme.get("fonts", {}) or {}).get(w) or {})
            for key in ("ea", "latin"):
                fam = fdict.get(key)
                if fam:
                    p = fidx.find([fam])
                    if p and p not in font_paths:
                        font_paths.append(p)
        glyph_res = textfit.glyph_coverage("".join(all_slide_text), font_paths)
        if glyph_res.get("checked") and glyph_res.get("missing"):
            miss = glyph_res["missing"]
            findings.append({"level": "warn", "code": "glyph_missing",
                             "message": f"{len(miss)} non-ASCII glyph(s) missing from theme font files: {''.join(miss[:20])!r}",
                             "slide": None, "missing": miss[:40]})
        elif not glyph_res.get("checked"):
            glyph_res = {**glyph_res, "font_paths": font_paths}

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
    anchors_partial = sum(1 for e in ev_all if e.get("partial"))
    anchors_page_mismatch = sum(1 for e in ev_all if e.get("page_match") is False)
    num_checked = sum(s["metrics"].get("numeric_claims", {}).get("checked", 0) for s in slide_reports)
    num_unmatched = sum(len(s["metrics"].get("numeric_claims", {}).get("unmatched", [])) for s in slide_reports)
    num_scoped_out = sum(len(s["metrics"].get("numeric_claims", {}).get("scoped_out", [])) for s in slide_reports)
    num_anchor_page = sum(s["metrics"].get("numeric_claims", {}).get("scope_counts", {}).get("anchor_page", 0) for s in slide_reports)
    num_document_only = sum(s["metrics"].get("numeric_claims", {}).get("scope_counts", {}).get("document_only", 0) for s in slide_reports)
    num_document = sum(s["metrics"].get("numeric_claims", {}).get("scope_counts", {}).get("document", 0) for s in slide_reports)
    overlap_count = sum(len(s["metrics"].get("overlaps", [])) for s in slide_reports)
    quality_codes = {"title_too_long", "draft_placeholder_left", "bullet_density_high", "bullet_too_long",
                     "notes_too_short", "notes_draft_placeholder", "language_mismatch", "plan_is_draft",
                     "narrative_missing_cover", "narrative_missing_conclusion", "narrative_thin",
                     "timing_dense", "timing_sparse"}
    content_quality["warnings"] = sorted({i["code"] for i in all_issues if i.get("code") in quality_codes})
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
        "table_placeholder_linked": totals["table_placeholders"],
        "chart_placeholder_linked": totals["chart_placeholders"],
        "theme_fonts": theme.get("fonts"),
        "theme_colors": theme.get("colors"),
        "pictures": totals["pictures"], "tables": totals["tables"], "charts": totals["charts"],
        "text_overlap_warnings": overlap_count,
        "glyph_check": {"checked": glyph_res.get("checked"), "missing_count": len(glyph_res.get("missing", []) or []),
                        "reason": glyph_res.get("reason")},
        "slide_numbers_present": slide_numbers_present,
        "title_sizes_pt": title_sizes,
    }
    report = {
        "schema_version": "pgdeck-audit/1.3",
        "deck_path": os.path.abspath(pptx_path),
        "overall": overall,
        "counts": {"fail": len(fails), "warn": len(warns), "issues": len(all_issues), "by_code": by_code},
        "template_compliance": compliance,
        "evidence": {
            "anchors_total": len(ev_all), "anchors_verified": anchors_verified,
            "anchors_partial": anchors_partial, "anchors_page_mismatch": anchors_page_mismatch,
            "numeric_tokens_checked": num_checked, "numeric_tokens_unmatched": num_unmatched,
            "numeric_tokens_page_mismatch": num_scoped_out,
            "numeric_scope": {"anchor_page": num_anchor_page, "document": num_document, "document_only": num_document_only},
            "page_scoped_checks": bool(src_pages_q),
            "source_pages_parsed": len(src_pages_q),
            "quote_normalization": "NFKC + punctuation/whitespace stripped",
            "manifest_used": bool(manifest), "manifest_pages": manifest_pages,
        },
        "findings": findings,
        "content_quality": content_quality,
        "issues": all_issues,
        "slides": slide_reports,
    }
    write_json(os.path.join(work_dir, "audit_report.json"), report)
    # markdown
    md = ["# Audit report", "",
          f"- Deck: `{os.path.abspath(pptx_path)}`",
          f"- Overall: **{overall.upper()}** — {len(fails)} fail, {len(warns)} warn",
          f"- Template compliance: placeholder-linked slides {compliance['slides_with_placeholder_shapes']}/{compliance['slide_count']} "
          f"({compliance['placeholder_inheritance_pct']}%); table/chart placeholders {compliance['table_placeholder_linked']}/{compliance['chart_placeholder_linked']}; "
          f"layouts used: {layout_usage}",
          f"- Evidence: anchors verified {anchors_verified}/{len(ev_all)} (partial {anchors_partial}, page-mismatch {anchors_page_mismatch}); "
          f"numeric tokens checked {num_checked}, unmatched {num_unmatched}, page-mismatch {num_scoped_out}; "
          f"page-scoped checks: {'yes' if src_pages_q else 'no'} ({len(src_pages_q)} pages)",
          f"- Overlaps (warn): {overlap_count}; glyph coverage checked: {glyph_res.get('checked')}"
          + (f" (missing {len(glyph_res.get('missing') or [])})" if glyph_res.get("checked") else ""),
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
