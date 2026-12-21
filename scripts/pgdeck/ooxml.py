"""Raw OOXML inspection helpers (lxml + zipfile; no python-pptx dependency)."""
from __future__ import annotations

import os
import posixpath
import zipfile
from typing import Any

from lxml import etree

from .util import die, norm_key, sha256_file, emu_to_in

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}

REL_TYPE_THEME = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
REL_TYPE_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
REL_TYPE_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
REL_TYPE_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"

PPTX_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
POTX_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"

PH_TYPE_NUM = {
    "title": 1, "body": 2, "ctrTitle": 3, "subTitle": 4, "dt": 16, "ftr": 15, "sldNum": 13,
    "pic": 18, "obj": 7, "chart": 8, "tbl": 12, "clipArt": 9, "dgm": 10, "media": 11,
    "sldImg": 17, "hdr": 14, "vertTitle": 5, "vertBody": 6,
}
LATENT_PH_TYPES = {"dt", "ftr", "sldNum"}


def _local(el) -> str:
    tag = el.tag
    return tag.split("}", 1)[1] if isinstance(tag, str) and "}" in tag else str(tag)


def read_xml(z: zipfile.ZipFile, part: str):
    try:
        return etree.fromstring(z.read(part))
    except KeyError:
        return None


def read_rels(z: zipfile.ZipFile, part: str) -> dict[str, dict]:
    """Return {rId: {'type', 'target', 'resolved'}} for a part."""
    d = posixpath.dirname(part)
    base = posixpath.basename(part)
    rels_part = posixpath.join(d, "_rels", base + ".rels") if d else posixpath.join("_rels", base + ".rels")
    root = read_xml(z, rels_part)
    out = {}
    if root is None:
        return out
    for rel in root.findall("rel:Relationship", NS):
        target = rel.get("Target", "")
        if target.startswith("/"):
            resolved = target.lstrip("/")
        else:
            resolved = posixpath.normpath(posixpath.join(d, target))
        out[rel.get("Id")] = {
            "type": rel.get("Type", ""),
            "target": target,
            "resolved": resolved,
            "mode": rel.get("TargetMode", "Internal"),
        }
    return out


def list_parts(z: zipfile.ZipFile) -> list[str]:
    return sorted(z.namelist())


def content_type_of(z: zipfile.ZipFile, part: str) -> str:
    root = read_xml(z, "[Content_Types].xml")
    if root is None:
        return ""
    for ov in root.findall("{http://schemas.openxmlformats.org/package/2006/content-types}Override"):
        if ov.get("PartName", "").lstrip("/") == part:
            return ov.get("ContentType", "")
    return ""


def is_potx(path: str) -> bool:
    try:
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            pres = [n for n in names if n.startswith("ppt/presentation") and n.endswith(".xml")][0]
            ct = content_type_of(z, pres)
            return "template" in ct or path.lower().endswith((".potx", ".potm"))
    except Exception:
        return path.lower().endswith((".potx", ".potm"))


def parse_theme(theme_xml: bytes) -> dict[str, Any]:
    root = etree.fromstring(theme_xml)
    out: dict[str, Any] = {"name": root.get("name", ""), "colors": {}, "fonts": {"major": {}, "minor": {}}}
    cs = root.find(".//a:clrScheme", NS)
    if cs is not None:
        for child in cs:
            key = _local(child)
            if not isinstance(child.tag, str):
                continue
            val = None
            for sub in child:
                if _local(sub) in ("srgbClr", "sysClr", "scrgbClr", "prstClr"):
                    val = sub.get("lastClr") or sub.get("val")
                    break
            if val:
                out["colors"][key] = val.upper()
    fs = root.find(".//a:fontScheme", NS)
    if fs is not None:
        for which in ("major", "minor"):
            node = fs.find(f"a:{which}Font", NS)
            if node is None:
                continue
            d = {}
            for tag in ("latin", "ea", "cs"):
                el = node.find(f"a:{tag}", NS)
                if el is not None:
                    d[tag] = el.get("typeface", "")
            scripts = {}
            for f in node.findall("a:font", NS):
                sc = f.get("script")
                tf = f.get("typeface")
                if sc and tf:
                    scripts[sc] = tf
            d["scripts"] = scripts
            out["fonts"][which] = d
    # default text style fonts inside theme (objectDefaults)
    return out


def _parse_xfrm(sp) -> dict | None:
    xfrm = sp.find("./p:spPr/a:xfrm", NS)
    if xfrm is None:
        return None
    off = xfrm.find("a:off", NS)
    ext = xfrm.find("a:ext", NS)
    if off is None or ext is None:
        return None
    return {
        "left": int(off.get("x", 0)), "top": int(off.get("y", 0)),
        "width": int(ext.get("cx", 0)), "height": int(ext.get("cy", 0)),
        "rot": xfrm.get("rot"),
        "flipH": xfrm.get("flipH"),
        "flipV": xfrm.get("flipV"),
    }


def _insets_emu(bodypr) -> dict | None:
    if bodypr is None:
        return None
    keys = {"lIns": 91440, "tIns": 45720, "rIns": 91440, "bIns": 45720}
    return {k: int(bodypr.get(k)) if bodypr.get(k) is not None else v for k, v in keys.items()}


def _ph_sizes_pt(sp) -> dict:
    """Read explicit/default text sizes (pt) per level from a placeholder shape."""
    out = {}
    tx = sp.find("p:txBody", NS)
    if tx is None:
        return out
    bodypr = tx.find("a:bodyPr", NS)
    out["_anchor"] = bodypr.get("anchor") if bodypr is not None else None
    out["_insets_emu"] = _insets_emu(bodypr)
    lst = tx.find("a:lstStyle", NS)
    if lst is not None:
        for i in range(1, 10):
            lvl = lst.find(f"a:lvl{i}pPr", NS)
            if lvl is not None:
                d = lvl.find("a:defRPr", NS)
                if d is not None and d.get("sz"):
                    out[i] = round(int(d.get("sz")) / 100.0, 1)
    return out


def _parse_placeholder(sp, layout: bool = True) -> dict | None:
    nv = sp.find("./p:nvSpPr/p:nvPr", NS)
    if nv is None:
        return None
    ph = nv.find("p:ph", NS)
    if ph is None:
        return None
    ptype = ph.get("type", "obj")
    idx = int(ph.get("idx", "0")) if str(ph.get("idx", "0")).lstrip("-").isdigit() else ph.get("idx")
    name_el = sp.find("./p:nvSpPr/p:cNvPr", NS)
    d = {
        "idx": idx,
        "type": ptype,
        "type_num": PH_TYPE_NUM.get(ptype),
        "name": name_el.get("name") if name_el is not None else "",
        "latent": ptype in LATENT_PH_TYPES,
    }
    xf = _parse_xfrm(sp)
    if xf:
        d["xfrm"] = xf
        d["left_in"] = emu_to_in(xf["left"])
        d["top_in"] = emu_to_in(xf["top"])
        d["width_in"] = emu_to_in(xf["width"])
        d["height_in"] = emu_to_in(xf["height"])
    sizes = _ph_sizes_pt(sp)
    anchor = sizes.pop("_anchor", None)
    insets = sizes.pop("_insets_emu", None)
    if sizes:
        d["default_sizes_pt"] = sizes
    if anchor:
        d["anchor"] = anchor
    if insets:
        d["insets_emu"] = insets
    return d


def _parse_txstyles(root) -> dict:
    out = {}
    ts = root.find("./p:txStyles", NS)
    if ts is None:
        return out
    for style_name in ("titleStyle", "bodyStyle", "otherStyle"):
        st = ts.find(f"p:{style_name}", NS)
        if st is None:
            continue
        d = {}
        for i in range(1, 10):
            lvl = st.find(f"a:lvl{i}pPr", NS)
            if lvl is not None:
                dr = lvl.find("a:defRPr", NS)
                if dr is not None and dr.get("sz"):
                    d[i] = round(int(dr.get("sz")) / 100.0, 1)
        out[style_name] = d
    return out


def _parse_default_text_style(root) -> dict:
    d = {}
    ds = root.find("./p:defaultTextStyle", NS)
    if ds is None:
        return d
    for i in range(1, 10):
        lvl = ds.find(f"a:lvl{i}pPr", NS)
        if lvl is not None:
            dr = lvl.find("a:defRPr", NS)
            if dr is not None and dr.get("sz"):
                d[i] = round(int(dr.get("sz")) / 100.0, 1)
    return d


def inspect_template(path: str) -> dict[str, Any]:
    """Inspect a .pptx/.potx template without modifying it."""
    if not zipfile.is_zipfile(path):
        die(f"Template is not a valid OOXML package: {path}", 2)
    report: dict[str, Any] = {
        "schema_version": "pgdeck-template/1.0",
        "source_path": path,
        "sha256": sha256_file(path),
        "is_potx": is_potx(path),
        "slide_size": {},
        "theme": {},
        "masters": [],
        "layouts": [],
        "existing_slides": [],
        "warnings": [],
    }
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        pres_candidates = [n for n in names if n.startswith("ppt/presentation") and n.endswith(".xml")]
        if not pres_candidates:
            die(f"No ppt/presentation*.xml in {path}", 2)
        pres_part = pres_candidates[0]
        pres = read_xml(z, pres_part)
        pres_rels = read_rels(z, pres_part)
        if report["is_potx"]:
            # python-pptx opens template content type as non-presentation; report clearly
            report["warnings"].append("Template has .potx template content type; deckctl build converts a working copy.")
        sz = pres.find("./p:sldSz", NS) if pres is not None else None
        if sz is not None:
            cx, cy = int(sz.get("cx", 0)), int(sz.get("cy", 0))
            report["slide_size"] = {
                "cx_emu": cx, "cy_emu": cy,
                "width_in": emu_to_in(cx), "height_in": emu_to_in(cy),
                "width_pt": round(cx / 12700, 1), "height_pt": round(cy / 12700, 1),
                "ratio": round(cx / cy, 4) if cy else None,
                "aspect": "16:9" if cy and abs(cx / cy - 16 / 9) < 0.03 else ("4:3" if cy and abs(cx / cy - 4 / 3) < 0.03 else "custom"),
            }
        if pres is not None:
            report["default_text_style_pt"] = _parse_default_text_style(pres)
        theme_seen = []
        layouts_seen = []
        master_ids = pres.findall("./p:sldMasterIdLst/p:sldMasterId", NS) if pres is not None else []
        for mi, mid in enumerate(master_ids):
            rid = mid.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
            target = pres_rels.get(rid, {}).get("resolved")
            if not target:
                continue
            mroot = read_xml(z, target)
            if mroot is None:
                continue
            mrels = read_rels(z, target)
            master_name = mroot.find("./p:cSld", NS).get("name", "") if mroot.find("./p:cSld", NS) is not None else ""
            # master placeholders (geometry + bodyPr) used as fallback for layout placeholders
            master_phs = []
            for sp in mroot.findall("./p:cSld/p:spTree/p:sp", NS):
                ph = _parse_placeholder(sp, layout=False)
                if ph:
                    master_phs.append(ph)
            master_styles = _parse_txstyles(mroot)
            theme_info = {}
            for r in mrels.values():
                if r["type"] == REL_TYPE_THEME:
                    troot = read_xml(z, r["resolved"])
                    if troot is not None:
                        theme_info = parse_theme(z.read(r["resolved"]))
                        theme_info["part"] = r["resolved"]
                        theme_seen.append(r["resolved"])
            if not report["theme"] and theme_info:
                report["theme"] = theme_info
            minfo = {
                "name": master_name,
                "part": target,
                "placeholders": master_phs,
                "tx_styles_pt": master_styles,
                "layouts": [],
            }
            for r in mrels.values():
                if r["type"] != REL_TYPE_LAYOUT:
                    continue
                lroot = read_xml(z, r["resolved"])
                if lroot is None:
                    continue
                csld = lroot.find("./p:cSld", NS)
                lname = (csld.get("name") if csld is not None else None) or lroot.get("name", "")
                placeholders = []
                other_shapes = []
                for sp in lroot.findall("./p:cSld/p:spTree/p:sp", NS):
                    ph = _parse_placeholder(sp, layout=True)
                    if ph:
                        # fill inherited xfrm from master placeholder with same type when absent
                        if "xfrm" not in ph:
                            mtype = ph["type"]
                            for m in master_phs:
                                if m["type"] == mtype or (mtype == "obj" and m["type"] == "body"):
                                    if "xfrm" in m:
                                        ph["xfrm_inherited_from_master"] = True
                                        ph["xfrm"] = m["xfrm"]
                                        ph["left_in"] = m["left_in"]
                                        ph["top_in"] = m["top_in"]
                                        ph["width_in"] = m["width_in"]
                                        ph["height_in"] = m["height_in"]
                                    break
                        placeholders.append(ph)
                    else:
                        nv = sp.find("./p:nvSpPr/p:cNvPr", NS)
                        other_shapes.append({"name": nv.get("name", "") if nv is not None else ""})
                ltypes = []
                lp = {"name": lname, "part": r["resolved"], "type": lroot.get("type", "custom"),
                      "preserve": lroot.get("preserve"), "showMasterSp": lroot.get("showMasterSp", "1"),
                      "placeholders": placeholders, "non_placeholder_shapes": other_shapes}
                minfo["layouts"].append(lp)
                layouts_seen.append(r["resolved"])
            report["masters"].append(minfo)
        report["layouts"] = [l for m in report["masters"] for l in m["layouts"]]
        # existing slides
        for r in pres_rels.values():
            if r["type"] != REL_TYPE_SLIDE:
                continue
            sroot = read_xml(z, r["resolved"])
            srels = read_rels(z, r["resolved"])
            layout = next((x["resolved"] for x in srels.values() if x["type"] == REL_TYPE_LAYOUT), None)
            texts = []
            if sroot is not None:
                for t in sroot.findall(".//a:t", NS):
                    if t.text and t.text.strip():
                        texts.append(t.text.strip())
            report["existing_slides"].append({
                "part": r["resolved"], "layout_part": layout, "text_preview": " | ".join(texts[:4])[:160],
            })
        report["has_notes_master"] = any(n.startswith("ppt/notesMasters/") for n in names)
    # attach computed hash of theme + master parts
    report["layout_count"] = len(report["layouts"])
    report["master_count"] = len(report["masters"])
    report["layouts_summary"] = []
    for l in report["layouts"]:
        phs = []
        for p in l["placeholders"]:
            if p.get("latent"):
                continue
            phs.append(f"idx{p['idx']}:{p['type']}" + (f"@({p.get('left_in')},{p.get('top_in')},{p.get('width_in')},{p.get('height_in')})" if "left_in" in p else ""))
        report["layouts_summary"].append({"name": l["name"], "type": l["type"], "placeholders": phs})
    return report


def template_markdown(report: dict) -> str:
    lines = []
    ss = report.get("slide_size", {})
    lines.append(f"# Template report: {report.get('source_path')}")
    lines.append("")
    lines.append(f"- Slide size: {ss.get('width_in')} x {ss.get('height_in')} in ({ss.get('aspect')})")
    lines.append(f"- Masters: {report.get('master_count')} | Layouts: {report.get('layout_count')} | Existing slides: {len(report.get('existing_slides', []))}")
    th = report.get("theme", {})
    if th:
        colors = th.get("colors", {})
        lines.append(f"- Theme: {th.get('name', '')} | colors: " + ", ".join(f"{k}=#{v}" for k, v in colors.items()))
        for which in ("major", "minor"):
            f = th.get("fonts", {}).get(which, {})
            lines.append(f"- {which} fonts: latin={f.get('latin')!r}, ea={f.get('ea')!r}, cs={f.get('cs')!r}, zh scripts={ {k: v for k, v in f.get('scripts', {}).items() if k in ('Hans', 'Hant', 'Jpan', 'Hang')} }")
    lines.append("")
    lines.append("## Layouts")
    lines.append("")
    lines.append("| Layout | Type | Placeholders (idx:type@x,y,w,h in) |")
    lines.append("|---|---|---|")
    for l in report.get("layouts", []):
        phs = []
        for p in l["placeholders"]:
            if p.get("latent"):
                continue
            loc = f"@({p.get('left_in')},{p.get('top_in')},{p.get('width_in')},{p.get('height_in')})" if "left_in" in p else "@inherited"
            sizes = p.get("default_sizes_pt") or {}
            sz = f" sz1={sizes.get(1)}" if sizes.get(1) else ""
            phs.append(f"{p['idx']}:{p['type']}{loc}{sz}")
        lines.append(f"| {l['name']} | {l['type']} | {'; '.join(phs)} |")
    lines.append("")
    lines.append("## Default sizes (pt)")
    lines.append("")
    for m in report.get("masters", []):
        lines.append(f"- Master {m['name']!r}: {m.get('tx_styles_pt')}")
    lines.append(f"- presentation defaultTextStyle: {report.get('default_text_style_pt')}")
    if report.get("warnings"):
        lines.append("")
        lines.append("## Warnings")
        for w in report["warnings"]:
            lines.append(f"- {w}")
    return "\n".join(lines) + "\n"


def template_brief_markdown(report: dict) -> str:
    """Compact layout cheat-sheet for the agent (keeps prompt/token budget small)."""
    ss = report.get("slide_size", {})
    th = report.get("theme", {})
    lines = [f"# Template brief: {os.path.basename(report.get('source_path') or '')}", ""]
    lines.append(f"- Slide: {ss.get('width_in')} x {ss.get('height_in')} in ({ss.get('aspect')}); layouts: {report.get('layout_count')}; existing slides: {len(report.get('existing_slides', []))}")
    mj = (th.get("fonts", {}) or {}).get("major", {})
    mn = (th.get("fonts", {}) or {}).get("minor", {})
    lines.append(f"- Theme fonts: major={mj.get('latin')}/{mj.get('ea')}; minor={mn.get('latin')}/{mn.get('ea')}")
    lines.append(f"- Theme colors: " + ", ".join(f"{k}=#{v}" for k, v in (th.get("colors") or {}).items()))
    lines.append("")
    lines.append("| # | layout (use as layout_name) | type | placeholders idx:type@x,y,w,h(in) |")
    lines.append("|---|---|---|---|")
    for i, l in enumerate(report.get("layouts", []), start=1):
        phs = []
        for p in l.get("placeholders", []):
            if p.get("latent"):
                continue
            loc = f"@({p.get('left_in')},{p.get('top_in')},{p.get('width_in')},{p.get('height_in')})" if "left_in" in p else "@inherited"
            phs.append(f"{p['idx']}:{p['type']}{loc}")
        lines.append(f"| {i} | {l['name']} | {l['type']} | {'; '.join(phs) if phs else '(no placeholders)'} |")
    lines.append("")
    return "\n".join(lines) + "\n"
