"""Source material extraction (PDF/MD/DOCX/CSV/images) and starting-deck extraction."""
from __future__ import annotations

import json
import os
import re
import shutil
import zipfile
from typing import Any

from . import ooxml
from .util import (append_jsonl, die, emu_to_in, ensure_dir, norm_ws, print_json, read_json, run_cmd,
                   sha256_file, slugify, which, write_json, now_iso)

CAPTION_RE = re.compile(
    r"^\s*(?P<label>Extended\s+Data\s+Fig(?:ure)?\.?|Supplementary\s+Fig(?:ure)?\.?|Figure|Fig\.?|Table|Tab\.?|图|表)"
    r"\s*(?P<num>[0-9]+[A-Za-z]?)"
    r"[\s\.\:：、\-—–]*(?P<text>.*)$",
    re.IGNORECASE,
)
DOI_RE = re.compile(r"10\.\d{4,9}/[^\s\"'<>]+")
ARXIV_RE = re.compile(r"arXiv:\s*\d{4}\.\d{4,5}(?:v\d+)?", re.IGNORECASE)


def _caption_kind(label: str) -> str:
    lab = (label or "").lower()
    return "table" if ("table" in lab or "tab" in lab or "表" in lab) else "figure"


def detect_captions(pages: list[str]) -> list[dict]:
    caps = []
    for pi, text in enumerate(pages, start=1):
        lines = text.splitlines()
        for li, line in enumerate(lines):
            m = CAPTION_RE.match(line.strip())
            if not m:
                continue
            label = m.group("label").strip()
            num = m.group("num").strip()
            desc = m.group("text").strip()
            # continuation lines (caption body): next 2 non-empty lines if they do not look like a new caption
            cont = []
            for nxt in lines[li + 1: li + 4]:
                s = nxt.strip()
                if not s:
                    continue
                if CAPTION_RE.match(s):
                    break
                if s.startswith("#") or re.match(r"^\d+(\.\d+)*\s+[A-Z\u4e00-\u9fff]", s):
                    break
                if re.match(r"^(Abstract|Introduction|Methods?|Results?|Discussion|Conclusions?|Limitations?|References|摘要|引言|方法|结果|讨论|结论|局限|参考文献)\b", s, re.IGNORECASE):
                    break
                cont.append(s)
                if len(" ".join(cont)) > 220:
                    break
            full = norm_ws(desc + " " + " ".join(cont))
            caps.append({
                "label": label, "kind": _caption_kind(label), "number": num, "page": pi,
                "text": full[:320],
            })
    # de-duplicate (same kind+number+page)
    seen = set()
    out = []
    for c in caps:
        key = (c["kind"], c["number"].lower(), c["page"])
        if key in seen:
            continue
        seen.add(key)
        out.append(c)
    return out


def _pdf_pages_pdftotext(pdf: str):
    if not which("pdftotext"):
        return None
    r = run_cmd(["pdftotext", "-layout", "-enc", "UTF-8", pdf, "-"], timeout=120)
    if r["returncode"] != 0 or not r["stdout"].strip():
        return None
    pages = r["stdout"].split("\f")
    if pages and pages[-1].strip() == "":
        pages = pages[:-1]
    return pages


def _pdf_pages_fitz(pdf: str):
    try:
        import fitz  # type: ignore
    except Exception:
        return None
    try:
        doc = fitz.open(pdf)
        return [page.get_text("text") or "" for page in doc]
    except Exception:
        return None


def _pdf_pages_pypdf(pdf: str):
    try:
        from pypdf import PdfReader  # type: ignore
    except Exception:
        try:
            from PyPDF2 import PdfReader  # type: ignore
        except Exception:
            return None
    try:
        return [p.extract_text() or "" for p in PdfReader(pdf).pages]
    except Exception:
        return None


def _pdf_page_count(pdf: str, pages: list[str] | None):
    if which("pdfinfo"):
        r = run_cmd(["pdfinfo", pdf], timeout=30)
        if r["returncode"] == 0:
            m = re.search(r"Pages:\s+(\d+)", r["stdout"])
            if m:
                return int(m.group(1))
    return len(pages) if pages is not None else None


def _extract_pdf_assets(pdf: str, page_count: int | None, assets_dir: str, pages_dir: str,
                        captions: list[dict], work: dict):
    """Extract embedded images and page renders with poppler when available."""
    result = {"assets": [], "page_renders": [], "tools": {}}
    ensure_dir(assets_dir)
    ensure_dir(pages_dir)
    image_pages = set()
    if which("pdfimages"):
        result["tools"]["pdfimages"] = which("pdfimages")
        r = run_cmd(["pdfimages", "-list", pdf], timeout=60)
        if r["returncode"] == 0:
            lines = [l for l in r["stdout"].splitlines() if l.strip()]
            # table header lines: page num type width height ...
            imgs = []
            for line in lines:
                parts = line.split()
                if len(parts) >= 5 and parts[0].isdigit() and parts[1].isdigit() and parts[2] in ("image", "mask", "smask", "stencil"):
                    if parts[2] != "image":
                        continue
                    try:
                        page, num, w, h = int(parts[0]), int(parts[1]), int(parts[3]), int(parts[4])
                    except ValueError:
                        continue
                    if w >= 220 and h >= 150:
                        imgs.append({"page": page, "num": num, "width": w, "height": h})
                        image_pages.add(page)
            result["pdfimages_list"] = imgs
            # extract images per relevant page (limit 24 pages)
            for page in sorted(image_pages)[:24]:
                prefix = os.path.join(assets_dir, f"pdf_p{page:02d}")
                rr = run_cmd(["pdfimages", "-png", "-f", str(page), "-l", str(page), pdf, prefix], timeout=90)
                if rr["returncode"] != 0:
                    result.setdefault("errors", []).append(rr.get("stderr", "")[:200] or rr.get("error"))
                    continue
                for fn in sorted(os.listdir(assets_dir)):
                    if fn.startswith(f"pdf_p{page:02d}-") and fn.lower().endswith(".png"):
                        fp = os.path.join(assets_dir, fn)
                        result["assets"].append({"page": page, "path": fp, "file": fn})
    if which("pdftoppm"):
        result["tools"]["pdftoppm"] = which("pdftoppm")
        cap_pages = sorted({c["page"] for c in captions})
        render_pages = sorted(set(cap_pages) | set(sorted(image_pages)[:16]))
        if not render_pages and page_count:
            render_pages = list(range(1, min(page_count, 6) + 1))
        for page in render_pages[:24]:
            prefix = os.path.join(pages_dir, f"page_{page:02d}")
            rr = run_cmd(["pdftoppm", "-png", "-r", "110", "-f", str(page), "-l", str(page), pdf, prefix], timeout=90)
            if rr["returncode"] == 0:
                for fn in sorted(os.listdir(pages_dir)):
                    if fn.startswith(f"page_{page:02d}") and fn.lower().endswith(".png"):
                        result["page_renders"].append({"page": page, "path": os.path.join(pages_dir, fn)})
    return result


def _read_docx(path: str) -> str:
    try:
        import docx  # type: ignore
        d = docx.Document(path)
        parts = []
        for p in d.paragraphs:
            t = p.text.strip()
            if t:
                style = getattr(p, "style", None)
                name = getattr(style, "name", "") or ""
                prefix = "## " if name.lower().startswith("heading") else ""
                parts.append(prefix + t)
        for ti, table in enumerate(d.tables, start=1):
            parts.append(f"\n[Table {ti}]")
            for row in table.rows:
                parts.append(" | ".join(c.text.strip() for c in row.cells))
        return "\n".join(parts)
    except Exception:
        try:
            with zipfile.ZipFile(path) as z:
                root = ooxml.etree.fromstring(z.read("word/document.xml"))
                ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
                return "\n".join("".join(t.text or "" for t in p.findall(".//w:t", ns)) for p in root.findall(".//w:p", ns))
        except Exception as e:
            return f"[docx extraction failed: {e}]"


def extract_source(input_dir: str, out_dir: str, render_pages: bool = True) -> dict:
    """Extract all readable source material from input_dir into out_dir."""
    if not os.path.isdir(input_dir):
        die(f"Input directory not found: {input_dir}", 2)
    ensure_dir(out_dir)
    assets_dir = os.path.join(out_dir, "assets")
    pages_dir = os.path.join(out_dir, "pages")
    ensure_dir(assets_dir)
    ensure_dir(pages_dir)

    manifest: dict[str, Any] = {
        "schema_version": "pgdeck-source/1.0",
        "extracted_at": now_iso(),
        "input_dir": os.path.abspath(input_dir),
        "files": [],
        "documents": [],
        "figures": [],
        "tables": [],
        "candidate_templates": [],
        "candidate_decks": [],
        "images": [],
        "warnings": [],
        "tools": {},
    }
    text_chunks = []
    docs = []
    all_text = []

    for root, dirs, files in os.walk(input_dir):
        dirs[:] = [d for d in sorted(dirs) if not d.startswith(".") and d not in ("__pycache__", "node_modules")]
        for fn in sorted(files):
            fp = os.path.join(root, fn)
            rel = os.path.relpath(fp, input_dir).replace("\\", "/")
            ext = os.path.splitext(fn)[1].lower()
            try:
                size = os.path.getsize(fp)
            except OSError:
                size = 0
            entry = {"path": fp, "rel": rel, "ext": ext, "size": size, "sha256": sha256_file(fp)}
            manifest["files"].append(entry)
            low = rel.lower()
            if ext in (".pptx", ".potx", ".pptm", ".ppt"):
                if "template" in low or "模板" in low or ext == ".potx":
                    manifest["candidate_templates"].append(fp)
                else:
                    manifest["candidate_decks"].append(fp)
                continue
            if ext == ".pdf":
                pages = _pdf_pages_pdftotext(fp) or _pdf_pages_fitz(fp) or _pdf_pages_pypdf(fp)
                method = "pdftotext" if pages is not None and which("pdftotext") else ("fitz" if _pdf_pages_fitz(fp) is not None else "pypdf")
                if pages is None:
                    manifest["warnings"].append(f"PDF text extraction failed for {rel}; try OCR tool if scanned.")
                    pages = []
                npages = _pdf_page_count(fp, pages)
                captions = detect_captions(pages)
                doc = {
                    "path": fp, "rel": rel, "kind": "pdf", "pages": npages or len(pages),
                    "text_method": method, "char_count": sum(len(p) for p in pages),
                    "sha256": entry["sha256"], "captions": captions,
                }
                # metadata hints from first page (raw lines only; never invent citations)
                head = [l.strip() for l in (pages[0].splitlines() if pages else []) if l.strip()][:12]
                doc["first_page_head"] = head
                full_text = "\n".join(pages)
                doc["doi_hints"] = sorted(set(DOI_RE.findall(full_text)))[:5]
                doc["arxiv_hints"] = sorted(set(ARXIV_RE.findall(full_text)))[:5]
                docs.append(doc)
                all_text.append(full_text)
                text_chunks.append(f"# Source: {rel} (PDF, {doc['pages']} pages)\n")
                for pi, ptxt in enumerate(pages, start=1):
                    text_chunks.append(f"\n<!-- page: {pi} -->\n{ptxt}\n")
                for c in captions:
                    (manifest["tables"] if c["kind"] == "table" else manifest["figures"]).append(
                        {"source": rel, **c})
                if render_pages:
                    assets = _extract_pdf_assets(fp, npages, assets_dir, pages_dir, captions, manifest["tools"])
                    manifest["tools"].update(assets.get("tools", {}))
                    for a in assets.get("assets", []):
                        a["source"] = rel
                        manifest["images"].append(a)
                    for r in assets.get("page_renders", []):
                        r["source"] = rel
                        manifest.setdefault("page_renders", []).append(r)
                    if assets.get("errors"):
                        manifest["warnings"] += [f"pdfimages: {e}" for e in assets["errors"][:5]]
                continue
            if ext in (".md", ".markdown", ".txt", ".rst"):
                try:
                    with open(fp, "r", encoding="utf-8-sig", errors="replace") as f:
                        txt = f.read()
                except Exception as e:
                    manifest["warnings"].append(f"Could not read {rel}: {e}")
                    continue
                pages = txt.split("\f") if "\f" in txt else [txt]
                captions = detect_captions(pages)
                docs.append({"path": fp, "rel": rel, "kind": "text", "pages": len(pages), "char_count": len(txt),
                             "sha256": entry["sha256"], "captions": captions})
                all_text.append(txt)
                text_chunks.append(f"# Source: {rel}\n\n{txt}\n")
                for c in captions:
                    c2 = dict(c)
                    if len(pages) == 1:
                        c2["page"] = c["page"]
                    (manifest["tables"] if c["kind"] == "table" else manifest["figures"]).append({"source": rel, **c2})
                continue
            if ext == ".docx":
                txt = _read_docx(fp)
                docs.append({"path": fp, "rel": rel, "kind": "docx", "pages": 1, "char_count": len(txt),
                             "sha256": entry["sha256"], "captions": []})
                all_text.append(txt)
                text_chunks.append(f"# Source: {rel} (DOCX)\n\n{txt}\n")
                continue
            if ext in (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff", ".gif", ".svg", ".emf", ".wmf"):
                dims = None
                try:
                    from PIL import Image
                    with Image.open(fp) as im:
                        dims = {"width_px": im.width, "height_px": im.height}
                except Exception:
                    pass
                manifest["images"].append({"path": fp, "rel": rel, "kind": "input_image", "sha256": entry["sha256"], **({"px": dims} if dims else {})})
                continue
            if ext == ".csv":
                try:
                    with open(fp, "r", encoding="utf-8-sig", errors="replace") as f:
                        lines = [f.readline().strip() for _ in range(6)]
                    manifest.setdefault("tables_data", []).append({"path": fp, "rel": rel, "preview": lines})
                except Exception:
                    pass
                continue
            # JSON/YAML other inputs are inventoried only
    manifest["documents"] = docs
    source_text_path = os.path.join(out_dir, "source_text.md")
    with open(source_text_path, "w", encoding="utf-8") as f:
        f.write("".join(text_chunks))
    manifest["source_text_md"] = source_text_path
    manifest["full_text_chars"] = sum(len(t) for t in all_text)
    manifest["extracted_at"] = now_iso()
    write_json(os.path.join(out_dir, "source_manifest.json"), manifest)
    # simple markdown summary
    md = [f"# Source extraction summary", "",
          f"- Input: `{manifest['input_dir']}`",
          f"- Documents: {len(docs)} | Figures captions: {len(manifest['figures'])} | Table captions: {len(manifest['tables'])} | Images: {len(manifest['images'])}",
          f"- Candidate templates: {manifest['candidate_templates']}",
          f"- Candidate starting decks: {manifest['candidate_decks']}", ""]
    for d in docs:
        md.append(f"## {d['rel']} ({d['kind']}, {d['pages']} pages, {d['char_count']} chars)")
        if d.get("first_page_head"):
            md.append("First page head (raw): " + " / ".join(d["first_page_head"][:6]))
        if d.get("doi_hints") or d.get("arxiv_hints"):
            md.append(f"DOI hints: {d.get('doi_hints')} arXiv: {d.get('arxiv_hints')}")
        md.append("")
    if manifest["figures"] or manifest["tables"]:
        md.append("## Captions (page, kind, number, text)")
        for c in manifest["figures"] + manifest["tables"]:
            md.append(f"- p.{c['page']} {c['kind']} {c['number']}: {c['text'][:180]}")
    if manifest["warnings"]:
        md += ["", "## Warnings"] + [f"- {w}" for w in manifest["warnings"]]
    with open(os.path.join(out_dir, "source_manifest.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(md) + "\n")
    return manifest


def _ph_type_name(shape) -> str | None:
    try:
        if shape.is_placeholder:
            t = shape.placeholder_format.type
            s = str(t)
            if "(" in s:
                s = s.split("(")[0].strip()
            return s.split(".")[-1].strip()
    except Exception:
        pass
    return None


def _shape_text_paragraphs(shape):
    paras = []
    if not getattr(shape, "has_text_frame", False):
        return paras
    for p in shape.text_frame.paragraphs:
        text = "".join(r.text for r in p.runs) or (p.text or "")
        text = text.strip()
        if not text:
            continue
        sizes = [r.font.size.pt for r in p.runs if r.font.size is not None]
        fonts = [r.font.name for r in p.runs if r.font.name]
        bold = any(bool(r.font.bold) for r in p.runs)
        emph = all(bool(r.font.bold) for r in p.runs if r.text.strip()) if p.runs else False
        paras.append({
            "text": text, "level": int(p.level or 0),
            "size_pt": max(sizes) if sizes else None,
            "font": fonts[0] if fonts else None,
            "bold": emph,
        })
    return paras


def extract_deck(deck_path: str, out_dir: str) -> dict:
    """Extract an existing starting deck into structured JSON + plan skeleton + assets."""
    try:
        from pptx import Presentation
        from pptx.enum.shapes import MSO_SHAPE_TYPE
    except Exception as e:
        die(f"python-pptx is required for extract-deck: {e}", 3)
    if not os.path.exists(deck_path):
        die(f"Starting deck not found: {deck_path}", 2)
    ensure_dir(out_dir)
    assets_dir = os.path.join(out_dir, "assets")
    ensure_dir(assets_dir)
    prs = Presentation(deck_path)
    sw, sh = prs.slide_width, prs.slide_height
    slides_out = []
    plan_slides = []
    img_counter = 0

    for si, slide in enumerate(prs.slides, start=1):
        layout_name = ""
        try:
            layout_name = slide.slide_layout.name
        except Exception:
            pass
        notes = ""
        try:
            if slide.has_notes_slide:
                notes = slide.notes_slide.notes_text_frame.text or ""
        except Exception:
            pass
        rec = {"slide": si, "layout_name": layout_name, "shapes": [], "notes": notes}
        title = ""
        title_shape_id = None
        body_items = []
        figures = []
        tables = []
        charts = []
        other_shapes = []

        def walk(shapes, depth=0):
            nonlocal img_counter, title, title_shape_id
            for shape in shapes:
                try:
                    st = shape.shape_type
                except Exception:
                    st = None
                st_name = str(st).split("(")[0].strip().split(".")[-1] if st is not None else "UNKNOWN"
                ph_type = _ph_type_name(shape) if shape.is_placeholder else None
                base = {
                    "name": getattr(shape, "name", ""), "shape_type": st_name, "placeholder_type": ph_type,
                    "left_in": emu_to_in(getattr(shape, "left", 0) or 0), "top_in": emu_to_in(getattr(shape, "top", 0) or 0),
                    "width_in": emu_to_in(getattr(shape, "width", 0) or 0), "height_in": emu_to_in(getattr(shape, "height", 0) or 0),
                }
                if st_name == "GROUP" and hasattr(shape, "shapes"):
                    base["children"] = []
                    rec["shapes"].append(base)
                    walk(shape.shapes, depth + 1)
                    continue
                if getattr(shape, "has_table", False) and shape.has_table:
                    tbl = shape.table
                    data = [[c.text.strip() for c in row.cells] for row in tbl.rows]
                    base["table"] = data
                    rec["shapes"].append(base)
                    tables.append(data)
                    continue
                if getattr(shape, "has_chart", False) and shape.has_chart:
                    ch = shape.chart
                    info = {"chart_type": str(ch.chart_type).split("(")[0].strip().split(".")[-1]}
                    try:
                        plot = ch.plots[0]
                        cats = [str(c) for c in plot.categories]
                        info["categories"] = cats
                        info["series"] = [{"name": s.name, "values": list(s.values)} for s in plot.series]
                    except Exception as e:
                        info["error"] = str(e)
                    base["chart"] = info
                    rec["shapes"].append(base)
                    charts.append(info)
                    continue
                if st_name in ("PICTURE", "LINKED_PICTURE", "PLACEHOLDER") and hasattr(shape, "image"):
                    try:
                        img = shape.image
                        img_counter += 1
                        ext = img.ext or "png"
                        fn = f"slide{si:02d}_img{len(figures)+1}.{ext}"
                        fp = os.path.join(assets_dir, fn)
                        with open(fp, "wb") as f:
                            f.write(img.blob)
                        pinfo = {"path": fp, "px": {"width": img.size[0], "height": img.size[1]}, "crop": {
                            "left": round(shape.crop_left, 4), "top": round(shape.crop_top, 4),
                            "right": round(shape.crop_right, 4), "bottom": round(shape.crop_bottom, 4)}}
                        base.update(pinfo)
                        rec["shapes"].append(base)
                        figures.append({"path": fp, "width_in": base["width_in"], "height_in": base["height_in"],
                                        "crop": pinfo["crop"], "px": pinfo["px"], "shape_name": base["name"]})
                        continue
                    except Exception:
                        pass
                if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
                    paras = _shape_text_paragraphs(shape)
                    base["paragraphs"] = paras
                    rec["shapes"].append(base)
                    if not paras:
                        other_shapes.append(base)
                        continue
                    # classify
                    txt_all = " ".join(p["text"] for p in paras)
                    top_in = base["top_in"]
                    if ph_type in ("FOOTER", "DATE", "SLIDE_NUMBER") or (top_in > 0.88 * (sh / 914400) and len(txt_all) < 80 and ph_type is None):
                        base["role"] = "footer_or_number"
                        other_shapes.append(base)
                        continue
                    is_title_ph = ph_type in ("TITLE", "CENTER_TITLE", "VERTICAL_TITLE")
                    largest = max([p["size_pt"] or 0 for p in paras] or [0])
                    if is_title_ph or (not title and top_in < 0.25 * (sh / 914400) and largest >= 20):
                        if not title:
                            title = txt_all
                            title_shape_id = base["name"]
                            base["role"] = "title"
                            continue
                    if ph_type == "SUBTITLE":
                        base["role"] = "subtitle"
                        body_items.append({"role": "subtitle", "texts": [p["text"] for p in paras], "font_pt": largest})
                    else:
                        base["role"] = "body"
                        body_items.append({"role": "body", "paras": paras, "placeholder_type": ph_type})
                    continue
                rec["shapes"].append(base)
                other_shapes.append(base)

        walk(slide.shapes)
        rec["title"] = title
        rec["body_items"] = body_items
        rec["figures"] = figures
        rec["tables"] = tables
        rec["charts"] = charts
        rec["other_shapes"] = other_shapes
        slides_out.append(rec)

        # ---- skeleton plan slide ----
        kind = "content"
        lname = (layout_name or "").lower()
        if si == 1 or any(k in lname for k in ("title slide", "封面", "cover")) and not any(b["role"] == "body" for b in body_items):
            kind = "cover"
        elif any(k in lname for k in ("section", "章节", "divider", "节标题")):
            kind = "section"
        elif any(k in lname for k in ("picture", "caption", "图片")):
            kind = "figure"
        elif title and any(k in title.lower() for k in ("outline", "agenda", "目录", "提纲")):
            kind = "agenda"
        elif title and any(k in title.lower() for k in ("reference", "参考文献", "bibliography")):
            kind = "reference"
        elif title and any(k in title.lower() for k in ("conclusion", "总结", "结论", "summary")):
            kind = "conclusion"
        elif figures:
            kind = "figure"
        elif tables:
            kind = "table"
        elif charts:
            kind = "chart"
        pslide = {
            "id": f"S{si:02d}", "kind": kind, "layout_hint": layout_name, "layout_name": layout_name,
            "title": title or (f"Slide {si}" if kind != "cover" else ""),
            "subtitle": None, "bullets": [], "columns": None,
            "figure": None, "table": None, "chart": None, "metrics": None,
            "notes": notes.strip(), "evidence": [], "uncertainty": None,
            "_source_slide": si, "_needs_review": True,
        }
        subtitle_texts = []
        for bi in body_items:
            if bi["role"] == "subtitle":
                subtitle_texts.extend(bi["texts"])
            elif bi["role"] == "body":
                for p in bi["paras"]:
                    pslide["bullets"].append({"text": p["text"], "level": p["level"], "emphasis": bool(p.get("bold"))})
        if kind == "cover":
            pslide["subtitle"] = " | ".join(subtitle_texts) if subtitle_texts else None
        if figures:
            f0 = figures[0]
            pslide["figure"] = {
                "path": f0["path"], "_starting_width_in": f0["width_in"], "_starting_height_in": f0["height_in"],
                "caption": "", "source_ref": f"starting deck slide {si}",
                "mode": "contain", "_placeholder_crop": f0["crop"],
            }
            if len(figures) > 1:
                pslide["_extra_figures"] = [f["path"] for f in figures[1:]]
        if tables:
            t0 = tables[0]
            if len(t0) >= 1:
                pslide["table"] = {"columns": t0[0], "rows": t0[1:], "caption": "", "source_ref": f"starting deck slide {si}"}
        if charts:
            c0 = charts[0]
            ctype_map = {"COLUMN_CLUSTERED": "column", "BAR_CLUSTERED": "bar", "LINE": "line", "PIE": "pie", "XY_SCATTER": "scatter"}
            pslide["chart"] = {
                "type": ctype_map.get(c0.get("chart_type", ""), "column"),
                "categories": c0.get("categories", []), "series": c0.get("series", []),
                "caption": "", "source_ref": f"starting deck slide {si}",
            }
        plan_slides.append(pslide)

    deck_report = {
        "schema_version": "pgdeck-starting-deck/1.0",
        "deck_path": deck_path,
        "sha256": sha256_file(deck_path),
        "slide_size_in": {"width": emu_to_in(sw), "height": emu_to_in(sh)},
        "slide_count": len(slides_out),
        "slides": slides_out,
    }
    plan = {
        "schema_version": "1.0",
        "case_id": None,
        "meta": {
            "title": slides_out[0]["title"] if slides_out else "",
            "subtitle": None, "author": None, "affiliation": None, "date": None,
            "language": None, "audience": None, "duration_min": None,
            "slide_count_target": len(slides_out), "footer": None, "page_numbers": True,
            "_needs_review": True,
        },
        "slides": plan_slides,
        "_notes": "Skeleton extracted from a starting deck. Review every slide before building.",
    }
    write_json(os.path.join(out_dir, "starting_deck.json"), deck_report)
    write_json(os.path.join(out_dir, "starting_plan_skeleton.json"), plan)
    # markdown summary
    md = [f"# Starting deck extraction: {os.path.basename(deck_path)}", "",
          f"- Slides: {len(slides_out)} | Size: {emu_to_in(sw)}x{emu_to_in(sh)} in", ""]
    for s in slides_out:
        md.append(f"## Slide {s['slide']} — layout: {s['layout_name']!r}")
        if s["title"]:
            md.append(f"- Title: {s['title']}")
        if s["body_items"]:
            n = sum(len(b.get('paras', [])) if b['role'] == 'body' else len(b.get('texts', [])) for b in s["body_items"])
            md.append(f"- Body items: {n}")
        if s["figures"]:
            md.append(f"- Figures: {[f['path'] for f in s['figures']]}")
        if s["tables"]:
            md.append(f"- Tables: {len(s['tables'])}")
        if s["notes"]:
            md.append(f"- Notes: {s['notes'][:160].replace(chr(10), ' / ')}")
        md.append("")
    with open(os.path.join(out_dir, "starting_deck.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(md) + "\n")
    return deck_report
