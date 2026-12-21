"""Source material extraction (PDF/MD/DOCX/CSV/images) and starting-deck extraction."""
from __future__ import annotations

import json
import os
import re
import shutil
import zipfile
from typing import Any

from . import ooxml
from .util import (append_jsonl, die, emu_to_in, ensure_dir, make_temp_dir, norm_ws, print_json, read_json, run_cmd,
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


def _fitz_pdf_assets(pdf: str, assets_dir: str, pages_dir: str, captions: list[dict], result: dict):
    """PyMuPDF fallback: embedded images (if poppler missing), caption-guided page crops at ~220 DPI."""
    try:
        import fitz  # type: ignore
        doc = fitz.open(pdf)
    except Exception as e:
        result.setdefault("notes", []).append(f"pymupdf unavailable/failed: {e}")
        return
    try:
        if not result.get("assets"):
            for pno in range(1, min(len(doc), 32) + 1):
                page = doc[pno - 1]
                for idx, im in enumerate(page.get_images(full=True)):
                    try:
                        xref, w, h = im[0], im[2], im[3]
                    except Exception:
                        continue
                    if w < 220 or h < 150:
                        continue
                    try:
                        pix = fitz.Pixmap(doc, xref)
                        if pix.n - pix.alpha >= 4:
                            pix = fitz.Pixmap(fitz.csRGB, pix)
                        fn = f"fitz_p{pno:02d}_{idx+1}.png"
                        fp = os.path.join(assets_dir, fn)
                        pix.save(fp)
                        result["assets"].append({"page": pno, "path": fp, "file": fn, "width": w, "height": h,
                                                 "px": [w, h], "method": "pymupdf"})
                    except Exception:
                        continue
        cap_pages = sorted({c["page"] for c in captions})[:24]
        rendered_pages = {r.get("page") for r in result.get("page_renders", [])}
        for pno in cap_pages:
            if pno < 1 or pno > len(doc):
                continue
            page = doc[pno - 1]
            pr = page.rect
            # full page render (200 dpi) when poppler did not render it
            if pno not in rendered_pages:
                try:
                    pix = page.get_pixmap(dpi=200)
                    fn = f"page_{pno:02d}.png"
                    fp = os.path.join(pages_dir, fn)
                    pix.save(fp)
                    result["page_renders"].append({"page": pno, "path": fp, "dpi": 200, "method": "pymupdf"})
                except Exception:
                    pass
            page_assets = [a["path"] for a in result.get("assets", []) if a.get("page") == pno]
            for c in [c for c in captions if c["page"] == pno][:6]:
                clip = None
                try:
                    needle = f"{c.get('label', '')} {c.get('number', '')}".strip()
                    rects = page.search_for(needle) if needle else []
                    if rects:
                        cap_top = min(r.y0 for r in rects)
                        top = pr.height * 0.055
                        bottom = max(cap_top - 4, top + pr.height * 0.18)
                        clip = fitz.Rect(pr.x0, top, pr.x1, min(bottom, pr.y1 - pr.height * 0.04))
                    else:
                        # fallback: crop upper 80% of the page (region above typical caption line)
                        clip = fitz.Rect(pr.x0, pr.height * 0.055, pr.x1, pr.y1 - pr.height * 0.16)
                    if clip is None or clip.height < pr.height * 0.12:
                        clip = fitz.Rect(pr.x0, pr.height * 0.055, pr.x1, pr.y1 - pr.height * 0.16)
                    pix = page.get_pixmap(dpi=220, clip=clip)
                    fn = f"crop_p{pno:02d}_{c.get('kind', 'figure')}{c.get('number', '')}.png"
                    fp = os.path.join(assets_dir, fn)
                    pix.save(fp)
                    result.setdefault("figure_assets", []).append({
                        "page": pno, "kind": c.get("kind"), "label": c.get("label"), "number": c.get("number"),
                        "caption": c.get("text", "")[:160], "path": fp, "file": fn, "type": "page_crop",
                        "method": "pymupdf", "dpi": 220, "px": [pix.width, pix.height],
                        "bbox_pt": [round(clip.x0, 1), round(clip.y0, 1), round(clip.x1, 1), round(clip.y1, 1)],
                        "embedded_image_candidates": page_assets[:4],
                    })
                except Exception as e:
                    result.setdefault("notes", []).append(f"page crop failed p{pno}: {e}")
        result.setdefault("tools", {})["pymupdf"] = "fitz"
    except Exception as e:
        result.setdefault("notes", []).append(f"fitz asset extraction failed: {e}")


def _bbox_lines(pdf: str, page: int):
    """Return (page_w_pt, page_h_pt, [{text,x0,y0,x1,y1}]) via `pdftotext -bbox-layout`."""
    if not which("pdftotext"):
        return None, None, []
    r = run_cmd(["pdftotext", "-bbox-layout", "-f", str(page), "-l", str(page), "-enc", "UTF-8", pdf, "-"], timeout=60)
    if r["returncode"] != 0 or "<page" not in r["stdout"]:
        return None, None, []
    xml = r["stdout"]
    m = re.search(r"<page[^>]*width=\"([0-9.]+)\"[^>]*height=\"([0-9.]+)\"", xml)
    pw = float(m.group(1)) if m else None
    ph = float(m.group(2)) if m else None
    lines = []
    for lm in re.finditer(r"<line[^>]*>(.*?)</line>", xml, re.DOTALL):
        words = []
        for wm in re.finditer(r"<word xMin=\"([0-9.]+)\" yMin=\"([0-9.]+)\" xMax=\"([0-9.]+)\" yMax=\"([0-9.]+)\">(.*?)</word>", lm.group(1), re.DOTALL):
            words.append({"x0": float(wm.group(1)), "y0": float(wm.group(2)), "x1": float(wm.group(3)),
                          "y1": float(wm.group(4)), "text": re.sub(r"<[^>]+>", "", wm.group(5))})
        if not words:
            continue
        text = " ".join(w["text"] for w in words)
        lines.append({"text": text, "x0": min(w["x0"] for w in words), "y0": min(w["y0"] for w in words),
                      "x1": max(w["x1"] for w in words), "y1": max(w["y1"] for w in words)})
    return pw, ph, lines


def _poppler_pdf_assets(pdf: str, assets_dir: str, captions: list[dict], result: dict):
    """Caption-guided crops using only Poppler + Pillow (no PyMuPDF required).

    `pdftotext -bbox-layout` gives the caption line's position in PDF points; the page is
    rasterised at 220 dpi with `pdftoppm` and cropped above (figures) or below (tables) the
    caption, so the resulting asset does not include the caption text itself.
    """
    if not which("pdftoppm") or not which("pdftotext") or not captions:
        return
    try:
        from PIL import Image
    except Exception as e:
        result.setdefault("notes", []).append(f"Pillow unavailable for poppler crops: {e}")
        return
    import tempfile
    existing = {(fa.get("page"), fa.get("kind"), str(fa.get("number"))) for fa in result.get("figure_assets", [])}
    by_page = {}
    for c in captions:
        key = (c.get("page"), c.get("kind"), str(c.get("number")))
        if key not in existing:
            by_page.setdefault(c.get("page"), []).append(c)
    if not by_page:
        return
    tmpdir = make_temp_dir("pgdeck_crop_", base=assets_dir)
    try:
        for pno in sorted(by_page, key=lambda x: x or 0)[:24]:
            if not pno or pno < 1:
                continue
            pw, ph, lines = _bbox_lines(pdf, pno)
            prefix = os.path.join(tmpdir, f"pg{pno:02d}")
            rr = run_cmd(["pdftoppm", "-png", "-r", "220", "-f", str(pno), "-l", str(pno), pdf, prefix], timeout=120)
            pngs = sorted(f for f in os.listdir(tmpdir) if f.startswith(f"pg{pno:02d}") and f.lower().endswith(".png"))
            if rr["returncode"] != 0 or not pngs:
                continue
            try:
                im = Image.open(os.path.join(tmpdir, pngs[0])).convert("RGB")
            except Exception:
                continue
            iw, ih = im.size
            sx = iw / pw if pw else iw / 612.0
            sy = ih / ph if ph else ih / 792.0
            for c in by_page[pno]:
                label = str(c.get("label", "")).split()[0].lower().rstrip(".")
                num = str(c.get("number", "")).lower()
                cap_line = None
                for ln in lines:
                    lt = ln["text"].strip().lower()
                    if num and re.search(r"(^|\s)" + re.escape(num) + r"(\b|[^\d])", lt) and (
                            label[:4] in lt or ("图" in lt and c.get("kind") != "table") or ("表" in lt and c.get("kind") == "table")):
                        cap_line = ln
                        break
                if c.get("kind") == "table":
                    if cap_line:
                        y0, y1 = min(cap_line["y1"] + 3, ih - 10), ih * 0.97
                        if y1 - y0 < ih * 0.10:
                            y0, y1 = ih * 0.12, ih * 0.97
                    else:
                        y0, y1 = ih * 0.12, ih * 0.97
                else:
                    if cap_line:
                        y0, y1 = ih * 0.035, max(cap_line["y0"] - 4, ih * 0.12)
                        if y1 - y0 < ih * 0.14:
                            y0, y1 = ih * 0.035, ih * 0.84
                    else:
                        y0, y1 = ih * 0.035, ih * 0.84
                box = (int(max(0, iw * 0.02)), int(max(0, y0)), int(min(iw, iw * 0.98)), int(min(ih, y1)))
                if box[3] - box[1] < 80 or box[2] - box[0] < 80:
                    continue
                crop = im.crop(box)
                fn = f"crop_p{pno:02d}_{c.get('kind', 'figure')}{c.get('number', '')}.png"
                fp = os.path.join(assets_dir, fn)
                crop.save(fp, "PNG")
                result.setdefault("figure_assets", []).append({
                    "page": pno, "kind": c.get("kind"), "label": c.get("label"), "number": c.get("number"),
                    "caption": c.get("text", "")[:160], "path": fp, "file": fn, "type": "page_crop",
                    "method": "poppler_bbox", "dpi": 220, "px": [crop.width, crop.height],
                    "bbox_pt": [round(box[0] / sx, 1), round(box[1] / sy, 1), round(box[2] / sx, 1), round(box[3] / sy, 1)],
                    "embedded_image_candidates": [a["path"] for a in result.get("assets", []) if a.get("page") == pno][:4],
                })
        result.setdefault("tools", {})["poppler_bbox"] = True
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


def _table_rows_from_text(pages: list[str], captions: list[dict]) -> None:
    """Attach rough tabular rows parsed from layout text after a `Table N` caption."""
    if not pages:
        return
    for c in captions:
        if c.get("kind") != "table":
            continue
        pno = c.get("page") or 1
        if pno < 1 or pno > len(pages):
            continue
        lines = pages[pno - 1].splitlines()
        start = None
        num = str(c.get("number", ""))
        for i, ln in enumerate(lines):
            if re.search(r"(?i)\bTable\s*\.?\s*" + re.escape(num) + r"\b", ln) and i >= 0:
                start = i
                break
        if start is None:
            continue
        rows, header = [], None
        for ln in lines[start:start + 40]:
            s = ln.strip()
            if not s:
                if rows:
                    break
                continue
            if re.match(r"^(Figure|Fig\.?|Table|Tab\.?|\d+\.\s+[A-Z]|[A-Z][A-Za-z ]{3,}$)", s) and rows:
                break
            cells = [x.strip() for x in re.split(r"\s{2,}|\t|\s*\|\s*", s) if x.strip()]
            if len(cells) >= 2:
                # skip caption line itself
                if header is None and re.match(r"(?i)^(Table|Tab\.?)\s*" + re.escape(num), cells[0]):
                    continue
                if header is None and len(cells) >= 2 and not any(re.search(r"\d", x) for x in cells[:2]):
                    header = cells
                else:
                    rows.append(cells)
        if rows or header:
            c["rows"] = rows[:30]
            if header:
                c["header"] = header[:12]
            c["_rows_heuristic"] = True


def _extract_pdf_assets(pdf: str, page_count: int | None, assets_dir: str, pages_dir: str,
                        captions: list[dict], work: dict):
    """Extract embedded images and page renders with poppler; supplement with PyMuPDF (crops)."""
    result = {"assets": [], "page_renders": [], "figure_assets": [], "tools": {}}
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
    # PyMuPDF supplement: embedded images if missing, caption-guided crops at 220 dpi
    _fitz_pdf_assets(pdf, assets_dir, pages_dir, captions, result)
    # Poppler-only caption crops: works without PyMuPDF (bbox from pdftotext -bbox-layout)
    try:
        _poppler_pdf_assets(pdf, assets_dir, captions, result)
    except Exception as e:
        result.setdefault("notes", []).append(f"poppler bbox crops failed: {e}")
    return result


def _ocr_pdf_pages(pdf: str, page_count: int | None, max_pages: int = 8):
    """OCR rasterised pages with tesseract when no text layer exists (best effort).

    Returns {"pages": [str], "confidence": float|None, "low_confidence_pages": [int], "languages": [...]}.
    """
    if not which("tesseract") or not which("pdftoppm"):
        return None
    tmp = make_temp_dir("pgdeck_ocr_")
    try:
        lang_arg = "eng+chi_sim"
        avail_langs = []
        try:
            lr = run_cmd(["tesseract", "--list-langs"], timeout=30)
            avail = set((lr.get("stdout") or "").split() + (lr.get("stderr") or "").split())
            avail_langs = sorted(a for a in avail if a.isalpha() and a != "osd")
            if "chi_sim" not in avail:
                lang_arg = "eng" if "eng" in avail else (avail_langs[:1] or ["eng"])[0]
        except Exception:
            lang_arg = "eng"
        pages = []
        confs = []
        low_pages = []
        n = min(page_count or 1, max_pages)
        for p in range(1, n + 1):
            prefix = os.path.join(tmp, f"p{p:02d}")
            run_cmd(["pdftoppm", "-png", "-r", "150", "-f", str(p), "-l", str(p), pdf, prefix], timeout=90)
            pngs = sorted(f for f in os.listdir(tmp) if f.startswith(f"p{p:02d}") and f.endswith(".png"))
            if not pngs:
                pages.append("")
                continue
            png = os.path.join(tmp, pngs[0])
            r = run_cmd(["tesseract", png, "stdout", "-l", lang_arg], timeout=120)
            pages.append(r["stdout"] if r["returncode"] == 0 else "")
            # confidence via TSV (mean over words with conf >= 0); failures are non-fatal
            try:
                rt = run_cmd(["tesseract", png, "stdout", "-l", lang_arg, "tsv"], timeout=120)
                if rt["returncode"] == 0:
                    vals = []
                    for line in (rt.get("stdout") or "").splitlines()[1:]:
                        cols = line.split("\t")
                        if len(cols) >= 12 and cols[11].strip():
                            try:
                                c = float(cols[10])
                                if c >= 0:
                                    vals.append(c)
                            except Exception:
                                pass
                    if vals:
                        mean_c = sum(vals) / len(vals)
                        confs.append(mean_c)
                        if mean_c < 60:
                            low_pages.append(p)
            except Exception:
                pass
        return {
            "pages": pages,
            "confidence": round(sum(confs) / len(confs), 1) if confs else None,
            "low_confidence_pages": low_pages,
            "languages": [lang_arg],
            "max_pages": n,
        }
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def _read_xlsx(path: str):
    """Read an xlsx workbook into [{name, rows}] with openpyxl or raw XML fallback."""
    try:
        import openpyxl  # type: ignore
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        out = []
        for ws in wb.worksheets[:6]:
            rows = []
            for row in ws.iter_rows(values_only=True):
                vals = ["" if v is None else str(v) for v in row]
                if any(v.strip() for v in vals):
                    rows.append(vals)
                if len(rows) >= 100:
                    break
            sheets_rows = list(rows)
            # openpyxl read_only may expose merged ranges; fill non-anchor cells from the top-left
            # value so tables keep repeated labels instead of empty cells.
            try:
                if getattr(ws, "merged_cells", None) and not getattr(ws, "read_only", False):
                    for rng in list(ws.merged_cells.ranges)[:200]:
                        min_col, min_row, max_col, max_row = rng.min_col, rng.min_row, rng.max_col, rng.max_row
                        v = ws.cell(min_row, min_col).value
                        if v is None:
                            continue
                        for rr in range(min_row, min(max_row, min_row + 100)):
                            for cc in range(min_col, min(max_col, min_col + 50)):
                                if len(sheets_rows) > rr - 1 and len(sheets_rows[rr - 1]) >= cc:
                                    if not str(sheets_rows[rr - 1][cc - 1]).strip():
                                        sheets_rows[rr - 1][cc - 1] = str(v)
            except Exception:
                pass
            out.append({"name": ws.title, "rows": sheets_rows})
        return out
    except Exception:
        pass
    try:
        with zipfile.ZipFile(path) as z:
            shared = []
            if "xl/sharedStrings.xml" in z.namelist():
                root = ooxml.etree.fromstring(z.read("xl/sharedStrings.xml"))
                ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
                for si in root.findall("m:si", ns):
                    shared.append("".join(t.text or "" for t in si.findall(".//m:t", ns)))
            sheets = []
            wb = ooxml.etree.fromstring(z.read("xl/workbook.xml"))
            ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
            names = [s.get("name") for s in wb.findall(".//m:sheet", ns)]
            sheet_files = sorted(n for n in z.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml$", n))
            for si, sf in enumerate(sheet_files[:6]):
                root = ooxml.etree.fromstring(z.read(sf))
                rows = []
                for row in root.findall(".//m:row", ns)[:100]:
                    vals = []
                    for c in row.findall("m:c", ns):
                        v = c.find("m:v", ns)
                        val = v.text if v is not None else ""
                        if c.get("t") == "s" and val and val.isdigit() and int(val) < len(shared):
                            val = shared[int(val)]
                        elif c.get("t") == "inlineStr":
                            val = "".join(t.text or "" for t in c.findall(".//m:t", ns))
                        vals.append(val or "")
                    if any(x.strip() for x in vals):
                        rows.append(vals)
                sheets.append({"name": names[si] if si < len(names) else sf, "rows": rows})
            return sheets
    except Exception:
        return []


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
                parts = []
                body = root.find("w:body", ns)
                if body is not None:
                    for child in body:
                        tag = child.tag.split("}")[-1]
                        if tag == "p":
                            txt = "".join(t.text or "" for t in child.findall(".//w:t", ns)).strip()
                            if txt:
                                pstyle = child.find("w:pPr/w:pStyle", ns)
                                style = pstyle.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val", "") if pstyle is not None else ""
                                parts.append(("## " if "Heading" in style or "heading" in style else "") + txt)
                        elif tag == "tbl":
                            parts.append("")
                            for row in child.findall("w:tr", ns):
                                cells = []
                                for cell in row.findall("w:tc", ns):
                                    cells.append(" ".join("".join(t.text or "" for t in p.findall(".//w:t", ns)) for p in cell.findall("w:p", ns)).strip())
                                parts.append(" | ".join(cells))
                            parts.append("")
                if not parts:
                    parts = ["".join(t.text or "" for t in p.findall(".//w:t", ns)) for p in root.findall(".//w:p", ns)]
                return "\n".join(parts)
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
        "schema_version": "pgdeck-source/1.2",
        "extracted_at": now_iso(),
        "input_dir": os.path.abspath(input_dir),
        "files": [],
        "documents": [],
        "figures": [],
        "tables": [],
        "candidate_templates": [],
        "candidate_decks": [],
        "images": [],
        "figure_assets": [],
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
            if ext in (".pptx", ".potx", ".pptm", ".potm", ".ppt"):
                if "template" in low or "模板" in low or ext in (".potx", ".potm"):
                    manifest["candidate_templates"].append(fp)
                else:
                    manifest["candidate_decks"].append(fp)
                continue
            if ext == ".pdf":
                pages = _pdf_pages_pdftotext(fp) or _pdf_pages_fitz(fp) or _pdf_pages_pypdf(fp)
                method = "pdftotext" if pages is not None and which("pdftotext") else ("fitz" if _pdf_pages_fitz(fp) is not None else "pypdf")
                npages = _pdf_page_count(fp, pages) if pages is not None else _pdf_page_count(fp, None)
                if not pages or sum(len(p.strip()) for p in pages) < 20:
                    ocr_res = _ocr_pdf_pages(fp, npages, max_pages=8) if render_pages else None
                    ocr_pages = (ocr_res or {}).get("pages") if isinstance(ocr_res, dict) else ocr_res
                    if ocr_pages and any(p.strip() for p in ocr_pages):
                        pages = ocr_pages + [""] * max(0, (npages or len(ocr_pages)) - len(ocr_pages))
                        method = "ocr:tesseract"
                        manifest.setdefault("ocr_pages", []).append({
                            "source": rel, "pages": len(ocr_pages), "tool": "tesseract",
                            "confidence": (ocr_res or {}).get("confidence") if isinstance(ocr_res, dict) else None,
                            "low_confidence_pages": (ocr_res or {}).get("low_confidence_pages") if isinstance(ocr_res, dict) else [],
                            "languages": (ocr_res or {}).get("languages") if isinstance(ocr_res, dict) else [],
                        })
                        manifest["warnings"].append(f"PDF {rel}: no text layer; OCR used (tesseract) — verify OCR text before citing.")
                        if isinstance(ocr_res, dict) and ocr_res.get("low_confidence_pages"):
                            manifest["warnings"].append(f"PDF {rel}: OCR low confidence on page(s) {ocr_res['low_confidence_pages'][:8]}; verify numbers/text.")
                    else:
                        manifest["warnings"].append(f"PDF text extraction failed for {rel}; try OCR tool if scanned.")
                        if pages is None:
                            pages = []
                captions = detect_captions(pages)
                _table_rows_from_text(pages, captions)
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
                    for fa in assets.get("figure_assets", []):
                        fa["source"] = rel
                        manifest["figure_assets"].append(fa)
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
                _table_rows_from_text(pages, captions)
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
            if ext in (".csv", ".tsv"):
                try:
                    import csv as _csv
                    import io as _io
                    delim = "\t" if ext == ".tsv" else ","
                    raw_bytes = open(fp, "rb").read()
                    text = None
                    for enc in ("utf-8-sig", "gb18030", "big5", "latin-1"):
                        try:
                            cand = raw_bytes.decode(enc)
                            if "\ufffd" not in cand:
                                text = cand
                                break
                        except Exception:
                            continue
                    if text is None:
                        text = raw_bytes.decode("utf-8", "replace")
                    rows = [[c.strip() for c in row] for row in _csv.reader(_io.StringIO(text), delimiter=delim)]
                    rows = [r for r in rows if any(x for x in r)][:100]
                    preview = [" | ".join(r) for r in rows[:6]]
                    manifest.setdefault("tables_data", []).append({"path": fp, "rel": rel, "rows": rows, "preview": preview})
                    if rows:
                        _tno = len([t for t in manifest["tables"] if t.get("source") == rel]) + 1
                        manifest["tables"].append({
                            "source": rel, "kind": "table", "label": "CSV", "number": str(_tno), "page": 1,
                            "text": f"{os.path.basename(rel)} ({len(rows)} rows)", "rows": rows[1:40],
                            "header": rows[0][:12], "_rows_heuristic": False,
                        })
                except Exception as e:
                    manifest["warnings"].append(f"Could not read {rel}: {e}")
                continue
            if ext in (".xlsx", ".xlsm"):
                sheets = _read_xlsx(fp)
                for sh in sheets:
                    rows = sh.get("rows") or []
                    if not rows:
                        continue
                    manifest.setdefault("tables_data", []).append({"path": fp, "rel": rel, "sheet": sh.get("name"), "rows": rows[:100],
                                                                    "preview": [" | ".join(r) for r in rows[:6]]})
                    _tno = len([t for t in manifest["tables"] if t.get("source") == rel]) + 1
                    manifest["tables"].append({
                        "source": rel, "kind": "table", "label": "Sheet", "number": str(_tno), "page": 1,
                        "text": f"{os.path.basename(rel)} / {sh.get('name')} ({len(rows)} rows)",
                        "rows": rows[1:40], "header": rows[0][:12], "_rows_heuristic": False,
                    })
                continue
            # JSON/YAML other inputs are inventoried only
    # attach image candidates (embedded images / caption-guided page crops) to figure & table captions
    for c in manifest["figures"] + manifest["tables"]:
        cands = []
        for fa in manifest["figure_assets"]:
            if (fa.get("source") == c.get("source") and fa.get("page") == c.get("page")
                    and fa.get("kind") == c.get("kind")
                    and str(fa.get("number", "")).lower() == str(c.get("number", "")).lower()):
                cands.append({"path": fa["path"], "type": fa.get("type"), "px": fa.get("px")})
        if not cands:
            for im in manifest["images"]:
                if im.get("source") == c.get("source") and im.get("page") == c.get("page") and im.get("kind") != "input_image":
                    cands.append({"path": im["path"], "type": "embedded_image",
                                  "px": im.get("px") or [im.get("width"), im.get("height")]})
        if cands:
            c["image_candidates"] = cands
    for fa in manifest["figure_assets"]:
        if not any(c.get("source") == fa.get("source") and c.get("page") == fa.get("page")
                   and c.get("kind") == fa.get("kind")
                   and str(c.get("number", "")).lower() == str(fa.get("number", "")).lower()
                   for c in manifest["figures"] + manifest["tables"]):
            entry = {"source": fa.get("source"), "label": fa.get("label"), "kind": fa.get("kind"),
                     "number": fa.get("number"), "page": fa.get("page"), "text": fa.get("caption", ""),
                     "_caption_inferred": True, "image_candidates": [{"path": fa["path"], "type": fa.get("type"), "px": fa.get("px")}]}
            (manifest["tables"] if fa.get("kind") == "table" else manifest["figures"]).append(entry)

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
          f"- Documents: {len(docs)} | Figures captions: {len(manifest['figures'])} | Table captions: {len(manifest['tables'])} | Images: {len(manifest['images'])} | Figure assets (crops/embedded): {len(manifest['figure_assets'])}",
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


def extract_deck(deck_path: str, out_dir: str, render: bool = False) -> dict:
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
        complex_list = []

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
                # complex constructs that a rebuild may not reproduce faithfully
                ctype = None
                xml_l = ""
                try:
                    xml_l = ooxml.etree.tostring(shape._element, encoding="unicode")
                except Exception:
                    pass
                if st_name == "GROUP":
                    ctype = "group"
                elif st_name in ("LINE", "CONNECTOR") and not getattr(shape, "has_text_frame", False):
                    ctype = "connector"
                elif "dgm:" in xml_l or "smartArt" in xml_l or "diagram" in xml_l.lower():
                    ctype = "smartart"
                elif "oleObj" in xml_l or "OLE" in st_name:
                    ctype = "ole_object"
                elif "custGeom" in xml_l:
                    ctype = "custom_geometry"
                if ctype:
                    base["complex"] = ctype
                    complex_list.append({"name": base["name"], "type": ctype})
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
        rec["complex_shapes"] = complex_list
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

    rendered = {"requested": bool(render)}
    if render:
        try:
            from . import render as render_mod
            rr = render_mod.render_deck(deck_path, os.path.join(out_dir, "starting_deck.pdf"),
                                        os.path.join(out_dir, "starting_pages"), out_dir)
            rendered.update({"status": rr.get("status"), "pages": rr.get("pages"), "pdf": rr.get("pdf_path"),
                             "previews": rr.get("previews", {}).get("files", []),
                             "issues": rr.get("issues", [])[:6]})
            for i, s in enumerate(slides_out, start=1):
                p = os.path.join(out_dir, "starting_pages", f"slide-{i:02d}.png")
                if os.path.exists(p):
                    s["page_render"] = p
                    if i - 1 < len(plan_slides):
                        plan_slides[i - 1]["_page_render"] = p
            # per-object crops of complex shapes from the rendered page (controlled fallback)
            try:
                from PIL import Image
                sw_in = emu_to_in(sw) or 1.0
                sh_in = emu_to_in(sh) or 1.0
                for si, s in enumerate(slides_out, start=1):
                    p = s.get("page_render")
                    if not p or not os.path.exists(p):
                        continue
                    with Image.open(p) as im:
                        W, H = im.size
                        k = 0
                        for shp in s.get("shapes", []):
                            if not shp.get("complex"):
                                continue
                            k += 1
                            x0 = max(0, int(shp.get("left_in", 0) / sw_in * W))
                            y0 = max(0, int(shp.get("top_in", 0) / sh_in * H))
                            x1 = min(W, int((shp.get("left_in", 0) + shp.get("width_in", 0)) / sw_in * W))
                            y1 = min(H, int((shp.get("top_in", 0) + shp.get("height_in", 0)) / sh_in * H))
                            if x1 - x0 < 8 or y1 - y0 < 8:
                                continue
                            fn = f"complex_s{si:02d}_{k}.png"
                            fp = os.path.join(assets_dir, fn)
                            im.crop((x0, y0, x1, y1)).save(fp)
                            shp["fallback_image"] = fp
                        # mirror onto complex_shapes list for easy consumption
                        for c in s.get("complex_shapes", []):
                            for shp in s.get("shapes", []):
                                if shp.get("complex") == c.get("type") and shp.get("name") == c.get("name") and shp.get("fallback_image"):
                                    c["fallback_image"] = shp["fallback_image"]
                                    break
            except Exception as e:
                rendered["object_fallback_error"] = f"{type(e).__name__}: {e}"
        except Exception as e:
            rendered.update({"status": "error", "error": str(e)})
    else:
        rendered["hint"] = ("Re-run with --render when the starting deck contains complex shapes "
                            "(groups/SmartArt/OLE/custom geometry): PNG page renders give controlled image fallbacks.")
    complex_all = [{"slide": s["slide"], **c} for s in slides_out for c in s.get("complex_shapes", [])]
    deck_report = {
        "schema_version": "pgdeck-starting-deck/1.2",
        "deck_path": deck_path,
        "sha256": sha256_file(deck_path),
        "slide_size_in": {"width": emu_to_in(sw), "height": emu_to_in(sh)},
        "slide_count": len(slides_out),
        "complex_shapes": complex_all,
        "complex_shape_count": len(complex_all),
        "complex_fallbacks": [{"slide": c["slide"], "name": c.get("name"), "type": c.get("type"),
                               "fallback_image": c.get("fallback_image")}
                              for c in complex_all if c.get("fallback_image")],
        "rendered": rendered,
        "slides": slides_out,
    }
    plan = {
        "schema_version": "1.2",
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
          f"- Slides: {len(slides_out)} | Size: {emu_to_in(sw)}x{emu_to_in(sh)} in",
          f"- Complex shapes: {len(complex_all)}"
          + (f" ({', '.join(sorted({c['type'] for c in complex_all}))})" if complex_all else ""),
          f"- Rendered page images: {rendered.get('status') or 'not requested'}", ""]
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
        if s.get("complex_shapes"):
            md.append(f"- Complex shapes: {[c['type'] + ':' + c['name'] for c in s['complex_shapes']]}")
            fb = [c.get("name") for c in s["complex_shapes"] if c.get("fallback_image")]
            if fb:
                md.append(f"- Complex shape fallback crops: {fb}")
        if s.get("page_render"):
            md.append(f"- Page render: {s['page_render']}")
        if s["notes"]:
            md.append(f"- Notes: {s['notes'][:160].replace(chr(10), ' / ')}")
        md.append("")
    if rendered.get("requested") and rendered.get("status") not in ("ok", "warn"):
        md.append(f"> Render unavailable/failed: {rendered.get('status')} {rendered.get('error') or ''}")
        md.append("")
    with open(os.path.join(out_dir, "starting_deck.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(md) + "\n")
    return deck_report
