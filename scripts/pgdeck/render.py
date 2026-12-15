"""Export pptx -> pdf -> png and verify the rendered output against the deck."""
from __future__ import annotations

import os
import re
import shlex
import shutil
import tempfile
from collections import Counter
from typing import Any

from . import ooxml
from .util import (die, ensure_dir, now_iso, read_json, run_cmd, sha256_file, which, write_json)

try:
    from pptx import Presentation
    HAS_PPTX = True
except Exception as _e:  # pragma: no cover
    HAS_PPTX = False
    _PPTX_ERR = str(_e)

RENDERER_NAMES = ["office-renderer", "soffice", "libreoffice", "unoconv", "pptx2pdf", "onlyoffice-converter"]
PDF_TOOLS = ["pdftoppm", "pdftocairo", "pdftotext", "pdfinfo", "pdffonts", "pdfimages"]
HELPER_TOOLS = ["pdf-render-tool", "pdf-text-tool", "font-discovery", "ocr-tool", "latex-compiler", "browser-automation"]


def _find_resources_yaml(explicit=None):
    cands = []
    if explicit:
        cands.append(explicit)
    cands += [
        os.path.join(os.getcwd(), "environment", "resources.yaml"),
        "/input/environment/resources.yaml", "/app/environment/resources.yaml", "/environment/resources.yaml",
        "/input/resources.yaml", "/app/resources.yaml",
    ]
    for c in cands:
        if c and os.path.exists(c):
            try:
                return c, open(c, "r", encoding="utf-8", errors="replace").read()
            except Exception:
                pass
    return None, None


def detect_capabilities(resources_yaml: str | None = None) -> dict:
    caps = {"binaries": {}, "python": {}, "resources_yaml": None, "resources_yaml_excerpt": None}
    for name in RENDERER_NAMES + PDF_TOOLS + HELPER_TOOLS + ["fc-list", "fc-match"]:
        p = which(name)
        if p:
            caps["binaries"][name] = p
    for mod in ["pptx", "lxml", "PIL", "fitz", "pypdf", "PyPDF2", "docx", "matplotlib", "fontTools"]:
        try:
            __import__(mod)
            caps["python"][mod] = True
        except Exception:
            caps["python"][mod] = False
    path, text = _find_resources_yaml(resources_yaml)
    caps["resources_yaml"] = path
    if text:
        caps["resources_yaml_excerpt"] = text[:3000]
        # harvest any absolute executable paths mentioned in the yaml
        for m in re.findall(r"(/[A-Za-z0-9_./\-]+|(?:[A-Za-z]:\\[^\s\"']+))", text):
            base = os.path.basename(m)
            if base and (base in RENDERER_NAMES or base in PDF_TOOLS or "render" in base.lower() or "office" in base.lower()):
                if os.path.exists(m):
                    caps["binaries"].setdefault(base, m)
    return caps


def _pptx_texts(pptx_path: str):
    if not HAS_PPTX:
        die(f"python-pptx is required for render verification: {_PPTX_ERR}", 3)
    prs = Presentation(pptx_path)
    out = []
    for slide in prs.slides:
        texts = []
        pics = 0
        for sh in slide.shapes:
            try:
                if sh.has_text_frame and sh.text_frame.text.strip():
                    texts.append(sh.text_frame.text)
            except Exception:
                pass
            try:
                if sh.has_table and sh.has_table:
                    for row in sh.table.rows:
                        for c in row.cells:
                            if c.text.strip():
                                texts.append(c.text)
            except Exception:
                pass
            try:
                if sh.has_chart and sh.has_chart:
                    ch = sh.chart
                    if ch.has_title:
                        texts.append(ch.chart_title.text_frame.text)
                    try:
                        for plot in ch.plots:
                            texts.append(" ".join(str(c) for c in plot.categories))
                            for s in plot.series:
                                texts.append(str(s.name))
                    except Exception:
                        pass
            except Exception:
                pass
            try:
                if hasattr(sh, "image"):
                    pics += 1
            except Exception:
                pass
        out.append({"slide": len(out) + 1, "text": "\n".join(texts), "pictures": pics})
    return out


def _norm_chars(s: str) -> str:
    return re.sub(r"[^0-9a-z\u4e00-\u9fff]+", "", (s or "").lower())


def _char_coverage(expected: str, rendered: str) -> float:
    e = Counter(_norm_chars(expected))
    r = Counter(_norm_chars(rendered))
    tot = sum(e.values())
    if tot == 0:
        return 1.0
    matched = sum(min(v, r.get(k, 0)) for k, v in e.items())
    return round(matched / tot, 4)


def _pdf_pages_via_pdftotext(pdf: str):
    if not which("pdftotext"):
        return None
    r = run_cmd(["pdftotext", "-layout", "-enc", "UTF-8", pdf, "-"], timeout=120)
    if r["returncode"] != 0:
        return None
    pages = r["stdout"].split("\f")
    if pages and not pages[-1].strip():
        pages = pages[:-1]
    return pages


def _pdf_pages_via_fitz(pdf: str):
    try:
        import fitz  # type: ignore
        doc = fitz.open(pdf)
        return [p.get_text("text") or "" for p in doc]
    except Exception:
        return None


def _pdf_info(pdf: str, pages):
    n = None
    if which("pdfinfo"):
        r = run_cmd(["pdfinfo", pdf], timeout=30)
        if r["returncode"] == 0:
            m = re.search(r"Pages:\s+(\d+)", r["stdout"])
            if m:
                n = int(m.group(1))
    if n is None and pages is not None:
        n = len(pages)
    return n


def _pdf_fonts(pdf: str):
    if not which("pdffonts"):
        return None
    r = run_cmd(["pdffonts", pdf], timeout=60)
    if r["returncode"] != 0:
        return None
    fonts = []
    started = False
    for line in r["stdout"].splitlines():
        if line.startswith("---") or line.startswith(" name"):
            started = True if line.startswith("---") else started
            continue
        if not started or not line.strip():
            continue
        parts = re.split(r"\s{2,}", line.strip())
        if len(parts) >= 6:
            fonts.append({"name": parts[0], "type": parts[1], "encoding": parts[2], "emb": parts[3].lower() == "yes",
                          "sub": parts[4].lower() == "yes", "uni": parts[5].lower() == "yes"})
        else:
            tokens = line.split()
            if len(tokens) >= 5:
                fonts.append({"name": tokens[0], "type": " ".join(tokens[1:-4]), "encoding": "",
                              "emb": "yes" in [t.lower() for t in tokens], "sub": False, "uni": False})
    return fonts


def _pdf_images_per_page(pdf: str):
    if not which("pdfimages"):
        return None
    r = run_cmd(["pdfimages", "-list", pdf], timeout=60)
    if r["returncode"] != 0:
        return None
    per_page = {}
    for line in r["stdout"].splitlines():
        parts = line.split()
        if len(parts) >= 5 and parts[0].isdigit() and parts[1].isdigit() and parts[2] == "image":
            p = int(parts[0])
            per_page[p] = per_page.get(p, 0) + 1
    return per_page


def render_pdf_to_png(pdf: str, png_dir: str, dpi: int = 110):
    ensure_dir(png_dir)
    for f in os.listdir(png_dir):
        if f.lower().endswith(".png"):
            try:
                os.remove(os.path.join(png_dir, f))
            except Exception:
                pass
    rec = {"ok": False, "method": None, "attempts": []}
    if which("pdftoppm"):
        prefix = os.path.join(png_dir, "slide")
        r = run_cmd(["pdftoppm", "-png", "-r", str(dpi), pdf, prefix], timeout=300)
        rec["attempts"].append({"cmd": r["cmd"], "returncode": r["returncode"], "stderr": r["stderr"][:400], "error": r["error"]})
        files = sorted([f for f in os.listdir(png_dir) if f.lower().endswith(".png")],
                       key=lambda x: int(re.findall(r"(\d+)", x)[-1]) if re.findall(r"(\d+)", x) else 0)
        if r["returncode"] == 0 and files:
            rec["ok"] = True; rec["method"] = "pdftoppm"
    if not rec["ok"] and which("pdftocairo"):
        prefix = os.path.join(png_dir, "slide")
        r = run_cmd(["pdftocairo", "-png", "-r", str(dpi), pdf, prefix], timeout=300)
        rec["attempts"].append({"cmd": r["cmd"], "returncode": r["returncode"], "stderr": r["stderr"][:400], "error": r["error"]})
        files = sorted([f for f in os.listdir(png_dir) if f.lower().endswith(".png")])
        if r["returncode"] == 0 and files:
            rec["ok"] = True; rec["method"] = "pdftocairo"
    if not rec["ok"]:
        try:
            import fitz  # type: ignore
            doc = fitz.open(pdf)
            files = []
            for i, page in enumerate(doc, start=1):
                pix = page.get_pixmap(dpi=dpi)
                fn = os.path.join(png_dir, f"slide-{i}.png")
                pix.save(fn)
                files.append(os.path.basename(fn))
            if files:
                rec["ok"] = True; rec["method"] = "pymupdf"
        except Exception as e:
            rec["attempts"].append({"method": "pymupdf", "error": str(e)})
    files = sorted([f for f in os.listdir(png_dir) if f.lower().endswith(".png")],
                   key=lambda x: int(re.findall(r"(\d+)", x)[-1]) if re.findall(r"(\d+)", x) else 0)
    # normalise names to slide-01.png ...
    renamed = []
    for i, fn in enumerate(files, start=1):
        target = f"slide-{i:02d}.png"
        src = os.path.join(png_dir, fn)
        dst = os.path.join(png_dir, target)
        if os.path.abspath(src) != os.path.abspath(dst):
            try:
                os.replace(src, dst)
            except Exception:
                shutil.copyfile(src, dst)
        renamed.append(target)
    rec["files"] = renamed
    rec["count"] = len(renamed)
    return rec


def _split_cmd(cmd_str: str):
    """Quote-aware splitter that preserves Windows backslashes (unlike shlex posix=True)."""
    parts, buf, quote = [], [], None
    i = 0
    s = cmd_str or ""
    while i < len(s):
        ch = s[i]
        if quote:
            if ch == quote:
                quote = None
            else:
                buf.append(ch)
        else:
            if ch in ("'", '"'):
                quote = ch
            elif ch.isspace():
                if buf:
                    parts.append("".join(buf)); buf = []
            else:
                buf.append(ch)
        i += 1
    if buf:
        parts.append("".join(buf))
    return parts


def _try_renderer(pptx: str, out_pdf: str, work_dir: str, renderer_cmd: str | None, caps: dict):
    """Attempt PPTX -> PDF conversion. Returns (ok, renderer_info, attempts)."""
    attempts = []
    out_pdf_abs = os.path.abspath(out_pdf)
    ensure_dir(os.path.dirname(out_pdf_abs))
    tmpdir = ensure_dir(os.path.join(work_dir, "_render_tmp"))
    if os.path.exists(out_pdf_abs):
        try:
            os.remove(out_pdf_abs)
        except Exception:
            pass
    if renderer_cmd:
        parts = [p.replace("{in}", pptx).replace("{out}", out_pdf_abs).replace("{outdir}", tmpdir)
                 for p in _split_cmd(renderer_cmd)]
        r = run_cmd(parts, timeout=300, cwd=tmpdir)
        attempts.append({"cmd": parts, "returncode": r["returncode"], "stderr": r["stderr"][-500:], "error": r["error"]})
        if os.path.exists(out_pdf_abs):
            return True, {"tool": "custom", "cmd_template": renderer_cmd}, attempts
        return False, {"tool": "custom", "cmd_template": renderer_cmd}, attempts

    tool = None
    for name in RENDERER_NAMES:
        p = which(name) or caps.get("binaries", {}).get(name)
        if p:
            tool = (name, p)
            break
    # CLI helper named office-renderer (unknown argument convention): probe help then common forms
    if tool and tool[0] == "office-renderer":
        p = tool[1]
        h = run_cmd([p, "--help"], timeout=20)
        help_text = (h["stdout"] + "\n" + h["stderr"])
        pats = []
        if "{out}" in help_text and "{in}" in help_text:
            pats = [[p, "convert", "{in}", "--output", "{out}"], [p, "convert", "{in}", "{out}"]]
        pats += [
            [p, "convert", pptx, "--out", out_pdf_abs],
            [p, "convert", pptx, "--output", out_pdf_abs],
            [p, "convert", pptx, out_pdf_abs],
            [p, pptx, "--output", out_pdf_abs],
            [p, pptx, "--out", out_pdf_abs],
            [p, pptx, out_pdf_abs],
        ]
        for args in pats:
            r = run_cmd(args, timeout=240, cwd=tmpdir)
            attempts.append({"cmd": args, "returncode": r["returncode"], "stderr": r["stderr"][-400:], "error": r["error"]})
            if os.path.exists(out_pdf_abs) and os.path.getsize(out_pdf_abs) > 1000:
                return True, {"tool": "office-renderer", "help_excerpt": help_text[:600]}, attempts
        return False, {"tool": "office-renderer", "help_excerpt": help_text[:600]}, attempts
    if tool and tool[0] in ("soffice", "libreoffice"):
        p = tool[1]
        args = [p, "--headless", "--norestore", "--convert-to", "pdf", "--outdir", tmpdir, pptx]
        r = run_cmd(args, timeout=300, cwd=tmpdir)
        attempts.append({"cmd": args, "returncode": r["returncode"], "stderr": r["stderr"][-400:], "error": r["error"]})
        stem = os.path.splitext(os.path.basename(pptx))[0] + ".pdf"
        cand = os.path.join(tmpdir, stem)
        if os.path.exists(cand) and os.path.getsize(cand) > 1000:
            shutil.copyfile(cand, out_pdf_abs)
            return True, {"tool": tool[0]}, attempts
        # soffice sometimes writes on stderr while returning 0; search any pdf in tmpdir
        pdfs = [f for f in os.listdir(tmpdir) if f.lower().endswith(".pdf")]
        if pdfs:
            shutil.copyfile(os.path.join(tmpdir, pdfs[0]), out_pdf_abs)
            return True, {"tool": tool[0]}, attempts
        return False, {"tool": tool[0]}, attempts
    if tool and tool[0] == "unoconv":
        args = [tool[1], "-f", "pdf", "-o", tmpdir, pptx]
        r = run_cmd(args, timeout=300, cwd=tmpdir)
        attempts.append({"cmd": args, "returncode": r["returncode"], "stderr": r["stderr"][-400:], "error": r["error"]})
        stem = os.path.splitext(os.path.basename(pptx))[0] + ".pdf"
        cand = os.path.join(tmpdir, stem)
        if os.path.exists(cand):
            shutil.copyfile(cand, out_pdf_abs)
            return True, {"tool": "unoconv"}, attempts
        return False, {"tool": "unoconv"}, attempts
    if tool and tool[0] == "pptx2pdf":
        args = [tool[1], pptx, out_pdf_abs]
        r = run_cmd(args, timeout=300, cwd=tmpdir)
        attempts.append({"cmd": args, "returncode": r["returncode"], "stderr": r["stderr"][-400:], "error": r["error"]})
        return os.path.exists(out_pdf_abs), {"tool": "pptx2pdf"}, attempts
    return False, {"tool": None, "reason": "no PPTX->PDF renderer found on PATH or in resources.yaml"}, attempts


def render_deck(pptx_path: str, pdf_out: str, previews_dir: str, work_dir: str,
                renderer_cmd: str | None = None, dpi: int = 110, resources_yaml: str | None = None) -> dict:
    if not os.path.exists(pptx_path):
        die(f"Deck not found: {pptx_path}", 2)
    ensure_dir(work_dir)
    ensure_dir(previews_dir)
    ensure_dir(os.path.dirname(os.path.abspath(pdf_out)))
    caps = detect_capabilities(resources_yaml)
    slides_expected = _pptx_texts(pptx_path) if HAS_PPTX else []
    ok, rinfo, attempts = _try_renderer(pptx_path, pdf_out, work_dir, renderer_cmd, caps)
    report = {
        "schema_version": "pgdeck-render/1.0",
        "rendered_at": now_iso(),
        "deck_path": os.path.abspath(pptx_path),
        "deck_sha256": sha256_file(pptx_path),
        "pdf_path": os.path.abspath(pdf_out),
        "pdf_sha256": None,
        "status": "failed",
        "renderer": rinfo,
        "attempts": attempts,
        "preview_dpi": dpi,
        "previews_dir": os.path.abspath(previews_dir),
        "capabilities": caps,
        "pages": None,
        "slide_count": len(slides_expected) or None,
        "page_count_match": None,
        "fonts": None,
        "non_embedded_fonts": [],
        "images_per_page": None,
        "slides": [],
        "issues": [],
    }
    if not ok or not os.path.exists(pdf_out):
        if rinfo.get("tool") is None and not renderer_cmd:
            report["status"] = "unavailable"
            report["issues"].append({"level": "warn", "code": "renderer_unavailable",
                                     "message": "No PPTX->PDF renderer detected. Read environment/resources.yaml, run `<tool> --help`, then pass --renderer-cmd \"<cmd> {in} {out}\"."})
        else:
            report["status"] = "failed"
            report["issues"].append({"level": "fail", "code": "pdf_export_failed",
                                     "message": f"Renderer {rinfo.get('tool')} failed to produce {pdf_out}; see attempts."})
        write_json(os.path.join(work_dir, "render_report.json"), report)
        _write_md(work_dir, report)
        return report

    report["pdf_sha256"] = sha256_file(pdf_out)
    pages = _pdf_pages_via_pdftotext(pdf_out) or _pdf_pages_via_fitz(pdf_out)
    npages = _pdf_info(pdf_out, pages)
    report["pages"] = npages
    report["page_count_match"] = (npages == len(slides_expected)) if (npages is not None and slides_expected) else None
    if report["page_count_match"] is False:
        report["issues"].append({"level": "fail", "code": "page_count_mismatch",
                                 "message": f"PDF pages {npages} != deck slides {len(slides_expected)}"})
    # previews
    png = render_pdf_to_png(pdf_out, previews_dir, dpi=dpi)
    report["previews"] = {"ok": png["ok"], "method": png["method"], "count": png["count"], "files": png["files"], "attempts": png["attempts"]}
    if not png["ok"]:
        report["issues"].append({"level": "warn", "code": "png_preview_failed",
                                 "message": "PDF was produced but PNG preview rendering failed."})
    # fonts
    fonts = _pdf_fonts(pdf_out)
    report["fonts"] = fonts
    if fonts is not None:
        non_emb = [f["name"] for f in fonts if not f["emb"]]
        report["non_embedded_fonts"] = non_emb
        if non_emb:
            report["issues"].append({"level": "warn", "code": "pdf_fonts_not_embedded",
                                     "message": f"Non-embedded PDF fonts: {non_emb[:6]}"})
        # theme fonts present?
        tpl = ooxml.inspect_template(pptx_path)
        theme = tpl.get("theme") or {}
        tnames = []
        for w in ("major", "minor"):
            for k in ("latin", "ea"):
                v = (theme.get("fonts", {}).get(w, {}) or {}).get(k)
                if v:
                    tnames.append(v)
        font_blob = " ".join(f["name"] for f in fonts).lower()
        missing_theme = [t for t in tnames if re.sub(r"[^a-z0-9]", "", t.lower()) not in re.sub(r"[^a-z0-9]", "", font_blob)]
        report["theme_fonts"] = tnames
        report["theme_fonts_not_matched_in_pdf"] = missing_theme
        if missing_theme:
            report["issues"].append({"level": "warn", "code": "font_substitution_suspected",
                                     "message": f"Theme font(s) not seen in PDF font list (substitution possible): {missing_theme[:4]}"})
        # CJK text present but no CJK font rendered?
        has_cjk = any(re.search(r"[\u4e00-\u9fff]", s["text"]) for s in slides_expected)
        if has_cjk:
            cjk_hint = re.compile(r"noto|cjk|yahei|simsun|song|hei|han|pingfang|wqy|wenquanyi|kai|ming|gothic|arialunicode|source", re.I)
            if not any(cjk_hint.search(f["name"]) or f["uni"] for f in fonts):
                report["issues"].append({"level": "fail", "code": "cjk_font_missing_in_pdf",
                                         "message": "CJK text exists but no CJK-capable/Unicode PDF font detected."})
    # image counts per page
    imgs = _pdf_images_per_page(pdf_out)
    report["images_per_page"] = imgs
    # per-slide comparison
    for i, s in enumerate(slides_expected):
        pg_text = pages[i] if pages is not None and i < len(pages) else ""
        cov = _char_coverage(s["text"], pg_text) if pages is not None else None
        srec = {"slide": i + 1, "text_coverage": cov, "pictures_expected": s["pictures"],
                "pdf_images": (imgs.get(i + 1, 0) if imgs is not None else None)}
        if cov is not None:
            if cov < 0.65:
                report["issues"].append({"level": "fail", "code": "pdf_text_mismatch",
                                         "message": f"Slide {i+1}: rendered text coverage {cov:.2f} < 0.65", "slide": i + 1})
            elif cov < 0.85:
                report["issues"].append({"level": "warn", "code": "pdf_text_partial",
                                         "message": f"Slide {i+1}: rendered text coverage {cov:.2f} < 0.85", "slide": i + 1})
            if "\ufffd" in pg_text:
                report["issues"].append({"level": "warn", "code": "pdf_replacement_char",
                                         "message": f"Slide {i+1}: PDF text contains U+FFFD replacement characters", "slide": i + 1})
        if imgs is not None and s["pictures"] > imgs.get(i + 1, 0):
            report["issues"].append({"level": "fail", "code": "pdf_image_missing",
                                     "message": f"Slide {i+1}: deck has {s['pictures']} picture(s) but PDF page lists {imgs.get(i + 1, 0)} image(s)",
                                     "slide": i + 1})
        # blank preview check
        pfile = os.path.join(previews_dir, f"slide-{i+1:02d}.png")
        if os.path.exists(pfile):
            try:
                from PIL import Image, ImageStat
                with Image.open(pfile) as im:
                    stat = ImageStat.Stat(im.convert("L"))
                    srec["preview_std"] = round(stat.stddev[0], 2)
                    if stat.stddev[0] < 2.0:
                        report["issues"].append({"level": "warn", "code": "blank_render",
                                                 "message": f"Slide {i+1}: preview looks blank (std={stat.stddev[0]:.2f})", "slide": i + 1})
            except Exception:
                pass
        report["slides"].append(srec)
    # overall status
    levels = [x["level"] for x in report["issues"]]
    report["status"] = "fail" if "fail" in levels else ("warn" if "warn" in levels else "ok")
    # summary metrics
    covs = [s["text_coverage"] for s in report["slides"] if s["text_coverage"] is not None]
    report["summary"] = {
        "status": report["status"], "pages": npages, "page_count_match": report["page_count_match"],
        "min_text_coverage": min(covs) if covs else None, "mean_text_coverage": round(sum(covs) / len(covs), 4) if covs else None,
        "preview_count": png["count"], "fails": sum(1 for x in levels if x == "fail"), "warns": sum(1 for x in levels if x == "warn"),
    }
    write_json(os.path.join(work_dir, "render_report.json"), report)
    _write_md(work_dir, report)
    return report


def _write_md(work_dir: str, report: dict):
    md = ["# Render report", "",
          f"- Deck: `{report['deck_path']}`",
          f"- Status: **{report['status'].upper()}** | renderer: {report['renderer']}",
          f"- PDF: `{report['pdf_path']}` (pages: {report['pages']}, match: {report['page_count_match']})",
          f"- Previews: {report.get('previews', {}).get('count', 0)} PNG(s) in `{report['previews_dir']}`",
          ""]
    if report.get("summary"):
        md.append(f"- Summary: {report['summary']}")
        md.append("")
    s = report.get("summary") or {}
    md.append(f"- Min text coverage: {s.get('min_text_coverage')} | mean: {s.get('mean_text_coverage')}")
    if report.get("non_embedded_fonts"):
        md.append(f"- Non-embedded fonts: {report['non_embedded_fonts']}")
    if report.get("theme_fonts_not_matched_in_pdf"):
        md.append(f"- Theme fonts not matched in PDF: {report['theme_fonts_not_matched_in_pdf']}")
    md.append("")
    if report["issues"]:
        md.append("## Issues")
        md.append("")
        md.append("| Level | Slide | Code | Message |")
        md.append("|---|---|---|---|")
        for i in report["issues"]:
            md.append(f"| {i['level'].upper()} | {i.get('slide', '-')} | {i['code']} | {str(i['message']).replace('|', '\\|')} |")
        md.append("")
    md.append("## Per-slide rendered checks")
    md.append("")
    md.append("| Slide | text coverage | pictures expected | pdf images | preview std |")
    md.append("|---|---|---|---|---|")
    for sl in report.get("slides", []):
        md.append(f"| {sl['slide']} | {sl.get('text_coverage')} | {sl.get('pictures_expected')} | {sl.get('pdf_images')} | {sl.get('preview_std', '-')} |")
    with open(os.path.join(work_dir, "render_report.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(md) + "\n")
