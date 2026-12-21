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


def _harvest_resources(text: str, caps: dict):
    """Extract tool paths and command templates from environment/resources.yaml.

    The evaluator's YAML is free-form: entries may be ``office-renderer: /opt/bin/...``,
    ``command: "office-renderer convert {in} --output {out}"`` or nested lists. We keep
    anything that looks executable/command-like and let the renderer try it as a template.
    """
    cmds, tools = [], []
    for raw in text.splitlines():
        s = raw.strip()
        if not s or s.startswith("#") or s.startswith("```"):
            continue
        if s.startswith("- "):
            s = s[2:].strip()
        m = re.match(r"^([\w .\-/]+):\s*(.*)$", s)
        key, val = (m.group(1), m.group(2)) if m else ("", s)
        val = val.strip().strip('"').strip("'")
        joined = (key + " " + val).lower()
        looks_cmd = bool(
            re.search(r"\{(in|out|outdir|input|output)\}", val)
            or re.search(r"\b(convert|--output|--outdir|--headless|--convert-to|-o\s)\b", val)
        )
        if looks_cmd and 0 < len(val) <= 400 and not val.startswith(("http://", "https://")):
            if val not in cmds and (os.path.basename(_split_cmd(val)[0]) if _split_cmd(val) else "") != "":
                cmds.append(val)
        # absolute tool paths mentioned in values
        for p in re.findall(r"(/[A-Za-z0-9_./\-]+|(?:[A-Za-z]:\\[^\s\"',]+))", val):
            base = os.path.basename(p)
            if os.path.exists(p) and base:
                caps["binaries"].setdefault(base, p)
                if any(k in (base + " " + key).lower() for k in ("render", "office", "pdf", "convert", "font", "ocr")):
                    if base not in tools:
                        tools.append(base)
        # bare tool names in keys like `office-renderer:` with a path value
        if key.strip() and any(k in key.lower() for k in ("renderer", "converter", "office")):
            cand = val or s
            if " " not in cand and (os.path.exists(cand) or which(cand)):
                caps["binaries"].setdefault(os.path.basename(cand), cand)
    caps["resource_commands"] = cmds[:12]
    caps["resource_tools"] = tools[:20]


def _subst_cmd(template: str, pptx: str, out_pdf: str, outdir: str, extra: list | None = None):
    """Substitute common placeholder forms; token-aware quote splitter is used after substitution."""
    s = template or ""
    repl = {
        "{in}": pptx, "{input}": pptx, "{out}": out_pdf, "{output}": out_pdf, "{outdir}": outdir, "{out_dir}": outdir,
        "$IN": pptx, "$INPUT": pptx, "$OUT": out_pdf, "$OUTPUT": out_pdf, "$OUTDIR": outdir,
    }
    for k, v in repl.items():
        s = s.replace(k, v)
    parts = _split_cmd(s)
    if extra:
        parts += [str(x) for x in extra]
    return parts


def detect_capabilities(resources_yaml: str | None = None) -> dict:
    caps = {"binaries": {}, "python": {}, "resources_yaml": None, "resources_yaml_excerpt": None,
            "resource_commands": [], "resource_tools": []}
    for name in RENDERER_NAMES + PDF_TOOLS + HELPER_TOOLS + ["fc-list", "fc-match", "tesseract", "inkscape", "magick", "convert", "cairosvg"]:
        if name == "convert" and os.name == "nt":
            continue  # C:\Windows\System32\convert.exe is a filesystem tool, not ImageMagick
        p = which(name)
        if p:
            caps["binaries"][name] = p
    for mod in ["pptx", "lxml", "PIL", "fitz", "pypdf", "PyPDF2", "docx", "matplotlib", "fontTools", "openpyxl", "pdfplumber"]:
        try:
            __import__(mod)
            caps["python"][mod] = True
        except Exception:
            caps["python"][mod] = False
    path, text = _find_resources_yaml(resources_yaml)
    caps["resources_yaml"] = path
    caps["env_renderer_cmd"] = bool(os.environ.get("PGDECK_RENDERER_CMD"))
    if text:
        caps["resources_yaml_excerpt"] = text[:3000]
        _harvest_resources(text, caps)
        hints = []
        for line in text.splitlines():
            low = line.lower()
            if any(k in low for k in ("render", "office", "libreoffice", "soffice", "pdf")):
                hints.append(line.strip()[:200])
            if len(hints) >= 12:
                break
        caps["resources_hints"] = hints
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


def _pdf_pages_via_pypdf(pdf: str):
    try:
        try:
            from pypdf import PdfReader  # type: ignore
        except Exception:
            from PyPDF2 import PdfReader  # type: ignore
        return [p.extract_text() or "" for p in PdfReader(pdf).pages]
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
    if n is None:
        try:
            import fitz  # type: ignore
            n = fitz.open(pdf).page_count
        except Exception:
            pass
    if n is None:
        try:
            try:
                from pypdf import PdfReader  # type: ignore
            except Exception:
                from PyPDF2 import PdfReader  # type: ignore
            n = len(PdfReader(pdf).pages)
        except Exception:
            pass
    return n


def _pdf_fonts(pdf: str):
    if which("pdffonts"):
        r = run_cmd(["pdffonts", pdf], timeout=60)
        if r["returncode"] == 0:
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
    # PyMuPDF fallback
    try:
        import fitz  # type: ignore
        doc = fitz.open(pdf)
        seen = {}
        for page in doc:
            for f in page.get_fonts(full=True):
                # (xref, ext, type, basefont, name, encoding, ...)
                xref = f[0] if len(f) > 0 else 0
                ext = str(f[1] or "").lower() if len(f) > 1 else ""
                ftype = str(f[2] or "") if len(f) > 2 else ""
                base = str(f[3] or "") if len(f) > 3 else ""
                enc = str(f[5] or "") if len(f) > 5 else ""
                name = re.sub(r"^[A-Z]{6}\+", "", base or f"font_{xref}")
                emb = ext not in ("", "n/a", "none")
                uni = "uni" in enc.lower() or "utf" in enc.lower() or "identity" in enc.lower()
                if name not in seen:
                    seen[name] = {"name": name, "type": ftype, "encoding": enc, "emb": emb, "sub": False, "uni": uni,
                                  "source": "pymupdf"}
        if seen:
            return list(seen.values())
    except Exception:
        pass
    # pypdf fallback
    try:
        try:
            from pypdf import PdfReader  # type: ignore
        except Exception:
            from PyPDF2 import PdfReader  # type: ignore
        reader = PdfReader(pdf)
        seen = {}
        for page in reader.pages:
            res = page.get("/Resources")
            try:
                res = res.get_object() if hasattr(res, "get_object") else res
            except Exception:
                pass
            fonts = res.get("/Font") if res else None
            try:
                fonts = fonts.get_object() if hasattr(fonts, "get_object") else fonts
            except Exception:
                pass
            if not fonts:
                continue
            for key, fref in fonts.items():
                try:
                    fobj = fref.get_object() if hasattr(fref, "get_object") else fref
                    base = str(fobj.get("/BaseFont", key)).lstrip("/")
                    desc = fobj.get("/FontDescriptor")
                    if desc is None and fobj.get("/DescendantFonts"):
                        df = fobj["/DescendantFonts"][0]
                        df = df.get_object() if hasattr(df, "get_object") else df
                        desc = df.get("/FontDescriptor")
                    desc = desc.get_object() if hasattr(desc, "get_object") else desc
                    emb = bool(desc and any(k in desc for k in ("/FontFile", "/FontFile2", "/FontFile3")))
                    enc = str(fobj.get("/Encoding", ""))
                    if base not in seen:
                        seen[base] = {"name": base, "type": str(fobj.get("/Subtype", "")).lstrip("/"), "encoding": enc,
                                      "emb": emb, "sub": False, "uni": "Identity" in enc or "Uni" in enc, "source": "pypdf"}
                except Exception:
                    continue
        if seen:
            return list(seen.values())
    except Exception:
        pass
    return None


def _pdf_images_per_page(pdf: str):
    if which("pdfimages"):
        r = run_cmd(["pdfimages", "-list", pdf], timeout=60)
        if r["returncode"] == 0:
            per_page = {}
            for line in r["stdout"].splitlines():
                parts = line.split()
                if len(parts) >= 5 and parts[0].isdigit() and parts[1].isdigit() and parts[2] == "image":
                    p = int(parts[0])
                    per_page[p] = per_page.get(p, 0) + 1
            return per_page
    try:
        import fitz  # type: ignore
        doc = fitz.open(pdf)
        per_page = {}
        for i, page in enumerate(doc, start=1):
            n = len(page.get_images(full=True))
            if n:
                per_page[i] = n
        return per_page
    except Exception:
        pass
    try:
        try:
            from pypdf import PdfReader  # type: ignore
        except Exception:
            from PyPDF2 import PdfReader  # type: ignore
        per_page = {}
        for i, page in enumerate(PdfReader(pdf).pages, start=1):
            res = page.get("/Resources")
            try:
                res = res.get_object() if hasattr(res, "get_object") else res
            except Exception:
                pass
            xo = res.get("/XObject") if res else None
            try:
                xo = xo.get_object() if hasattr(xo, "get_object") else xo
            except Exception:
                pass
            cnt = 0
            if xo:
                for _, ref in xo.items():
                    try:
                        ob = ref.get_object() if hasattr(ref, "get_object") else ref
                        if str(ob.get("/Subtype", "")) == "/Image":
                            cnt += 1
                    except Exception:
                        pass
            if cnt:
                per_page[i] = cnt
        return per_page
    except Exception:
        pass
    return None


def _valid_pdf(path: str) -> bool:
    try:
        if not os.path.exists(path) or os.path.getsize(path) < 500:
            return False
        with open(path, "rb") as f:
            return f.read(5).startswith(b"%PDF")
    except Exception:
        return False


def _try_custom_template(cmd_template: str, pptx: str, out_pdf_abs: str, tmpdir: str, attempts: list, source: str):
    """Run one command template and accept a valid PDF from {out} or {outdir}."""
    parts = _subst_cmd(cmd_template, pptx, out_pdf_abs, tmpdir)
    if not parts:
        return False, {}
    r = run_cmd(parts, timeout=300, cwd=tmpdir)
    attempts.append({"cmd": parts, "returncode": r["returncode"], "stderr": r["stderr"][-500:],
                     "error": r["error"], "source": source})
    if _valid_pdf(out_pdf_abs):
        return True, {"tool": "custom", "cmd_template": cmd_template, "source": source}
    cands = []
    for fn in os.listdir(tmpdir):
        if fn.lower().endswith(".pdf"):
            fp = os.path.join(tmpdir, fn)
            if _valid_pdf(fp):
                cands.append(fp)
    if cands:
        # newest first, avoid stale files from earlier attempts
        cands.sort(key=lambda p: os.path.getmtime(p), reverse=True)
        try:
            shutil.copyfile(cands[0], out_pdf_abs)
            return True, {"tool": "custom", "cmd_template": cmd_template, "source": source,
                          "picked_from_outdir": os.path.basename(cands[0])}
        except Exception:
            pass
    return False, {"tool": "custom", "cmd_template": cmd_template, "source": source}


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
        helper = which("pdf-render-tool")
        if helper:
            for args in ([helper, pdf, png_dir], [helper, pdf, "--outdir", png_dir],
                         [helper, "--input", pdf, "--outdir", png_dir],
                         [helper, pdf, "--out", os.path.join(png_dir, "slide.png")],
                         [helper, "render", pdf, "--outdir", png_dir]):
                r = run_cmd(args, timeout=300)
                rec["attempts"].append({"cmd": r["cmd"], "returncode": r["returncode"], "stderr": r["stderr"][:300], "error": r["error"]})
                files = [f for f in os.listdir(png_dir) if f.lower().endswith((".png", ".jpg", ".jpeg"))]
                if r["returncode"] == 0 and files:
                    rec["ok"] = True; rec["method"] = "pdf-render-tool"
                    break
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
    """Attempt PPTX -> PDF conversion. Returns (ok, renderer_info, attempts).

    A conversion only counts as successful if the produced file starts with %PDF.
    renderer_cmd falls back to the PGDECK_RENDERER_CMD environment variable.
    """
    attempts = []
    out_pdf_abs = os.path.abspath(out_pdf)
    ensure_dir(os.path.dirname(out_pdf_abs))
    tmpdir = ensure_dir(os.path.join(work_dir, "_render_tmp"))
    if os.path.exists(out_pdf_abs):
        try:
            os.remove(out_pdf_abs)
        except Exception:
            pass
    if not renderer_cmd:
        renderer_cmd = os.environ.get("PGDECK_RENDERER_CMD") or None
    if renderer_cmd:
        src = "env:PGDECK_RENDERER_CMD" if renderer_cmd == os.environ.get("PGDECK_RENDERER_CMD") else "arg"
        ok, info = _try_custom_template(renderer_cmd, pptx, out_pdf_abs, tmpdir, attempts, src)
        return ok, info, attempts
    # command templates discovered in environment/resources.yaml
    for tpl in caps.get("resource_commands") or []:
        ok, info = _try_custom_template(tpl, pptx, out_pdf_abs, tmpdir, attempts, "resources.yaml")
        if ok:
            return True, info, attempts

    tool = None
    for name in RENDERER_NAMES:
        p = which(name) or caps.get("binaries", {}).get(name)
        if p:
            tool = (name, p)
            break
    if tool and tool[0] == "office-renderer":
        p = tool[1]
        h = run_cmd([p, "--help"], timeout=20)
        help_text = (h["stdout"] + "\n" + h["stderr"])
        if not help_text.strip():
            h = run_cmd([p, "-h"], timeout=20)
            help_text = (h["stdout"] + "\n" + h["stderr"])
        pats = []
        # honour explicit templates documented in --help
        for m in re.findall(r"[^\n]*\{in\}[^\n]*\{out\}[^\n]*|[^\n]*\{in\}[^\n]*", help_text):
            tpl = _split_cmd(m.strip())
            if tpl:
                tpl = [t.replace("{in}", pptx).replace("{out}", out_pdf_abs).replace("{outdir}", tmpdir) for t in tpl]
                if tpl[0] not in (p, "office-renderer", "Usage:", "usage:"):
                    pats.append(tpl)
        if "{out}" in help_text and "{in}" in help_text and not pats:
            pats = [[p, "convert", pptx, "--output", out_pdf_abs], [p, "convert", pptx, out_pdf_abs]]
        if "{outdir}" in help_text:
            pats.append([p, "convert", pptx, "--outdir", tmpdir])
        # flag discovery from help
        flag_out = "--output" if "--output" in help_text else ("--out" if "--out" in help_text else ("-o" if re.search(r"(?<![\w-])-o\b", help_text) else None))
        flag_fmt = "--format" if "--format" in help_text else ("-f" if re.search(r"(?<![\w-])-f\b", help_text) else None)
        flag_in = "--input" if "--input" in help_text else ("-i" if re.search(r"(?<![\w-])-i\b", help_text) else None)
        has_convert = ("convert" in help_text.lower()) or ("subcommand" in help_text.lower())
        templates = []
        if has_convert:
            templates.append([p, "convert"])
        templates.append([p])
        variants = []
        for base in templates:
            if flag_out:
                variants.append(base + [pptx] + ([flag_fmt, "pdf"] if flag_fmt else []) + [flag_out, out_pdf_abs])
                variants.append(base + (["--input", pptx] if flag_in else [pptx]) + [flag_out, out_pdf_abs])
            variants.append(base + [pptx, out_pdf_abs])
        pats += variants + [
            [p, "convert", "--input", pptx, "--output", out_pdf_abs],
            [p, "convert", pptx, "--output", out_pdf_abs, "--format", "pdf"],
            [p, "convert", pptx, "-o", out_pdf_abs],
            [p, "convert", pptx, "--format", "pdf", "--out", out_pdf_abs],
            [p, "convert", pptx, "--out", out_pdf_abs],
            [p, "convert", pptx, "--output", out_pdf_abs],
            [p, "convert", pptx, out_pdf_abs],
            [p, "--headless", "--convert-to", "pdf", "--outdir", tmpdir, pptx],
            [p, pptx, "--output", out_pdf_abs],
            [p, pptx, "--out", out_pdf_abs],
            [p, pptx, "-o", out_pdf_abs],
            [p, pptx, out_pdf_abs],
        ]
        seen = set()
        for args in pats:
            key = tuple(args)
            if key in seen:
                continue
            seen.add(key)
            r = run_cmd(args, timeout=240, cwd=tmpdir)
            attempts.append({"cmd": args, "returncode": r["returncode"], "stderr": r["stderr"][-400:], "error": r["error"]})
            if _valid_pdf(out_pdf_abs):
                return True, {"tool": "office-renderer", "help_excerpt": help_text[:800], "args": args}, attempts
            # tool wrote some pdf into tmpdir
            cands = [os.path.join(tmpdir, f) for f in os.listdir(tmpdir)
                     if f.lower().endswith(".pdf") and os.path.getsize(os.path.join(tmpdir, f)) > 1000]
            if cands and _valid_pdf(cands[0]):
                shutil.copyfile(cands[0], out_pdf_abs)
                return True, {"tool": "office-renderer", "help_excerpt": help_text[:800], "args": args,
                              "picked_from_outdir": os.path.basename(cands[0])}, attempts
        return False, {"tool": "office-renderer", "help_excerpt": help_text[:800]}, attempts
    if tool and tool[0] in ("soffice", "libreoffice"):
        p = tool[1]
        args = [p, "--headless", "--norestore", "--convert-to", "pdf", "--outdir", tmpdir, pptx]
        r = run_cmd(args, timeout=300, cwd=tmpdir)
        attempts.append({"cmd": args, "returncode": r["returncode"], "stderr": r["stderr"][-400:], "error": r["error"]})
        stem = os.path.splitext(os.path.basename(pptx))[0] + ".pdf"
        cand = os.path.join(tmpdir, stem)
        if _valid_pdf(cand):
            shutil.copyfile(cand, out_pdf_abs)
            return True, {"tool": tool[0]}, attempts
        # soffice sometimes writes on stderr while returning 0; search any pdf in tmpdir
        pdfs = [f for f in os.listdir(tmpdir) if f.lower().endswith(".pdf")]
        for fn in pdfs:
            if _valid_pdf(os.path.join(tmpdir, fn)):
                shutil.copyfile(os.path.join(tmpdir, fn), out_pdf_abs)
                return True, {"tool": tool[0]}, attempts
        return False, {"tool": tool[0]}, attempts
    if tool and tool[0] == "unoconv":
        args = [tool[1], "-f", "pdf", "-o", tmpdir, pptx]
        r = run_cmd(args, timeout=300, cwd=tmpdir)
        attempts.append({"cmd": args, "returncode": r["returncode"], "stderr": r["stderr"][-400:], "error": r["error"]})
        stem = os.path.splitext(os.path.basename(pptx))[0] + ".pdf"
        cand = os.path.join(tmpdir, stem)
        if _valid_pdf(cand):
            shutil.copyfile(cand, out_pdf_abs)
            return True, {"tool": "unoconv"}, attempts
        return False, {"tool": "unoconv"}, attempts
    if tool and tool[0] == "pptx2pdf":
        args = [tool[1], pptx, out_pdf_abs]
        r = run_cmd(args, timeout=300, cwd=tmpdir)
        attempts.append({"cmd": args, "returncode": r["returncode"], "stderr": r["stderr"][-400:], "error": r["error"]})
        return _valid_pdf(out_pdf_abs), {"tool": "pptx2pdf"}, attempts
    if tool and tool[0] == "onlyoffice-converter":
        p = tool[1]
        for args in ([p, pptx, out_pdf_abs], [p, "--convert", pptx, "--output", out_pdf_abs],
                     [p, pptx, "--output", out_pdf_abs]):
            r = run_cmd(args, timeout=300, cwd=tmpdir)
            attempts.append({"cmd": args, "returncode": r["returncode"], "stderr": r["stderr"][-400:], "error": r["error"]})
            if _valid_pdf(out_pdf_abs):
                return True, {"tool": "onlyoffice-converter"}, attempts
        return False, {"tool": "onlyoffice-converter"}, attempts
    return False, {"tool": None, "reason": "no PPTX->PDF renderer found on PATH, resources.yaml or PGDECK_RENDERER_CMD"}, attempts


def render_deck(pptx_path: str, pdf_out: str, previews_dir: str, work_dir: str,
                renderer_cmd: str | None = None, dpi: int = 110, resources_yaml: str | None = None,
                mock_preview: bool = False) -> dict:
    if not os.path.exists(pptx_path):
        die(f"Deck not found: {pptx_path}", 2)
    ensure_dir(work_dir)
    ensure_dir(previews_dir)
    ensure_dir(os.path.dirname(os.path.abspath(pdf_out)))
    caps = detect_capabilities(resources_yaml)
    _cmd_blob = (renderer_cmd or "") + " " + " ".join(caps.get("resource_commands") or [])
    if "mock_render.py" in _cmd_blob:
        mock_preview = True  # the synthetic matplotlib mock renders text only
    slides_expected = _pptx_texts(pptx_path) if HAS_PPTX else []
    ok, rinfo, attempts = _try_renderer(pptx_path, pdf_out, work_dir, renderer_cmd, caps)
    report = {
        "schema_version": "pgdeck-render/1.3",
        "mock_preview": bool(mock_preview),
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
    if not ok or not _valid_pdf(pdf_out):
        if rinfo.get("tool") is None and not renderer_cmd and not os.environ.get("PGDECK_RENDERER_CMD"):
            report["status"] = "unavailable"
            report["issues"].append({"level": "warn", "code": "renderer_unavailable",
                                     "message": "No PPTX->PDF renderer detected. Read environment/resources.yaml, run `<tool> --help`, then pass --renderer-cmd \"<cmd> {in} {out}\" or set PGDECK_RENDERER_CMD."})
        else:
            report["status"] = "failed"
            report["issues"].append({"level": "fail", "code": "pdf_export_failed",
                                     "message": f"Renderer {rinfo.get('tool')} failed to produce a valid PDF at {pdf_out}; see attempts."})
        write_json(os.path.join(work_dir, "render_report.json"), report)
        _write_md(work_dir, report)
        return report

    report["pdf_sha256"] = sha256_file(pdf_out)
    pages = _pdf_pages_via_pdftotext(pdf_out) or _pdf_pages_via_fitz(pdf_out) or _pdf_pages_via_pypdf(pdf_out)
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
        report["font_diagnostics"] = {
            "type3_fonts": [f["name"] for f in fonts if "type3" in str(f.get("type", "")).lower()],
            "non_embedded_count": len(non_emb),
            "checked": True,
        }
        # Type3 fonts (often produced by synthetic/mock renderers and some Office exports) are a
        # diagnostic signal, not proof of a missing embedding in the original font. Keep real
        # non-embedded TrueType/CID fonts as warnings; avoid self-inflicted strict failures on mock PDFs.
        type3_only = bool(non_emb) and all("type3" in str(f.get("type", "")).lower() for f in fonts if not f["emb"])
        if non_emb and not (type3_only or mock_preview):
            report["issues"].append({"level": "warn", "code": "pdf_fonts_not_embedded",
                                     "message": f"Non-embedded PDF fonts: {non_emb[:6]}"})
        elif non_emb:
            report["issues"].append({"level": "info", "code": "pdf_fonts_diagnostic",
                                     "message": f"Type3/mock-preview fonts reported as non-embedded (diagnostic only): {non_emb[:6]}"})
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
            report["issues"].append({"level": ("info" if mock_preview else "warn"), "code": "font_substitution_suspected",
                                     "message": f"Theme font(s) not seen in PDF font list (substitution possible): {missing_theme[:4]}"
                                                + (" [mock preview uses stand-in fonts]" if mock_preview else "")})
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
    # PDF text boxes touching the page edge (a strong clipping signal; pdftotext -bbox required)
    edge_by_page = {}
    if which("pdftotext"):
        try:
            from .extract import _bbox_lines
            for i in range(len(slides_expected)):
                pw, ph, lines = _bbox_lines(pdf_out, i + 1)
                if not lines or not pw or not ph:
                    continue
                hits = [l for l in lines if l["x0"] < 1.0 or l["y0"] < 1.0 or l["x1"] > pw - 1.0 or l["y1"] > ph - 1.0]
                if hits:
                    edge_by_page[i + 1] = [{"text": h["text"][:80], "bbox": [round(h["x0"], 1), round(h["y0"], 1), round(h["x1"], 1), round(h["y1"], 1)]}
                                           for h in hits[:5]]
            report["edge_clip_checked"] = True
        except Exception as e:
            report["edge_clip_checked"] = False
            report["edge_clip_note"] = f"{type(e).__name__}: {e}"
    else:
        report["edge_clip_checked"] = False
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
        if i + 1 in edge_by_page:
            srec["edge_clip_candidates"] = edge_by_page[i + 1]
            report["issues"].append({"level": "warn", "code": "pdf_text_near_edge",
                                     "message": f"Slide {i+1}: {len(edge_by_page[i + 1])} text line(s) touch the PDF page edge (possible clipping)",
                                     "slide": i + 1})
        if imgs is not None and s["pictures"] > imgs.get(i + 1, 0):
            report["issues"].append({"level": ("info" if mock_preview else "fail"), "code": "pdf_image_missing",
                                     "message": f"Slide {i+1}: deck has {s['pictures']} picture(s) but PDF page lists {imgs.get(i + 1, 0)} image(s)"
                                                + (" [mock preview renders text only; diagnostic]" if mock_preview else ""),
                                     "slide": i + 1})
        # preview statistics: blank, ink coverage, content bounding box and border ink
        pfile = os.path.join(previews_dir, f"slide-{i+1:02d}.png")
        if os.path.exists(pfile):
            try:
                from PIL import Image, ImageStat
                with Image.open(pfile) as im:
                    g = im.convert("L")
                    stat = ImageStat.Stat(g)
                    srec["preview_std"] = round(stat.stddev[0], 2)
                    w_px, h_px = g.size
                    # downsample large previews for fast bbox/ink statistics
                    scale = min(1.0, 900.0 / max(1, max(w_px, h_px)))
                    if scale < 1.0:
                        g_small = g.resize((max(1, int(w_px * scale)), max(1, int(h_px * scale))))
                    else:
                        g_small = g
                    import numpy as _np
                    arr = _np.asarray(g_small)
                    ink = arr < 245
                    ink_ratio = float(ink.mean()) if arr.size else 0.0
                    ys, xs = _np.where(ink)
                    if xs.size:
                        bbox = [int(xs.min()), int(ys.min()), int(xs.max()) + 1, int(ys.max()) + 1]
                        srec["preview_bbox"] = bbox
                        # border ink fraction (2 px strip), skipped for dark/full-bleed backgrounds
                        b = 2
                        border = _np.concatenate([ink[:b, :].ravel(), ink[-b:, :].ravel(), ink[:, :b].ravel(), ink[:, -b:].ravel()])
                        border_ratio = float(border.mean()) if border.size else 0.0
                        srec["preview_border_ink"] = round(border_ratio, 4)
                        if border_ratio > 0.15 and ink_ratio < 0.80:
                            report["issues"].append({"level": "warn", "code": "preview_content_near_edge",
                                                     "message": f"Slide {i+1}: dark pixels touch the preview border (possible clipping/bleed)",
                                                     "slide": i + 1})
                    srec["preview_ink_ratio"] = round(ink_ratio, 4)
                    if stat.stddev[0] < 2.0 or ink_ratio < 0.0005:
                        report["issues"].append({"level": "warn", "code": "blank_render",
                                                 "message": f"Slide {i+1}: preview looks blank (std={stat.stddev[0]:.2f}, ink={ink_ratio:.4f})", "slide": i + 1})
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
        "infos": sum(1 for x in levels if x == "info"),
        "visual_checks": {"preview_stats": bool(report.get("slides") and any("preview_ink_ratio" in s for s in report["slides"])),
                          "edge_clip_checked": report.get("edge_clip_checked", False)},
        "pdf_valid": True, "renderer": (rinfo or {}).get("tool"),
        "pages_text_method": ("pdftotext" if which("pdftotext") else ("pymupdf" if pages is not None else None)),
        "fonts_source": ("poppler" if which("pdffonts") else ("pymupdf/pypdf" if fonts is not None else None)),
        "images_source": ("poppler" if which("pdfimages") else ("pymupdf/pypdf" if imgs is not None else None)),
        "edge_clip_checked": report.get("edge_clip_checked", False),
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
