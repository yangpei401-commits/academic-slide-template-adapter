"""Font discovery, text measurement and fit estimation.

Works with Pillow + real font files when available; falls back to a conservative
character-width heuristic otherwise. Used by build (fit ladder) and audit.
"""
from __future__ import annotations

import os
import re
import sys
import unicodedata

try:
    from PIL import ImageFont
except Exception:  # pragma: no cover
    ImageFont = None

SCALE = 4
_FONT_CACHE = {}
_FAMILY_CACHE = {}
_FILENAME_HINTS = {
    "msyhbd": "Microsoft YaHei", "msyh": "Microsoft YaHei", "msyhl": "Microsoft YaHei Light",
    "simsun": "SimSun", "nsimsun": "NSimSun", "simhei": "SimHei", "simkai": "KaiTi", "simfang": "FangSong",
    "dengb": "DengXian", "deng": "DengXian", "arialbd": "Arial", "ariali": "Arial", "arial": "Arial",
    "timesbd": "Times New Roman", "timesi": "Times New Roman", "times": "Times New Roman",
    "calibrib": "Calibri", "calibri": "Calibri", "cambria": "Cambria", "consola": "Consolas",
    "segoeui": "Segoe UI", "georgia": "Georgia", "verdana": "Verdana", "tahoma": "Tahoma",
}


def _hint_family(path: str) -> str:
    stem = re.sub(r"[^a-z0-9]+", "", os.path.splitext(os.path.basename(path))[0].lower())
    for k in sorted(_FILENAME_HINTS, key=len, reverse=True):
        if stem == k or stem.startswith(k):
            return _FILENAME_HINTS[k]
    return ""


def _read_font_family(path: str) -> str:
    """Resolve a font file's family name (filename hints first, then fontTools name table)."""
    if not path:
        return ""
    if path in _FAMILY_CACHE:
        return _FAMILY_CACHE[path]
    fam = _hint_family(path)
    if not fam:
        try:
            from fontTools.ttLib import TTFont  # type: ignore
            f = TTFont(path, fontNumber=0, lazy=True)
            fam = f["name"].getDebugName(1) or ""
            f.close()
        except Exception:
            fam = ""
    _FAMILY_CACHE[path] = fam
    return fam


def is_cjk(ch: str) -> bool:
    o = ord(ch)
    return (
        0x1100 <= o <= 0x11FF or 0x2E80 <= o <= 0xA4CF or 0xAC00 <= o <= 0xD7AF
        or 0xF900 <= o <= 0xFAFF or 0xFE30 <= o <= 0xFE4F or 0xFF00 <= o <= 0xFF60
        or 0xFFE0 <= o <= 0xFFE6 or 0x20000 <= o <= 0x3FFFD or 0x3000 <= o <= 0x303F
    )


def _norm_name(s: str) -> str:
    return re.sub(r"[^a-z0-9\u4e00-\u9fff]+", "", (s or "").lower())


def default_font_dirs():
    dirs = []
    if sys.platform.startswith("win"):
        dirs += [r"C:\Windows\Fonts", os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "Windows", "Fonts")]
    elif sys.platform == "darwin":
        dirs += ["/System/Library/Fonts", "/Library/Fonts", os.path.expanduser("~/Library/Fonts")]
    else:
        dirs += ["/usr/share/fonts", "/usr/local/share/fonts", os.path.expanduser("~/.fonts"), os.path.expanduser("~/.local/share/fonts")]
    return [d for d in dirs if d and os.path.isdir(d)]


class FontIndex:
    """Lazy index of local font files. Optional family names via fc-list/fontTools."""

    def __init__(self, extra_dirs=None, use_fc_list=True):
        self.entries = []  # (path, norm_stem, family_norm)
        self.dirs = list(default_font_dirs()) + list(extra_dirs or [])
        self._built = False
        self.use_fc_list = use_fc_list

    def _add(self, path, family=None):
        stem = os.path.splitext(os.path.basename(path))[0]
        hint = family or _hint_family(path)
        self.entries.append({"path": path, "stem": _norm_name(stem), "family": _norm_name(hint or stem),
                             "family_parsed": bool(hint)})

    def build(self, max_fonts=3000):
        if self._built:
            return self
        self._built = True
        if self.use_fc_list:
            try:
                import subprocess
                p = subprocess.run(["fc-list", ":", "file", "family"], stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=10)
                if p.returncode == 0:
                    for line in p.stdout.decode("utf-8", "replace").splitlines():
                        if ":" not in line:
                            continue
                        path, rest = line.split(":", 1)
                        family = rest.split(":")[0].strip()
                        if path.lower().endswith((".ttf", ".otf", ".ttc")) and os.path.exists(path.strip()):
                            self._add(path.strip(), family.split(",")[0].strip())
                            if len(self.entries) >= max_fonts:
                                return self
            except Exception:
                pass
        for d in self.dirs:
            base_depth = d.rstrip("/\\").count(os.sep)
            for root, dirs, files in os.walk(d):
                if root.count(os.sep) - base_depth > 4:
                    dirs[:] = []
                    continue
                for fn in files:
                    if fn.lower().endswith((".ttf", ".otf", ".ttc")):
                        self._add(os.path.join(root, fn))
                        if len(self.entries) >= max_fonts:
                            return self
        return self

    def _fc_match(self, name, bold=False):
        """Ask fontconfig for an exact family match (Linux runtime with many fonts)."""
        if not getattr(self, "use_fc_list", True):
            return None
        try:
            import subprocess
            pattern = f"{name}:style={'Bold' if bold else 'Regular'}"
            p = subprocess.run(["fc-match", "-f", "%{file}", pattern], stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=8)
            if p.returncode == 0:
                path = p.stdout.decode("utf-8", "replace").strip()
                if path and os.path.exists(path) and path.lower().endswith((".ttf", ".otf", ".ttc")):
                    return path
        except Exception:
            pass
        return None

    def find(self, names, bold=False):
        """Return best matching font path for candidate family names (ordered)."""
        self.build()
        if not names:
            return None
        for name in names:
            if not name:
                continue
            nn = _norm_name(name)
            if not nn:
                continue
            best = None
            best_score = -1
            for e in self.entries:
                if not e["stem"] and not e["family"]:
                    continue
                if nn in e["family"] or nn in e["stem"]:
                    score = 100 + (20 if e["family"] == nn else 0) + (10 if nn == e["stem"] else 0)
                elif e["family"] and len(e["family"]) > 4 and e["family"] in nn:
                    score = 60
                else:
                    continue
                is_bold = ("bold" in e["stem"]) or ("black" in e["stem"]) or ("heavy" in e["stem"])
                is_italic = ("italic" in e["stem"]) or ("oblique" in e["stem"])
                if bold and is_bold:
                    score += 15
                if not bold and not is_bold:
                    score += 5
                if is_italic:
                    score -= 8
                if score > best_score:
                    best_score, best = score, e["path"]
            if best:
                return best
            # family names unknown from filenames (e.g. Linux fonts without fc-list): parse lazily
            tried = 0
            for e in self.entries:
                if e.get("family_parsed"):
                    continue
                tried += 1
                if tried > 800:
                    break
                fam = _read_font_family(e["path"])
                if fam:
                    e["family"] = _norm_name(fam)
                    e["family_parsed"] = True
                    if nn in e["family"]:
                        best = e["path"]
                        break
            if best:
                return best
            fc = self._fc_match(name, bold=bold)
            if fc:
                self._add(fc, family=name)
                return fc
        return None

    def has_family(self, name):
        return bool(self.find([name]))


def _load_pil_font(path, px_size):
    if ImageFont is None or not path:
        return None
    key = (path, px_size)
    if key in _FONT_CACHE:
        return _FONT_CACHE[key]
    font = None
    try:
        font = ImageFont.truetype(path, px_size)
    except Exception:
        try:
            font = ImageFont.truetype(path, px_size, index=0)
        except Exception:
            font = None
    _FONT_CACHE[key] = font
    return font


def _heuristic_char_em(ch: str) -> float:
    if ch == " ":
        return 0.28
    if ch == "\t":
        return 1.0
    if is_cjk(ch):
        return 1.0
    if ch.isdigit():
        return 0.56
    if "A" <= ch <= "Z":
        return 0.66
    if "a" <= ch <= "z":
        return 0.53
    if ch in ".,;:'\"!|`":
        return 0.28
    if ch in "-–—()[]/":
        return 0.36
    return 0.58


def style_paths(theme_latin, theme_ea, index: FontIndex | None = None, bold=False):
    """Resolve theme family names to actual font file paths."""
    idx = index or FontIndex()
    latin_candidates = [theme_latin] if theme_latin else []
    latin_candidates += ["DejaVu Sans", "Liberation Sans", "Arial", "Noto Sans", "Noto Sans CJK SC", "Microsoft YaHei", "SimSun"]
    ea_candidates = [theme_ea] if theme_ea else []
    ea_candidates += ["Noto Sans CJK SC", "Source Han Sans SC", "Noto Sans SC", "Microsoft YaHei", "SimSun", "PingFang SC", "WenQuanYi Micro Hei", "Noto Sans CJK JP", "DejaVu Sans"]
    latin = idx.find(latin_candidates, bold=bold)
    ea = idx.find(ea_candidates, bold=bold)
    return latin, ea


def _measure_run(text: str, size_pt: float, path: str | None, bold: bool, fallback_ea: bool):
    if not text:
        return 0.0
    pil_font = _load_pil_font(path, max(1, int(round(size_pt * SCALE)))) if path else None
    if pil_font is not None:
        try:
            w = pil_font.getlength(text) / SCALE
            return w
        except Exception:
            pass
    w = 0.0
    for ch in text:
        em = _heuristic_char_em(ch)
        if fallback_ea and is_cjk(ch):
            em = 1.0
        w += em * size_pt
    if bold:
        w *= 1.03
    return w


def line_height_pt(size_pt: float, latin_path=None, ea_path=None):
    hs = []
    for p in (latin_path, ea_path):
        f = _load_pil_font(p, max(1, int(round(size_pt * SCALE)))) if p else None
        if f is not None:
            try:
                asc, desc = f.getmetrics()
                hs.append((asc + desc) / SCALE)
            except Exception:
                pass
    if hs:
        return round(max(max(hs), size_pt * 1.05), 2)
    return round(size_pt * 1.22, 2)


def measure_text(text: str, size_pt: float, latin_path=None, ea_path=None, bold=False):
    """Width in points; CJK characters use the East-Asian font path, others the Latin path."""
    total = 0.0
    if not text:
        return 0.0
    use_ea = ea_path or latin_path
    buf = []
    buf_cjk = None
    for ch in text:
        c = is_cjk(ch)
        if buf_cjk is None:
            buf_cjk = c
        if c != buf_cjk:
            run = "".join(buf)
            total += _measure_run(run, size_pt, use_ea if buf_cjk else latin_path, bold, buf_cjk)
            buf, buf_cjk = [], c
        buf.append(ch)
    if buf:
        total += _measure_run("".join(buf), size_pt, use_ea if buf_cjk else latin_path, bold, buf_cjk)
    return total


# Basic CJK kinsoku sets: closing punctuation may not start a line; opening punctuation may not end one.
_CJK_NO_START = "，。、；：！？）》」』】〕〉…—％‰℃,.;:!?%)]}"
_CJK_NO_END = "（《「『【〔〈“‘([{"


def _tokenize(text: str):
    """Breakable tokens: CJK chars with basic kinsoku binding; Latin words with trailing spaces.

    Closing CJK punctuation is attached to the preceding token and opening punctuation to the
    following character, so wrap_text does not place punctuation at the start/end of a line.
    Latin words keep hyphens/slashes inside the token (hard-broken only if wider than the box).
    """
    tokens = []
    i = 0
    n = len(text)
    while i < n:
        ch = text[i]
        if ch == "\n":
            tokens.append("\n")
            i += 1
        elif is_cjk(ch):
            if ch in _CJK_NO_START and tokens and tokens[-1] != "\n":
                tokens[-1] += ch
                i += 1
            elif ch in _CJK_NO_END and i + 1 < n and text[i + 1] != "\n":
                tokens.append(ch + text[i + 1])
                i += 2
            else:
                tokens.append(ch)
                i += 1
        elif ch.isspace():
            j = i
            while j < n and text[j].isspace() and text[j] != "\n":
                j += 1
            tokens.append(text[i:j])
            i = j
        else:
            j = i
            while j < n and not text[j].isspace() and not is_cjk(text[j]) and text[j] != "\n":
                j += 1
            tokens.append(text[i:j])
            i = j
    return tokens


def wrap_text(text: str, max_width_pt: float, size_pt: float, latin_path=None, ea_path=None, bold=False):
    """Greedy wrap with hard breaks for over-long tokens. Returns list of lines."""
    lines = []
    for raw_line in (text or "").split("\n"):
        if raw_line == "":
            lines.append("")
            continue
        cur = ""
        cur_w = 0.0
        for tok in _tokenize(raw_line):
            if tok == "\n":
                lines.append(cur.rstrip())
                cur, cur_w = "", 0.0
                continue
            tw = measure_text(tok, size_pt, latin_path, ea_path, bold)
            if cur_w + tw <= max_width_pt or (not cur.strip() and tw <= max_width_pt):
                cur += tok
                cur_w += tw
                continue
            if cur.strip():
                lines.append(cur.rstrip())
                cur, cur_w = "", 0.0
                if tok.isspace():
                    continue
                tw = measure_text(tok, size_pt, latin_path, ea_path, bold)
            if tw <= max_width_pt:
                cur, cur_w = tok, tw
            else:
                # hard-break an over-wide token character by character
                for ch in tok:
                    cw = measure_text(ch, size_pt, latin_path, ea_path, bold)
                    if cur and cur_w + cw > max_width_pt:
                        lines.append(cur)
                        cur, cur_w = "", 0.0
                    cur += ch
                    cur_w += cw
        lines.append(cur.rstrip())
    return lines


def estimate_paragraphs(paras, box_width_pt, box_height_pt, insets=None, latin_path=None, ea_path=None):
    """Estimate required height for paragraphs inside a text frame.

    paras: list of dicts {text, size_pt, bold?, level?, space_before_pt?, space_after_pt?,
            line_spacing? (multiplier), indent_pt?}
    insets: dict {l,t,r,b} in points (default 7.2/3.6/7.2/3.6 = 0.1in/0.05in)
    """
    ins = {"l": 7.2, "t": 3.6, "r": 7.2, "b": 3.6}
    if insets:
        ins.update({k: float(v) for k, v in insets.items() if k in ins and v is not None})
    avail_w = max(1.0, box_width_pt - ins["l"] - ins["r"])
    avail_h = max(1.0, box_height_pt - ins["t"] - ins["b"])
    total_h = 0.0
    line_count = 0
    details = []
    for p in paras:
        size = float(p.get("size_pt") or 18)
        level = int(p.get("level") or 0)
        bold = bool(p.get("bold"))
        indent = p.get("indent_pt")
        if indent is None:
            indent = level * 18.0 + (14.0 if level > 0 else 0.0)
        w = max(8.0, avail_w - indent)
        lines = wrap_text(p.get("text", ""), w, size, latin_path, ea_path, bold)
        lh = line_height_pt(size, latin_path, ea_path)
        ls = float(p.get("line_spacing") or 1.0)
        sb = float(p.get("space_before_pt") or 0.0)
        sa = float(p.get("space_after_pt") or 0.0)
        ph = len(lines) * lh * ls + sb + sa
        total_h += ph
        line_count += len(lines)
        details.append({"lines": len(lines), "height_pt": round(ph, 2), "size_pt": size, "preview": (p.get("text", "")[:40])})
    return {
        "required_pt": round(total_h, 2),
        "available_pt": round(avail_h, 2),
        "overflow_ratio": round(total_h / avail_h, 4) if avail_h > 0 else 99.0,
        "line_count": line_count,
        "details": details,
        "insets_pt": ins,
    }


_GLYPH_CACHE = {}


def glyph_coverage(text: str, font_paths: list[str | None]):
    """Check which non-ASCII characters are missing from the given font file(s).

    Uses fontTools when available. Returns {"checked": bool, "missing": [chars], "reason": str|None}.
    Characters present in ANY of the supplied fonts count as covered.
    """
    chars = sorted({ch for ch in (text or "") if ord(ch) > 127 and not ch.isspace()})
    if not chars:
        return {"checked": True, "missing": [], "reason": None}
    paths = [p for p in (font_paths or []) if p]
    if not paths:
        return {"checked": False, "missing": [], "reason": "no font files available"}
    try:
        from fontTools.ttLib import TTFont  # type: ignore
    except Exception:
        return {"checked": False, "missing": [], "reason": "fontTools not installed"}
    covered = set()
    used = []
    for p in paths:
        if p in _GLYPH_CACHE:
            cm = _GLYPH_CACHE[p]
        else:
            try:
                f = TTFont(p, fontNumber=0, lazy=True)
                cm = set((f.getBestCmap() or {}).keys())
                f.close()
            except Exception:
                cm = set()
            _GLYPH_CACHE[p] = cm
        if cm:
            used.append(p)
            covered |= cm
    if not covered:
        return {"checked": False, "missing": [], "reason": "could not read font cmap"}
    missing = [ch for ch in chars if ord(ch) not in covered]
    return {"checked": True, "missing": missing, "reason": None, "fonts_checked": used}


def fit_ladder(base_pt: float, floor_pt: float, factor: float = 0.92, min_step: float = 1.0):
    """Descending integer font-size ladder from base to floor inclusive."""
    base = int(round(base_pt))
    floor = int(round(floor_pt))
    if base <= floor:
        return [base]
    sizes = [base]
    cur = base
    while cur > floor:
        nxt = max(floor, int(round(cur * factor)))
        if nxt >= cur:
            nxt = cur - 1
        sizes.append(nxt)
        cur = nxt
    # dedupe preserving order
    out = []
    for s in sizes:
        if not out or s != out[-1]:
            out.append(s)
    return out


def choose_fit(paras_builder, base_pt, floor_pt, box_width_pt, box_height_pt, insets=None,
               latin_path=None, ea_path=None, factor=0.92):
    """Try font sizes from base down to floor; return first that fits, else floor with overflow flag."""
    ladder = fit_ladder(base_pt, floor_pt, factor=factor)
    tries = []
    chosen = None
    for size in ladder:
        paras = paras_builder(size)
        est = estimate_paragraphs(paras, box_width_pt, box_height_pt, insets, latin_path, ea_path)
        tries.append({"size_pt": size, "overflow_ratio": est["overflow_ratio"], "required_pt": est["required_pt"]})
        chosen = {"size_pt": size, "estimate": est}
        if est["overflow_ratio"] <= 1.0:
            break
    out = dict(chosen)
    out["tries"] = tries
    out["overflow"] = out["estimate"]["overflow_ratio"] > 1.0
    out["base_pt"] = int(round(base_pt))
    out["floor_pt"] = int(round(floor_pt))
    return out
