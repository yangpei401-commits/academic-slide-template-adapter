"""Shared utilities for pgdeck."""
from __future__ import annotations

import hashlib
import json
import os
import re
import subprocess
import sys
import time
from datetime import datetime, timezone

EMU_PER_INCH = 914400
EMU_PER_PT = 12700
PT_PER_INCH = 72.0


def now_iso() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


ERROR_CODES = {
    "E_USAGE": "invalid arguments or missing required input",
    "E_NOT_FOUND": "required file/directory/template not found",
    "E_MISSING_DEP": "required Python package or external tool is unavailable",
    "E_PLAN_INVALID": "deck_plan.json failed validation",
    "E_BUILD_FAILED": "deck build failed",
    "E_AUDIT_FAILED": "audit could not run or found blocking failures",
    "E_RENDER_UNAVAILABLE": "no PPTX->PDF renderer detected",
    "E_RENDER_FAILED": "renderer failed to produce a valid PDF",
    "E_CONTRACT_UNRESOLVED": "output_contract placeholders/files unresolved",
    "E_TIMEOUT": "external tool timed out",
    "E_INTERNAL": "unexpected internal error",
}


def suggest_fix(msg: str, err_code: str | None = None) -> str:
    text = f"{msg or ''} {err_code or ''}".lower()
    if "no module named" in text and any(k in text for k in ("pptx", "lxml", "pil", "pillow")):
        return "Install Python dependencies: `python3 -m pip install python-pptx lxml pillow`, or use the runtime scientific-python interpreter."
    if "no module named" in text:
        return "Install the missing package with `python3 -m pip install <package>`; the toolkit falls back gracefully for fitz/pypdf/openpyxl/pdfplumber when absent."
    if "plan not found" in text or err_code == "E_PLAN_INVALID":
        return "Run `deckctl init` or `deckctl draft-plan` to create a draft plan, then validate with `deckctl validate-plan <plan> --template <template>`."
    if "template" in text and ("not found" in text or "no template" in text):
        return "Pass `--template /input/<file>.pptx` explicitly or check `deckctl extract-source` candidate_templates."
    if "renderer" in text or err_code in ("E_RENDER_UNAVAILABLE", "E_RENDER_FAILED"):
        return "Run `deckctl doctor`; read environment/resources.yaml for office-renderer; pass `--renderer-cmd \"<cmd> {in} {out}\"` or set PGDECK_RENDERER_CMD."
    if "overflow" in text or "too_small" in text or "fit" in text:
        return "Shorten text or lower font floor; run `audit` to see the exact slide, then rebuild. `inplace` can grow/shrink text conservatively on an existing deck."
    if "contract" in text:
        return "Check result.json contract_fill.unresolved and verify-output --strict; fill missing literal fields or relax the placeholder in the plan."
    if "timeout" in text:
        return "Reduce page/PDF limits (use --quick / --no-render / smaller max pages) or run the tool manually with a longer timeout."
    return "Inspect the JSON error and run `deckctl doctor`; the failing step can be rerun independently."


def die(msg: str, code: int = 2, err_code: str | None = None, hint: str | None = None, extra: dict | None = None) -> "None":
    ec = err_code or ("E_USAGE" if code == 2 else ("E_MISSING_DEP" if code == 3 else "E_INTERNAL"))
    payload = {"ok": False, "error": msg, "error_code": ec, "hint": hint or suggest_fix(msg, ec)}
    if extra:
        payload.update(extra)
    print(json.dumps(payload, ensure_ascii=False), file=sys.stderr)
    raise SystemExit(code)


def warn(msg: str) -> None:
    if os.environ.get("PGDECK_QUIET") in ("1", "true", "yes"):
        return
    print(f"[warn] {msg}", file=sys.stderr)


def make_temp_dir(prefix: str = "pgdeck_", base: str | None = None) -> str:
    """Create a unique scratch directory with normal permissions.

    Unlike tempfile.mkdtemp, this works in sandboxed Windows environments where
    mkdtemp's restrictive ACL blocks the child process from listing its files.
    """
    import tempfile
    import uuid
    root = base or tempfile.gettempdir()
    ensure_dir(root)
    path = os.path.join(root, f"{prefix}{uuid.uuid4().hex[:10]}")
    ensure_dir(path)
    return path


def ensure_dir(path: str) -> str:
    os.makedirs(path, exist_ok=True)
    return path


def read_json(path: str, default=None):
    if not path or not os.path.exists(path):
        return default
    with open(path, "r", encoding="utf-8-sig") as f:
        return json.load(f)


def write_json(path: str, obj) -> str:
    ensure_dir(os.path.dirname(os.path.abspath(path)))
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2, default=str)
        f.write("\n")
    return path


def append_jsonl(path: str, obj) -> None:
    ensure_dir(os.path.dirname(os.path.abspath(path)))
    with open(path, "a", encoding="utf-8") as f:
        f.write(json.dumps(obj, ensure_ascii=False, default=str) + "\n")


def sha256_file(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def sha256_text(text: str) -> str:
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def emu_to_in(v) -> float:
    try:
        return round(float(v) / EMU_PER_INCH, 4)
    except Exception:
        return 0.0


def in_to_emu(v: float) -> int:
    return int(round(float(v) * EMU_PER_INCH))


def pt_to_emu(v: float) -> int:
    return int(round(float(v) * EMU_PER_PT))


def emu_to_pt(v) -> float:
    try:
        return round(float(v) / EMU_PER_PT, 2)
    except Exception:
        return 0.0


def norm_ws(s: str) -> str:
    return re.sub(r"\s+", " ", s or "").strip()


def norm_key(s: str) -> str:
    return re.sub(r"[\s_\-—–·:：.。/\\()（）\[\]【】]+", "", (s or "").lower())


def slugify(s: str, maxlen: int = 60) -> str:
    s = re.sub(r"[^\w\u4e00-\u9fff\-]+", "-", (s or "").strip().lower()).strip("-")
    return (s or "untitled")[:maxlen]


def run_cmd(cmd, timeout: int = 120, cwd: str | None = None, env: dict | None = None):
    """Run a command without a shell. Returns a structured record; never raises."""
    t0 = time.time()
    rec = {
        "cmd": cmd if isinstance(cmd, list) else [str(cmd)],
        "returncode": None,
        "stdout": "",
        "stderr": "",
        "duration_s": 0.0,
        "error": None,
    }
    try:
        proc = subprocess.run(
            rec["cmd"],
            cwd=cwd,
            env=env,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            timeout=timeout,
            check=False,
        )
        rec["returncode"] = proc.returncode
        rec["stdout"] = proc.stdout.decode("utf-8", "replace")
        rec["stderr"] = proc.stderr.decode("utf-8", "replace")
    except FileNotFoundError as e:
        rec["error"] = f"not found: {e}"
    except subprocess.TimeoutExpired:
        rec["error"] = f"timeout after {timeout}s"
    except Exception as e:  # pragma: no cover
        rec["error"] = f"{type(e).__name__}: {e}"
    rec["duration_s"] = round(time.time() - t0, 3)
    return rec


def which(name: str):
    from shutil import which as _which
    return _which(name)


def print_json(obj) -> None:
    print(json.dumps(obj, ensure_ascii=False, indent=2, default=str))


def rel_or_abs(path: str, base: str) -> str:
    try:
        return os.path.relpath(path, base).replace("\\", "/")
    except Exception:
        return path
