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


def die(msg: str, code: int = 2) -> "None":
    print(json.dumps({"ok": False, "error": msg}, ensure_ascii=False), file=sys.stderr)
    raise SystemExit(code)


def warn(msg: str) -> None:
    print(f"[warn] {msg}", file=sys.stderr)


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
