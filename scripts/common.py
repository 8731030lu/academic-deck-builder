# -*- coding: utf-8 -*-
"""Shared helpers for the academic-deck-builder scripts.

Stdlib only. Every JSON file written by this toolkit is UTF-8 (no ASCII
escaping) so page-level evidence, source locators and Chinese text stay
readable for humans and for the verifier.
"""
import json
import os
import shutil
import subprocess
import sys
import time

INCH_EMU = 914400  # EMU per inch (PowerPoint drawing units)


def load_json(path, default=None):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default


def save_json(path, obj):
    """Atomically write JSON; returns the path written."""
    d = os.path.dirname(os.path.abspath(path))
    os.makedirs(d, exist_ok=True)
    tmp = os.path.join(d, os.path.basename(path) + ".tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)
        f.write("\n")
    os.replace(tmp, path)
    return path


def run(cmd, timeout=120, cwd=None, env=None):
    """Run a command; return (exit_code, stdout, stderr). Never raises.

    Captures bytes and decodes UTF-8 with replacement so Windows locales (GBK)
    cannot break on UTF-8 tool output (pdftotext, fc-list, soffice).
    """
    try:
        p = subprocess.run(cmd, capture_output=True, timeout=timeout, cwd=cwd, env=env)
        out = (p.stdout or b"").decode("utf-8", "replace")
        err = (p.stderr or b"").decode("utf-8", "replace")
        return p.returncode, out, err
    except FileNotFoundError:
        return 127, "", "command not found: %s" % (cmd[0] if cmd else "")
    except subprocess.TimeoutExpired:
        return 124, "", "timeout after %ds" % timeout
    except Exception as e:  # noqa: BLE001
        return 1, "", "run error: %r" % (e,)


def which(names):
    """First existing binary among *names*; None if none found."""
    if isinstance(names, str):
        names = [names]
    for n in names:
        p = shutil.which(n)
        if p:
            return p
    return None


def emu_in(v):
    """EMU -> inches, rounded to 3 decimals."""
    try:
        return round(float(v) / INCH_EMU, 3)
    except Exception:
        return None


def in_emu(v):
    """inches -> EMU."""
    return int(round(float(v) * INCH_EMU))


def pt_emu(v):
    """points -> EMU (1 pt = 12700 EMU)."""
    return int(round(float(v) * 12700))


def esc_xml(s):
    """Escape a string for XML text/attribute content."""
    return (
        str(s)
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("'", "&apos;")
    )


def cjk_ratio(s):
    """Weighted CJK character fraction of a string (used for font size fits)."""
    if not s:
        return 0.0
    n = 0
    c = 0
    for ch in s:
        n += 1
        if "\u2e80" <= ch <= "\u9fff" or "\uf900" <= ch <= "\ufaff" or "\uff00" <= ch <= "\uffef":
            c += 1
    return c / n


def norm_number(s):
    """Normalize a numeric token for cross-file matching (strip , . spaces)."""
    return s.replace(",", "").replace(" ", "").replace("\u00a0", "")


def timestamp():
    return time.strftime("%Y-%m-%dT%H:%M:%S%z", time.localtime())


if __name__ == "__main__":
    print("common.py: stdlib helpers, import only")
    sys.exit(0)
