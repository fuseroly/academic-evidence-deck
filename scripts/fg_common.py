"""Shared utilities for Deck Forge (standard library only)."""
from __future__ import annotations

import datetime as _dt
import hashlib
import json
import math
import os
import re
import tempfile
import unicodedata
from pathlib import Path

EMU_PER_INCH = 914400
EMU_PER_PT = 12700


class ForgeError(Exception):
    """A user-actionable failure: bad input, unsafe operation, or failed check."""


def utc_now() -> str:
    return _dt.datetime.now(_dt.timezone.utc).isoformat(timespec="seconds").replace("+00:00", "Z")


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: os.PathLike | str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def sha256_text(text: str) -> str:
    return sha256_bytes(text.encode("utf-8"))


def read_json(path: os.PathLike | str):
    p = Path(path)
    try:
        with p.open("r", encoding="utf-8-sig") as f:
            return json.load(f)
    except FileNotFoundError as e:
        raise ForgeError(f"JSON file not found: {p}") from e
    except json.JSONDecodeError as e:
        raise ForgeError(f"Invalid JSON in {p}: line {e.lineno}, column {e.colno}: {e.msg}") from e
    except OSError as e:
        raise ForgeError(f"Cannot read {p}: {e}") from e


def atomic_write_bytes(path: os.PathLike | str, data: bytes) -> None:
    dest = Path(path)
    dest.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=dest.name + ".", suffix=".tmp", dir=str(dest.parent))
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, dest)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)


def atomic_write_text(path: os.PathLike | str, text: str) -> None:
    atomic_write_bytes(path, text.encode("utf-8"))


def atomic_write_json(path: os.PathLike | str, value) -> None:
    text = json.dumps(value, ensure_ascii=False, indent=2) + "\n"
    atomic_write_text(path, text)


def slugify(text: str, maxlen: int = 60) -> str:
    text = unicodedata.normalize("NFKC", str(text)).strip()
    text = re.sub(r"[^\w\u4e00-\u9fff.-]+", "-", text, flags=re.UNICODE).strip("-._")
    return (text or "item")[:maxlen]


def as_list(value) -> list:
    if value is None:
        return []
    return value if isinstance(value, list) else [value]


def coerce_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        return value
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, float):
        if math.isfinite(value) and value.is_integer():
            return str(int(value))
        return repr(value)
    if isinstance(value, (list, tuple)):
        return "; ".join(coerce_text(v) for v in value)
    return str(value)


def first_nonempty(*values):
    for v in values:
        if v is None:
            continue
        if isinstance(v, str) and not v.strip():
            continue
        if isinstance(v, (list, dict)) and not v:
            continue
        return v
    return None


# ---------- colour helpers ----------

def hex_to_rgb(value: str) -> tuple[int, int, int]:
    s = str(value or "").strip().lstrip("#")
    if len(s) == 3:
        s = "".join(c * 2 for c in s)
    if len(s) != 6 or not re.fullmatch(r"[0-9A-Fa-f]{6}", s):
        raise ValueError(f"invalid RGB hex: {value!r}")
    return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)


def rgb_to_hex(rgb) -> str:
    return "".join(f"{max(0, min(255, int(round(c)))):02X}" for c in rgb[:3])


def blend(c1: str, c2: str, t: float) -> str:
    a, b = hex_to_rgb(c1), hex_to_rgb(c2)
    t = max(0.0, min(1.0, float(t)))
    return rgb_to_hex(tuple(a[i] + (b[i] - a[i]) * t for i in range(3)))


def relative_luminance(color: str) -> float:
    vals = []
    for c in hex_to_rgb(color):
        v = c / 255.0
        vals.append(v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4)
    return 0.2126 * vals[0] + 0.7152 * vals[1] + 0.0722 * vals[2]


def contrast_ratio(c1: str, c2: str) -> float:
    a, b = sorted((relative_luminance(c1), relative_luminance(c2)), reverse=True)
    return (a + 0.05) / (b + 0.05)


def best_ink(background: str, dark: str = "172033", light: str = "FFFFFF") -> str:
    return dark if contrast_ratio(background, dark) >= contrast_ratio(background, light) else light


# ---------- approximate text metrics (QA estimation only) ----------

def display_width_em(text: str) -> float:
    """Approximate rendered width in em. Wide CJK glyphs count 1 em, Latin ~0.55 em."""
    total = 0.0
    for ch in text:
        if ch in "\n\r\t":
            continue
        ea = unicodedata.east_asian_width(ch)
        if ea in ("W", "F"):
            total += 1.0
        elif ch == " ":
            total += 0.30
        elif ch in "ilI.,:;'!|":
            total += 0.27
        elif ch in "mwMW@#%&":
            total += 0.82
        elif ch.isupper() or ch.isdigit():
            total += 0.62
        else:
            total += 0.52
    return total


def estimate_lines(text: str, width_pt: float, font_pt: float) -> int:
    if not text.strip() or width_pt <= 0 or font_pt <= 0:
        return 0
    usable_em = max(1.0, width_pt / font_pt)
    lines = 0
    for raw in text.split("\n"):
        if not raw:
            lines += 1
            continue
        # word-aware greedy wrap for space-delimited text; otherwise character wrap
        if " " in raw.strip() and display_width_em(raw) > usable_em:
            cur = 0.0
            n = 1
            for word in raw.split(" "):
                w = display_width_em(word)
                add = w + (0.3 if cur > 0 else 0)
                if cur > 0 and cur + add > usable_em:
                    n += 1
                    cur = w
                else:
                    cur += add
                while cur > usable_em:
                    n += 1
                    cur -= usable_em
            lines += n
        else:
            lines += max(1, math.ceil(display_width_em(raw) / usable_em))
    return lines


def safe_rel(path: os.PathLike | str, root: os.PathLike | str) -> str:
    try:
        return str(Path(path).resolve().relative_to(Path(root).resolve())).replace("\\", "/")
    except Exception:
        return str(Path(path).resolve()).replace("\\", "/")


def normalize_ws(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").replace("\u00ad", "").replace("\ufeff", "")).strip()


def alnum_fold(text: str) -> str:
    return re.sub(r"[\W_]+", "", unicodedata.normalize("NFKC", text or ""), flags=re.UNICODE).lower()


def numeric_tokens(text: str) -> list[str]:
    # numbers including signs, decimals, exponent and percent (not years separately)
    return re.findall(r"(?<![A-Za-z])(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?%?", text or "")


def value_in_text(value, text: str) -> bool:
    """Check a short numeric or textual evidence value against extracted source text."""
    s = coerce_text(value).strip()
    if not s:
        return True
    src = normalize_ws(text)
    if normalize_ws(s).lower() in src.lower():
        return True
    return alnum_fold(s) in alnum_fold(src)


def tail(text: str | bytes | None, limit: int = 1800) -> str:
    if text is None:
        return ""
    if isinstance(text, bytes):
        text = text.decode("utf-8", errors="replace")
    return text[-limit:]
