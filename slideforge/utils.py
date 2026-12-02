"""Shared helpers: colour parsing, rough text metrics, small IO utilities.

The text metrics here are deliberately *estimates*: a .pptx has no layout
engine we can query ahead of time, so we approximate how many lines a block
of text will take and let PowerPoint's ``normAutofit`` clean up the rest.
"""

from __future__ import annotations

import hashlib
import re
from typing import Iterable, List, Sequence, Tuple

_HEX_RE = re.compile(r"^#?([0-9a-fA-F]{3}|[0-9a-fA-F]{6})$")


def hex_to_rgb_tuple(value: str, default: str = "#000000") -> Tuple[int, int, int]:
    """``"#1d4ed8"`` / ``"1d4ed8"`` / ``"#abc"`` -> ``(29, 78, 216)``."""
    v = (value or "").strip() or default
    m = _HEX_RE.match(v)
    if not m:
        m = _HEX_RE.match(default)
        v = default
    h = m.group(1)
    if len(h) == 3:
        h = "".join(c * 2 for c in h)
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def hex_to_pptx_rgb(value: str, default: str = "#000000"):
    from pptx.dml.color import RGBColor

    r, g, b = hex_to_rgb_tuple(value, default)
    return RGBColor(r, g, b)


def hex_to_mpl_color(value: str, default: str = "#000000") -> str:
    r, g, b = hex_to_rgb_tuple(value, default)
    return "#%02x%02x%02x" % (r, g, b)


def mix(c1: str, c2: str, ratio: float) -> str:
    """Linear blend of two hex colours, ``ratio=0`` -> c1, ``1`` -> c2."""
    r1, g1, b1 = hex_to_rgb_tuple(c1)
    r2, g2, b2 = hex_to_rgb_tuple(c2)
    r = round(r1 + (r2 - r1) * ratio)
    g = round(g1 + (g2 - g1) * ratio)
    b = round(b1 + (b2 - b1) * ratio)
    return "#%02x%02x%02x" % (r, g, b)


# --------------------------------------------------------------------------
# text metrics
# --------------------------------------------------------------------------

#: characters that are narrow in essentially every sans/serif font
_NARROW = set("ilj.,;:!|'`\"()[]{}-–/\\ ")
_WIDE = set("MWmw@%")


def char_width_em(ch: str, bold: bool = False) -> float:
    """Very rough advance width of one character, in ``em`` units."""
    o = ord(ch)
    if o < 128:
        if ch in _NARROW:
            w = 0.29
        elif ch in _WIDE:
            w = 0.86
        elif ch.isdigit():
            w = 0.56
        elif ch.isupper():
            w = 0.66
        else:
            w = 0.52
        return w * (1.045 if bold else 1.0)
    # CJK, full-width forms, CJK punctuation
    if 0x2E80 <= o <= 0x9FFF or 0xFF00 <= o <= 0xFFEF or 0x3000 <= o <= 0x303F:
        return 1.0
    return 0.62


def text_width_em(text: str, bold: bool = False) -> float:
    return sum(char_width_em(c, bold) for c in text)


#: advance width of one glyph in a listing font, in ``em``.
#:
#: Consolas (what PowerPoint/HWPs use when the text says ``Consolas``) advances
#: 0.55 em, but every other common monospace face — Courier New, Liberation Mono,
#: DejaVu Sans Mono, and therefore LibreOffice, WPS and browser previews — uses
#: 0.60 em. Sizing listings for 0.55 made long comment lines end exactly on the
#: panel edge in PowerPoint and run ~9% past it everywhere else, so plan for the
#: wider face and let PowerPoint keep a comfortable right margin.
MONO_CHAR_EM = 0.60


def code_line_em(text: str) -> float:
    """Advance width of one listing line, in ``em``.

    Code is set in a monospace face, so *every* ASCII glyph — ``.``, ``(`` and
    ``M`` alike — has the same advance. The heuristic table above is tuned for
    prose, where a dot is much narrower than a capital; using it for code
    under-estimated long comment lines by ~30% (and even an exact Consolas
    measurement is 9% narrower than the fallback faces), which is why they ran
    past the right edge of the panel. CJK comments use the full-width East-Asian
    font, one em per glyph.
    """
    return sum(1.0 if ord(ch) >= 0x2E80 else MONO_CHAR_EM for ch in str(text))


def _tokens(text: str) -> List[str]:
    """Split into wrap candidates: ASCII words, spaces, single CJK chars."""
    out: List[str] = []
    buf: List[str] = []
    for ch in text:
        if ch.isspace():
            if buf:
                out.append("".join(buf))
                buf = []
            out.append(" ")
        elif ord(ch) < 128:
            buf.append(ch)
        else:
            if buf:
                out.append("".join(buf))
                buf = []
            out.append(ch)
    if buf:
        out.append("".join(buf))
    return out


def wrap_lines(text: str, width_em: float, bold: bool = False) -> List[str]:
    """Greedy wrap, used only for height estimation."""
    if width_em <= 0:
        return [text]
    lines: List[str] = []
    for para in str(text).split("\n"):
        cur = ""
        cur_w = 0.0
        for tok in _tokens(para):
            w = text_width_em(tok, bold)
            if tok == " " and not cur:
                continue
            if cur_w + w > width_em and cur:
                lines.append(cur.rstrip())
                cur = "" if tok == " " else tok
                cur_w = 0.0 if tok == " " else w
            else:
                cur += tok
                cur_w += w
        lines.append(cur.rstrip())
    return lines or [""]


def line_count(text: str, font_pt: float, width_in: float, bold: bool = False) -> int:
    """Estimated number of rendered lines of ``text`` inside ``width_in``."""
    if not text:
        return 1
    width_em = max(1.0, width_in * 72.0 / max(font_pt, 1.0))
    return max(1, len(wrap_lines(text, width_em, bold)))


def short_hash(*parts: object, n: int = 12) -> str:
    h = hashlib.sha1()
    for p in parts:
        h.update(str(p).encode("utf-8", "ignore"))
        h.update(b"\x00")
    return h.hexdigest()[:n]


def slugify(text: str, fallback: str = "deck") -> str:
    s = re.sub(r"[^\w\u4e00-\u9fff-]+", "-", (text or "").strip()).strip("-")
    return (s or fallback)[:60]


def clamp(value: float, lo: float, hi: float) -> float:
    return max(lo, min(hi, value))


def join_nonempty(parts: Iterable[str], sep: str = " · ") -> str:
    return sep.join([p for p in parts if p])


def split_top_level(text: str, sep: str = "&") -> List[str]:
    """Split on ``sep`` while respecting ``{}`` nesting."""
    out, buf, depth = [], [], 0
    i = 0
    while i < len(text):
        ch = text[i]
        if ch == "\\" and i + 1 < len(text):
            buf.append(text[i : i + 2])
            i += 2
            continue
        if ch == "{":
            depth += 1
        elif ch == "}":
            depth = max(0, depth - 1)
        if ch == sep and depth == 0:
            out.append("".join(buf))
            buf = []
        else:
            buf.append(ch)
        i += 1
    out.append("".join(buf))
    return [p.strip() for p in out]


def split_rows(text: str) -> List[str]:
    """Split a LaTeX body on top-level ``\\\\`` (matrix / aligned rows)."""
    rows, buf, depth = [], [], 0
    i = 0
    while i < len(text):
        ch = text[i]
        if ch == "\\":
            if text[i : i + 2] == "\\\\" and depth == 0:
                rows.append("".join(buf))
                buf = []
                i += 2
                continue
            buf.append(text[i : i + 2])
            i += 2
            continue
        if ch == "{":
            depth += 1
        elif ch == "}":
            depth = max(0, depth - 1)
        buf.append(ch)
        i += 1
    rows.append("".join(buf))
    return [r.strip() for r in rows if r.strip()]


def plain_text(inlines: Sequence[dict]) -> str:
    """Flatten a run list into plain text (used for footers, notes, sizing)."""
    parts = []
    for seg in inlines or []:
        t = seg.get("type")
        if t == "text":
            parts.append(seg.get("text", ""))
        elif t == "math":
            parts.append(seg.get("tex", ""))
        elif t == "image":
            parts.append(seg.get("alt", "") or "")
    return "".join(parts)
