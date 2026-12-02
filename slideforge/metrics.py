"""Text measurement backed by real font files when they can be found.

A ``.pptx`` has no layout engine we can query, so we measure glyphs with
Pillow using the same font family PowerPoint would use on this machine. When
the font cannot be located we fall back to the heuristic width table in
:mod:`slideforge.utils`.
"""

from __future__ import annotations

from typing import Dict, Optional, Tuple

from .utils import char_width_em

_CJK_START = 0x2E80


class TextMeasurer:
    def __init__(self) -> None:
        self._fonts: Dict[Tuple[str, bool], object] = {}
        self._char_w: Dict[Tuple[str, bool, str], float] = {}
        self._tried: set = set()
        self._font_ok = True
        try:
            from PIL import ImageFont  # noqa: F401
        except Exception:  # pragma: no cover
            self._font_ok = False

    # -- font lookup -----------------------------------------------------
    def _font(self, family: str, bold: bool):
        key = (family or "", bool(bold))
        if key in self._fonts:
            return self._fonts[key]
        font = None
        if self._font_ok and key not in self._tried:
            self._tried.add(key)
            try:
                from matplotlib import font_manager
                from PIL import ImageFont

                path = font_manager.findfont(
                    font_manager.FontProperties(family=family, weight="bold" if bold else "normal"),
                    fallback_to_default=False,
                )
                if path:
                    font = ImageFont.truetype(path, 100)
            except Exception:
                font = None
        self._fonts[key] = font
        return font

    # -- public ----------------------------------------------------------
    def width_em(self, text: str, family: str = "Segoe UI", bold: bool = False) -> float:
        if not text:
            return 0.0
        font = self._font(family, bold)
        if font is None:
            return sum(char_width_em(c, bold) for c in text)
        total = 0.0
        for ch in text:
            total += self._one(ch, family, bold, font)
        return total

    def _one(self, ch: str, family: str, bold: bool, font) -> float:
        key = (family, bold, ch)
        cached = self._char_w.get(key)
        if cached is not None:
            return cached
        if ord(ch) >= _CJK_START:
            w = 1.0
        elif ch.isspace():
            try:
                w = font.getlength(" ") / 100.0
            except Exception:
                w = 0.28
        else:
            try:
                w = font.getlength(ch) / 100.0
            except Exception:
                w = char_width_em(ch, bold)
        self._char_w[key] = w
        return w

    def capacity_em(self, width_in: float, font_pt: float) -> float:
        return max(1.0, (width_in * 72.0) / max(font_pt, 1.0))

    def width_in(self, text: str, font_pt: float, family: str, bold: bool = False) -> float:
        return self.width_em(text, family, bold) * font_pt / 72.0


_default: Optional[TextMeasurer] = None


def default_measurer() -> TextMeasurer:
    global _default
    if _default is None:
        _default = TextMeasurer()
    return _default
