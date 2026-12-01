"""Generate the small badges shown at the top of the README.

They are plain SVG files committed under ``docs/badges/`` instead of
shields.io URLs on purpose: shields.io is slow (or unreachable) on some
networks, and a half-loaded badge shows up as raw alt text on GitHub.
Local files always render, and regenerating them after a version bump is
one command::

    python tools/make_badges.py

Only the width measurement needs Pillow, which is already a dependency.
"""

from __future__ import annotations

from pathlib import Path

import tomllib

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "docs" / "badges"

FONT_CANDIDATES = [
    "C:/Windows/Fonts/verdana.ttf",
    "C:/Windows/Fonts/arialbd.ttf",
    "/System/Library/Fonts/Supplemental/Verdana.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
]


CJK_FONT_CANDIDATES = [
    "C:/Windows/Fonts/msyh.ttc",
    "/System/Library/Fonts/PingFang.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
]


def _measure() -> "callable":
    """Width of a label at 11px, counting CJK glyphs with a CJK font.

    Verdana has no Chinese glyphs, so measuring ``.pptx 可编辑`` with it
    under-reports the width and the text would overflow the pill.
    """
    from PIL import ImageFont

    latin = cjk = None
    for candidate in FONT_CANDIDATES:
        if Path(candidate).exists():
            latin = ImageFont.truetype(candidate, 11)
            break
    for candidate in CJK_FONT_CANDIDATES:
        if Path(candidate).exists():
            cjk = ImageFont.truetype(candidate, 11)
            break

    def width(text: str) -> float:
        total = 0.0
        for ch in text:
            wide = ord(ch) > 0x2E7F
            if wide and cjk is not None:
                total += cjk.getlength(ch)
            elif latin is not None:
                total += latin.getlength(ch)
            else:
                total += 11.0 if wide else 6.2
        return total

    return width


def svg(label: str, value: str, color: str) -> str:
    width = _measure()
    # CJK glyphs render a hair wider in the browser than the font metric,
    # so give every wide character an extra pixel of room
    def pad(text: str, base: int = 11) -> int:
        return round(width(text) + base + sum(1.5 for ch in text if ord(ch) > 0x2E7F))

    label_w = pad(label)
    value_w = pad(value)
    total = label_w + value_w
    return f"""<svg xmlns="http://www.w3.org/2000/svg" width="{total}" height="20" role="img" aria-label="{label}: {value}">
  <title>{label}: {value}</title>
  <linearGradient id="s" x2="0" y2="100%">
    <stop offset="0" stop-color="#bbb" stop-opacity=".1"/>
    <stop offset="1" stop-opacity=".1"/>
  </linearGradient>
  <clipPath id="r"><rect width="{total}" height="20" rx="3" fill="#fff"/></clipPath>
  <g clip-path="url(#r)">
    <rect width="{label_w}" height="20" fill="#555"/>
    <rect x="{label_w}" width="{value_w}" height="20" fill="{color}"/>
    <rect width="{total}" height="20" fill="url(#s)"/>
  </g>
  <g fill="#fff" text-anchor="middle" font-family="Verdana,Geneva,DejaVu Sans,sans-serif" font-size="11">
    <text x="{label_w / 2:.1f}" y="15" fill="#010101" fill-opacity=".3">{label}</text>
    <text x="{label_w / 2:.1f}" y="14">{label}</text>
    <text x="{label_w + value_w / 2:.1f}" y="15" fill="#010101" fill-opacity=".3">{value}</text>
    <text x="{label_w + value_w / 2:.1f}" y="14">{value}</text>
  </g>
</svg>
"""


def main() -> int:
    version = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))["project"]["version"]
    badges = [
        ("release", "release", f"v{version}", "#2F6FED"),
        ("license", "license", "MIT", "#2EA043"),
        ("python", "python", "3.9+", "#3776AB"),
        ("output", "output", "editable .pptx", "#E36209"),
    ]
    OUT.mkdir(parents=True, exist_ok=True)
    for name, label, value, color in badges:
        path = OUT / f"{name}.svg"
        path.write_text(svg(label, value, color), encoding="utf-8", newline="\n")
        print(f"{path.relative_to(ROOT)}  ({path.stat().st_size} bytes)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
