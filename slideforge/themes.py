"""Built-in visual themes and theme resolution.

A theme is a plain dict; anything a theme does not define falls back to
``DEFAULT_THEME``. Users can also pass their own JSON file, which is merged
on top of a built-in theme (see :func:`load_theme`).
"""

from __future__ import annotations

import copy
import json
import os
from pathlib import Path
from typing import Any, Dict, List

from .utils import mix

DEFAULT_COLORS: Dict[str, str] = {
    "bg": "#FFFFFF",
    "bg_alt": "#F4F6F8",
    "title": "#111827",
    "text": "#374151",
    "muted": "#9CA3AF",
    "accent": "#2563EB",
    "accent2": "#0EA5E9",
    "on_accent": "#FFFFFF",
    "border": "#E5E7EB",
    "code_bg": "#0F172A",
    "code_text": "#E2E8F0",
    "code_keyword": "#7DD3FC",
    "code_string": "#A5E3A0",
    "code_number": "#FBBF7A",
    "code_comment": "#7C8CA3",
    "code_func": "#F0ABFC",
    "code_op": "#94A3B8",
    "table_header_bg": "#111827",
    "table_header_text": "#FFFFFF",
    "table_row_bg": "#FFFFFF",
    "table_alt_bg": "#F9FAFB",
    "table_border": "#E5E7EB",
    "quote_bar": "#2563EB",
    "math": "#111827",
}

DEFAULT_FONTS: Dict[str, str] = {
    "title": "Segoe UI",
    "body": "Segoe UI",
    "ea": "Microsoft YaHei",
    "mono": "Consolas",
}

DEFAULT_SIZES: Dict[str, float] = {
    "cover_title": 48,
    "cover_subtitle": 19,
    "section_title": 36,
    "title": 30,
    "body": 19,
    "small": 11.5,
    "code": 12.5,
    "quote": 26,
}

DEFAULT_THEME: Dict[str, Any] = {
    "name": "default",
    "label": "Default",
    "description": "",
    "colors": DEFAULT_COLORS,
    "fonts": DEFAULT_FONTS,
    "sizes": DEFAULT_SIZES,
    "line_spacing": 1.28,
    "radius": 0.06,
    "preview": {"font": "'Segoe UI', system-ui, -apple-system, sans-serif"},
}


def _theme(
    name: str,
    label: str,
    description: str,
    colors: Dict[str, str],
    fonts: Dict[str, str] | None = None,
    sizes: Dict[str, float] | None = None,
    **extra: Any,
) -> Dict[str, Any]:
    base = copy.deepcopy(DEFAULT_THEME)
    base.update(
        {
            "name": name,
            "label": label,
            "description": description,
            "colors": {**DEFAULT_COLORS, **colors},
            "fonts": {**DEFAULT_FONTS, **(fonts or {})},
            "sizes": {**DEFAULT_SIZES, **(sizes or {})},
        }
    )
    base.update(extra)
    return base


BUILTIN_THEMES: Dict[str, Dict[str, Any]] = {
    "midnight": _theme(
        "midnight",
        "夜幕 Midnight",
        "深色底 + 冷蓝强调色，适合技术分享与产品发布。",
        colors={
            "bg": "#0B1220",
            "bg_alt": "#141E31",
            "title": "#F7FAFF",
            "text": "#C3D0E0",
            "muted": "#7A8BA3",
            "accent": "#4F9CF9",
            "accent2": "#9B7CF6",
            "on_accent": "#06101F",
            "border": "#22304A",
            "code_bg": "#0E1729",
            "code_text": "#D6E2F0",
            "code_keyword": "#7DD3FC",
            "code_string": "#9AE6B4",
            "code_number": "#FBBF7A",
            "code_comment": "#64748B",
            "code_func": "#F0ABFC",
            "code_op": "#94A3B8",
            "table_header_bg": "#1B2740",
            "table_header_text": "#E8F0FA",
            "table_row_bg": "#0F192A",
            "table_alt_bg": "#131F33",
            "table_border": "#22304A",
            "quote_bar": "#4F9CF9",
            "math": "#EAF2FF",
            "cover_grad": ["#0B1220", "#1B2A45"],
        },
        preview={"font": "'Segoe UI', system-ui, sans-serif"},
    ),
    "paper": _theme(
        "paper",
        "纸白 Paper",
        "暖白纸感 + 朱砂强调色，中文长文与学术汇报都耐看。",
        colors={
            "bg": "#FFFFFF",
            "bg_alt": "#F8F5F0",
            "title": "#1C1917",
            "text": "#3F3A34",
            "muted": "#9A9188",
            "accent": "#B03A2E",
            "accent2": "#1F6F8B",
            "on_accent": "#FFFFFF",
            "border": "#E8E1D8",
            "code_bg": "#F3EFE9",
            "code_text": "#2C2723",
            "code_keyword": "#B03A2E",
            "code_string": "#4B7A4E",
            "code_number": "#9A5B13",
            "code_comment": "#9A9188",
            "code_func": "#1F6F8B",
            "code_op": "#6B635C",
            "table_header_bg": "#1C1917",
            "table_header_text": "#FBF8F3",
            "table_row_bg": "#FFFFFF",
            "table_alt_bg": "#F8F5F0",
            "table_border": "#E8E1D8",
            "quote_bar": "#B03A2E",
            "math": "#1C1917",
            "cover_grad": ["#FBF7F1", "#EFE6D9"],
        },
        preview={"font": "Georgia, 'Songti SC', 'SimSun', serif"},
    ),
    "academic": _theme(
        "academic",
        "学术 Academic",
        "衬线字体 + 靛蓝配色，接近论文与答辩模板的观感。",
        colors={
            "bg": "#FFFFFF",
            "bg_alt": "#EEF2FF",
            "title": "#0F172A",
            "text": "#334155",
            "muted": "#94A3B8",
            "accent": "#1E3A8A",
            "accent2": "#B45309",
            "on_accent": "#FFFFFF",
            "border": "#DBE2EF",
            "code_bg": "#F1F5FB",
            "code_text": "#1E293B",
            "code_keyword": "#1E3A8A",
            "code_string": "#166534",
            "code_number": "#B45309",
            "code_comment": "#94A3B8",
            "code_func": "#6D28D9",
            "code_op": "#475569",
            "table_header_bg": "#1E3A8A",
            "table_header_text": "#FFFFFF",
            "table_row_bg": "#FFFFFF",
            "table_alt_bg": "#F5F8FF",
            "table_border": "#DBE2EF",
            "quote_bar": "#B45309",
            "math": "#0F172A",
            "cover_grad": ["#FFFFFF", "#E8EEFC"],
        },
        fonts={"title": "Georgia", "body": "Georgia", "ea": "Microsoft YaHei"},
        sizes={"title": 28, "body": 18},
        preview={"font": "Georgia, 'Songti SC', 'SimSun', serif"},
    ),
    "ocean": _theme(
        "ocean",
        "海湾 Ocean",
        "浅蓝底 + 青色强调，清爽、适合数据分析与教学。",
        colors={
            "bg": "#F7FBFF",
            "bg_alt": "#E6F3FC",
            "title": "#0B3B5B",
            "text": "#28536B",
            "muted": "#7BA3BD",
            "accent": "#0369A1",
            "accent2": "#0891B2",
            "on_accent": "#FFFFFF",
            "border": "#CFE4F2",
            "code_bg": "#0C2233",
            "code_text": "#D7E9F5",
            "code_keyword": "#7DD3FC",
            "code_string": "#9AE6B4",
            "code_number": "#FBBF7A",
            "code_comment": "#7497B1",
            "code_func": "#F0ABFC",
            "code_op": "#94A3B8",
            "table_header_bg": "#0B3B5B",
            "table_header_text": "#EAF6FF",
            "table_row_bg": "#FFFFFF",
            "table_alt_bg": "#EDF7FE",
            "table_border": "#CFE4F2",
            "quote_bar": "#0891B2",
            "math": "#0B3B5B",
            "cover_grad": ["#E6F3FC", "#F9FDFF"],
        },
        preview={"font": "'Segoe UI', system-ui, sans-serif"},
    ),
    "forest": _theme(
        "forest",
        "森林 Forest",
        "墨绿底 + 荧光绿强调，适合环保、生物与可持续主题。",
        colors={
            "bg": "#0E1B17",
            "bg_alt": "#16261F",
            "title": "#F0FAF4",
            "text": "#BFD8CB",
            "muted": "#6E8A7C",
            "accent": "#4ADE80",
            "accent2": "#FDE68A",
            "on_accent": "#06200F",
            "border": "#22392F",
            "code_bg": "#0B1613",
            "code_text": "#D6EAE0",
            "code_keyword": "#7DD3FC",
            "code_string": "#BBF7D0",
            "code_number": "#FDE68A",
            "code_comment": "#5F7A6C",
            "code_func": "#F0ABFC",
            "code_op": "#94A3B8",
            "table_header_bg": "#1B2E26",
            "table_header_text": "#E7F7EE",
            "table_row_bg": "#101E19",
            "table_alt_bg": "#16261F",
            "table_border": "#22392F",
            "quote_bar": "#4ADE80",
            "math": "#E9F9F0",
            "cover_grad": ["#0E1B17", "#1C3A2C"],
        },
        preview={"font": "'Segoe UI', system-ui, sans-serif"},
    ),
}

THEME_ORDER: List[str] = ["midnight", "paper", "academic", "ocean", "forest"]


def theme_summary() -> List[Dict[str, str]]:
    return [
        {
            "name": name,
            "label": BUILTIN_THEMES[name]["label"],
            "description": BUILTIN_THEMES[name]["description"],
            "bg": BUILTIN_THEMES[name]["colors"]["bg"],
            "accent": BUILTIN_THEMES[name]["colors"]["accent"],
            "text": BUILTIN_THEMES[name]["colors"]["text"],
        }
        for name in THEME_ORDER
    ]


def _deep_merge(base: Dict[str, Any], override: Dict[str, Any]) -> Dict[str, Any]:
    out = copy.deepcopy(base)
    for key, value in (override or {}).items():
        if isinstance(value, dict) and isinstance(out.get(key), dict):
            out[key] = _deep_merge(out[key], value)
        else:
            out[key] = copy.deepcopy(value)
    return out


def derive(theme: Dict[str, Any]) -> Dict[str, Any]:
    """Fill in colours a theme may have left implicit."""
    t = copy.deepcopy(theme)
    colors = t.setdefault("colors", {})
    colors.setdefault("cover_grad", [colors.get("bg", "#FFFFFF"), mix(colors.get("bg", "#FFFFFF"), colors.get("accent", "#2563EB"), 0.16)])
    if len(colors["cover_grad"]) == 1:
        colors["cover_grad"] = [colors["cover_grad"][0], colors["cover_grad"][0]]
    t.setdefault("line_spacing", 1.28)
    t.setdefault("radius", 0.06)
    t.setdefault("preview", {"font": "'Segoe UI', system-ui, sans-serif"})
    t["dark"] = _is_dark(colors.get("bg", "#FFFFFF"))
    return t


def _is_dark(hex_color: str) -> bool:
    from .utils import hex_to_rgb_tuple

    r, g, b = hex_to_rgb_tuple(hex_color)
    return (0.299 * r + 0.587 * g + 0.114 * b) < 128


def get_theme(name: str = "midnight") -> Dict[str, Any]:
    if name in BUILTIN_THEMES:
        return derive(BUILTIN_THEMES[name])
    key = (name or "").strip().lower()
    if key in BUILTIN_THEMES:
        return derive(BUILTIN_THEMES[key])
    return derive(BUILTIN_THEMES["midnight"])


def load_theme(name_or_path: str = "midnight", base: str = "midnight") -> Dict[str, Any]:
    """Accept a built-in name *or* a path to a JSON theme file."""
    if name_or_path and os.path.exists(name_or_path):
        raw = json.loads(Path(name_or_path).read_text(encoding="utf-8"))
        merged = _deep_merge(get_theme(base), raw)
        merged["name"] = raw.get("name") or Path(name_or_path).stem
        merged["label"] = raw.get("label") or merged["name"]
        return derive(merged)
    return get_theme(name_or_path)
