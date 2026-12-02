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
    "kicker": 10.5,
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
    # layout knobs: a theme can turn the decoration off and push the title down
    "title_top": 0.62,
    "body_gap": 0.32,
    "title_rule": True,
    "title_rule_width": 0.42,
    "title_rule_thickness": 0.05,
    "decor": True,
    "kicker": True,
    "kicker_from_section": False,
    "image_border": False,
    # academic typesetting: booktabs rules, numbered figures / tables / equations
    "table_style": "banded",
    "number_captions": False,
    "equation_numbers": False,
    "caption_from_alt": False,
    "caption_labels": {"figure": "图", "table": "表"},
    "preset": "",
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
    "thesis": _theme(
        "thesis",
        "论文白 Thesis",
        "纯白底 + 深墨标题 + 一点蓝，留白充裕，适合科研报告、答辩与项目评审。",
        colors={
            "bg": "#FFFFFF",
            "bg_alt": "#F5F6F8",
            "title": "#111111",
            "text": "#545454",
            "muted": "#9AA0A6",
            "accent": "#2F6FED",
            "accent2": "#6D9BF5",
            "title_rule": "#1E40AF",
            "on_accent": "#FFFFFF",
            "border": "#E6E6E6",
            "code_bg": "#F7F8FA",
            "code_text": "#24292F",
            "code_keyword": "#CF222E",
            "code_string": "#0A3069",
            "code_number": "#0550AE",
            "code_comment": "#8B949E",
            "code_func": "#8250DF",
            "code_op": "#57606A",
            "table_header_bg": "#FFFFFF",
            "table_header_text": "#111111",
            "table_row_bg": "#FFFFFF",
            "table_alt_bg": "#FAFAFA",
            "table_border": "#DCDCDC",
            "table_rule": "#2B2B2B",
            "quote_bar": "#2F6FED",
            "math": "#111111",
            "cover_grad": ["#FFFFFF", "#FFFFFF"],
        },
        sizes={
            "cover_title": 44,
            "cover_subtitle": 19,
            "section_title": 34,
            "title": 31,
            "body": 18.5,
            "small": 10.5,
            "kicker": 11,
            "code": 11.5,
            "quote": 25,
        },
        title_top=0.80,
        body_gap=0.30,
        title_rule="half",
        title_rule_width=0.42,
        title_rule_thickness=0.05,
        decor=False,
        kicker=True,
        # no automatic chapter label above the title: it repeated what the
        # heading below already said. An explicit <!-- kicker: --> still shows.
        kicker_from_section=False,
        image_border=True,
        table_style="booktabs",
        number_captions=True,
        equation_numbers=True,
        caption_from_alt=True,
        preset="paper",
        line_spacing=1.46,
        radius=0.0,
        preview={"font": "'Segoe UI', 'Microsoft YaHei', system-ui, sans-serif"},
    ),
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
        preset="dark",
        preview={"font": "'Segoe UI', system-ui, sans-serif"},
    ),
    "sepia": _theme(
        "sepia",
        "暖白 Sepia",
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

THEME_ORDER: List[str] = ["thesis", "midnight", "sepia", "academic", "ocean", "forest"]
DEFAULT_THEME_NAME = "thesis"

#: The two headline looks offered in the workbench and via ``--style``.
STYLE_PRESETS: List[Dict[str, str]] = [
    {
        "id": "paper",
        "theme": "thesis",
        "label": "论文白",
        "hint": "白底 · 三线表 · 图表编号",
        "description": "纯白底、深墨标题、三线表与图注编号，适合科研报告、答辩与评审。",
    },
    {
        "id": "dark",
        "theme": "midnight",
        "label": "夜幕深色",
        "hint": "深色底 · 冷蓝强调",
        "description": "深色底、冷蓝强调与渐变封面，适合技术分享、产品发布与线上直播。",
    },
]


def style_summary() -> List[Dict[str, str]]:
    out = []
    for preset in STYLE_PRESETS:
        theme = BUILTIN_THEMES[preset["theme"]]
        colors = theme["colors"]
        out.append(
            {
                **preset,
                "bg": colors["bg"],
                "accent": colors["accent"],
                "text": colors["text"],
                "title": colors["title"],
                "dark": _is_dark(colors["bg"]),
            }
        )
    return out


def resolve_style(name: str) -> str:
    """Map a style id (``paper`` / ``dark``) or a theme name to a theme name."""
    key = (name or "").strip().lower()
    for preset in STYLE_PRESETS:
        if key in (preset["id"], preset["theme"]):
            return preset["theme"]
    return name


def theme_summary() -> List[Dict[str, str]]:
    return [
        {
            "name": name,
            "label": BUILTIN_THEMES[name]["label"],
            "description": BUILTIN_THEMES[name]["description"],
            "bg": BUILTIN_THEMES[name]["colors"]["bg"],
            "accent": BUILTIN_THEMES[name]["colors"]["accent"],
            "text": BUILTIN_THEMES[name]["colors"]["text"],
            "preset": BUILTIN_THEMES[name].get("preset", ""),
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
    t.setdefault("title_top", 0.62)
    t.setdefault("body_gap", 0.32)
    t.setdefault("title_rule", True)
    t.setdefault("title_rule_width", 0.42)
    t.setdefault("title_rule_thickness", 0.05)
    t.setdefault("decor", True)
    t.setdefault("kicker", True)
    t.setdefault("kicker_from_section", False)
    t.setdefault("image_border", False)
    t.setdefault("table_style", "banded")
    t.setdefault("number_captions", False)
    t.setdefault("equation_numbers", False)
    t.setdefault("caption_from_alt", False)
    t.setdefault("caption_labels", {"figure": "图", "table": "表"})
    t.setdefault("preset", "")
    t.setdefault("sizes", copy.deepcopy(DEFAULT_SIZES))
    t["sizes"].setdefault("kicker", DEFAULT_SIZES["kicker"])
    t.setdefault("preview", {"font": "'Segoe UI', system-ui, sans-serif"})
    t["dark"] = _is_dark(colors.get("bg", "#FFFFFF"))
    return t


def _is_dark(hex_color: str) -> bool:
    from .utils import hex_to_rgb_tuple

    r, g, b = hex_to_rgb_tuple(hex_color)
    return (0.299 * r + 0.587 * g + 0.114 * b) < 128


def get_theme(name: str = DEFAULT_THEME_NAME) -> Dict[str, Any]:
    if name in BUILTIN_THEMES:
        return derive(BUILTIN_THEMES[name])
    key = (name or "").strip().lower()
    if key in BUILTIN_THEMES:
        return derive(BUILTIN_THEMES[key])
    return derive(BUILTIN_THEMES[DEFAULT_THEME_NAME])


def load_theme(name_or_path: str = DEFAULT_THEME_NAME, base: str = DEFAULT_THEME_NAME) -> Dict[str, Any]:
    """Accept a built-in name *or* a path to a JSON theme file."""
    if name_or_path and os.path.exists(name_or_path):
        raw = json.loads(Path(name_or_path).read_text(encoding="utf-8"))
        merged = _deep_merge(get_theme(base), raw)
        merged["name"] = raw.get("name") or Path(name_or_path).stem
        merged["label"] = raw.get("label") or merged["name"]
        return derive(merged)
    return get_theme(name_or_path)
