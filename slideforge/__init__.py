"""SlideForge — turn Markdown / LaTeX / JSON into a polished .pptx.

Quick start::

    from slideforge import render
    render(open("deck.md").read(), "deck.pptx", filename="deck.md", theme="thesis")
"""

from __future__ import annotations

from typing import Any, Dict, List, Optional

__version__ = "0.2.0"
__all__ = [
    "__version__",
    "render",
    "build_deck",
    "parse_any",
    "parse_markdown",
    "parse_json",
    "parse_latex",
    "get_theme",
    "load_theme",
    "theme_summary",
    "THEME_ORDER",
]


def render(
    text: str,
    output: str,
    *,
    filename: str = "deck.md",
    theme: Optional[str] = None,
    base_dir: str = ".",
    **kwargs: Any,
) -> List[str]:
    """Parse ``text`` and write a ``.pptx`` to ``output``. Returns warnings."""
    from .builder import build_deck
    from .parser import parse_any
    from .themes import DEFAULT_THEME_NAME, load_theme

    deck = parse_any(text, filename)
    chosen = theme or deck["meta"].get("theme") or DEFAULT_THEME_NAME
    theme_obj = load_theme(chosen)
    prs, warnings = build_deck(deck, theme_obj, base_dir=base_dir, **kwargs)
    prs.save(str(output))
    return warnings


def __getattr__(name: str) -> Any:  # lazy re-exports keep import time tiny
    if name in ("parse_any", "parse_markdown", "parse_json", "parse_yaml", "deck_from_data"):
        from . import parser

        return getattr(parser, name)
    if name in ("parse_latex", "latex_to_markdown"):
        from . import latex

        return getattr(latex, name)
    if name in ("get_theme", "load_theme", "theme_summary", "THEME_ORDER", "BUILTIN_THEMES"):
        from . import themes

        return getattr(themes, name)
    if name == "build_deck":
        from .builder import build_deck

        return build_deck
    raise AttributeError(name)
