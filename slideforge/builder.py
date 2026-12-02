"""Render a deck AST into a PowerPoint file."""

from __future__ import annotations

import math
import re
from typing import Any, Dict, List, Optional, Sequence, Tuple

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from .assets import AssetResolver
from .highlight import tokenize
from .mathrender import MathRenderer
from .metrics import default_measurer
from .pptx_kit import (
    ALIGN,
    add_line,
    add_picture_fit,
    add_rect,
    add_textbox,
    clear_bullet,
    gradient_fill,
    reset_table_style,
    set_bullet,
    set_cell_border,
    set_cell_borders,
    set_cell_margins,
    set_fill_alpha,
    set_letter_spacing,
    set_norm_autofit,
    set_run_font,
)
from .utils import code_line_em, mix, plain_text

SLIDE_W = 13.3333
SLIDE_H = 7.5
MARGIN_X = 0.85
CONTENT_W = SLIDE_W - 2 * MARGIN_X
TOP_Y = 0.62
BODY_Y = 1.92
BODY_H = SLIDE_H - BODY_Y - 0.95
GAP = 0.22

BREAK = "\n"


def _split_words(text: str) -> List[str]:
    """Split into wrap-able pieces: words, spaces and single CJK chars."""
    out: List[str] = []
    buf: List[str] = []
    for ch in text:
        if ch == BREAK:
            if buf:
                out.append("".join(buf))
                buf = []
            out.append(BREAK)
        elif ch.isspace():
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


class DeckBuilder:
    def __init__(
        self,
        deck: Dict[str, Any],
        theme: Dict[str, Any],
        *,
        math_renderer: Optional[MathRenderer] = None,
        resolver: Optional[AssetResolver] = None,
        page_numbers: bool = True,
        footer_text: Optional[str] = None,
        base_dir: str = ".",
    ):
        self.deck = deck
        self.theme = theme
        self.colors = theme["colors"]
        self.fonts = theme["fonts"]
        self.sizes = theme["sizes"]
        # layout knobs a theme may override (see themes.DEFAULT_THEME)
        self.title_top = float(theme.get("title_top", TOP_Y) or TOP_Y)
        # "stub" (short accent block) | "half" | "full" | True / False
        self.title_rule = theme.get("title_rule", True)
        self.rule_thickness = float(theme.get("title_rule_thickness", 0.05) or 0.05)
        self.rule_width = float(theme.get("title_rule_width", 0.42) or 0.42)
        self.decor = bool(theme.get("decor", True))
        self.kicker_on = bool(theme.get("kicker", True))
        self.kicker_from_section = bool(theme.get("kicker_from_section", False))
        self.image_border = bool(theme.get("image_border", False))
        self.body_gap = float(theme.get("body_gap", 0.32) or 0.32)
        # academic niceties: booktabs tables, numbered figures / tables / equations
        self.table_style = str(theme.get("table_style", "banded") or "banded")
        self.number_captions = bool(theme.get("number_captions", False))
        self.equation_numbers = bool(theme.get("equation_numbers", False))
        self.caption_from_alt = bool(theme.get("caption_from_alt", False))
        self.caption_labels = dict(theme.get("caption_labels") or {"figure": "图", "table": "表"})
        self.math = math_renderer or MathRenderer()
        self.resolver = resolver or AssetResolver(base_dir)
        self.measurer = default_measurer()
        self.page_numbers = page_numbers
        self.footer_text = footer_text if footer_text is not None else (deck["meta"].get("footer") or "")
        self.warnings: List[str] = []
        self._notes_seen: List[str] = []
        self._last_flow_bottom = 0.0
        self._page_no = 0
        self._page_title = ""
        self._fig_no = 0
        self._tbl_no = 0
        self._eq_no = 0

    # ------------------------------------------------------------------
    # entry point
    # ------------------------------------------------------------------
    def build(self) -> Presentation:
        prs = Presentation()
        prs.slide_width = Inches(SLIDE_W)
        prs.slide_height = Inches(SLIDE_H)
        blank = prs.slide_layouts[6]
        total = len(self.deck["slides"])
        for i, ast in enumerate(self.deck["slides"], start=1):
            self._page_no = i
            self._page_title = (ast.get("title_text") or "").strip()
            slide = prs.slides.add_slide(blank)
            self._paint_background(slide, ast)
            layout = ast.get("layout") or "bullets"
            handler = getattr(self, "_layout_%s" % layout.replace("-", "_"), self._layout_bullets)
            handler(slide, ast)
            self._chrome(slide, ast, i, total)
            self._add_notes(slide, ast)
        if self.math.warnings:
            self.warnings.extend(self.math.warnings)
        if self.resolver.warnings:
            self.warnings.extend(self.resolver.warnings)
        return prs

    # ------------------------------------------------------------------
    # background & chrome
    # ------------------------------------------------------------------
    def _paint_background(self, slide, ast) -> None:
        colors = self.colors
        if ast.get("bg"):
            bg = ast["bg"]
            try:
                fill = slide.background.fill
                fill.solid()
                from .utils import hex_to_pptx_rgb

                fill.fore_color.rgb = hex_to_pptx_rgb(bg, colors["bg"])
                self._bg_is_gradient = False
                return
            except Exception:
                pass
        try:
            fill = slide.background.fill
            fill.solid()
            from .utils import hex_to_pptx_rgb

            if ast.get("layout") in ("cover", "end"):
                fill.fore_color.rgb = hex_to_pptx_rgb(colors["cover_grad"][0])
            else:
                fill.fore_color.rgb = hex_to_pptx_rgb(colors["bg"])
        except Exception:
            add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, fill=colors["bg"])
        if ast.get("layout") in ("cover", "end", "section") and self.decor:
            grad = colors.get("cover_grad") or [colors["bg"], colors["bg_alt"]]
            panel = add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, fill=grad[0])
            panel.shadow.inherit = False
            gradient_fill(panel, grad[0], grad[1], angle=115)

    def _chrome(self, slide, ast, index: int, total: int) -> None:
        layout = ast.get("layout")
        if layout in ("cover", "end"):
            return
        y = SLIDE_H - 0.62
        left = self.footer_text or self.deck["meta"].get("author") or ""
        if left:
            box, tf = add_textbox(slide, MARGIN_X, y, CONTENT_W - 1.0, 0.3, anchor="middle", wrap=False)
            p = tf.paragraphs[0]
            run = p.add_run()
            run.text = left
            set_run_font(run, family=self.fonts["body"], ea_family=self.fonts["ea"], size_pt=self.sizes["small"], color=self.colors["muted"])
        if self.page_numbers:
            box, tf = add_textbox(slide, SLIDE_W - MARGIN_X - 0.9, y, 0.9, 0.3, anchor="middle", wrap=False)
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.RIGHT
            run = p.add_run()
            run.text = f"{index:02d}"
            set_run_font(run, family=self.fonts["body"], ea_family=self.fonts["ea"], size_pt=self.sizes["small"], color=self.colors["muted"])

    def _add_notes(self, slide, ast) -> None:
        notes = (ast.get("notes") or "").strip()
        if not notes:
            return
        try:
            slide.notes_slide.notes_text_frame.text = notes
        except Exception:
            pass

    # ------------------------------------------------------------------
    # shared pieces
    # ------------------------------------------------------------------
    def _title(self, slide, ast, *, size: Optional[float] = None, underline: Optional[bool] = None) -> float:
        inlines = ast.get("title") or []
        size = size or self.sizes["title"]
        top = self.title_top
        kicker = self._kicker_text(ast)
        if kicker:
            self._draw_kicker(slide, kicker, top)
            top += max(0.34, self.sizes.get("kicker", 10.5) * 2.6 / 72.0)
        if not inlines:
            # no heading at all: the preamble of a note, so the text starts at the
            # top margin (a split-off page keeps its title, it never lands here)
            return top if kicker else 0.0
        if underline is None:
            underline = self.title_rule
        text = plain_text(inlines)
        lines = self.measurer.width_em(text, self.fonts["title"], True) / max(1.0, self.measurer.capacity_em(CONTENT_W, size))
        lines = max(1, math.ceil(lines - 0.02))
        while lines > 2 and size > self.sizes["title"] * 0.62:
            size *= 0.92
            lines = max(1, math.ceil(self.measurer.width_em(text, self.fonts["title"], True) / max(1.0, self.measurer.capacity_em(CONTENT_W, size)) - 0.02))
        h = lines * size * 1.16 / 72.0
        box, tf = add_textbox(slide, MARGIN_X, top, CONTENT_W, h + 0.06, anchor="top")
        self._fill_paragraph(tf.paragraphs[0], inlines, size=size, color=self.colors["title"], bold=True, font=self.fonts["title"], line_spacing=1.04)
        y = top + h
        rule = self._rule_geometry(underline)
        if rule:
            width, thickness, color = rule
            gap = 0.30 if width > 1.2 else 0.12
            add_rect(slide, MARGIN_X, y + gap, width, thickness, fill=color)
            return y + gap + thickness
        return y

    def _rule_geometry(self, spec) -> Optional[Tuple[float, float, str]]:
        """Width / height / colour of the line under a title, or ``None``."""
        if not spec:
            return None
        color = self.colors.get("title_rule") or self.colors["accent"]
        name = "stub" if spec is True else str(spec).lower()
        if name in ("stub", "accent", "true", "short"):
            return (0.72, 0.055, color)
        if name in ("half", "half-width"):
            ratio = self.rule_width if 0 < self.rule_width <= 1 else self.rule_width / CONTENT_W
            return (CONTENT_W * ratio, self.rule_thickness, color)
        if name in ("full", "line", "wide"):
            return (CONTENT_W, self.rule_thickness, color)
        return None

    def _kicker_text(self, ast) -> str:
        """The small label above a title: explicit > current section."""
        if not self.kicker_on:
            return ""
        text = (ast.get("kicker") or "").strip()
        if not text and self.kicker_from_section:
            text = (ast.get("section") or "").strip()
        if not text:
            return ""
        # latin labels look better tracked out in caps; CJK keeps its own casing
        return text.upper() if all(ord(c) < 128 for c in text) else text

    def _draw_kicker(self, slide, text: str, y: float, *, color: Optional[str] = None) -> float:
        size = self.sizes.get("kicker", 10.5)
        box, tf = add_textbox(slide, MARGIN_X, y, CONTENT_W, size * 2.0 / 72.0, anchor="middle", wrap=False)
        p = tf.paragraphs[0]
        run = p.add_run()
        run.text = text
        set_run_font(
            run,
            family=self.fonts["body"],
            ea_family=self.fonts["ea"],
            size_pt=size,
            bold=True,
            color=color or self.colors["accent"],
        )
        set_letter_spacing(run, 1.6)
        return y + size * 2.0 / 72.0

    def _fill_paragraph(
        self,
        p,
        inlines: Sequence[Dict[str, Any]],
        *,
        size: float,
        color: str,
        bold: bool = False,
        italic: bool = False,
        font: Optional[str] = None,
        line_spacing: Optional[float] = None,
        code_color: Optional[str] = None,
        mono_size: Optional[float] = None,
    ) -> None:
        font = font or self.fonts["body"]
        if line_spacing:
            p.line_spacing = line_spacing
        for seg in inlines:
            if seg["type"] != "text":
                continue
            run = p.add_run()
            run.text = seg.get("text", "")
            is_code = bool(seg.get("code"))
            faded = bool(seg.get("muted"))  # breadcrumb in front of a title
            set_run_font(
                run,
                family=self.fonts["mono"] if is_code else font,
                ea_family=self.fonts["ea"],
                size_pt=(mono_size or size * 0.92) if is_code else size,
                bold=(bold or bool(seg.get("bold"))) and not faded,
                italic=italic or bool(seg.get("italic")),
                color=self.colors["muted"] if faded else ((code_color or self.colors["accent"]) if is_code else color),
                underline=bool(seg.get("link")),
            )

    def _has_math(self, inlines: Sequence[Dict[str, Any]]) -> bool:
        return any(seg.get("type") == "math" for seg in inlines or [])

    # ------------------------------------------------------------------
    # text flow (with inline formula support)
    # ------------------------------------------------------------------
    def _flow_text(
        self,
        slide,
        inlines: Sequence[Dict[str, Any]],
        x: float,
        y: float,
        w: float,
        h: float,
        *,
        size: float,
        color: str,
        font: Optional[str] = None,
        bold: bool = False,
        italic: bool = False,
        align: str = "left",
        line_spacing: float = 1.32,
        bullet: Optional[str] = None,
        bullet_color: Optional[str] = None,
        bullet_level: int = 0,
        anchor: str = "top",
    ) -> None:
        font = font or self.fonts["body"]
        if not self._has_math(inlines):
            indent = 0.34 * (bullet_level + 1) if bullet else 0.0
            box, tf = add_textbox(slide, x, y, w, h, anchor=anchor)
            p = tf.paragraphs[0]
            p.alignment = ALIGN.get(align, PP_ALIGN.LEFT)
            if bullet:
                p.line_spacing = line_spacing
                set_bullet(
                    p,
                    char=bullet,
                    color=bullet_color or self.colors["accent"],
                    indent_in=0.34,
                    level=bullet_level,
                    font=self.fonts["ea"],
                )
            else:
                p.line_spacing = line_spacing
            self._fill_paragraph(p, inlines, size=size, color=color, bold=bold, italic=italic, font=font)
            self._maybe_autofit(tf, inlines, size, w - indent, h, line_spacing)
            return

        self._flow_with_math(
            slide,
            inlines,
            x,
            y,
            w,
            h,
            size=size,
            color=color,
            font=font,
            bold=bold,
            italic=italic,
            align=align,
            line_spacing=line_spacing,
            bullet=bullet,
            bullet_color=bullet_color or self.colors["accent"],
            bullet_level=bullet_level,
            anchor=anchor,
        )

    def _maybe_autofit(self, tf, inlines, size: float, w: float, h: float, line_spacing: float) -> None:
        text = plain_text(inlines)
        per_line = max(1.0, self.measurer.capacity_em(max(w, 0.5), size))
        lines = sum(max(1, math.ceil(self.measurer.width_em(part, self.fonts["body"]) / per_line - 0.02)) for part in text.split("\n"))
        need = lines * size * line_spacing / 72.0
        if need > h + 0.02:
            set_norm_autofit(tf, max(0.55, h / need))

    def _flow_with_math(
        self,
        slide,
        inlines,
        x,
        y,
        w,
        h,
        *,
        size,
        color,
        font,
        bold,
        italic,
        align,
        line_spacing,
        bullet,
        bullet_color,
        bullet_level,
        anchor,
    ) -> None:
        indent = 0.34 * (bullet_level + 1) if bullet else 0.0
        atoms = self._build_atoms(inlines, size, font, bold, italic, color)
        cap = max(0.5, w - indent)

        # line breaking
        lines: List[List[Dict[str, Any]]] = [[]]
        used = 0.0
        for atom in atoms:
            if atom["kind"] == "break":
                lines.append([])
                used = 0.0
                continue
            aw = atom["w"]
            if used + aw > cap and lines[-1]:
                lines.append([])
                used = 0.0
                if atom["kind"] == "text" and atom["text"].strip() == "":
                    continue
            lines[-1].append(atom)
            used += aw

        line_h = size * line_spacing / 72.0
        total_h = len(lines) * line_h
        start_y = y
        if anchor == "middle":
            start_y = y + max(0.0, (h - total_h) / 2)
        elif anchor == "bottom":
            start_y = y + max(0.0, h - total_h)
        if total_h > h:
            self.warnings.append("含公式的段落可能超出文本框，请缩短内容")

        cy = start_y
        for li, line in enumerate(lines):
            line_w = sum(a["w"] for a in line)
            if align == "center":
                cx = x + indent + max(0.0, (cap - line_w) / 2)
            elif align == "right":
                cx = x + indent + max(0.0, cap - line_w)
            else:
                cx = x + indent
            if bullet and li == 0:
                bsize = size * 0.95
                box, tf = add_textbox(slide, x, cy + (line_h - bsize * 1.3 / 72) / 2, indent - 0.06, bsize * 1.3 / 72, anchor="middle", wrap=False)
                p = tf.paragraphs[0]
                run = p.add_run()
                run.text = bullet
                set_run_font(run, family=self.fonts["ea"], ea_family=self.fonts["ea"], size_pt=bsize, color=bullet_color, bold=True)
            self._draw_line(slide, line, cx, cy, line_h, size, color, font, bold, italic)
            cy += line_h

    def _build_atoms(self, inlines, size, font, bold, italic, color) -> List[Dict[str, Any]]:
        atoms: List[Dict[str, Any]] = []
        for seg in inlines:
            st = seg.get("type")
            if st == "text":
                style = {
                    "bold": bool(seg.get("bold")) or bold,
                    "italic": bool(seg.get("italic")) or italic,
                    "code": bool(seg.get("code")),
                }
                for piece in _split_words(seg.get("text", "")):
                    if piece == BREAK:
                        atoms.append({"kind": "break"})
                        continue
                    fam = self.fonts["mono"] if style["code"] else font
                    fsize = size * 0.92 if style["code"] else size
                    atoms.append(
                        {
                            "kind": "text",
                            "text": piece,
                            "w": self.measurer.width_in(piece, fsize, fam, style["bold"]),
                            "size": fsize,
                            "font": fam,
                            **style,
                        }
                    )
            elif st == "math":
                img = self.math.render(seg.get("tex", ""), color=color, font_size=size * 1.4)
                if img.width:
                    # place the picture at the size it was rendered for: the PNG was
                    # drawn at 1.4x, so scale it back by the same factor. Anything that
                    # depends on the ink height makes one-letter variables look huge.
                    h_in = (img.height / float(self.math.dpi or 220)) / 1.4
                    h_in = max(h_in, size * 0.9 / 72.0)
                    atoms.append({"kind": "math", "path": img.path, "h": h_in, "w": h_in * img.aspect})
                else:
                    atoms.append(
                        {
                            "kind": "text",
                            "text": seg.get("tex", ""),
                            "w": self.measurer.width_in(seg.get("tex", ""), size, self.fonts["mono"]),
                            "size": size,
                            "font": self.fonts["mono"],
                            "bold": False,
                            "italic": False,
                            "code": False,
                        }
                    )
        return atoms

    def _draw_line(self, slide, line, x, y, line_h, size, color, font, bold, italic) -> None:
        cx = x
        pending: Optional[Dict[str, Any]] = None

        def flush() -> None:
            nonlocal pending, cx
            if not pending:
                return
            tw = max(pending["w"], 0.05)
            # a little slack: measured widths differ slightly from PowerPoint's own
            # shaping, and `wrap=False` means the extra room is never visible
            box, tf = add_textbox(slide, cx, y, tw + 0.35, line_h, anchor="middle", wrap=False)
            p = tf.paragraphs[0]
            p.line_spacing = 1.0
            run = p.add_run()
            run.text = pending["text"]
            set_run_font(
                run,
                family=pending["font"],
                ea_family=self.fonts["ea"],
                size_pt=pending["size"],
                bold=pending["bold"],
                italic=pending["italic"],
                color=self.colors["accent"] if pending["code"] else color,
            )
            cx += tw
            pending = None

        for atom in line:
            if atom["kind"] == "text":
                if pending and (
                    pending["bold"],
                    pending["italic"],
                    pending["code"],
                    pending["font"],
                    pending["size"],
                ) == (atom["bold"], atom["italic"], atom["code"], atom["font"], atom["size"]):
                    pending = {**pending, "text": pending["text"] + atom["text"], "w": pending["w"] + atom["w"]}
                else:
                    flush()
                    pending = dict(atom)
            else:
                flush()
                try:
                    slide.shapes.add_picture(
                        atom["path"],
                        Inches(cx),
                        Inches(y + (line_h - atom["h"]) / 2 + size * 0.04 / 72.0),
                        height=Inches(atom["h"]),
                    )
                except Exception:
                    pass
                cx += atom["w"]
        flush()

    # ------------------------------------------------------------------
    # blocks
    # ------------------------------------------------------------------
    def _block_height(self, block: Dict[str, Any], w: float, size: float) -> float:
        t = block["type"]
        if t == "paragraph":
            return self._text_height(block.get("inlines", []), size, w, 1.35) + 0.06
        if t == "subhead":
            return size * 1.3 / 72.0 + 0.16
        if t == "bullets":
            total = 0.0
            for item in block.get("items", []):
                lvl = int(item.get("level", 0))
                iw = w - 0.34 * (lvl + 1)
                total += self._text_height(item.get("inlines", []), size, iw, 1.32) + 0.11
                for child in item.get("children", []):
                    total += self._block_height(child, iw - 0.3, size * 0.92)
            return total
        if t == "code":
            lines = (block.get("code") or "").count("\n") + 1
            code_size = self._code_font_size(block, w, size * 0.72)
            return lines * code_size * 1.42 / 72.0 + 0.52 + (0.34 if block.get("caption") else 0)
        if t == "table":
            rows = len(block.get("rows") or []) + (1 if block.get("header") else 0)
            cap = 0.46 if block.get("caption") else 0.0
            if self.table_style == "booktabs":
                # rows cannot render shorter than text + cell margins, so reserve that
                return max(0.4, rows) * 0.44 + 0.22 + cap
            return max(0.4, rows) * min(0.5, size * 1.9 / 72.0) + 0.16 + cap
        if t == "quote":
            return self._text_height(block.get("inlines", []), size * 1.12, w - 0.5, 1.5) + 0.35
        if t == "math":
            img = self.math.render(block.get("tex", ""), color=self.colors["math"], font_size=size * 1.3)
            if img.width:
                # displayed height is bounded by the slide width, but it shrinks a
                # little with the type size, which is what auto-fit relies on
                hh = min(2.4, max(0.6, (w * 0.58) / max(img.aspect, 0.15))) * (size / 19.0) ** 0.5
            else:
                hh = 1.2
            return hh + (0.36 if block.get("caption") else 0) + 0.1
        if t == "image":
            return min(w * 0.68, 4.1) + self._caption_height(self._caption_source(block), w)
        if t == "divider":
            return 0.3
        return 0.4

    def _text_height(self, inlines, size: float, w: float, spacing: float) -> float:
        text = plain_text(inlines)
        if not text:
            return 0.0
        cap = max(1.0, self.measurer.capacity_em(max(w, 0.6), size))
        lines = 0
        for part in text.split("\n"):
            lines += max(1, math.ceil(self.measurer.width_em(part, self.fonts["body"]) / cap - 0.02))
        return lines * size * spacing / 72.0

    def _code_font_size(self, block: Dict[str, Any], w: float, preferred: float) -> float:
        lines = (block.get("code") or "").split("\n") or [""]
        longest = max((code_line_em(ln) for ln in lines), default=10)
        avail = max(1.0, w - 0.7)
        size = preferred
        if longest > 0:
            size = min(size, max(8.0, avail * 72.0 / longest))
        return max(7.5, size)

    def _plan(
        self, blocks: Sequence[Dict[str, Any]], w: float, base: float, avail_h: float, grow: bool = True
    ) -> Tuple[List[Dict[str, Any]], float]:
        gap = GAP if len(blocks) < 4 else GAP * 0.72
        gap_total = gap * max(0, len(blocks) - 1)

        def measure(size: float):
            plans = [{"block": b, "h": self._block_height(b, w, size)} for b in blocks]
            return plans, sum(p["h"] for p in plans) + gap_total

        chosen = None
        for scale in (1.0, 0.95, 0.9, 0.85, 0.8, 0.75, 0.7, 0.65):
            plans, total = measure(base * scale)
            if total <= avail_h:
                chosen = (plans, base * scale, total, scale)
                break

        if chosen is None:
            size = base * 0.65
            plans, total = measure(size)
            avail = max(0.4, avail_h - gap_total)
            flexible = [p for p in plans if p["block"]["type"] in ("image", "math")]
            rigid = sum(p["h"] for p in plans if p["block"]["type"] not in ("image", "math"))
            if flexible and rigid + 0.5 * len(flexible) <= avail:
                # figures and formulas scale freely; text does not, or it overlaps
                # whatever comes after it
                per = max(0.5, (avail - rigid) / len(flexible))
                for plan in flexible:
                    plan["h"] = per
            elif total > avail:
                k = avail / total if total > 0 else 1.0
                for plan in plans:
                    plan["h"] = max(0.3, plan["h"] * k)
            where = f"第 {self._page_no} 页"
            if self._page_title:
                where += f"「{self._page_title}」"
            self.warnings.append(f"{where} 内容偏多，已自动压缩排版，建议拆分或精简")
            return plans, size

        plans, size, total, scale = chosen
        # sparse slides: grow the type a little so the page does not look empty
        if grow and total < avail_h * 0.55 and scale >= 1.0:
            for factor in (1.1, 1.2, 1.26):
                if factor > 1.28:
                    break
                p2, t2 = measure(base * factor)
                if t2 <= avail_h * 0.94:
                    plans, size, total = p2, base * factor, t2
        return plans, size

    def _render_flow(
        self,
        slide,
        blocks,
        x: float,
        y: float,
        w: float,
        h: float,
        base_size: float,
        align: str = "left",
        grow: bool = True,
        valign: str = "auto",
    ) -> float:
        blocks = [b for b in blocks if b["type"] != "column-break"]
        if not blocks:
            return 0.0
        plans, size = self._plan(blocks, w, base_size, h, grow=grow)
        gap = GAP if len(plans) < 4 else GAP * 0.72
        total_h = sum(p["h"] for p in plans) + gap * max(0, len(plans) - 1)
        cy = y
        if valign == "top":
            cy = y
        elif total_h < h * 0.66:
            # sparse page: centre it, but not so far down that the title floats alone
            cy = y + min((h - total_h) / 2, 1.0)
        for plan in plans:
            self._draw_block(slide, plan["block"], x, cy, w, plan["h"], size, align=align)
            cy += plan["h"] + gap
        self._last_flow_bottom = cy - gap
        return cy - y - gap

    def _draw_block(self, slide, block, x: float, y: float, w: float, h: float, size: float, align: str = "left") -> None:
        t = block["type"]
        if t == "paragraph":
            self._flow_text(slide, block["inlines"], x, y, w, h, size=size, color=self.colors["text"], align=align, line_spacing=1.35)
        elif t == "subhead":
            box, tf = add_textbox(slide, x, y, w, h, anchor="middle")
            p = tf.paragraphs[0]
            self._fill_paragraph(p, block.get("inlines", []), size=size * 0.92, color=self.colors["accent"], bold=True)
        elif t == "bullets":
            self._draw_bullets(slide, block, x, y, w, size)
        elif t == "code":
            self._draw_code(slide, block, x, y, w, h, size)
        elif t == "table":
            self._draw_table(slide, block, x, y, w, h, size)
        elif t == "quote":
            self._draw_quote(slide, block, x, y, w, h, size)
        elif t == "image":
            self._draw_image(slide, block, x, y, w, h)
        elif t == "math":
            self._draw_math(slide, block, x, y, w, h, size)
        elif t == "divider":
            add_line(slide, x, y + h / 2, x + w * 0.3, y + h / 2, self.colors["border"], 1.0)

    def _draw_bullets(self, slide, block, x: float, y: float, w: float, size: float) -> None:
        items = block.get("items", [])
        if not items:
            return
        ordered = bool(block.get("ordered"))

        def item_indent(level: int) -> float:
            return 0.34 * (level + 1)

        heights = [
            self._text_height(it.get("inlines", []), size, w - item_indent(int(it.get("level", 0))), 1.32) + 0.1
            for it in items
        ]
        total = sum(heights)

        if any(self._has_math(it.get("inlines", [])) for it in items):
            # inline formulas need manual positioning: fall back to one box per item
            cy = y
            for idx, item in enumerate(items):
                lvl = int(item.get("level", 0))
                ih = heights[idx]
                if ordered and lvl == 0:
                    box, tf = add_textbox(slide, x, cy, item_indent(lvl) - 0.04, size * 1.32 / 72.0, anchor="middle", wrap=False)
                    run = tf.paragraphs[0].add_run()
                    run.text = f"{idx + 1}."
                    set_run_font(run, family=self.fonts["body"], ea_family=self.fonts["ea"], size_pt=size, bold=True, color=self.colors["accent"])
                    self._flow_text(slide, item.get("inlines", []), x + item_indent(lvl), cy, w - item_indent(lvl), ih, size=size, color=self.colors["text"], line_spacing=1.32)
                else:
                    self._flow_text(
                        slide,
                        item.get("inlines", []),
                        x,
                        cy,
                        w,
                        ih,
                        size=size,
                        color=self.colors["text"],
                        line_spacing=1.32,
                        bullet="◦" if lvl else "•",
                        bullet_level=lvl,
                    )
                cy += ih
            return

        box, tf = add_textbox(slide, x, y, w, max(0.4, total * 1.06), anchor="top")
        first = True
        for item in items:
            lvl = int(item.get("level", 0))
            p = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            p.line_spacing = 1.32
            p.space_before = Pt(0)
            p.space_after = Pt(size * 0.52)
            set_bullet(
                p,
                char="◦" if lvl else "•",
                color=self.colors["accent"],
                indent_in=0.34,
                level=lvl,
                numbered=ordered,
                font=self.fonts["ea"],
            )
            self._fill_paragraph(p, item.get("inlines", []), size=size, color=self.colors["text"], line_spacing=1.32)
            for child in item.get("children", []):
                if child["type"] == "paragraph" and child.get("inlines"):
                    cp = tf.add_paragraph()
                    cp.line_spacing = 1.3
                    cp.space_after = Pt(size * 0.3)
                    set_bullet(cp, char="◦", color=self.colors["muted"], indent_in=0.34, level=lvl + 1, font=self.fonts["ea"])
                    self._fill_paragraph(cp, child["inlines"], size=size * 0.92, color=self.colors["muted"])

    def _draw_code(self, slide, block, x: float, y: float, w: float, h: float, size: float) -> None:
        colors = self.colors
        lines = (block.get("code") or "").split("\n") or [""]
        pad_x, pad_y = 0.28, 0.22
        # every ASCII glyph has the same advance in a monospace face, so the line
        # width is simply the glyph count — measuring it with the prose table
        # (where a "." is half a capital) under-counted long comment lines by a
        # third and let them run out of the panel.
        longest = max((code_line_em(ln) for ln in lines), default=10.0)
        # keep a visible gutter on the right: a listing that ends exactly on the
        # box edge looks clipped the moment the renderer rounds a glyph advance
        width_limit = (w - 2 * pad_x - 0.18) * 72.0 / max(longest, 1.0)
        height_limit = (max(h, 0.8) - 2 * pad_y) * 72.0 / max(len(lines) * 1.42, 1.0)
        code_size = max(8.0, min(width_limit, height_limit, 21.0, self.sizes["code"] * 1.7))
        line_h = code_size * 1.42 / 72.0
        natural_h = len(lines) * line_h + 2 * pad_y
        cap_h = 0.34 if block.get("caption") else 0.0  # room for the caption below
        avail = max(0.6, h - cap_h)
        panel_h = min(avail, natural_h)
        panel_y = y + max(0.0, (h - cap_h - panel_h) / 2)
        add_rect(
            slide,
            x,
            panel_y,
            w,
            panel_h,
            fill=colors["code_bg"],
            shape=MSO_SHAPE.ROUNDED_RECTANGLE,
            radius=0.09,
            line=mix(colors["code_bg"], colors["bg"], 0.22),
            line_width=0.75,
        )
        add_rect(slide, x, panel_y + 0.12, 0.05, max(0.2, panel_h - 0.24), fill=colors["accent"], alpha=0.55)

        # the panel was sized from the same line height, so a listing that exactly
        # fits must not lose its last line to a rounding error
        max_lines = max(1, int((panel_h - 2 * pad_y) / line_h + 0.02))
        show = list(lines[:max_lines])
        if len(lines) > max_lines:
            show[-1] = show[-1] + "  …"
        box, tf = add_textbox(slide, x + pad_x, panel_y + pad_y, w - 2 * pad_x, max(0.4, panel_h - 2 * pad_y), anchor="top")
        tf.word_wrap = False
        first = True
        for line in show:
            p = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            p.line_spacing = 1.42
            p.alignment = PP_ALIGN.LEFT
            clear_bullet(p)
            if not line:
                run = p.add_run()
                run.text = " "
                set_run_font(run, family=self.fonts["mono"], ea_family=self.fonts["ea"], size_pt=code_size, color=colors["code_text"])
                continue
            for text, kind in tokenize(line, block.get("lang", "")):
                run = p.add_run()
                run.text = text
                color = {
                    "kw": colors["code_keyword"],
                    "str": colors["code_string"],
                    "num": colors["code_number"],
                    "com": colors["code_comment"],
                    "fn": colors["code_func"],
                    "op": colors["code_op"],
                }.get(kind, colors["code_text"])
                set_run_font(run, family=self.fonts["mono"], ea_family=self.fonts["ea"], size_pt=code_size, color=color)
        if block.get("caption"):
            cb, ctf = add_textbox(slide, x, panel_y + panel_h + 0.08, w, 0.3, anchor="middle", wrap=False)
            run = ctf.paragraphs[0].add_run()
            run.text = block["caption"]
            set_run_font(run, family=self.fonts["body"], ea_family=self.fonts["ea"], size_pt=self.sizes["small"], color=colors["muted"])

    # ---------------------------------------------------------------- tables
    _NUMERIC_CELL_RE = re.compile(
        r"^[-+±]?\s*\d[\d,　 ]*(?:\.\d+)?\s*(?:%|‰)?\s*(?:M|K|B|k|ms|s|ms|GB|MB|TB|×|x|pt|px|nm|℃)?$",
        re.I,
    )

    def _numeric_columns(self, rows: List[List[Any]], ncols: int) -> set:
        """Columns whose body cells are (mostly) numbers — right align them."""
        out = set()
        for c in range(ncols):
            vals = [plain_text(r[c]).strip() for r in rows if c < len(r) and plain_text(r[c]).strip()]
            if len(vals) < 2:
                continue
            hits = sum(1 for v in vals if self._NUMERIC_CELL_RE.match(v))
            if hits >= max(2, int(len(vals) * 0.7)):
                out.add(c)
        return out

    def _numbered(self, caption: str, kind: str) -> str:
        """Prefix a caption with 图 1 / 表 2 when the theme numbers captions."""
        caption = (caption or "").strip()
        if not caption or not self.number_captions:
            return caption
        label = str(self.caption_labels.get(kind) or "").strip()
        if not label:
            return caption
        if re.match(rf"^{re.escape(label)}\s*\d+", caption) or re.match(r"^(?:fig(?:ure)?|tab(?:le)?|eq)\b\.?\s*\d+", caption, re.I):
            return caption
        if kind == "figure":
            self._fig_no += 1
            n = self._fig_no
        elif kind == "table":
            self._tbl_no += 1
            n = self._tbl_no
        else:
            return caption
        return f"{label} {n}\u3000{caption}"

    def _draw_caption(self, slide, x: float, y: float, w: float, text: str, kind: str = "figure", anchor: str = "middle") -> None:
        if not text:
            return
        color = self.colors["text"] if kind == "table" else self.colors["muted"]
        box, tf = add_textbox(slide, x, y, w, 0.3, anchor=anchor)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = text
        set_run_font(run, family=self.fonts["body"], ea_family=self.fonts["ea"], size_pt=self.sizes["small"], color=color)

    def _draw_table(self, slide, block, x: float, y: float, w: float, h: float, size: float) -> float:
        colors = self.colors
        header = block.get("header") or []
        rows = block.get("rows") or []
        ncols = max(len(header), max((len(r) for r in rows), default=0), 1)
        all_rows = ([header] if header else []) + rows
        if not all_rows:
            return y
        booktabs = self.table_style == "booktabs"
        caption = block.get("caption") or ""
        cap_h = 0.0
        if caption:
            # table captions sit above the rules, the way journals typeset them
            self._draw_caption(slide, x, y + 0.04, w, self._numbered(caption, "table"), kind="table", anchor="bottom")
            cap_h = 0.46
        # column widths weighted by content length
        weights = []
        for c in range(ncols):
            longest = 0
            for row in all_rows:
                if c < len(row):
                    longest = max(longest, len(plain_text(row[c])))
            weights.append(max(4, min(longest, 42)))
        total_w = sum(weights)
        widths = [w * weight / total_w for weight in weights]
        font_size = min(size * 0.86, 15.5)
        nrows = len(all_rows)
        row_h = min(0.52, max(0.36 if booktabs else 0.32, (h - cap_h - 0.05) / max(1, nrows)))
        tbl_shape = slide.shapes.add_table(nrows, ncols, Inches(x), Inches(y + cap_h), Inches(w), Inches(row_h * nrows))
        table = tbl_shape.table
        reset_table_style(table)
        for i, cw in enumerate(widths):
            table.columns[i].width = Inches(cw)
        for r in range(nrows):
            table.rows[r].height = Inches(row_h)

        numeric = self._numeric_columns(rows, ncols) if booktabs else set()

        for r, row in enumerate(all_rows):
            is_head = bool(header) and r == 0
            for c in range(ncols):
                cell = table.cell(r, c)
                if booktabs:
                    # no fills, no vertical rules: only the three classic rules
                    cell.fill.background()
                else:
                    cell.fill.solid()
                    if is_head:
                        cell.fill.fore_color.rgb = _rgb(colors["table_header_bg"])
                    else:
                        cell.fill.fore_color.rgb = _rgb(colors["table_alt_bg"] if (r % 2 == 0 and r > 1) else colors["table_row_bg"])
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                if booktabs:
                    set_cell_margins(cell, 0.12, 0.12, 0.05, 0.05)
                    rule = colors.get("table_rule") or colors["table_border"]
                    if is_head:
                        set_cell_borders(cell, {"T": (rule, 1.5), "B": (rule, 0.75)})
                    elif r == nrows - 1:
                        set_cell_borders(cell, {"B": (rule, 1.5)})
                    else:
                        set_cell_borders(cell, {})
                else:
                    set_cell_margins(cell, 0.1, 0.1, 0.05, 0.05)
                    set_cell_border(cell, color=colors["table_border"], width_pt=0.75, edges=("B",))
                tf = cell.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                p.alignment = PP_ALIGN.RIGHT if c in numeric else PP_ALIGN.LEFT
                inlines = row[c] if c < len(row) else []
                self._fill_paragraph(
                    p,
                    inlines,
                    size=font_size,
                    color=colors["table_header_text"] if is_head else colors["text"],
                    bold=is_head,
                )
        return y + cap_h + row_h * nrows

    def _draw_quote(self, slide, block, x: float, y: float, w: float, h: float, size: float) -> None:
        colors = self.colors
        add_rect(slide, x, y + 0.05, 0.06, max(0.4, h - 0.2), fill=colors["quote_bar"])
        qsize = min(size * 1.22, self.sizes["quote"])
        self._flow_text(
            slide,
            block.get("inlines", []),
            x + 0.36,
            y,
            w - 0.36,
            h - (0.3 if block.get("cite") else 0),
            size=qsize,
            color=colors["title"],
            italic=True,
            line_spacing=1.42,
        )
        if block.get("cite"):
            box, tf = add_textbox(slide, x + 0.36, y + h - 0.34, w, 0.3, anchor="middle", wrap=False)
            run = tf.paragraphs[0].add_run()
            run.text = "— " + block["cite"]
            set_run_font(run, family=self.fonts["body"], ea_family=self.fonts["ea"], size_pt=self.sizes["small"] + 1, color=colors["muted"])

    def _caption_source(self, block: Dict[str, Any]) -> str:
        """Explicit caption first; markdown alt text doubles as one in paper mode."""
        cap = (block.get("caption") or "").strip()
        if not cap and self.caption_from_alt:
            cap = (block.get("alt") or "").strip()
        return cap

    def _caption_height(self, text: str, w: float) -> float:
        if not text:
            return 0.0
        size = self.sizes["small"]
        em = self.measurer.width_em(text, self.fonts["body"], False) / max(1.0, self.measurer.capacity_em(w, size))
        return 0.32 if em <= 1.0 else 0.6

    def _draw_image(self, slide, block, x: float, y: float, w: float, h: float) -> None:
        raw = self._caption_source(block)
        caption = self._numbered(raw, "figure") if raw else ""
        cap_h = self._caption_height(caption, w)
        path = self.resolver.resolve(block.get("src", ""))
        if not path:
            add_rect(slide, x, y, w, h - cap_h, fill=self.colors["bg_alt"], line=self.colors["border"], radius=0.08, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
            return
        try:
            pic = add_picture_fit(slide, path, x, y, w, h - cap_h)
        except Exception as exc:  # a format python-pptx cannot embed
            self.resolver.warnings.append(f"图片无法嵌入（{exc}）：{block.get('src', '')}")
            add_rect(slide, x, y, w, h - cap_h, fill=self.colors["bg_alt"], line=self.colors["border"], radius=0.08, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
            return
        if self.image_border:
            # a hairline keeps screenshots from floating on white
            pic.line.color.rgb = _rgb(self.colors["border"])
            pic.line.width = Pt(1.25)
        if caption:
            box, tf = add_textbox(slide, x, y + h - cap_h, w, cap_h, anchor="top")
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            run = p.add_run()
            run.text = caption
            set_run_font(run, family=self.fonts["body"], ea_family=self.fonts["ea"], size_pt=self.sizes["small"], color=self.colors["muted"])

    def _draw_math(self, slide, block, x: float, y: float, w: float, h: float, size: float) -> None:
        img = self.math.render(block.get("tex", ""), color=self.colors["math"], font_size=size * 1.35)
        if not img.width:
            return
        cap_h = 0.32 if block.get("caption") else 0.0
        avail_h = max(0.5, h - cap_h)
        eq = ""
        if self.equation_numbers:
            self._eq_no += 1
            eq = f"({self._eq_no})"
        img_h = min(avail_h, (w * (0.86 if eq else 0.92)) / max(img.aspect, 0.12))
        img_w = img_h * img.aspect
        px = x + (w - img_w) / 2
        py = y + (avail_h - img_h) / 2
        slide.shapes.add_picture(img.path, Inches(px), Inches(py), width=Inches(img_w), height=Inches(img_h))
        if eq:
            box, tf = add_textbox(slide, x + w - 0.9, py + img_h / 2 - 0.18, 0.9, 0.36, anchor="middle", wrap=False)
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.RIGHT
            run = p.add_run()
            run.text = eq
            set_run_font(run, family=self.fonts["body"], ea_family=self.fonts["ea"], size_pt=max(11.0, size * 0.9), color=self.colors["text"])
        if block.get("caption"):
            box, tf = add_textbox(slide, x, y + avail_h + 0.04, w, 0.28, anchor="middle", wrap=False)
            tf.paragraphs[0].alignment = PP_ALIGN.CENTER
            run = tf.paragraphs[0].add_run()
            run.text = block["caption"]
            set_run_font(run, family=self.fonts["body"], ea_family=self.fonts["ea"], size_pt=self.sizes["small"], color=self.colors["muted"])

    # ------------------------------------------------------------------
    # layouts
    # ------------------------------------------------------------------
    def _layout_cover(self, slide, ast) -> None:
        colors = self.colors
        if self.decor:
            # decorative rings
            ring = add_rect(slide, SLIDE_W - 4.2, -1.5, 6.4, 6.4, fill=None, line=colors["accent"], line_width=1.2, shape=MSO_SHAPE.OVAL)
            set_fill_alpha(ring, 0.0)
            try:
                ring.line.color.rgb = _rgb(mix(colors["accent"], colors["bg"], 0.55))
            except Exception:
                pass
            add_rect(slide, SLIDE_W - 2.6, 1.0, 2.6, 2.6, fill=colors["accent"], shape=MSO_SHAPE.OVAL, alpha=0.12)

        inlines = ast.get("title") or []
        size = self.sizes["cover_title"]
        text = plain_text(inlines)
        cap = self.measurer.capacity_em(CONTENT_W * 0.84, size)
        lines = max(1, math.ceil(self.measurer.width_em(text, self.fonts["title"], True) / max(1.0, cap) - 0.02))
        while lines > 3 and size > self.sizes["cover_title"] * 0.6:
            size *= 0.9
            lines = max(1, math.ceil(self.measurer.width_em(text, self.fonts["title"], True) / max(1.0, self.measurer.capacity_em(CONTENT_W * 0.84, size)) - 0.02))
        title_h = lines * size * 1.16 / 72.0

        kicker = self._kicker_text(ast)
        kick_h = max(0.34, self.sizes.get("kicker", 10.5) * 2.6 / 72.0) if kicker else 0.0
        total_h = title_h + (0.9 if ast.get("subtitle") else 0.0) + kick_h
        top = max(1.6, (SLIDE_H - total_h) / 2 - 0.35)
        if kicker:
            self._draw_kicker(slide, kicker, top, color=colors["accent"])
            top += kick_h
        if self.decor:
            add_rect(slide, MARGIN_X, top - 0.42, 0.62, 0.07, fill=colors["accent"])
        box, tf = add_textbox(slide, MARGIN_X, top, CONTENT_W * 0.86, title_h + 0.1, anchor="top")
        self._fill_paragraph(tf.paragraphs[0], inlines, size=size, color=colors["title"], bold=True, font=self.fonts["title"], line_spacing=1.04)
        if ast.get("subtitle"):
            sub_y = top + title_h + (0.22 if self.decor else 0.36)
            box, tf = add_textbox(slide, MARGIN_X + 0.02, sub_y, CONTENT_W * 0.8, 0.6, anchor="top")
            self._fill_paragraph(tf.paragraphs[0], ast["subtitle"], size=self.sizes["cover_subtitle"], color=colors["text"], font=self.fonts["body"], line_spacing=1.3)

        meta_parts = [str(ast.get("author") or "").strip(), str(ast.get("date") or "").strip()]
        meta = "   ·   ".join([m for m in meta_parts if m])
        if meta:
            box, tf = add_textbox(slide, MARGIN_X, SLIDE_H - 1.05, CONTENT_W, 0.4, anchor="middle", wrap=False)
            run = tf.paragraphs[0].add_run()
            run.text = meta
            set_run_font(run, family=self.fonts["body"], ea_family=self.fonts["ea"], size_pt=self.sizes["small"] + 2, color=colors["muted"])
        if self.decor:
            add_rect(slide, MARGIN_X, SLIDE_H - 1.18, 1.1, 0.035, fill=colors["accent"], alpha=0.6)
        else:
            # a hairline instead of a coloured dash: quieter, more "paper" like
            add_line(slide, MARGIN_X, SLIDE_H - 1.18, MARGIN_X + CONTENT_W, SLIDE_H - 1.18, colors["border"], 0.9)

    def _layout_end(self, slide, ast) -> None:
        colors = self.colors
        inlines = ast.get("title") or [{"type": "text", "text": "Thank you"}]
        box, tf = add_textbox(slide, MARGIN_X, SLIDE_H / 2 - 1.1, CONTENT_W, 1.4, anchor="bottom")
        tf.paragraphs[0].alignment = PP_ALIGN.CENTER
        self._fill_paragraph(tf.paragraphs[0], inlines, size=self.sizes["cover_title"] * 0.86, color=colors["title"], bold=True, font=self.fonts["title"])
        if self.decor:
            add_rect(slide, SLIDE_W / 2 - 0.45, SLIDE_H / 2 + 0.5, 0.9, 0.06, fill=colors["accent"])
        body = ast.get("blocks") or []
        if body:
            self._render_flow(slide, body, MARGIN_X + 2.4, SLIDE_H / 2 + 0.85, CONTENT_W - 4.8, 1.6, self.sizes["body"], align="center")

    def _layout_section(self, slide, ast) -> None:
        colors = self.colors
        idx = ast.get("index", 1)
        if not self.decor:
            # quiet section page: small blue index, big title, hairline under
            body_top = SLIDE_H / 2 - 1.15
            box, tf = add_textbox(slide, MARGIN_X, body_top - 0.52, 2.0, 0.34, anchor="middle", wrap=False)
            run = tf.paragraphs[0].add_run()
            run.text = f"{idx:02d}"
            set_run_font(run, family=self.fonts["body"], ea_family=self.fonts["ea"], size_pt=self.sizes.get("kicker", 10.5) + 1, bold=True, color=colors["accent"])
            set_letter_spacing(run, 1.4)
            inlines = ast.get("title") or []
            box, tf = add_textbox(slide, MARGIN_X, body_top, CONTENT_W * 0.82, 1.1, anchor="top")
            self._fill_paragraph(tf.paragraphs[0], inlines, size=self.sizes["section_title"], color=colors["title"], bold=True, font=self.fonts["title"], line_spacing=1.1)
            add_line(slide, MARGIN_X, body_top + 0.92, MARGIN_X + 1.6, body_top + 0.92, colors["accent"], 2.0)
            if ast.get("subtitle"):
                box, tf = add_textbox(slide, MARGIN_X, body_top + 1.12, CONTENT_W * 0.7, 0.8, anchor="top")
                self._fill_paragraph(tf.paragraphs[0], ast["subtitle"], size=self.sizes["body"], color=colors["text"], font=self.fonts["body"], line_spacing=1.35)
            if ast.get("blocks"):
                self._render_flow(slide, ast["blocks"], MARGIN_X, body_top + 1.26, CONTENT_W * 0.78, 1.6, self.sizes["body"])
            return
        # oversized ghost number, tinted towards the background
        box, tf = add_textbox(slide, SLIDE_W - 4.9, 0.35, 4.4, 3.4, anchor="top", wrap=False)
        tf.paragraphs[0].alignment = PP_ALIGN.RIGHT
        run = tf.paragraphs[0].add_run()
        run.text = f"{idx:02d}"
        set_run_font(
            run,
            family=self.fonts["title"],
            ea_family=self.fonts["ea"],
            size_pt=168,
            bold=True,
            color=mix(colors["accent"], colors["bg"], 0.80),
        )
        body_top = SLIDE_H / 2 - 1.3
        add_rect(slide, MARGIN_X, body_top + 0.1, 0.14, 1.5, fill=colors["accent"])
        inlines = ast.get("title") or []
        size = self.sizes["section_title"]
        box, tf = add_textbox(slide, MARGIN_X + 0.55, body_top, CONTENT_W - 1.0, 1.1, anchor="top")
        self._fill_paragraph(tf.paragraphs[0], inlines, size=size, color=colors["title"], bold=True, font=self.fonts["title"], line_spacing=1.1)
        if ast.get("subtitle"):
            box, tf = add_textbox(slide, MARGIN_X + 0.57, body_top + 0.95, CONTENT_W - 1.6, 0.8, anchor="top")
            self._fill_paragraph(tf.paragraphs[0], ast["subtitle"], size=self.sizes["body"], color=colors["text"], font=self.fonts["body"], line_spacing=1.35)
        if ast.get("blocks"):
            self._render_flow(slide, ast["blocks"], MARGIN_X + 0.57, body_top + 1.55, CONTENT_W - 1.6, 2.0, self.sizes["body"])

    def _body_top(self, bottom: float) -> float:
        """Where the text starts on this page.

        Normally just under the title. A page with neither a heading nor a
        section label is a preamble (the lead-in of a note): pushing it down to
        the body margin left a hole where a title should have been.
        """
        if bottom <= 0:
            return 1.15
        return max(BODY_Y, bottom + self.body_gap)

    def _layout_bullets(self, slide, ast) -> None:
        bottom = self._title(slide, ast)
        y = self._body_top(bottom)
        h = SLIDE_H - y - 0.85
        self._render_flow(
            slide,
            ast.get("blocks") or [],
            MARGIN_X,
            y,
            CONTENT_W,
            h,
            self.sizes["body"],
            valign="top" if bottom <= 0 else "auto",
        )

    def _layout_code(self, slide, ast) -> None:
        bottom = self._title(slide, ast)
        y = self._body_top(bottom)
        h = SLIDE_H - y - 0.8
        blocks = ast.get("blocks") or []
        codes = [b for b in blocks if b["type"] == "code"]
        # text before the first listing goes on top, text after the last one below
        first = next((i for i, b in enumerate(blocks) if b["type"] == "code"), 0)
        last = max((i for i, b in enumerate(blocks) if b["type"] == "code"), default=-1)
        before = [b for b in blocks[:first] if b["type"] in ("paragraph", "subhead")]
        after = [b for b in blocks[last + 1 :] if b["type"] in ("paragraph", "subhead")]
        cursor = y
        if before:
            # reserve what the lead-in actually needs, or it spills onto the listing
            lead_h = min(h * 0.45, sum(self._block_height(b, CONTENT_W, self.sizes["body"]) for b in before) + 0.1)
            used = self._render_flow(slide, before, MARGIN_X, cursor, CONTENT_W, lead_h, self.sizes["body"])
            cursor += used + 0.14
        tail_h = 0.0
        if after:
            tail_h = min(
                h * 0.4,
                sum(self._block_height(b, CONTENT_W, self.sizes["body"] * 0.95) for b in after) + 0.1,
            )
        if codes:
            remaining = max(1.0, y + h - cursor - tail_h) - GAP * (len(codes) - 1)
            weights = [max(1, (c.get("code") or "").count("\n") + 1) for c in codes]
            total_w = sum(weights)
            for c, wt in zip(codes, weights):
                slot = max(0.8, remaining * wt / total_w)
                self._draw_code(slide, c, MARGIN_X, cursor, CONTENT_W, slot, self.sizes["code"])
                cursor += slot + GAP
        if after:
            self._render_flow(
                slide, after, MARGIN_X, y + h - tail_h, CONTENT_W, tail_h, self.sizes["body"] * 0.95
            )

    def _layout_table(self, slide, ast) -> None:
        bottom = self._title(slide, ast)
        y = self._body_top(bottom)
        h = SLIDE_H - y - 0.85
        blocks = ast.get("blocks") or []
        tables = [b for b in blocks if b["type"] == "table"]
        rest = [b for b in blocks if b["type"] != "table"]
        # leave room for the trailing paragraph so the table never runs into it
        rest_h = 0.0
        if rest:
            rest_h = sum(self._block_height(b, CONTENT_W, self.sizes["body"] * 0.92) for b in rest) + 0.18
        avail = max(1.2, h - rest_h)
        cursor = y
        if len(tables) == 1 and not rest:
            cap = 0.46 if tables[0].get("caption") else 0.0
            rows = len(tables[0].get("rows") or []) + (1 if tables[0].get("header") else 0)
            row_h = min(0.52, max(0.36, (avail - cap - 0.05) / max(1, rows)))
            table_h = row_h * rows + cap
            cursor = y + max(0.0, (avail - table_h) / 2)
        for b in tables:
            cursor = self._draw_table(slide, b, MARGIN_X, cursor, CONTENT_W, max(0.6, avail - (cursor - y)), self.sizes["body"]) + 0.24
        if rest:
            top = max(cursor, y + avail + 0.12)
            self._render_flow(slide, rest, MARGIN_X, top, CONTENT_W, max(0.5, y + h - top), self.sizes["body"] * 0.92, valign="top")

    def _draw_images(self, slide, imgs: Sequence[Dict[str, Any]], x: float, y: float, w: float, h: float) -> None:
        """Draw one or more figures in the given area — never silently drop one."""
        if not imgs:
            return
        if len(imgs) == 1:
            self._draw_image(slide, imgs[0], x, y, w, h)
            return
        gap = 0.2
        if len(imgs) <= 3:
            slot = (h - gap * (len(imgs) - 1)) / len(imgs)
            for i, img in enumerate(imgs):
                self._draw_image(slide, img, x, y + i * (slot + gap), w, slot)
            return
        cols = 2
        rows = int(math.ceil(len(imgs) / cols))
        cw = (w - gap * (cols - 1)) / cols
        ch = (h - gap * (rows - 1)) / rows
        for i, img in enumerate(imgs):
            r, c = divmod(i, cols)
            self._draw_image(slide, img, x + c * (cw + gap), y + r * (ch + gap), cw, ch)

    def _layout_image(self, slide, ast) -> None:
        bottom = self._title(slide, ast)  # a split-off page repeats the section title
        y = self._body_top(bottom)
        h = SLIDE_H - y - 0.8
        imgs = [b for b in ast.get("blocks") or [] if b["type"] == "image"]
        rest = [b for b in ast.get("blocks") or [] if b["type"] != "image"]
        img_h = h - (0.9 if rest else 0)
        self._draw_images(slide, imgs, MARGIN_X, y, CONTENT_W, img_h)
        if rest:
            self._render_flow(slide, rest, MARGIN_X, y + img_h + 0.12, CONTENT_W, 0.8, self.sizes["body"] * 0.9)

    def _image_aspect(self, block) -> float:
        """Width / height of a figure, 0 when it cannot be read."""
        path = self.resolver.resolve(block.get("src", ""))
        if not path:
            return 0.0
        try:
            from PIL import Image

            with Image.open(path) as im:
                return (im.width / im.height) if im.height else 0.0
        except Exception:
            return 0.0

    def _layout_image_right(self, slide, ast) -> None:
        bottom = self._title(slide, ast)
        y = self._body_top(bottom)
        h = SLIDE_H - y - 0.85
        blocks = ast.get("blocks") or []
        imgs = [b for b in blocks if b["type"] == "image"]
        rest = [b for b in blocks if b["type"] != "image"]
        if imgs and self._image_aspect(imgs[0]) > 3.2:
            # a very wide screenshot (a cropped table row, a toolbar) is unreadable
            # in a half-width column: run it full bleed and put the text underneath
            tail_h = 0.0
            if rest:
                needed = sum(
                    self._block_height(b, CONTENT_W, self.sizes["body"] * 0.92) for b in rest
                ) + GAP * max(0, len(rest) - 1)
                tail_h = min(h * 0.5, max(0.9, needed))
            self._draw_images(slide, imgs, MARGIN_X, y, CONTENT_W, max(1.2, h - tail_h - 0.12))
            if rest:
                self._render_flow(
                    slide, rest, MARGIN_X, y + h - tail_h, CONTENT_W, tail_h, self.sizes["body"] * 0.92
                )
            return
        text_w = CONTENT_W * 0.46
        img_x = MARGIN_X + text_w + 0.5
        img_w = CONTENT_W - text_w - 0.5
        if rest:
            # text starts right under the title instead of floating in the middle
            self._render_flow(slide, rest, MARGIN_X, y, text_w, h, self.sizes["body"], grow=False, valign="top")
        self._draw_images(slide, imgs, img_x, y, img_w, h)

    def _layout_quote(self, slide, ast) -> None:
        blocks = ast.get("blocks") or []
        quotes = [b for b in blocks if b["type"] == "quote"]
        self._title(slide, ast, underline=False)
        y = 2.3
        h = SLIDE_H - y - 1.4
        for q in quotes:
            self._draw_quote(slide, q, MARGIN_X + 0.4, y, CONTENT_W - 0.8, h, self.sizes["body"] * 1.1)

    def _layout_math(self, slide, ast) -> None:
        bottom = self._title(slide, ast)
        y = self._body_top(bottom)
        h = SLIDE_H - y - 0.9
        maths = [b for b in ast.get("blocks") or [] if b["type"] == "math"]
        rest = [b for b in ast.get("blocks") or [] if b["type"] != "math"]
        if maths:
            self._draw_math(slide, maths[0], MARGIN_X, y, CONTENT_W, h - (1.0 if rest else 0), self.sizes["body"] * 1.1)
        if rest:
            self._render_flow(slide, rest, MARGIN_X, y + h - 0.9, CONTENT_W, 0.9, self.sizes["body"] * 0.9)

    def _layout_columns(self, slide, ast) -> None:
        bottom = self._title(slide, ast)
        y = self._body_top(bottom)
        h = SLIDE_H - y - 0.85
        blocks = ast.get("blocks") or []
        left: List[Dict[str, Any]] = []
        right: List[Dict[str, Any]] = []
        target = left
        for b in blocks:
            if b["type"] == "column-break":
                # a break before any content (or a duplicate) is ignored
                if left or target is right:
                    target = right
                continue
            target.append(b)
        gap = 0.7
        cw = (CONTENT_W - gap) / 2
        # both columns start at the same baseline, otherwise headings drift apart
        self._render_flow(slide, left, MARGIN_X, y, cw, h, self.sizes["body"], grow=False, valign="top")
        left_bottom = self._last_flow_bottom
        if right:
            self._render_flow(slide, right, MARGIN_X + cw + gap, y, cw, h, self.sizes["body"], grow=False, valign="top")
            divider_x = MARGIN_X + cw + gap / 2
            add_line(slide, divider_x, y + 0.06, divider_x, max(left_bottom, self._last_flow_bottom), self.colors["border"], 1.0)


def italic_default(seg) -> bool:
    return bool(seg.get("italic"))


def _rgb(hex_color: str):
    from .utils import hex_to_pptx_rgb

    return hex_to_pptx_rgb(hex_color)


def build_deck(
    deck: Dict[str, Any],
    theme: Dict[str, Any],
    *,
    page_numbers: bool = True,
    footer_text: Optional[str] = None,
    math_engine: str = "auto",
    base_dir: str = ".",
) -> Tuple[Presentation, List[str]]:
    builder = DeckBuilder(
        deck,
        theme,
        math_renderer=MathRenderer(engine=math_engine),
        page_numbers=page_numbers,
        footer_text=footer_text,
        base_dir=base_dir,
    )
    prs = builder.build()
    return prs, builder.warnings
