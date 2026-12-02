"""Development helper: render a .pptx to PNG images so you can eyeball layout.

This is *not* a faithful PowerPoint renderer — it re-draws shapes and text with
Pillow using approximate metrics. It is good enough to spot overlaps, clipped
text and bad spacing while iterating on the templates.

    python tools/pptx_preview.py deck.pptx -o previews --width 1600
"""

from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path
from typing import List, Optional, Sequence, Tuple

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu

EMU_PER_PT = 12700


def find_font(family: str, bold: bool = False, italic: bool = False, cjk: bool = False) -> Optional[str]:
    from matplotlib import font_manager

    candidates = []
    if cjk:
        candidates += ["Microsoft YaHei", "SimHei", "PingFang SC", "Noto Sans CJK SC", "Source Han Sans SC", "SimSun"]
    if family:
        candidates.append(family)
    candidates += ["DejaVu Sans"]
    for name in candidates:
        try:
            path = font_manager.findfont(
                font_manager.FontProperties(family=name, weight="bold" if bold else "normal"),
                fallback_to_default=False,
            )
            if path and os.path.exists(path):
                return path
        except Exception:
            continue
    return None


def has_cjk(text: str) -> bool:
    return any(ord(c) > 0x2E80 for c in text or "")


class Renderer:
    def __init__(self, prs: Presentation, width: int = 1600):
        self.prs = prs
        self.scale = width / prs.slide_width
        self.width = width
        self.height = int(prs.slide_height * self.scale)
        self._fonts: dict = {}

    def px(self, emu) -> float:
        return float(emu) * self.scale

    def font(self, family: str, px: int, bold=False, italic=False, cjk=False):
        key = (family, px, bold, italic, cjk)
        if key in self._fonts:
            return self._fonts[key]
        path = find_font(family, bold, italic, cjk)
        try:
            f = ImageFont.truetype(path, px) if path else ImageFont.load_default()
        except Exception:
            f = ImageFont.load_default()
        self._fonts[key] = f
        return f

    # -- colour helpers --------------------------------------------------
    def solid_color(self, shape, elem_name: str = "fill") -> Optional[Tuple[int, int, int, int]]:
        from pptx.oxml.ns import qn

        spPr = shape._element.spPr if hasattr(shape._element, "spPr") else None
        if spPr is None:
            return None
        node = spPr.find(qn("a:solidFill"))
        if node is None:
            return None
        clr = node[0]
        hexv = clr.get("val") if clr.get("val") else "000000"
        alpha_el = clr.find(qn("a:alpha"))
        alpha = int(alpha_el.get("val")) / 100000 if alpha_el is not None else 1.0
        if len(hexv) == 6:
            rgb = tuple(int(hexv[i : i + 2], 16) for i in (0, 2, 4))
        else:
            rgb = (0, 0, 0)
        return rgb + (int(255 * alpha),)

    def fill_of(self, shape):
        try:
            node = shape._element.spPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}gradFill")
            if node is not None:
                from pptx.oxml.ns import qn

                stops = node.findall(qn("a:gsLst") + "/" + qn("a:gs"))
                if len(stops) >= 2:
                    def col(el):
                        c = el.find(qn("a:srgbClr"))
                        v = c.get("val")
                        return tuple(int(v[i : i + 2], 16) for i in (0, 2, 4))

                    return ("grad", col(stops[0]), col(stops[-1]))
        except Exception:
            pass
        return self.solid_color(shape)

    # -- drawing ---------------------------------------------------------
    def draw_shape(self, img, shape) -> None:
        draw = ImageDraw.Draw(img, "RGBA")
        kind = str(shape.shape_type)
        if shape.shape_type == 13 or "PICTURE" in kind:
            self.draw_picture(img, shape)
            return
        if shape.has_table if hasattr(shape, "has_table") else False:
            self.draw_table(img, shape)
            return
        if shape.shape_type == 9 or "LINE" in kind:
            self.draw_line(draw, shape)
            return
        self.draw_autoshape(img, shape)
        if shape.has_text_frame and shape.text_frame.text.strip():
            self.draw_text(img, shape)

    def draw_line(self, draw, shape) -> None:
        color = (120, 120, 120, 255)
        width = 1
        try:
            rgb = shape.line.color.rgb
            color = (rgb[0], rgb[1], rgb[2], 255)
            width = max(1, int(self.px(shape.line.width or Emu(EMU_PER_PT)) / 0.75))
        except Exception:
            pass
        draw.line(
            [self.px(shape.left), self.px(shape.top), self.px(shape.left + shape.width), self.px(shape.top + shape.height)],
            fill=color,
            width=width,
        )

    def draw_autoshape(self, img, shape) -> None:
        draw = ImageDraw.Draw(img, "RGBA")
        x0, y0 = self.px(shape.left), self.px(shape.top)
        x1, y1 = x0 + self.px(shape.width), y0 + self.px(shape.height)
        fill = self.fill_of(shape)
        prst = None
        try:
            prst = shape._element.spPr.find(
                "{http://schemas.openxmlformats.org/drawingml/2006/main}prstGeom"
            ).get("prst")
        except Exception:
            pass
        if fill is None or (fill is not None and not fill):
            return
        if isinstance(fill, tuple) and fill and fill[0] == "grad":
            top, bottom = fill[1], fill[2]
            steps = max(1, int(y1 - y0))
            for i in range(steps):
                t = i / max(1, steps - 1)
                c = tuple(int(top[j] + (bottom[j] - top[j]) * t) for j in range(3))
                draw.line([(x0, y0 + i), (x1, y0 + i)], fill=c + (255,))
        elif prst == "ellipse":
            draw.ellipse([x0, y0, x1, y1], fill=fill)
        elif prst == "roundRect":
            draw.rounded_rectangle([x0, y0, x1, y1], radius=max(4, min(x1 - x0, y1 - y0) * 0.08), fill=fill)
        else:
            draw.rectangle([x0, y0, x1, y1], fill=fill)

    def draw_picture(self, img, shape) -> None:
        try:
            blob = shape.image.blob
            import io

            pic = Image.open(io.BytesIO(blob)).convert("RGBA")
        except Exception:
            return
        x0, y0 = int(self.px(shape.left)), int(self.px(shape.top))
        w, h = max(1, int(self.px(shape.width))), max(1, int(self.px(shape.height)))
        pic = pic.resize((w, h), Image.LANCZOS)
        img.alpha_composite(pic, (x0, y0))

    def draw_text(self, img, shape) -> None:
        draw = ImageDraw.Draw(img, "RGBA")
        tf = shape.text_frame
        left = self.px(shape.left) + self.px(tf.margin_left or 0)
        right = self.px(shape.left + shape.width) - self.px(tf.margin_right or 0)
        top = self.px(shape.top) + self.px(tf.margin_top or 0)
        bottom = self.px(shape.top + shape.height) - self.px(tf.margin_bottom or 0)
        max_w = max(10, right - left)
        # PowerPoint honours word_wrap=False by letting long lines run past the
        # box; code blocks rely on that. Wrapping them here would draw a preview
        # nobody will ever see in PowerPoint.
        wrap_w = 10 ** 6 if tf.word_wrap is False else max_w

        lines: List = []
        auto_no = 0
        for p in tf.paragraphs:
            p_size = None
            for r in p.runs:
                if r.font.size:
                    p_size = max(p_size or 0, r.font.size.pt)
            size_pt = p_size or 18.0
            spacing = p.line_spacing if isinstance(p.line_spacing, float) else 1.22
            line_h = size_pt * spacing * EMU_PER_PT * self.scale
            cur: List = []
            cur_w = 0.0
            bullet = self.bullet_of(p)
            if self.is_numbered(p):
                auto_no += 1
                bullet = f"{auto_no}."
            start_idx = len(lines)
            hang = self.indent_px(p) if bullet else 0.0
            avail = wrap_w - hang
            wrapped = False
            for r in p.runs:
                txt = r.text
                if not txt:
                    continue
                sz = r.font.size.pt if r.font.size else size_pt
                bold = bool(r.font.bold)
                italic = bool(r.font.italic)
                fam = r.font.name or "Segoe UI"
                color = (40, 40, 40, 255)
                try:
                    c = r.font.color.rgb
                    color = (c[0], c[1], c[2], 255)
                except Exception:
                    pass
                f = self.font(fam, max(6, int(round(sz * EMU_PER_PT * self.scale))), bold, italic, has_cjk(txt))
                for piece in self.wrap(txt, f, avail - cur_w):
                    if piece is None:
                        lines.append((cur, line_h, 0.0 if not wrapped else hang))
                        wrapped = True
                        cur, cur_w = [], 0.0
                        continue
                    cur.append((piece, f, color))
                    cur_w += f.getlength(piece) if hasattr(f, "getlength") else len(piece) * sz
            lines.append((cur, line_h, 0.0 if not wrapped else hang))
            if bullet and len(lines) > start_idx:
                bf = self.font("Segoe UI", max(6, int(round(size_pt * EMU_PER_PT * self.scale))), True, False, False)
                lines[start_idx][0].insert(0, (bullet + " ", bf, (120, 120, 120, 255)))

        total_h = sum(row[1] for row in lines)
        anchor = tf.vertical_anchor
        y = top
        if anchor == MSO_ANCHOR.MIDDLE:
            y = top + max(0, (bottom - top - total_h) / 2)
        elif anchor == MSO_ANCHOR.BOTTOM:
            y = top + max(0, bottom - top - total_h)
        for line, line_h, hang in lines:
            width = sum(f.getlength(t) if hasattr(f, "getlength") else len(t) * 10 for t, f, _ in line)
            align = None
            if tf.paragraphs:
                align = tf.paragraphs[0].alignment
            x = left + hang
            if align == PP_ALIGN.CENTER:
                x = left + (max_w - width) / 2
            elif align == PP_ALIGN.RIGHT:
                x = left + max_w - width
            for text, f, color in line:
                draw.text((x, y), text, font=f, fill=color)
                x += f.getlength(text) if hasattr(f, "getlength") else len(text) * 10
            y += line_h

    def is_numbered(self, p) -> bool:
        try:
            from pptx.oxml.ns import qn

            pPr = p._p.pPr
            return pPr is not None and pPr.find(qn("a:buAutoNum")) is not None
        except Exception:
            return False

    def bullet_of(self, p) -> str:
        try:
            from pptx.oxml.ns import qn

            pPr = p._p.pPr
            if pPr is None:
                return ""
            el = pPr.find(qn("a:buChar"))
            return el.get("char") if el is not None else ""
        except Exception:
            return ""

    def indent_px(self, p) -> float:
        try:
            pPr = p._p.pPr
            marL = pPr.get("marL") or 0
            return self.px(int(marL))
        except Exception:
            return 0.0

    def wrap(self, text: str, font, max_w: float):
        """Yield pieces; ``None`` means "hard line break"."""
        if max_w <= 5:
            yield text
            return
        buf = ""
        for ch in text:
            if ch == "\n":
                if buf:
                    yield buf
                buf = ""
                yield None
                continue
            buf += ch
            if font.getlength(buf) > max_w:
                # PowerPoint breaks at spaces and, failing that, right after a
                # hyphen or slash (``citation-`` / ``count``); only break inside
                # a word when neither exists.
                cut = buf.rfind(" ")
                if cut > 0:
                    yield buf[:cut]
                    buf = buf[cut + 1 :]
                else:
                    hyphen = max(buf.rfind("-"), buf.rfind("/"))
                    if hyphen > 2 and len(buf) - hyphen < 24 and font.getlength(buf[: hyphen + 1]) <= max_w:
                        yield buf[: hyphen + 1]
                        buf = buf[hyphen + 1 :]
                    else:
                        yield buf[:-1]
                        buf = buf[-1]
                yield None
        if buf:
            yield buf

    def draw_table(self, img, shape) -> None:
        draw = ImageDraw.Draw(img, "RGBA")
        table = shape.table
        y_emu = shape.top
        for r, row in enumerate(table.rows):
            row_h = row.height
            x_emu = shape.left
            for c, col in enumerate(table.columns):
                col_w = col.width
                cell = table.cell(r, c)
                try:
                    rgb = cell.fill.fore_color.rgb
                    draw.rectangle(
                        [self.px(x_emu), self.px(y_emu), self.px(x_emu + col_w), self.px(y_emu + row_h)],
                        fill=(rgb[0], rgb[1], rgb[2], 255),
                    )
                except Exception:
                    pass
                self.draw_cell_rules(draw, cell, x_emu, y_emu, col_w, row_h)
                self.draw_text(img, _CellProxy(cell, x_emu, y_emu, col_w, row_h))
                x_emu += col_w
            y_emu += row_h

    def draw_cell_rules(self, draw, cell, x, y, w, h) -> None:
        """Draw the per-edge cell borders written by ``pptkit.set_cell_borders``."""
        from pptx.oxml.ns import qn

        tcPr = cell._tc.tcPr
        if tcPr is None:
            return
        edges = {"a:lnL": ((x, y), (x, y + h)), "a:lnR": ((x + w, y), (x + w, y + h)),
                 "a:lnT": ((x, y), (x + w, y)), "a:lnB": ((x, y + h), (x + w, y + h))}
        for tag, (p0, p1) in edges.items():
            ln = tcPr.find(qn(tag))
            if ln is None:
                continue
            solid = ln.find(qn("a:solidFill"))
            if solid is None:
                continue
            clr = solid.find(qn("a:srgbClr"))
            if clr is None:
                continue
            val = clr.get("val") or "000000"
            if len(val) != 6:
                continue
            rgb = tuple(int(val[i : i + 2], 16) for i in (0, 2, 4))
            try:
                width = max(1, int(round(self.px(int(ln.get("w") or 12700)))))
            except Exception:
                width = 1
            draw.line([self.px(p0[0]), self.px(p0[1]), self.px(p1[0]), self.px(p1[1])], fill=rgb + (255,), width=width)

    def render(self, index: int) -> Image.Image:
        slide = self.prs.slides[index]
        img = Image.new("RGBA", (self.width, self.height), (255, 255, 255, 255))
        bg = slide.background
        try:
            rgb = bg.fill.fore_color.rgb
            img.paste(Image.new("RGBA", img.size, (rgb[0], rgb[1], rgb[2], 255)), (0, 0))
        except Exception:
            pass
        for shape in slide.shapes:
            layer = Image.new("RGBA", img.size, (0, 0, 0, 0))
            try:
                self.draw_shape(layer, shape)
                img.alpha_composite(layer)
            except Exception as exc:  # pragma: no cover
                print(f"  ! shape skipped: {exc}")
        return img.convert("RGB")


class _CellProxy:
    """Give a table cell the few attributes ``draw_text`` needs."""

    def __init__(self, cell, left, top, w, h):
        self.left, self.top, self.width, self.height = int(left), int(top), int(w), int(h)
        tf = cell.text_frame
        if tf.margin_left is None:
            tf.margin_left = 0
        if tf.margin_right is None:
            tf.margin_right = 0
        if tf.margin_top is None:
            tf.margin_top = 0
        if tf.margin_bottom is None:
            tf.margin_bottom = 0
        self.text_frame = cell.text_frame
        self.shape_type = None
        self._element = cell._tc
        tf = cell.text_frame
        tf.margin_left = tf.margin_left or 0
        tf.margin_right = tf.margin_right or 0
        tf.margin_top = tf.margin_top or 0
        tf.margin_bottom = tf.margin_bottom or 0

    def __getattr__(self, item):
        return None


def main(argv: Optional[Sequence[str]] = None) -> int:
    ap = argparse.ArgumentParser(description="pptx -> PNG (approximate, for QA)")
    ap.add_argument("pptx")
    ap.add_argument("-o", "--out", default="previews")
    ap.add_argument("--width", type=int, default=1600)
    ap.add_argument("--pages", default="", help="e.g. 1,3-5")
    args = ap.parse_args(argv)

    prs = Presentation(args.pptx)
    renderer = Renderer(prs, args.width)
    outdir = Path(args.out)
    outdir.mkdir(parents=True, exist_ok=True)

    wanted = None
    if args.pages:
        wanted = set()
        for part in args.pages.split(","):
            if "-" in part:
                a, b = part.split("-")
                wanted.update(range(int(a), int(b) + 1))
            else:
                wanted.add(int(part))

    for i in range(len(prs.slides)):
        if wanted and (i + 1) not in wanted:
            continue
        img = renderer.render(i)
        path = outdir / f"slide-{i + 1:02d}.png"
        img.save(path)
        print(f"wrote {path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
