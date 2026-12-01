"""Thin helpers over python-pptx that fill its gaps (bullets, borders, ...)."""

from __future__ import annotations

from typing import Dict, Iterable, Optional, Sequence, Tuple

from lxml import etree
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

from .utils import hex_to_pptx_rgb

ALIGN = {
    "left": PP_ALIGN.LEFT,
    "center": PP_ALIGN.CENTER,
    "right": PP_ALIGN.RIGHT,
    "justify": PP_ALIGN.JUSTIFY,
}

ANCHOR = {
    "top": MSO_ANCHOR.TOP,
    "middle": MSO_ANCHOR.MIDDLE,
    "bottom": MSO_ANCHOR.BOTTOM,
}


def clean_hex(value: str, default: str = "#000000") -> str:
    return value.lstrip("#") if value else default.lstrip("#")


def rgb(value: str, default: str = "#000000") -> RGBColor:
    return hex_to_pptx_rgb(value, default)


# ---------------------------------------------------------------------------
# text
# ---------------------------------------------------------------------------


def set_run_font(
    run,
    *,
    family: str = "Segoe UI",
    ea_family: Optional[str] = None,
    size_pt: Optional[float] = None,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    color: Optional[str] = None,
    underline: Optional[bool] = None,
) -> None:
    f = run.font
    if family:
        f.name = family
    if size_pt:
        f.size = Pt(size_pt)
    if bold is not None:
        f.bold = bold
    if italic is not None:
        f.italic = italic
    if underline is not None:
        f.underline = underline
    if color:
        f.color.rgb = rgb(color)
    if ea_family or family:
        rPr = run._r.get_or_add_rPr()
        for tag in ("a:ea", "a:cs"):
            el = rPr.find(qn(tag))
            if el is None:
                el = etree.SubElement(rPr, qn(tag))
            el.set("typeface", ea_family or family)


def set_letter_spacing(run, spacing_pt: float = 1.2) -> None:
    """Tracking (character spacing), which python-pptx does not expose."""
    rPr = run._r.get_or_add_rPr()
    rPr.set("spc", str(int(round(spacing_pt * 100))))


def set_norm_autofit(text_frame, scale: Optional[float] = None) -> None:
    """Use PowerPoint's "shrink text on overflow" with our own fontScale hint."""
    bodyPr = text_frame._txBody.find(qn("a:bodyPr"))
    if bodyPr is None:
        return
    for tag in ("a:noAutofit", "a:spAutoFit", "a:normAutofit"):
        for el in bodyPr.findall(qn(tag)):
            bodyPr.remove(el)
    el = etree.SubElement(bodyPr, qn("a:normAutofit"))
    if scale and scale < 0.999:
        el.set("fontScale", str(int(round(scale * 100000))))
        el.set("lnSpcReduction", str(int(round((1 - max(scale, 0.5)) * 20000))))


def add_textbox(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    anchor: str = "top",
    margins: Tuple[float, float, float, float] = (0, 0, 0, 0),
    wrap: bool = True,
):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = wrap
    tf.margin_left = Inches(margins[0])
    tf.margin_top = Inches(margins[1])
    tf.margin_right = Inches(margins[2])
    tf.margin_bottom = Inches(margins[3])
    tf.vertical_anchor = ANCHOR.get(anchor, MSO_ANCHOR.TOP)
    return box, tf


def set_bullet(
    paragraph,
    *,
    char: str = "•",
    color: Optional[str] = None,
    size_pct: float = 100.0,
    indent_in: float = 0.30,
    level: int = 0,
    font: str = "Arial",
    numbered: bool = False,
) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pPr.set("marL", str(int(Inches(indent_in * (level + 1)))))
    pPr.set("indent", str(-int(Inches(indent_in))))
    for tag in (
        "a:buNone",
        "a:buChar",
        "a:buAutoNum",
        "a:buClr",
        "a:buClrTx",
        "a:buSzPct",
        "a:buSzTx",
        "a:buFont",
        "a:buFontTx",
    ):
        for el in pPr.findall(qn(tag)):
            pPr.remove(el)
    if color:
        buClr = etree.SubElement(pPr, qn("a:buClr"))
        etree.SubElement(buClr, qn("a:srgbClr")).set("val", clean_hex(color))
    etree.SubElement(pPr, qn("a:buSzPct")).set("val", str(int(size_pct * 1000)))
    etree.SubElement(pPr, qn("a:buFont")).set("typeface", font)
    if numbered:
        etree.SubElement(pPr, qn("a:buAutoNum")).set("type", "arabicPeriod")
    else:
        etree.SubElement(pPr, qn("a:buChar")).set("char", char)


def clear_bullet(paragraph) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    for tag in ("a:buChar", "a:buAutoNum"):
        for el in pPr.findall(qn(tag)):
            pPr.remove(el)
    if pPr.find(qn("a:buNone")) is None:
        etree.SubElement(pPr, qn("a:buNone"))


# ---------------------------------------------------------------------------
# shapes
# ---------------------------------------------------------------------------


def add_rect(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    fill: Optional[str] = None,
    line: Optional[str] = None,
    line_width: float = 1.0,
    shape=MSO_SHAPE.RECTANGLE,
    radius: Optional[float] = None,
    alpha: Optional[float] = None,
):
    try:
        sp = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    except Exception:
        sp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sp.shadow.inherit = False
    if fill:
        sp.fill.solid()
        sp.fill.fore_color.rgb = rgb(fill)
        if alpha is not None:
            set_fill_alpha(sp, alpha)
    else:
        sp.fill.background()
    if line:
        sp.line.color.rgb = rgb(line)
        sp.line.width = Pt(line_width)
    else:
        sp.line.fill.background()
    if radius is not None and shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        try:
            sp.adjustments[0] = max(0.0, min(0.5, radius / max(min(w, h), 0.01)))
        except Exception:
            pass
    if sp.has_text_frame:
        sp.text_frame.word_wrap = True
        sp.text_frame.margin_left = 0
        sp.text_frame.margin_right = 0
        sp.text_frame.margin_top = 0
        sp.text_frame.margin_bottom = 0
    return sp


def set_fill_alpha(shape, alpha: float) -> None:
    try:
        spPr = shape.fill._xPr
        solid = spPr.find(qn("a:solidFill"))
        if solid is None:
            return
        clr = solid[0]
        for el in clr.findall(qn("a:alpha")):
            clr.remove(el)
        etree.SubElement(clr, qn("a:alpha")).set("val", str(int(max(0.0, min(1.0, alpha)) * 100000)))
    except Exception:
        pass


def gradient_fill(shape, c1: str, c2: str, angle: float = 90.0) -> None:
    try:
        shape.fill.gradient()
        stops = shape.fill.gradient_stops
        stops[0].color.rgb = rgb(c1)
        stops[0].position = 0.0
        if len(stops) > 1:
            stops[1].color.rgb = rgb(c2)
            stops[1].position = 1.0
        shape.fill.gradient_angle = angle
    except Exception:
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(c1)


def add_line(slide, x1: float, y1: float, x2: float, y2: float, color: str, width_pt: float = 1.0, alpha: Optional[float] = None):
    from pptx.enum.shapes import MSO_CONNECTOR

    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    ln.line.color.rgb = rgb(color)
    ln.line.width = Pt(width_pt)
    if alpha is not None:
        try:
            spPr = ln.line._xPr if hasattr(ln.line, "_xPr") else None
            solid = spPr.find(qn("a:solidFill")) if spPr is not None else None
            if solid is not None:
                etree.SubElement(solid[0], qn("a:alpha")).set("val", str(int(alpha * 100000)))
        except Exception:
            pass
    return ln


def add_picture_fit(
    slide,
    path: str,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    align: str = "center",
    valign: str = "middle",
    max_scale: float = 1.0,
):
    from PIL import Image

    try:
        with Image.open(path) as im:
            iw, ih = im.width, im.height
    except Exception:
        iw, ih = 16, 9
    if not iw or not ih:
        iw, ih = 16, 9
    aspect = iw / ih
    if w / h > aspect:
        new_h = h * max_scale
        new_w = new_h * aspect
    else:
        new_w = w * max_scale
        new_h = new_w / aspect
    if align == "left":
        px = x
    elif align == "right":
        px = x + w - new_w
    else:
        px = x + (w - new_w) / 2
    if valign == "top":
        py = y
    elif valign == "bottom":
        py = y + h - new_h
    else:
        py = y + (h - new_h) / 2
    pic = slide.shapes.add_picture(path, Inches(px), Inches(py), Inches(new_w), Inches(new_h))
    return pic


# ---------------------------------------------------------------------------
# tables
# ---------------------------------------------------------------------------


NO_STYLE_NO_GRID = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"


def reset_table_style(table) -> None:
    tbl = table._tbl
    tblPr = tbl.tblPr
    for el in tblPr.findall(qn("a:tableStyleId")):
        tblPr.remove(el)
    style = etree.SubElement(tblPr, qn("a:tableStyleId"))
    style.text = NO_STYLE_NO_GRID
    table.first_row = True
    table.horz_banding = False
    table.vert_banding = False


def set_cell_borders(cell, borders: Dict[str, Tuple[str, float]]) -> None:
    """Draw per-edge cell rules, e.g. ``{"T": (color, 1.5), "B": (color, 0.75)}``.

    Any edge missing from the mapping is explicitly set to "no line", which is
    what booktabs-style tables need (no vertical rules at all).
    """
    tcPr = cell._tc.get_or_add_tcPr()
    tags = {"L": "a:lnL", "R": "a:lnR", "T": "a:lnT", "B": "a:lnB"}
    order = ["L", "R", "T", "B"]
    for edge in order:
        for el in tcPr.findall(qn(tags[edge])):
            tcPr.remove(el)
    for idx, edge in enumerate(order):
        ln = etree.Element(qn(tags[edge]))
        spec = borders.get(edge)
        ln.set("w", str(int((spec[1] if spec else 0.75) * 12700)))
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        if spec and spec[0]:
            fill = etree.SubElement(ln, qn("a:solidFill"))
            etree.SubElement(fill, qn("a:srgbClr")).set("val", clean_hex(spec[0]))
            etree.SubElement(ln, qn("a:prstDash")).set("val", "solid")
        else:
            etree.SubElement(ln, qn("a:noFill"))
        tcPr.insert(idx, ln)


def set_cell_border(cell, *, color: str, width_pt: float = 1.0, edges: Sequence[str] = ("L", "R", "T", "B")) -> None:
    set_cell_borders(cell, {edge: (color, width_pt) for edge in edges})


def set_cell_margins(cell, left: float = 0.10, right: float = 0.10, top: float = 0.05, bottom: float = 0.05) -> None:
    cell.margin_left = Inches(left)
    cell.margin_right = Inches(right)
    cell.margin_top = Inches(top)
    cell.margin_bottom = Inches(bottom)
