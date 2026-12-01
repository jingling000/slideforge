"""Paper-mode typography: booktabs rules, numbered captions, equation numbers."""

from __future__ import annotations

from pptx.oxml.ns import qn

from slideforge.builder import build_deck
from slideforge.parser import parse_markdown
from slideforge.themes import STYLE_PRESETS, get_theme, resolve_style, style_summary, theme_summary


def _build(md: str, theme: str = "thesis", base_dir: str = "."):
    deck = parse_markdown(md)
    prs, warnings = build_deck(deck, get_theme(theme), base_dir=base_dir)
    return deck, prs, warnings


def _has_rule(cell, edge: str) -> bool:
    tcPr = cell._tc.tcPr
    ln = tcPr.find(qn(f"a:ln{edge}"))
    return ln is not None and ln.find(qn("a:solidFill")) is not None


def _all_text(prs) -> str:
    out = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                out.append(shape.text_frame.text)
    return "\n".join(out)


# --------------------------------------------------------------------- styles
def test_two_headline_styles_are_exposed():
    summary = style_summary()
    assert [s["id"] for s in summary] == ["paper", "dark"]
    assert [s["theme"] for s in summary] == ["thesis", "midnight"]
    assert summary[0]["dark"] is False and summary[1]["dark"] is True


def test_style_ids_resolve_to_themes():
    assert resolve_style("paper") == "thesis"
    assert resolve_style("dark") == "midnight"
    assert resolve_style("ocean") == "ocean"


def test_theme_summary_marks_presets():
    presets = {t["name"]: t["preset"] for t in theme_summary()}
    assert presets["thesis"] == "paper"
    assert presets["midnight"] == "dark"
    assert presets["forest"] == ""


def test_thesis_enables_academic_switches():
    theme = get_theme("thesis")
    assert theme["table_style"] == "booktabs"
    assert theme["number_captions"] is True
    assert theme["equation_numbers"] is True
    assert theme["caption_from_alt"] is True


def test_other_themes_keep_the_classic_table():
    theme = get_theme("midnight")
    assert theme["table_style"] == "banded"
    assert theme["number_captions"] is False


# ----------------------------------------------------------------- booktabs
TABLE_MD = """# 结果

<!-- caption: 主实验对比 -->

| 方法 | 参数量 | MAE |
| --- | --- | --- |
| 基线 | 12 M | 0.98 |
| 本文 | 6.8 M | 0.63 |
"""


def test_caption_directive_attaches_to_table():
    deck, _, _ = _build(TABLE_MD)
    table = next(b for b in deck["slides"][0]["blocks"] if b["type"] == "table")
    assert table["caption"] == "主实验对比"


def test_booktabs_table_has_three_rules_and_no_vertical_lines():
    _, prs, _ = _build(TABLE_MD)
    table = next(sh for sh in prs.slides[0].shapes if sh.has_table).table
    header, body, last = table.cell(0, 0), table.cell(1, 0), table.cell(2, 0)
    assert _has_rule(header, "T") and _has_rule(header, "B")
    assert not _has_rule(header, "L") and not _has_rule(header, "R")
    assert not _has_rule(body, "B")
    assert _has_rule(last, "B")


def test_caption_is_numbered_in_paper_mode():
    _, prs, _ = _build(TABLE_MD)
    assert "表 1\u3000主实验对比" in _all_text(prs)


def test_dark_theme_leaves_caption_unnumbered():
    _, prs, _ = _build(TABLE_MD.replace("<!-- caption: 主实验对比 -->\n", ""), theme="midnight")
    assert "表 1" not in _all_text(prs)


def test_numbering_is_sequential_across_slides():
    md = TABLE_MD + "\n---\n\n# 第二张表\n\n<!-- caption: 消融 -->\n\n| a | b |\n| --- | --- |\n| 1 | 2 |\n"
    _, prs, _ = _build(md)
    text = _all_text(prs)
    assert "表 1\u3000主实验对比" in text
    assert "表 2\u3000消融" in text


# ------------------------------------------------------------------ figures
def test_figure_caption_uses_alt_text(tmp_path):
    from PIL import Image

    img = tmp_path / "plot.png"
    Image.new("RGB", (320, 180), (240, 244, 250)).save(img)
    md = "# 图\n\n![训练曲线](plot.png)\n"
    _, prs, _ = _build(md, base_dir=str(tmp_path))
    assert "图 1\u3000训练曲线" in _all_text(prs)


def test_explicit_caption_wins_over_alt_without_double_numbering(tmp_path):
    from PIL import Image

    img = tmp_path / "plot.png"
    Image.new("RGB", (320, 180), (250, 250, 250)).save(img)
    md = "# 图\n\n<!-- caption: 图 2 手工编号 -->\n\n![alt 文本](plot.png)\n"
    _, prs, _ = _build(md, base_dir=str(tmp_path))
    text = _all_text(prs)
    assert "图 2 手工编号" in text
    assert "图 1" not in text


# -------------------------------------------------------------------- math
def test_display_equations_are_numbered():
    md = "# 公式\n\n$$\na = b\n$$\n\n说明文字\n\n$$\nc = d\n$$\n"
    _, prs, _ = _build(md)
    text = _all_text(prs)
    assert "(1)" in text and "(2)" in text


def test_dark_theme_skips_equation_numbers():
    md = "# 公式\n\n$$\na = b\n$$\n"
    _, prs, _ = _build(md, theme="midnight")
    assert "(1)" not in _all_text(prs)
