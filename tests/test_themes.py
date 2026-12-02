"""White "thesis" look: theme knobs, kicker labels and `##` section dividers."""

import pytest

from slideforge.builder import build_deck
from slideforge.parser import parse_markdown
from slideforge.themes import DEFAULT_THEME_NAME, THEME_ORDER, get_theme


def test_default_theme_is_thesis():
    assert DEFAULT_THEME_NAME == "thesis"
    assert THEME_ORDER[0] == "thesis"
    theme = get_theme()
    assert theme["colors"]["bg"] == "#FFFFFF"
    assert theme["dark"] is False
    # the quiet look: a thin accent rule under the title (half the text width),
    # no rings on the cover, no automatic label above the titles, thin frame
    # around figures
    assert theme["title_rule"] == "half"
    assert theme["decor"] is False
    assert theme["kicker"] is True
    assert theme["kicker_from_section"] is False
    assert theme["image_border"] is True
    assert theme["title_top"] < 1.1  # titles sit high on the page


def test_other_themes_keep_decorations():
    for name in ("midnight", "sepia", "academic", "ocean", "forest"):
        theme = get_theme(name)
        assert theme["title_rule"] is True
        assert theme["decor"] is True
        assert theme["kicker_from_section"] is False


def test_kicker_is_opt_in_only():
    md = """## 方法

一段说明。

---

# 显式标签

<!-- kicker: 方法细节 -->

正文。

---

## 实验

---

# 结果

一段结论。
"""
    deck = parse_markdown(md)
    slides = deck["slides"]
    assert [s["layout"] for s in slides] == ["section", "bullets", "section", "bullets"]
    # only a written directive produces a label
    assert slides[1]["kicker"] == "方法细节"
    assert slides[3]["kicker"] == ""
    # the chapter is still recorded, it is just not printed above the title
    assert slides[1]["section"] == "方法"
    assert slides[3]["section"] == "实验"


def test_h2_is_not_a_section_when_splitting_by_headings():
    md = "## 第一页\n\n内容一。\n\n## 第二页\n\n内容二。\n"
    deck = parse_markdown(md)
    assert all(s["layout"] != "section" for s in deck["slides"])


def test_thesis_deck_builds(tmp_path):
    md = """---
title: 测试报告
theme: thesis
---

## 背景

---

# 问题

<!-- kicker: 背景 -->

一句话说明。

---

# 公式

$$E = mc^2$$
"""
    deck = parse_markdown(md)
    prs, _ = build_deck(deck, get_theme("thesis"))
    out = tmp_path / "thesis.pptx"
    prs.save(str(out))
    assert out.exists()

    from pptx import Presentation

    prs2 = Presentation(str(out))
    assert len(prs2.slides) == len(deck["slides"])
    # every text-bearing shape must stay inside the canvas
    for slide in prs2.slides:
        for shape in slide.shapes:
            assert shape.left >= 0 and shape.top >= 0
            assert shape.left + shape.width <= prs2.slide_width + 10
            assert shape.top + shape.height <= prs2.slide_height + 10


@pytest.mark.parametrize("layout", ["bullets", "table", "columns", "image", "math", "code"])
def test_thesis_layouts_render(tmp_path, layout):
    md = f"""---
title: 布局 {layout}
---

# 标题 {layout}

<!-- layout: {layout} -->

一句话。

- 第一条
- 第二条

<!-- col -->

- 第三列
"""
    deck = parse_markdown(md)
    deck["slides"][-1]["layout"] = layout
    prs, _ = build_deck(deck, get_theme("thesis"))
    prs.save(str(tmp_path / f"{layout}.pptx"))

def test_h2_with_real_content_is_not_a_divider():
    md = """## 数据表

| a | b |
| --- | --- |
| 1 | 2 |

---

## 图示

![x](a.png)
"""
    deck = parse_markdown(md)
    assert deck["slides"][0]["layout"] == "table"
    assert deck["slides"][1]["layout"] == "image"


def _rule_widths(theme: dict):
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    from slideforge.builder import CONTENT_W, build_deck  # noqa: F401

    deck = parse_markdown("---\ncover: false\n---\n# 标题\n\n正文。\n")
    prs, _ = build_deck(deck, theme)
    slide = prs.slides[0]
    return [
        round(sh.width / 914400, 3)
        for sh in slide.shapes
        if sh.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and sh.height / 914400 < 0.1
    ], CONTENT_W


def test_title_rule_geometry():
    """``title_rule`` takes a length: stub bar, half the text width, or the full width."""
    from slideforge.themes import get_theme

    base = get_theme("thesis")
    half, content_w = _rule_widths(dict(base, title_rule="half"))
    assert half and abs(half[0] - content_w * 0.42) < 0.05

    full, _ = _rule_widths(dict(base, title_rule="full"))
    assert abs(full[0] - content_w) < 0.05

    stub, _ = _rule_widths(dict(base, title_rule=True))
    assert abs(stub[0] - 0.72) < 0.05

    assert _rule_widths(dict(base, title_rule=False))[0] == []
