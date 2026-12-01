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
    # the quiet look: no accent rule under titles, no rings on the cover,
    # a label above each title, thin frame around figures
    assert theme["title_rule"] is False
    assert theme["decor"] is False
    assert theme["kicker"] is True
    assert theme["kicker_from_section"] is True
    assert theme["image_border"] is True
    assert theme["title_top"] > 1.0


def test_other_themes_keep_decorations():
    for name in ("midnight", "paper", "academic", "ocean", "forest"):
        theme = get_theme(name)
        assert theme["title_rule"] is True
        assert theme["decor"] is True
        assert theme["kicker_from_section"] is False


def test_kicker_directive_and_section_inheritance():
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
    # explicit directive wins
    assert slides[1]["kicker"] == "方法细节"
    # everything else inherits the current section name
    assert slides[1]["section"] == "方法"
    assert slides[3]["section"] == "实验"
    assert slides[3]["kicker"] == ""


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
