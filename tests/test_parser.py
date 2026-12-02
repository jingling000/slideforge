import json

import pytest

from slideforge.parser import (
    ParseError,
    deck_from_data,
    extract_math,
    parse_any,
    parse_json,
    parse_markdown,
    split_frontmatter,
    split_slides,
)


def test_split_frontmatter():
    text = "---\ntitle: 标题\nauthor: 我\n---\n\n# 第一页\n"
    meta, body = split_frontmatter(text)
    assert meta["title"] == "标题"
    assert meta["author"] == "我"
    assert body.strip().startswith("# 第一页")


def test_no_frontmatter():
    meta, body = split_frontmatter("# hi\n")
    assert meta == {}
    assert body == "# hi\n"


def test_split_slides_ignores_fences():
    body = "# A\n\n```\n---\n```\n\n---\n\n# B\n"
    chunks = split_slides(body)
    assert len(chunks) == 2
    assert "```" in chunks[0]
    assert chunks[1].startswith("# B")


def test_extract_math_inline_and_block():
    text = "行内 $E = mc^2$ 结束\n\n$$\n\\frac{1}{2}\n$$\n"
    body, store = extract_math(text)
    assert len(store) == 2
    assert store[0]["display"] is False
    assert store[1]["tex"].strip() == "\\frac{1}{2}"
    assert "$" not in body


def test_math_in_code_fence_is_untouched():
    text = "```python\nprice = '$5'\n```\n"
    body, store = extract_math(text)
    assert store == []
    assert "$5" in body


def test_basic_deck():
    md = """---
title: 演示
author: 张三
---

# 一

- 第一点
- 第二点

---

# 二

正文段落
"""
    deck = parse_markdown(md)
    assert deck["meta"]["title"] == "演示"
    assert [s["layout"] for s in deck["slides"]] == ["cover", "bullets", "bullets"]
    assert deck["slides"][1]["blocks"][0]["type"] == "bullets"
    assert len(deck["slides"][1]["blocks"][0]["items"]) == 2


def test_ordered_and_nested_list():
    md = "# t\n\n1. 一\n   - 子项\n2. 二\n"
    deck = parse_markdown(md)
    block = deck["slides"][0]["blocks"][0]
    assert block["ordered"] is True
    assert [i["level"] for i in block["items"]] == [0, 1, 0]


def test_table_block():
    md = "# t\n\n| a | b |\n| --- | --- |\n| 1 | 2 |\n"
    deck = parse_markdown(md)
    table = deck["slides"][0]["blocks"][0]
    assert table["type"] == "table"
    assert len(table["header"]) == 2
    assert len(table["rows"]) == 1


def test_code_block_language():
    md = "# t\n\n```python\nprint(1)\n```\n"
    deck = parse_markdown(md)
    assert deck["slides"][0]["layout"] == "code"
    assert deck["slides"][0]["blocks"][0]["lang"] == "python"


def test_layout_directive_and_notes():
    md = "# t\n\n<!-- layout: section -->\n<!-- notes: 讲稿内容 -->\n\n只有一句话。\n"
    deck = parse_markdown(md)
    slide = deck["slides"][0]
    assert slide["layout"] == "section"
    assert slide["notes"] == "讲稿内容"


def test_columns_layout():
    md = "# 两栏\n\n左边\n\n<!-- col -->\n\n右边\n"
    deck = parse_markdown(md)
    slide = deck["slides"][0]
    assert slide["layout"] == "columns"
    assert any(b["type"] == "column-break" for b in slide["blocks"])


def test_heading_split_fallback():
    md = "## 第一页\n\n内容一\n\n## 第二页\n\n内容二\n\n## 第三页\n\n内容三\n"
    deck = parse_markdown(md)
    assert len(deck["slides"]) == 3


def test_lone_h1_is_the_deck_title_not_a_page():
    """Notes often use "#" for the title and "###" for the sections — honour that."""
    md = (
        "# Python如何调用API\n\n"
        "事情是这样的，某某某问我能不能批量检查序列。\n\n"
        "### 1. 调用模块\n\n```python\nimport requests\n```\n\n"
        "### 2. 定义函数\n\n写一个函数。\n"
    )
    deck = parse_markdown(md)
    assert deck["meta"]["title"] == "Python如何调用API"
    assert deck["slides"][0]["layout"] == "cover"
    titles = [s["title_text"] for s in deck["slides"]]
    # the lead-in keeps the page it makes, but not the deck title on top of it
    assert titles == ["Python如何调用API", "", "1. 调用模块", "2. 定义函数"]


def test_h1_per_page_still_splits_without_a_cover():
    md = "# 第一页\n\n内容一\n\n# 第二页\n\n内容二\n"
    deck = parse_markdown(md)
    assert [s["title_text"] for s in deck["slides"]] == ["第一页", "第二页"]


def test_frontmatter_title_wins_over_a_lone_h1():
    md = "---\ntitle: 正经标题\n---\n\n# 正文里的大标题\n\n### 一\n\n内容\n"
    deck = parse_markdown(md)
    assert deck["meta"]["title"] == "正经标题"
    # the frontmatter title already covers the deck, so the h1 stays a page
    assert "正文里的大标题" in [s["title_text"] for s in deck["slides"]]


def test_json_deck():
    data = {
        "meta": {"title": "JSON 演示", "theme": "sepia"},
        "slides": [
            {"title": "封面"},
            {"layout": "bullets", "title": "要点", "bullets": ["一", {"text": "二", "level": 1}]},
            {"layout": "code", "title": "代码", "code": {"lang": "python", "code": "print(1)"}},
            {"layout": "table", "title": "表", "table": {"header": ["a"], "rows": [["1"]]}},
        ],
    }
    deck = deck_from_data(data)
    assert deck["meta"]["title"] == "JSON 演示"
    # meta.title produces an automatic cover slide first
    assert deck["slides"][0]["layout"] == "cover"
    assert deck["slides"][2]["blocks"][0]["type"] == "bullets"
    assert deck["slides"][3]["blocks"][0]["lang"] == "python"
    assert deck["slides"][4]["blocks"][0]["header"]


def test_json_empty_raises():
    with pytest.raises(ParseError):
        parse_json(json.dumps({"slides": []}))


def test_parse_any_dispatch():
    assert parse_any('{"slides": [{"title": "a"}]}', "x.json")["source"] == "json"
    assert parse_any("# a\n", "x.md")["source"] == "markdown"


def test_inline_styles_survive():
    md = "# t\n\n**加粗** 与 *斜体* 与 `代码`\n"
    deck = parse_markdown(md)
    inlines = deck["slides"][0]["blocks"][0]["inlines"]
    assert any(seg.get("bold") for seg in inlines)
    assert any(seg.get("italic") for seg in inlines)
    assert any(seg.get("code") for seg in inlines)
