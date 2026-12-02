"""A blog post is not a slide deck: pages that do not fit get split, not squeezed."""

from __future__ import annotations

from pathlib import Path

from PIL import Image

from slideforge.builder import build_deck
from slideforge.parser import parse_markdown
from slideforge.themes import get_theme

IMAGES = ["a.png", "b.png", "c.png", "d.png", "e.png", "f.png"]


def _make_images(tmp_path: Path, names=IMAGES, size=(800, 450)) -> None:
    for name in names:
        Image.new("RGB", size, (230, 230, 230)).save(tmp_path / name)


def _blocks_of(deck):
    return [b["type"] for s in deck["slides"] for b in s["blocks"]]


def test_nested_heading_is_a_page_of_its_own():
    md = """# 教程

导语。

## 安装

### 1. 下载

下载地址如下。

### 2. 使用

打开即用。
"""
    deck = parse_markdown(md)
    titles = [s["title_text"] for s in deck["slides"]]
    # a page one level below the chapter says so in its own title
    assert "安装 | 1. 下载" in titles and "安装 | 2. 使用" in titles
    page = next(s for s in deck["slides"] if s["title_text"] == "安装 | 1. 下载")
    # and the chapter is not printed again as a small label above it
    assert page["kicker"] == ""


def test_chapter_is_not_a_breadcrumb_of_itself():
    md = """# 笔记

## 1. 起因

起因正文。

## 3. 具体安装过程

概述。

### 1. 下载

下载正文。

### 2. 安装

安装正文。
"""
    deck = parse_markdown(md)
    titles = [s["title_text"] for s in deck["slides"]]
    assert "3. 具体安装过程" in titles, "the chapter keeps its own plain title"
    assert titles.count("3. 具体安装过程 | 1. 下载") == 1
    assert titles.count("3. 具体安装过程 | 2. 安装") == 1


def test_flat_note_gets_no_breadcrumb():
    """``#`` deck title + ``###`` pages has no chapter in between: nothing to prepend."""
    md = "# 标题\n\n### 1. 调用模块\n\n正文。\n\n### 2. 定义函数\n\n正文。\n"
    deck = parse_markdown(md)
    assert [s["title_text"] for s in deck["slides"]][1:] == ["1. 调用模块", "2. 定义函数"]


def test_many_images_are_split_not_dropped(tmp_path):
    _make_images(tmp_path)
    md = "# 截图\n\n" + "\n\n".join(f"步骤 {i}\n\n![]({name})" for i, name in enumerate(IMAGES, 1))
    deck = parse_markdown(md)

    per_page = [[b["type"] for b in s["blocks"]].count("image") for s in deck["slides"]]
    assert sum(per_page) == len(IMAGES), "no screenshot may disappear"
    assert max(per_page) == 1, "one screenshot per page"


def test_long_section_splits_into_continuation_pages():
    para = "这是一段很长的说明文字，" * 22
    md = "# 长文\n\n## 说明\n\n" + "\n\n".join([para] * 4)
    deck = parse_markdown(md)

    assert len(deck["slides"]) > 2
    titles = [s["title_text"] for s in deck["slides"]]
    # every page of the section repeats the same heading, with no "（续）" suffix
    assert titles.count("说明") == len(deck["slides"]) - 1
    assert "" not in titles
    assert deck["slides"][-1]["continued"] is True
    assert deck["slides"][-1]["title_text"] == "说明"


def test_a_divider_that_overflows_becomes_content_pages():
    para = "这是一段很长的说明文字，" * 22
    md = "## 长节\n\n" + "\n\n".join([para] * 4) + "\n\n---\n\n## 下一节\n\n短句。\n"
    deck = parse_markdown(md)

    long_pages = [s for s in deck["slides"] if s["title_text"] == "长节"]
    assert len(long_pages) > 1
    # prose that no longer fits a divider is rendered as text, not as a big
    # centred section page with the paragraph spilling off the slide
    assert all(s["layout"] == "bullets" for s in long_pages)
    assert next(s for s in deck["slides"] if s["title_text"] == "下一节")["layout"] == "section"


def test_text_before_an_image_keeps_its_order():
    md = """# 顺序

第一段

![](a.png)

第二段

![](b.png)
"""
    deck = parse_markdown(md)
    kinds = _blocks_of(deck)
    assert kinds == ["paragraph", "image", "paragraph", "image"]
    texts = [b.get("inlines") for b in deck["slides"][0]["blocks"] if b["type"] == "paragraph"]
    assert texts[0][0]["text"].startswith("第一段")


def test_paginate_false_keeps_the_page_whole(tmp_path):
    _make_images(tmp_path)
    md = "---\npaginate: false\n---\n\n# 全部一页\n\n" + "\n\n".join(
        f"步骤 {i}\n\n![]({name})" for i, name in enumerate(IMAGES[:3], 1)
    )
    deck = parse_markdown(md)
    assert len(deck["slides"]) == 1
    assert _blocks_of(deck).count("image") == 3


def test_split_h2_keeps_subheadings_inline():
    md = """# 教程

## 安装

### 1. 下载

内容一。

### 2. 使用

内容二。
"""
    deck = parse_markdown(md, split="h2")
    titles = [s["title_text"] for s in deck["slides"]]
    assert "安装" in titles
    assert not any(t.startswith("1. 下载") for t in titles)


def test_wide_screenshot_runs_full_width(tmp_path):
    _make_images(tmp_path, ["toolbar.png"], size=(1200, 120))
    md = "# 工具栏\n\n跟着红框操作。\n\n![](toolbar.png)\n"
    deck = parse_markdown(md)
    prs, _ = build_deck(deck, get_theme("thesis"), base_dir=str(tmp_path))

    slide = prs.slides[0]
    picture = next(sh for sh in slide.shapes if sh.shape_type == 13)
    assert picture.width / prs.slide_width > 0.8


def test_webp_images_are_converted(tmp_path):
    from slideforge.builder import build_deck
    from slideforge.themes import get_theme

    Image.new("RGB", (320, 180), (90, 120, 160)).save(tmp_path / "shot.webp", "WEBP")
    deck = parse_markdown("# 截图\n\n![](shot.webp)\n")
    prs, warnings = build_deck(deck, get_theme("thesis"), base_dir=str(tmp_path))
    assert not [w for w in warnings if "无法嵌入" in w]
    assert any(sh.shape_type == 13 for sh in prs.slides[0].shapes)


def test_repo_blog_post_example_builds_clean():
    """examples/blog-post.md is a real blog post — keep it buildable and intact."""
    root = Path(__file__).resolve().parents[1] / "examples"
    deck = parse_markdown((root / "blog-post.md").read_text(encoding="utf-8"))
    # cover + the ten pages the post itself is made of
    assert len(deck["slides"]) == 11
    assert deck["slides"][0]["layout"] == "cover"
    assert deck["meta"]["title"].startswith("【40】")
    # the deck title belongs to the cover only
    assert all(s["title_text"] != deck["meta"]["title"] for s in deck["slides"][1:])

    prs, warnings = build_deck(deck, get_theme("thesis"), base_dir=str(root))
    assert warnings == []
    pictures = [sh for s in prs.slides for sh in s.shapes if sh.shape_type == 13]
    assert len(pictures) == 7
    assert all(sum(sh.shape_type == 13 for sh in s.shapes) <= 1 for s in prs.slides)
