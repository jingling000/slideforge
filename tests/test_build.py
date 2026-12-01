import os

import pytest
from pptx import Presentation

from slideforge.builder import build_deck
from slideforge.parser import DECK_SAMPLE, parse_markdown
from slideforge.themes import THEME_ORDER, get_theme, load_theme


@pytest.fixture(scope="module")
def sample_deck():
    return parse_markdown(DECK_SAMPLE)


def test_build_sample(tmp_path, sample_deck):
    prs, warnings = build_deck(sample_deck, get_theme("midnight"))
    out = tmp_path / "demo.pptx"
    prs.save(str(out))

    assert out.exists() and out.stat().st_size > 20_000
    prs2 = Presentation(str(out))
    assert len(prs2.slides) == len(sample_deck["slides"])
    assert prs2.slide_width / prs2.slide_height == pytest.approx(16 / 9, rel=0.01)
    assert isinstance(warnings, list)


@pytest.mark.parametrize("name", THEME_ORDER)
def test_all_themes_build(tmp_path, sample_deck, name):
    prs, _ = build_deck(sample_deck, get_theme(name))
    out = tmp_path / f"{name}.pptx"
    prs.save(str(out))
    assert len(Presentation(str(out)).slides) == len(sample_deck["slides"])


def test_math_slide_contains_pictures(tmp_path):
    md = "# 公式\n\n$$\\frac{a}{b} = \\sqrt{c}$$\n"
    deck = parse_markdown(md)
    prs, _ = build_deck(deck, get_theme("sepia"))
    slide = prs.slides[0]
    pictures = [s for s in slide.shapes if s.shape_type == 13]
    assert pictures, "公式应当被渲染成图片插入幻灯片"


def test_every_slide_has_text(sample_deck):
    prs, _ = build_deck(sample_deck, get_theme("academic"))
    for i, slide in enumerate(prs.slides):
        texts = [s.text_frame.text for s in slide.shapes if s.has_text_frame]
        assert any(t.strip() for t in texts), f"第 {i + 1} 页没有任何文字"


def test_custom_theme_file(tmp_path):
    import json

    path = tmp_path / "mine.json"
    path.write_text(
        json.dumps({"name": "mine", "colors": {"accent": "#FF0066", "bg": "#101010"}}),
        encoding="utf-8",
    )
    theme = load_theme(str(path))
    assert theme["name"] == "mine"
    assert theme["colors"]["accent"] == "#FF0066"
    # unspecified keys fall back to the base theme
    assert theme["colors"]["text"]


def test_notes_are_written(tmp_path):
    md = "# 页\n\n内容\n\n<!-- notes: 这里是备注 -->\n"
    deck = parse_markdown(md)
    prs, _ = build_deck(deck, get_theme("midnight"))
    notes = prs.slides[0].notes_slide.notes_text_frame.text
    assert "这里是备注" in notes


def test_image_block_missing_file(tmp_path):
    md = "# 图\n\n![缺失](not-exists.png)\n"
    deck = parse_markdown(md)
    prs, warnings = build_deck(deck, get_theme("midnight"), base_dir=str(tmp_path))
    assert len(prs.slides) == 1
    assert any("找不到图片" in w for w in warnings)
