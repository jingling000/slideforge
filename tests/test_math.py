import os

from slideforge.mathrender import MathRenderer, sanitize_for_mathtext
from slideforge.utils import split_rows, split_top_level, text_width_em, wrap_lines


def test_sanitize_macros():
    out = sanitize_for_mathtext(r"\text{acc} \le \ge \ne \mathbb{R} \dfrac{1}{2}")
    assert r"\mathrm{acc}" in out
    assert r"\leq" in out and r"\geq" in out and r"\neq" in out
    assert r"\frac" in out
    assert r"\mathbf{R}" in out


def test_sanitize_keeps_longer_macros():
    out = sanitize_for_mathtext(r"\leq \leftrightarrow")
    assert r"\leq" in out
    assert r"\leftrightarrow" in out


def test_render_simple_formula():
    renderer = MathRenderer()
    img = renderer.render("E = mc^2", "#111111", 24)
    assert img.width > 10 and img.height > 5
    assert os.path.exists(img.path)


def test_render_matrix_and_cases():
    renderer = MathRenderer()
    matrix = renderer.render(r"\begin{pmatrix} a & b \\ c & d \end{pmatrix}", "#000000", 20)
    cases = renderer.render(r"\begin{cases} x & x>0 \\ -x & x \le 0 \end{cases}", "#000000", 20)
    assert matrix.width > 0 and cases.width > 0
    assert not renderer.warnings


def test_render_aligned_rows():
    renderer = MathRenderer()
    img = renderer.render(r"\begin{aligned} a &= b \\ c &= d \end{aligned}", "#000000", 20)
    assert img.width > 0


def test_render_weird_input_does_not_raise():
    renderer = MathRenderer()
    img = renderer.render(r"\undefinedmacro{x}", "#000000", 18)
    assert img is not None  # falls back to plain text rendering


def test_split_helpers():
    assert split_top_level("a & b & c") == ["a", "b", "c"]
    assert split_rows(r"a \\ b") == ["a", "b"]
    assert split_top_level(r"\frac{a}{b} & c") == [r"\frac{a}{b}", "c"]


def test_text_metrics():
    assert text_width_em("abc") > text_width_em("ii")
    lines = wrap_lines("hello world " * 6, 10)
    assert len(lines) > 1
