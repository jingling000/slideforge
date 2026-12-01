"""Pure helpers behind the upload API (no FastAPI/httpx needed)."""

import pytest

from slideforge.server import _ascii_filename, _collect_srcs, _safe_relpath


@pytest.mark.parametrize(
    "raw, expected",
    [
        ("demo.md", "demo.md"),
        ("assets/benchmark.png", "assets/benchmark.png"),
        ("assets\\benchmark.png", "assets/benchmark.png"),
        ("../../etc/passwd", "etc/passwd"),
        ("./a/./b/c.png", "a/b/c.png"),
        ("C:/tmp/x.png", "C:/tmp/x.png".replace(":", "")),
        ("", "asset"),
    ],
)
def test_safe_relpath(raw, expected):
    out = _safe_relpath(raw)
    assert out == expected
    assert not out.startswith("/") and ".." not in out.split("/")


def test_ascii_filename_keeps_extension():
    assert _ascii_filename("demo.pptx") == "demo.pptx"
    # a fully Chinese name must still land on a usable latin-1 fallback
    assert _ascii_filename("季度复盘.pptx") == "deck.pptx"
    assert _ascii_filename("Q3-复盘.pptx") == "Q3.pptx"
    for name in ("quarter.pptx", _ascii_filename("季度复盘.pptx")):
        name.encode("latin-1")  # must not raise


def test_collect_srcs_walks_nested_blocks():
    deck = {
        "slides": [
            {"blocks": [{"type": "image", "src": "assets/a.png"}]},
            {"blocks": [{"type": "columns", "columns": [[{"type": "image", "src": "b.png"}]]}]},
        ]
    }
    out: list = []
    _collect_srcs(deck["slides"], out)
    assert out == ["assets/a.png", "b.png"]
