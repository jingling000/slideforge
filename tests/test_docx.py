"""Word (.docx) import: the package is read with zipfile, so the fixtures are hand-made."""

from __future__ import annotations

import base64
import zipfile
from pathlib import Path

import pytest

from slideforge.builder import build_deck
from slideforge.docx import docx_to_markdown
from slideforge.parser import ParseError, parse_docx, parse_file
from slideforge.themes import load_theme

NS = (
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
    'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
)

PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="
)

STYLES = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles {NS}>
  <w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/></w:style>
  <w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/></w:style>
  <w:style w:type="paragraph" w:styleId="1"><w:name w:val="heading 1"/>
    <w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="2"><w:name w:val="heading 2"/>
    <w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="ListBullet"><w:name w:val="List Bullet"/>
    <w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/></w:style>
  <w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/></w:style>
</w:styles>"""

NUMBERING = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering {NS}>
  <w:abstractNum w:abstractNumId="0">
    <w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl>
    <w:lvl w:ilvl="1"><w:numFmt w:val="bullet"/><w:lvlText w:val="○"/></w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="1">
    <w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
  <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
</w:numbering>"""

RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/spec" TargetMode="External"/>
</Relationships>"""

CORE = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
 xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title>季度复盘</dc:title><dc:subject>2026 Q4</dc:subject><dc:creator>张三</dc:creator>
</cp:coreProperties>"""


def para(text: str, style: str = "", bold: str = "", extra: str = "") -> str:
    ppr = f'<w:pPr><w:pStyle w:val="{style}"/></w:pPr>' if style else ""
    run = f"<w:r>{bold}<w:t>{text}</w:t></w:r>" if text else ""
    return f"<w:p>{ppr}{run}{extra}</w:p>"


def list_para(text: str, num_id: str = "1", ilvl: int = 0) -> str:
    return (
        "<w:p><w:pPr><w:numPr>"
        f'<w:ilvl w:val="{ilvl}"/><w:numId w:val="{num_id}"/>'
        f"</w:numPr></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>"
    )


def picture() -> str:
    return (
        "<w:p><w:r><w:drawing><wp:inline>"
        '<wp:docPr id="1" name="图片 1" descr="流程图"/>'
        "<a:graphic><a:graphicData><a:blip r:embed=\"rId1\"/></a:graphicData></a:graphic>"
        "</wp:inline></w:drawing></w:r></w:p>"
    )


def table() -> str:
    def cell(text: str) -> str:
        return f"<w:tc><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc>"

    rows = [("指标", "数值"), ("转化率", "12.4%")]
    body = "".join("<w:tr>" + "".join(cell(c) for c in row) + "</w:tr>" for row in rows)
    return f"<w:tbl>{body}</w:tbl>"


def build_docx(path: Path) -> Path:
    doc = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document {NS}><w:body>'
        + para("季度复盘", "Title")
        + para("2026 Q4", "Subtitle")
        + para("背景", "1")
        + para("上半年增长放缓，需要重新梳理渠道。")
        + para("进展", "1")
        + para("数据", "2")
        + para("这是加粗的重点", bold="<w:rPr><w:b/></w:rPr>")
        + para("普通段落一句。")
        + list_para("渠道 A 贡献 60%")
        + list_para("渠道 B 下滑", ilvl=1)
        + list_para("先看漏斗", num_id="2")
        + list_para("再看转化", num_id="2")
        + picture()
        + para("图 1 转化漏斗", "Caption")
        + table()
        + para("引用一段原文。", "Quote")
        + para("结论", "2")
        + para("继续投入 A 渠道。")
        + "</w:body></w:document>"
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("word/document.xml", doc)
        z.writestr("word/styles.xml", STYLES)
        z.writestr("word/numbering.xml", NUMBERING)
        z.writestr("word/_rels/document.xml.rels", RELS)
        z.writestr("word/media/image1.png", PNG)
        z.writestr("docProps/core.xml", CORE)
    return path


@pytest.fixture()
def sample_docx(tmp_path: Path) -> Path:
    return build_docx(tmp_path / "report.docx")


def test_frontmatter_and_cover(sample_docx: Path):
    md, warnings = docx_to_markdown(sample_docx.read_bytes())
    assert md.startswith("---\n")
    assert "title: 季度复盘" in md
    assert "subtitle: 2026 Q4" in md
    assert "author: 张三" in md
    assert warnings == []


def test_headings_become_pages(sample_docx: Path):
    md, _ = docx_to_markdown(sample_docx.read_bytes())
    assert "<!-- layout: section -->\n# 背景" in md
    assert "<!-- layout: section -->\n# 进展" in md
    # a page title inside a chapter carries the chapter as a crumb directive
    assert "<!-- kicker:" not in md
    assert "<!-- crumb: 进展 -->\n# 数据" in md
    assert "<!-- crumb: 进展 -->\n# 结论" in md


def test_inline_formatting_and_lists(sample_docx: Path):
    md, _ = docx_to_markdown(sample_docx.read_bytes())
    assert "**这是加粗的重点**" in md
    assert "- 渠道 A 贡献 60%" in md
    assert "    - 渠道 B 下滑" in md          # nested one level
    assert "1. 先看漏斗" in md               # decimal numbering
    # two bullets in a row must stay one list, otherwise each becomes its own block
    assert "- 渠道 A 贡献 60%\n    - 渠道 B 下滑" in md


def test_image_caption_and_table(sample_docx: Path):
    md, _ = docx_to_markdown(sample_docx.read_bytes())
    assert "![流程图](data:image/png;base64," in md
    assert "<!-- caption: 图 1 转化漏斗 -->" in md
    # the caption must sit above its figure, otherwise the parser attaches it to the next table
    assert md.index("<!-- caption:") < md.index("![流程图]")
    assert "| 指标 | 数值 |" in md
    assert "| 转化率 | 12.4% |" in md


def test_quote(sample_docx: Path):
    md, _ = docx_to_markdown(sample_docx.read_bytes())
    assert "> 引用一段原文。" in md


def test_parse_docx_builds_a_deck(sample_docx: Path):
    deck = parse_docx(str(sample_docx))
    assert deck["source"] == "docx"
    titles = [s["title_text"] for s in deck["slides"]]
    assert titles[0] == "季度复盘"          # auto cover from front matter
    assert "背景" in titles and "进展 | 数据" in titles
    assert deck["warnings"] == []
    assert "imported_markdown" not in deck["meta"]

    kept = parse_docx(str(sample_docx), keep_markdown=True)
    assert kept["meta"]["imported_markdown"].startswith("---")


def test_deck_renders_to_pptx(sample_docx: Path, tmp_path: Path):
    deck = parse_docx(str(sample_docx))
    prs, warnings = build_deck(deck, load_theme("thesis"), base_dir=str(tmp_path))
    assert len(prs.slides) == len(deck["slides"])
    assert warnings == []
    out = tmp_path / "out.pptx"
    prs.save(str(out))
    assert out.stat().st_size > 20_000


def test_parse_file_dispatches_on_suffix(sample_docx: Path):
    deck = parse_file(str(sample_docx))
    assert deck["source"] == "docx"


def test_legacy_doc_is_rejected(tmp_path: Path):
    bad = tmp_path / "old.docx"
    bad.write_bytes(b"\xd0\xcf\x11\xe0 legacy binary")
    with pytest.raises(ParseError) as exc:
        parse_docx(str(bad))
    assert "另存为 .docx" in str(exc.value)


def test_missing_document_part(tmp_path: Path):
    broken = tmp_path / "broken.docx"
    with zipfile.ZipFile(broken, "w") as z:
        z.writestr("docProps/core.xml", CORE)
    with pytest.raises(ParseError):
        parse_docx(str(broken))
