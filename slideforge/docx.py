"""Word (.docx) -> Markdown, so a report written in Word can become slides.

The importer reads the OOXML package directly (``zipfile`` + ``ElementTree``)
instead of pulling in ``python-docx`` / ``lxml``: the app ships as a single
executable, and a Word reader that works on the raw XML keeps the download
small and the behaviour predictable.

What is mapped:

============================  ==========================================
Word                          SlideForge Markdown
============================  ==========================================
Title / Subtitle              front matter (cover page)
Heading 1 / 2 / 3             section divider / page title / sub-heading
List Bullet / List Number     ``-`` / ``1.``, nesting from the outline level
bold / italic / strike        ``**`` / ``*`` / ``~~``
hyperlink                     ``[text](url)``
inline picture                ``![](data:…)`` or a file on disk
table                         GitHub table (first row = header)
Caption style                 ``<!-- caption: … -->``
page break                    ignored (headings already split pages)
============================  ==========================================

Equations (OMML), SmartArt and charts have no Markdown equivalent: their text
is kept as plain text and a warning is reported.
"""

from __future__ import annotations

import base64
import hashlib
import io
import mimetypes
import posixpath
import re
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from xml.etree import ElementTree as ET

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "pt": "http://schemas.openxmlformats.org/package/2006/relationships",
    "dc": "http://purl.org/dc/elements/1.1/",
}


def _n(tag: str) -> str:
    """``"w:p"`` -> ``"{namespace}p"``."""
    prefix, _, local = tag.partition(":")
    return f"{{{NS[prefix]}}}{local}"


W_P, W_TBL, W_TR, W_TC = _n("w:p"), _n("w:tbl"), _n("w:tr"), _n("w:tc")
W_R, W_T, W_TAB, W_BR = _n("w:r"), _n("w:t"), _n("w:tab"), _n("w:br")
W_PPR, W_RPR, W_VAL = _n("w:pPr"), _n("w:rPr"), _n("w:val")
R_ID, R_EMBED, R_LINK = _n("r:id"), _n("r:embed"), _n("r:link")
A_BLIP = _n("a:blip")
M_OMATH, M_OMATHPARA, M_T = _n("m:oMath"), _n("m:oMathPara"), _n("m:t")
WP_DOCPR = _n("wp:docPr")

_ESCAPE_RE = re.compile(r"([\\`*_\[\]])")
_BULLET_FMTS = {"bullet", "none", ""}
_TITLE_STYLES = {"title", "标题", "大标题"}
_SUBTITLE_STYLES = {"subtitle", "副标题"}
_MONO_RE = re.compile(r"consolas|courier|mono|menlo|monaco|fira|code", re.I)
_LIST_LINE_RE = re.compile(r"^\s*(?:[-*+]|\d+\.)\s")
_SOFTWARE_AUTHORS = {"ntko", "microsoft office user", "microsoft 用户", "wps", "admin", "administrator", "user", "author"}


def _text_of(el: Optional[ET.Element]) -> str:
    if el is None:
        return ""
    return "".join(node.text or "" for node in el.iter(W_T))


def _escape(text: str) -> str:
    """Escape the few characters that would change meaning inside a paragraph."""
    return _ESCAPE_RE.sub(r"\\\1", text)


def _int(value: Optional[str]) -> Optional[int]:
    try:
        return int(str(value))
    except (TypeError, ValueError):
        return None


def _flag(el: Optional[ET.Element]) -> bool:
    """``<w:b/>`` / ``<w:b w:val="0"/>`` -> True / False."""
    if el is None:
        return False
    return (el.get(W_VAL) or "true").lower() not in ("0", "false", "off")


class _Style:
    """One paragraph style, flattened across its ``basedOn`` chain."""

    __slots__ = ("sid", "name", "based", "num_id", "ilvl", "outline")

    def __init__(self, sid: str, name: str = "", based: str = "") -> None:
        self.sid, self.name, self.based = sid, name, based
        self.num_id: str = ""
        self.ilvl: Optional[int] = None
        self.outline: Optional[int] = None


class DocxConverter:
    """Turn the bytes of a ``.docx`` into Markdown + warnings."""

    def __init__(
        self,
        data: bytes,
        image_mode: str = "data",
        image_dir: Optional[str] = None,
        max_image_bytes: int = 2_500_000,
        max_total_image_bytes: int = 12_000_000,
    ) -> None:
        self.zip = zipfile.ZipFile(io.BytesIO(data))
        self.image_mode = image_mode  # "data" (base64) or "files" (write to disk)
        self.image_dir = Path(image_dir) if image_dir else None
        self.max_image_bytes = max_image_bytes
        self.max_total_image_bytes = max_total_image_bytes
        self._image_bytes = 0
        self.warnings: List[str] = []
        self.styles: Dict[str, _Style] = {}
        self.rels: Dict[str, Tuple[str, str]] = {}
        self.numbering: Dict[str, Dict[int, str]] = {}
        self._media: Dict[str, str] = {}
        self._math_warned = False
        self._doc: Optional[ET.Element] = None

    # -- package --------------------------------------------------------
    def _xml(self, name: str) -> Optional[ET.Element]:
        try:
            return ET.fromstring(self.zip.read(name))
        except KeyError:
            return None
        except ET.ParseError as exc:  # a broken part should not kill the build
            self.warnings.append(f"无法解析 {name}：{exc}")
            return None

    def _load(self) -> None:
        self._doc = self._xml("word/document.xml")
        if self._doc is None:
            raise ValueError("这个 .docx 里没有正文（word/document.xml），可能不是 Word 文件")

        styles = self._xml("word/styles.xml")
        for st in styles.iter(_n("w:style")) if styles is not None else []:
            sid = st.get(_n("w:styleId")) or ""
            name_el, based_el = st.find(_n("w:name")), st.find(_n("w:basedOn"))
            style = _Style(
                sid,
                (name_el.get(W_VAL) if name_el is not None else "") or "",
                (based_el.get(W_VAL) if based_el is not None else "") or "",
            )
            ppr = st.find(W_PPR)
            if ppr is not None:
                num = ppr.find(f"{_n('w:numPr')}/{_n('w:numId')}")
                ilvl = ppr.find(f"{_n('w:numPr')}/{_n('w:ilvl')}")
                outline = ppr.find(_n("w:outlineLvl"))
                style.num_id = (num.get(W_VAL) if num is not None else "") or ""
                style.ilvl = _int(ilvl.get(W_VAL)) if ilvl is not None else None
                style.outline = _int(outline.get(W_VAL)) if outline is not None else None
            self.styles[sid] = style

        rels = self._xml("word/_rels/document.xml.rels")
        for rel in rels.iter(_n("pt:Relationship")) if rels is not None else []:
            self.rels[rel.get("Id") or ""] = (rel.get("Target") or "", rel.get("Type") or "")

        numbering = self._xml("word/numbering.xml")
        if numbering is not None:
            abstracts: Dict[str, Dict[int, str]] = {}
            for an in numbering.iter(_n("w:abstractNum")):
                levels: Dict[int, str] = {}
                for lvl in an.iter(_n("w:lvl")):
                    fmt = lvl.find(_n("w:numFmt"))
                    levels[_int(lvl.get(_n("w:ilvl"))) or 0] = (fmt.get(W_VAL) if fmt is not None else "") or "bullet"
                abstracts[an.get(_n("w:abstractNumId")) or ""] = levels
            for num in numbering.iter(_n("w:num")):
                ref = num.find(_n("w:abstractNumId"))
                key = (ref.get(W_VAL) if ref is not None else "") or ""
                self.numbering[num.get(_n("w:numId")) or ""] = abstracts.get(key, {})

    # -- style resolution ------------------------------------------------
    def _style(self, sid: str) -> Optional[_Style]:
        if not sid:
            return None
        flat: Optional[_Style] = None
        cur, seen = self.styles.get(sid), set()
        while cur is not None and cur.sid not in seen:
            seen.add(cur.sid)
            if flat is None:
                flat = _Style(cur.sid, cur.name)
            if not flat.name and cur.name:
                flat.name = cur.name
            if not flat.num_id and cur.num_id:
                flat.num_id = cur.num_id
            if flat.ilvl is None and cur.ilvl is not None:
                flat.ilvl = cur.ilvl
            if flat.outline is None and cur.outline is not None:
                flat.outline = cur.outline
            cur = self.styles.get(cur.based) if cur.based else None
        return flat

    def _para_style(self, p: ET.Element) -> Optional[_Style]:
        ppr = p.find(W_PPR)
        if ppr is None:
            return None
        pstyle = ppr.find(_n("w:pStyle"))
        return self._style((pstyle.get(W_VAL) if pstyle is not None else "") or "")

    def _heading_level(self, p: ET.Element, st: Optional[_Style]) -> int:
        ppr = p.find(W_PPR)
        if ppr is not None:
            out = ppr.find(_n("w:outlineLvl"))
            if out is not None:
                lvl = _int(out.get(W_VAL))
                if lvl is not None:
                    return lvl + 1
        if st is not None:
            if st.outline is not None:
                return st.outline + 1
            name = st.name.strip().lower()
            m = re.match(r"^(?:heading|标题)\s*([1-9])$", name)
            if m:
                return int(m.group(1))
            if name in ("heading", "标题", "headline"):
                return 1
            m = re.match(r"^heading([1-9])$", (st.sid or "").strip().lower())
            if m:
                return int(m.group(1))
        return 0

    def _numbering_of(self, p: ET.Element, st: Optional[_Style]) -> Tuple[str, int]:
        """(numId, ilvl) from the paragraph itself, falling back to its style."""
        num_id, ilvl = (st.num_id if st else ""), (st.ilvl if st else None)
        ppr = p.find(W_PPR)
        if ppr is not None:
            num = ppr.find(_n("w:numPr"))
            if num is not None:
                id_el, lvl_el = num.find(_n("w:numId")), num.find(_n("w:ilvl"))
                if id_el is not None:
                    num_id = id_el.get(W_VAL) or num_id
                if lvl_el is not None and _int(lvl_el.get(W_VAL)) is not None:
                    ilvl = _int(lvl_el.get(W_VAL))
        return num_id, int(ilvl or 0)

    def _is_ordered(self, num_id: str, ilvl: int) -> bool:
        return self.numbering.get(num_id, {}).get(ilvl, "bullet").lower() not in _BULLET_FMTS

    # -- inline ----------------------------------------------------------
    def _inline(self, p: ET.Element) -> str:
        segs: List[Tuple[str, Tuple[bool, bool, bool, bool]]] = []
        self._walk(p, (False, False, False, False), segs)
        return _join(segs)

    def _walk(self, el: ET.Element, fmt: Tuple[bool, bool, bool, bool], out: List[Tuple[str, Tuple[bool, bool, bool, bool]]]) -> None:
        for child in el:
            tag = child.tag
            if tag == W_R:
                self._run(child, fmt, out)
            elif tag == _n("w:hyperlink"):
                rid = child.get(R_ID) or ""
                url = self.rels.get(rid, ("", ""))[0] if rid else ""
                inner: List[Tuple[str, Tuple[bool, bool, bool, bool]]] = []
                self._walk(child, (False, False, False, False), inner)
                label = _join(inner).strip()
                if label and url.startswith(("http://", "https://", "mailto:")):
                    out.append((f"[{label}]({url})", (False, False, False, False)))
                else:
                    out.extend(inner)
            elif tag in (M_OMATH, M_OMATHPARA):
                if not self._math_warned:
                    self.warnings.append("Word 公式（OMML）按纯文本导入，建议改写为 $…$ 或 $$…$$")
                    self._math_warned = True
                text = "".join(node.text or "" for node in child.iter(M_T))
                if text:
                    out.append((text, fmt))
            elif tag in (_n("w:drawing"), _n("w:pict")):
                self._figure(child, out)
            elif tag in (_n("w:smartTag"), _n("w:ins"), _n("w:sdt"), _n("w:sdtContent"), _n("w:fldSimple"), _n("w:customXml")):
                self._walk(child, fmt, out)

    def _run(self, run: ET.Element, fmt: Tuple[bool, bool, bool, bool], out: List[Tuple[str, Tuple[bool, bool, bool, bool]]]) -> None:
        rpr = run.find(W_RPR)
        if rpr is not None:
            strike_el = rpr.find(_n("w:strike"))
            if strike_el is None:
                strike_el = rpr.find(_n("w:dstrike"))
            fonts = rpr.find(_n("w:rFonts"))
            face = ""
            if fonts is not None:
                face = (fonts.get(_n("w:ascii")) or "") + (fonts.get(_n("w:hAnsi")) or "")
            fmt = (
                _flag(rpr.find(_n("w:b"))),
                _flag(rpr.find(_n("w:i"))),
                bool(_MONO_RE.search(face)),
                _flag(strike_el),
            )

        buf: List[str] = []
        for child in run:
            tag = child.tag
            if tag == W_T:
                buf.append(child.text or "")
            elif tag == W_TAB:
                buf.append(" ")
            elif tag in (W_BR, _n("w:cr")):
                buf.append("\n")
            elif tag == _n("w:noBreakHyphen"):
                buf.append("-")
            elif tag in (_n("w:drawing"), _n("w:pict")):
                if buf:
                    out.append(("".join(buf), fmt))
                    buf = []
                self._figure(child, out)
        if buf:
            out.append(("".join(buf), fmt))

    def _figure(self, el: ET.Element, out: List[Tuple[str, Tuple[bool, bool, bool, bool]]]) -> None:
        blip = el.find(f".//{A_BLIP}")
        rid = ""
        if blip is not None:
            rid = blip.get(R_EMBED) or blip.get(R_LINK) or ""
        if not rid:
            # a text box is a drawing too: keep its words, drop the frame
            for box in el.iter(_n("w:txbxContent")):
                for para in box.iter(W_P):
                    text = self._inline(para).strip()
                    if text:
                        out.append((text + "\n", (False, False, False, False)))
            return
        doc_pr = el.find(f".//{WP_DOCPR}")
        descr = ""
        if doc_pr is not None:
            descr = doc_pr.get("descr") or doc_pr.get("title") or ""
        src = self._image_src(rid)
        if not src:
            return
        target = f"<{src}>" if re.search(r"[\s()]", src) else src
        alt = re.sub(r"[\[\]\n]", " ", descr).strip()
        out.append((f"\n\n![{alt}]({target})\n\n", (False, False, False, False)))

    def _image_src(self, rid: str) -> str:
        target = self.rels.get(rid, ("", ""))[0]
        if not target:
            return ""
        part = posixpath.normpath(posixpath.join("word", target))
        if part in self._media:
            return self._media[part]
        try:
            blob = self.zip.read(part)
        except KeyError:
            self.warnings.append(f"图片缺失：{part}")
            return ""
        ext = Path(part).suffix.lower() or ".png"
        if self.image_mode == "data":
            if len(blob) > self.max_image_bytes:
                self.warnings.append(f"图片过大已跳过（>{self.max_image_bytes // 1000} KB）：{Path(part).name}")
                return ""
            if self._image_bytes + len(blob) > self.max_total_image_bytes:
                self.warnings.append("图片总量超出上限，后面的图片没有导入（可改用命令行导入）")
                self._media[part] = ""
                return ""
            self._image_bytes += len(blob)
            mime = mimetypes.guess_type("x" + ext)[0] or "image/png"
            src = f"data:{mime};base64,{base64.b64encode(blob).decode('ascii')}"
        else:
            folder = self.image_dir or Path.cwd()
            folder.mkdir(parents=True, exist_ok=True)
            out = folder / f"{Path(part).stem}-{hashlib.sha1(blob).hexdigest()[:6]}{ext}"
            if not out.exists():
                out.write_bytes(blob)
            src = out.resolve().as_posix()
        self._media[part] = src
        return src

    # -- block -----------------------------------------------------------
    def _table(self, tbl: ET.Element) -> str:
        rows: List[List[str]] = []
        for tr in tbl.findall(W_TR):
            cells: List[str] = []
            for tc in tr.findall(W_TC):
                tcpr = tc.find(_n("w:tcPr"))
                if tcpr is not None:
                    vm = tcpr.find(_n("w:vMerge"))
                    if vm is not None and (vm.get(W_VAL) or "continue") == "continue":
                        cells.append("")  # continuation of the cell above
                        continue
                if tc.find(".//" + W_TBL) is not None:
                    self.warnings.append("表格里嵌套的表格已拍平为文字")
                parts = [self._inline(p).strip() for p in tc.findall(W_P)]
                cells.append(" <br> ".join(p for p in parts if p).replace("|", "\\|"))
            if any(c.strip() for c in cells):
                rows.append(cells)
        if not rows:
            return ""
        width = max(len(r) for r in rows)
        rows = [r + [""] * (width - len(r)) for r in rows]
        out = ["| " + " | ".join(c or " " for c in rows[0]) + " |", "|" + "---|" * width]
        out += ["| " + " | ".join(c or " " for c in row) + " |" for row in rows[1:]]
        return "\n".join(out)

    # -- main ------------------------------------------------------------
    def convert(self) -> Tuple[str, List[str]]:
        self._load()
        body = self._doc.find(_n("w:body")) if self._doc is not None else None
        if body is None:
            raise ValueError("这个 .docx 没有正文内容")

        meta = self._core_meta()
        pages: List[Dict[str, Any]] = [{"title": "", "lines": [], "level": 0}]
        pending_caption = ""
        awaiting_caption = False

        def flush_caption() -> None:
            nonlocal pending_caption, awaiting_caption
            if pending_caption and pages[-1]["lines"]:
                for i in range(len(pages[-1]["lines"]) - 1, -1, -1):
                    if pages[-1]["lines"][i].startswith("!["):
                        pages[-1]["lines"].insert(i, f"<!-- caption: {pending_caption} -->")
                        break
            pending_caption, awaiting_caption = "", False

        for block in body:
            if block.tag == W_TBL:
                flush_caption()
                md = self._table(block)
                if md:
                    pages[-1]["lines"].append(md)
                continue
            if block.tag != W_P:
                continue

            st = self._para_style(block)
            raw = self._inline(block)
            text = raw.strip()
            if not text:
                continue

            name = (st.name if st else "").strip().lower()
            # Title/Subtitle paragraphs are cover material, not a slide body
            if name in _TITLE_STYLES:
                meta.setdefault("title", text)
                continue
            if name in _SUBTITLE_STYLES:
                meta.setdefault("subtitle", text)
                continue

            if text.startswith("!["):
                if awaiting_caption:
                    flush_caption()
                pages[-1]["lines"].append(text)
                awaiting_caption = True
                continue

            level = self._heading_level(block, st)
            if level:
                flush_caption()
                pages.append({"title": text, "lines": [], "level": level})
                continue

            is_caption = name.startswith(("caption", "题注", "图表标题"))
            if awaiting_caption:
                if is_caption:
                    pending_caption = text.replace("-->", "→")
                    flush_caption()
                    continue
                flush_caption()
            if is_caption:
                pending_caption = text.replace("-->", "→")
                continue

            num_id, ilvl = self._numbering_of(block, st)
            if num_id and num_id != "0":
                marker = "1." if self._is_ordered(num_id, ilvl) else "-"
                pages[-1]["lines"].append(f"{'    ' * ilvl}{marker} {text}")
            elif "quote" in name or "引用" in name:
                pages[-1]["lines"].append("> " + text.replace("\n", " "))
            else:
                pages[-1]["lines"].append(text)

        if not meta.get("title") and not any(p["level"] for p in pages):
            for page in pages:
                for i, line in enumerate(page["lines"]):
                    if _title_candidate(line):
                        meta["title"] = line
                        del page["lines"][i]
                        break
                if meta.get("title"):
                    break

        return self._emit(meta, pages), self.warnings

    def _core_meta(self) -> Dict[str, str]:
        meta: Dict[str, str] = {}
        core = self._xml("docProps/core.xml")
        if core is None:
            return meta
        for key, tag in (("title", "dc:title"), ("subtitle", "dc:subject"), ("author", "dc:creator")):
            el = core.find(_n(tag))
            value = " ".join("".join(el.itertext()).split()) if el is not None else ""
            if value:
                meta[key] = value
        if meta.get("author", "").lower() in _SOFTWARE_AUTHORS:
            meta.pop("author", None)  # "NTKO" / "Microsoft Office User" is the tool, not a person
        return meta

    def _emit(self, meta: Dict[str, str], pages: List[Dict[str, Any]]) -> str:
        if pages and not pages[0]["lines"] and not pages[0]["title"]:
            pages.pop(0)

        levels = sorted({p["level"] for p in pages if p["title"]})
        divider = len(levels) >= 2
        page_level = levels[-1] if levels else 1
        chapter = ""

        head = ["---"]
        for key in ("title", "subtitle", "author"):
            if meta.get(key):
                head.append(f"{key}: {_yaml(meta[key])}")
        head.append("---")

        chunks: List[str] = []
        for page in pages:
            title, lines, level = page["title"], page["lines"], page["level"]
            if not title and not lines:
                continue
            if divider and title and level < page_level:
                chapter = title
                # a divider only stays a divider while the chapter intro still fits it
                intro = sum(len(x) for x in lines)
                if intro <= 160:
                    body = f"<!-- layout: section -->\n# {title}"
                else:
                    body = f"# {title}"
            elif title:
                # a page inside a chapter says so in its title; the parser turns
                # this directive into the faded "章节 | 页" prefix
                crumb = f"<!-- crumb: {chapter.replace('-->', '→')} -->\n" if chapter and chapter != title else ""
                body = f"{crumb}# {title}"
            else:
                body = ""
            chunk = _join_lines([body] + lines if body else lines)
            if chunk:
                chunks.append(chunk)

        md = "\n".join(head) + "\n"
        if chunks:
            md += "\n---\n\n".join(chunks) + "\n"
        return md


def _title_candidate(line: str) -> bool:
    """A plain first line can stand in for a missing Title style."""
    if not line or len(line) > 60 or "\n" in line:
        return False
    if line[0] in "|>-*+#!":
        return False
    return not line.endswith(("。", ".", "；", ";"))


def _yaml(value: str) -> str:
    value = " ".join(value.split())
    if re.search(r"^[>|&*!%@`{}\[\],#?:-]|:\s| #", value):
        return '"' + value.replace('"', '\\"') + '"'
    return value


def _join_lines(lines: List[str]) -> str:
    """Join page lines: paragraphs get a blank line, list items stay together."""
    out = ""
    prev = ""
    for line in lines:
        if not line.strip():
            continue
        tight = bool(_LIST_LINE_RE.match(line)) and bool(_LIST_LINE_RE.match(prev))
        tight = tight or (line.startswith(">") and prev.startswith(">"))
        if not out:
            out = line
        else:
            out += ("\n" if tight else "\n\n") + line
        prev = line
    return out


def _join(segs: List[Tuple[str, Tuple[bool, bool, bool, bool]]]) -> str:
    """Merge adjacent runs sharing formatting, then wrap them in Markdown."""
    merged: List[Tuple[str, Tuple[bool, bool, bool, bool]]] = []
    for text, fmt in segs:
        if not text:
            continue
        if merged and merged[-1][1] == fmt:
            merged[-1] = (merged[-1][0] + text, fmt)
        else:
            merged.append((text, fmt))

    out: List[str] = []
    for text, (bold, italic, code, strike) in merged:
        if text == "\n":
            out.append("\n")
            continue
        if text.lstrip().startswith("!["):
            out.append(text)  # an image is already Markdown: never escape it
            continue
        core = text.strip(" \t")
        if not core:
            out.append(text)
            continue
        lead = text[: len(text) - len(text.lstrip(" \t"))]
        trail = text[len(text.rstrip(" \t")) :]
        if code:
            piece = "`" + core.replace("`", "'") + "`"
        else:
            piece = _escape(core)
            if bold and italic:
                piece = f"***{piece}***"
            elif bold:
                piece = f"**{piece}**"
            elif italic:
                piece = f"*{piece}*"
        if strike:
            piece = f"~~{piece}~~"
        out.append(lead + piece + trail)
    return "".join(out).replace("** **", " ")


def docx_to_markdown(
    data: bytes,
    image_mode: str = "data",
    image_dir: Optional[str] = None,
    max_image_bytes: int = 2_500_000,
) -> Tuple[str, List[str]]:
    """Convert the bytes of a ``.docx`` into SlideForge Markdown.

    ``image_mode="data"`` inlines pictures as base64 data URIs (web workbench:
    nothing may touch the disk); ``"files"`` writes them into ``image_dir`` and
    links them by path (command line: keeps the folder inspectable).
    """
    if not data:
        raise ValueError("文件是空的")
    if data[:2] != b"PK":
        raise ValueError("这不是 .docx 文件（Word 97-2003 的 .doc 请先另存为 .docx）")
    return DocxConverter(data, image_mode=image_mode, image_dir=image_dir, max_image_bytes=max_image_bytes).convert()


def docx_to_markdown_file(path: str, **kwargs: Any) -> Tuple[str, List[str]]:
    p = Path(path)
    mode = kwargs.pop("image_mode", "files")
    image_dir = kwargs.pop("image_dir", None) or (p.parent / f"{p.stem}-media")
    return docx_to_markdown(p.read_bytes(), image_mode=mode, image_dir=str(image_dir), **kwargs)
