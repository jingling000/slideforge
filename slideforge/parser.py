"""Turn Markdown / JSON / YAML into a slide deck AST.

The AST is plain JSON-able dicts so that the very same structure can be
rendered by the Python ``.pptx`` builder *and* by the browser preview.
"""

from __future__ import annotations

import json
import math
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from markdown_it import MarkdownIt

from .metrics import default_measurer
from .utils import code_line_em, plain_text

LAYOUTS = (
    "cover",
    "section",
    "bullets",
    "code",
    "table",
    "image",
    "image-right",
    "quote",
    "math",
    "columns",
    "end",
)

_PH_RE = re.compile(r"@@SF([ib])(\d+)@@")
_INLINE_MATH_RE = re.compile(r"(?<!\\)\$(?!\s)((?:\\.|[^$\\])+?)(?<!\s)\$")
_SLIDE_SPLIT_RE = re.compile(r"^\s*(?:---+|\*\*\*+|___+)\s*$")
_DIRECTIVE_RE = re.compile(r"<!--\s*([a-zA-Z_-]+)\s*:\s*(.*?)\s*-->", re.S)
_COL_RE = re.compile(r"<!--\s*col\s*-->", re.I)
_ATX_LINE_RE = re.compile(r"^(#{1,6})[ \t]+(\S.*?)[ \t]*$")

# Word files are imported through slideforge.docx; everything else is text
DOCX_EXT = (".docx",)
LEGACY_DOC_EXT = (".doc",)


class ParseError(ValueError):
    """Raised when input cannot be understood as a deck."""


# ---------------------------------------------------------------------------
# math extraction
# ---------------------------------------------------------------------------


def extract_math(text: str) -> Tuple[str, List[Dict[str, Any]]]:
    """Replace ``$..$`` / ``$$..$$`` with placeholders, collecting the LaTeX."""
    store: List[Dict[str, Any]] = []
    out: List[str] = []
    in_fence = False
    fence_char = ""
    pending: Optional[List[str]] = None

    for raw in text.split("\n"):
        stripped = raw.strip()

        if in_fence:
            out.append(raw)
            if stripped.startswith(fence_char * 3):
                in_fence = False
            continue

        if pending is not None:
            idx = raw.find("$$")
            if idx >= 0:
                pending.append(raw[:idx])
                store.append({"tex": "\n".join(pending).strip(), "display": True})
                out.append("@@SFb%d@@" % (len(store) - 1))
                rest = raw[idx + 2 :]
                if rest.strip():
                    out.append(rest)
                pending = None
            else:
                pending.append(raw)
            continue

        if stripped.startswith("```") or stripped.startswith("~~~"):
            in_fence = True
            fence_char = stripped[0]
            out.append(raw)
            continue

        single = re.match(r"^\s*\$\$(.+?)\$\$\s*$", raw)
        if single:
            store.append({"tex": single.group(1).strip(), "display": True})
            out.append("@@SFb%d@@" % (len(store) - 1))
            continue

        if stripped.startswith("$$"):
            pending = [raw[raw.find("$$") + 2 :]]
            continue

        out.append(_extract_inline_math(raw, store))

    if pending:
        store.append({"tex": "\n".join(pending).strip(), "display": True})
        out.append("@@SFb%d@@" % (len(store) - 1))

    return "\n".join(out), store


def _extract_inline_math(line: str, store: List[Dict[str, Any]]) -> str:
    if "$" not in line:
        return line

    def repl(m: "re.Match[str]") -> str:
        store.append({"tex": m.group(1).strip(), "display": False})
        return "@@SFi%d@@" % (len(store) - 1)

    return _INLINE_MATH_RE.sub(repl, line)


# ---------------------------------------------------------------------------
# front matter / slide splitting
# ---------------------------------------------------------------------------


def split_frontmatter(text: str) -> Tuple[Dict[str, Any], str]:
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    if not lines or lines[0].strip() != "---":
        return {}, text
    for i in range(1, len(lines)):
        if lines[i].strip() in ("---", "..."):
            raw = "\n".join(lines[1:i])
            body = "\n".join(lines[i + 1 :])
            return _parse_frontmatter(raw), body
    return {}, text


def _parse_frontmatter(raw: str) -> Dict[str, Any]:
    try:
        import yaml

        data = yaml.safe_load(raw)
        if isinstance(data, dict):
            return {str(k): v for k, v in data.items()}
        if data is None:
            return {}
    except Exception:
        pass
    meta: Dict[str, Any] = {}
    for line in raw.split("\n"):
        if ":" in line and not line.strip().startswith("#"):
            k, _, v = line.partition(":")
            meta[k.strip()] = v.strip().strip('"').strip("'")
    return meta


def split_slides(body: str) -> List[str]:
    """Split on top-level ``---`` rules, ignoring fenced code blocks."""
    chunks: List[List[str]] = [[]]
    in_fence = False
    fence_char = ""
    for line in body.split("\n"):
        stripped = line.strip()
        if in_fence:
            chunks[-1].append(line)
            if stripped.startswith(fence_char * 3):
                in_fence = False
            continue
        if stripped.startswith("```") or stripped.startswith("~~~"):
            in_fence = True
            fence_char = stripped[0]
            chunks[-1].append(line)
            continue
        if _SLIDE_SPLIT_RE.match(line):
            chunks.append([])
            continue
        chunks[-1].append(line)
    out = ["\n".join(c).strip() for c in chunks]
    return [c for c in out if c]


def atx_headings(body: str) -> List[Tuple[int, int, str]]:
    """Every ATX heading outside code fences, as ``(level, line_index, text)``."""
    heads: List[Tuple[int, int, str]] = []
    in_fence = False
    fence_char = ""
    for idx, line in enumerate(body.split("\n")):
        stripped = line.strip()
        if in_fence:
            if stripped.startswith(fence_char * 3):
                in_fence = False
            continue
        if stripped.startswith("```") or stripped.startswith("~~~"):
            in_fence = True
            fence_char = stripped[0]
            continue
        m = re.match(r"^(#{1,6})[ \t]+(\S.*?)[ \t]*$", line)
        if m:
            heads.append((len(m.group(1)), idx, m.group(2)))
    return heads


def heading_plan(body: str, have_title: bool = False) -> Optional[Dict[str, Any]]:
    """Work out which heading level starts a page, from the document itself.

    Notes are written the way their author thinks, not the way a tool wants it.
    A single ``#`` on top of a pile of ``###`` means "this is the deck title and
    those are the pages"; ``##`` chapters with ``###`` inside them mean two
    levels of nesting. Picking a fixed level gets one of those wrong.
    """
    heads = atx_headings(body)
    if len(heads) < 2:
        return None

    levels = [h[0] for h in heads]
    top = min(levels)
    deck: Optional[Tuple[int, int, str]] = None
    rest = heads
    if not have_title and levels.count(top) == 1 and heads[0][0] == top:
        # one lone top-level heading: it titles the whole deck, not a page
        deck = heads[0]
        rest = heads[1:]
    if len(rest) < 2:
        return None

    page_level = min(h[0] for h in rest)
    return {
        "deck": deck,
        "page_level": page_level,
        "levels": (page_level, page_level + 1),
    }


def split_by_headings(body: str, levels: Sequence[int] = (2, 3)) -> List[str]:
    """Fallback splitter: start a new slide at every heading in ``levels``."""
    wanted = set(levels)
    pat = re.compile(r"^(#{%d,%d})\s+\S" % (min(wanted), max(wanted)))
    chunks: List[List[str]] = []
    in_fence = False
    fence_char = ""
    for line in body.split("\n"):
        stripped = line.strip()
        if in_fence:
            if chunks:
                chunks[-1].append(line)
            if stripped.startswith(fence_char * 3):
                in_fence = False
            continue
        if stripped.startswith("```") or stripped.startswith("~~~"):
            in_fence = True
            fence_char = stripped[0]
            if chunks:
                chunks[-1].append(line)
            continue
        if pat.match(line) and chunks:
            level = len(line) - len(line.lstrip("#"))
            if level in wanted:
                chunks.append([line])
                continue
        if not chunks:
            chunks.append([line])
        else:
            chunks[-1].append(line)
    out = ["\n".join(c).strip() for c in chunks]
    return [c for c in out if c]


# ---------------------------------------------------------------------------
# markdown -> blocks
# ---------------------------------------------------------------------------


class _BlockParser:
    def __init__(self, md: MarkdownIt, store: List[Dict[str, Any]]):
        self.md = md
        self.store = store

    # -- inline -----------------------------------------------------------
    def inline(self, text: str) -> List[Dict[str, Any]]:
        prepared = _extract_inline_math(str(text), self.store)
        tokens = self.md.parseInline(prepared)
        for tok in tokens:
            if tok.type == "inline":
                return self._inlines(tok)
        return [{"type": "text", "text": str(text)}] if text else []

    def _inlines(self, tok) -> List[Dict[str, Any]]:
        res: List[Dict[str, Any]] = []
        bold = italic = strike = code = 0
        link: Optional[str] = None

        for child in tok.children or []:
            ty = child.type
            if ty == "text":
                res.extend(
                    self._text_segments(
                        child.content,
                        bold=bold > 0,
                        italic=italic > 0,
                        strike=strike > 0,
                        code=code > 0,
                        link=link,
                    )
                )
            elif ty == "strong_open":
                bold += 1
            elif ty == "strong_close":
                bold = max(0, bold - 1)
            elif ty == "em_open":
                italic += 1
            elif ty == "em_close":
                italic = max(0, italic - 1)
            elif ty == "s_open":
                strike += 1
            elif ty == "s_close":
                strike = max(0, strike - 1)
            elif ty == "code_inline":
                res.append({"type": "text", "text": child.content, "code": True})
            elif ty == "link_open":
                link = child.attrGet("href")
                if link and not link.startswith(("http://", "https://", "mailto:")):
                    link = None
            elif ty == "link_close":
                link = None
            elif ty == "image":
                res.append(
                    {
                        "type": "image",
                        "src": child.attrGet("src") or "",
                        "alt": plain_text([{"type": "text", "text": child.content or ""}]),
                    }
                )
            elif ty in ("softbreak", "hardbreak"):
                res.append({"type": "text", "text": "\n" if ty == "hardbreak" else " "})
            elif ty == "math":
                res.append({"type": "math", "tex": getattr(child, "content", ""), "display": False})
        return _merge_runs(res)

    def _text_segments(self, text: str, **style: Any) -> List[Dict[str, Any]]:
        out: List[Dict[str, Any]] = []
        pos = 0
        for m in _PH_RE.finditer(text):
            if m.start() > pos:
                seg = {"type": "text", "text": text[pos : m.start()], **{k: v for k, v in style.items() if v}}
                out.append(seg)
            idx = int(m.group(2))
            item = self.store[idx] if idx < len(self.store) else {"tex": "", "display": False}
            out.append({"type": "math", "tex": item["tex"], "display": item["display"]})
            pos = m.end()
        if pos < len(text):
            seg = {"type": "text", "text": text[pos:], **{k: v for k, v in style.items() if v}}
            out.append(seg)
        return out

    # -- block ------------------------------------------------------------
    def parse_chunk(self, chunk: str) -> Dict[str, Any]:
        """Return ``{"title": inlines|None, "subtitle": ..., "blocks": [...]}``."""
        tokens = self.md.parse(chunk)
        title: Optional[List[Dict[str, Any]]] = None
        subtitle: Optional[List[Dict[str, Any]]] = None
        title_level = 0
        heading_seen = 0
        blocks: List[Dict[str, Any]] = []
        pending_caption = ""
        i, n = 0, len(tokens)

        while i < n:
            tok = tokens[i]
            ty = tok.type

            if ty == "heading_open":
                level = int(tok.tag[1]) if len(tok.tag) > 1 else 1
                content = self._inlines(tokens[i + 1]) if i + 1 < n else []
                i += 3
                if content:
                    if title is None:
                        title = content
                        title_level = level
                    elif subtitle is None and not blocks:
                        subtitle = content
                    else:
                        blocks.append({"type": "subhead", "level": level, "inlines": content})
                    heading_seen += 1
                continue

            if ty == "paragraph_open":
                content = self._inlines(tokens[i + 1]) if i + 1 < n else []
                i += 3
                if not content:
                    continue
                if len(content) == 1 and content[0]["type"] == "math" and content[0].get("display"):
                    blocks.append({"type": "math", "tex": content[0]["tex"]})
                elif all(seg["type"] == "image" for seg in content):
                    for seg in content:
                        blocks.append({"type": "image", "src": seg["src"], "alt": seg.get("alt", ""), "caption": pending_caption})
                        pending_caption = ""
                else:
                    imgs = [seg for seg in content if seg["type"] == "image"]
                    if imgs:
                        # keep the reading order: text before a figure stays before it
                        run: List[Dict[str, Any]] = []
                        for seg in content:
                            if seg["type"] == "image":
                                run = _trim_run(run)
                                if run and plain_text(run).strip():
                                    blocks.append({"type": "paragraph", "inlines": list(run)})
                                run = []
                                blocks.append(
                                    {
                                        "type": "image",
                                        "src": seg["src"],
                                        "alt": seg.get("alt", ""),
                                        "caption": pending_caption,
                                    }
                                )
                                pending_caption = ""
                            else:
                                run.append(seg)
                        run = _trim_run(run)
                        if run and plain_text(run).strip():
                            blocks.append({"type": "paragraph", "inlines": run})
                    else:
                        blocks.append({"type": "paragraph", "inlines": content})
                continue

            if ty in ("fence", "code_block"):
                info = (getattr(tok, "info", "") or "").strip()
                lang = info.split()[0] if info else "text"
                info_caption = info.split(None, 1)[1].strip() if len(info.split(None, 1)) > 1 else ""
                blocks.append(
                    {
                        "type": "code",
                        "lang": lang or "text",
                        "code": (tok.content or "").rstrip("\n"),
                        "caption": pending_caption or info_caption,
                    }
                )
                pending_caption = ""
                i += 1
                continue

            if ty == "table_open":
                header, rows, cur = [], [], None
                in_head = False
                i += 1
                while i < n and tokens[i].type != "table_close":
                    tt = tokens[i].type
                    if tt == "thead_open":
                        in_head = True
                    elif tt == "thead_close":
                        in_head = False
                    elif tt == "tr_open":
                        cur = []
                    elif tt == "tr_close":
                        if cur is not None:
                            (header if in_head or not header else rows).append(cur)
                        cur = None
                    elif tt in ("th_open", "td_open"):
                        cell: List[Dict[str, Any]] = []
                        if i + 1 < n and tokens[i + 1].type == "inline":
                            cell = self._inlines(tokens[i + 1])
                            i += 1
                        if cur is not None:
                            cur.append(cell)
                    i += 1
                i += 1
                blocks.append({"type": "table", "header": (header[0] if header else []), "rows": rows, "caption": pending_caption})
                pending_caption = ""
                continue

            if ty in ("bullet_list_open", "ordered_list_open"):
                items, i = self._parse_list(tokens, i)
                blocks.append({"type": "bullets", "ordered": ty == "ordered_list_open", "items": items})
                continue

            if ty == "blockquote_open":
                i += 1
                parts: List[Dict[str, Any]] = []
                while i < n and tokens[i].type != "blockquote_close":
                    if tokens[i].type == "inline":
                        parts.extend(self._inlines(tokens[i]))
                    i += 1
                i += 1
                blocks.append({"type": "quote", "inlines": parts})
                continue

            if ty == "hr":
                blocks.append({"type": "divider"})
                i += 1
                continue

            if ty == "html_block":
                raw = tok.content or ""
                if _COL_RE.search(raw):
                    blocks.append({"type": "column-break"})
                else:
                    m = _DIRECTIVE_RE.search(raw)
                    if m and m.group(1).lower() in ("caption", "fig", "table"):
                        pending_caption = m.group(2).strip()
                i += 1
                continue

            i += 1

        return {"title": title, "subtitle": subtitle, "blocks": blocks, "title_level": title_level}

    def _parse_list(self, tokens, i: int):
        items: List[Dict[str, Any]] = []
        stack: List[Dict[str, Any]] = []
        i += 1  # consume the opening list token
        depth = 0
        n = len(tokens)
        while i < n:
            ty = tokens[i].type
            if ty in ("bullet_list_open", "ordered_list_open"):
                depth += 1
                i += 1
                continue
            if ty in ("bullet_list_close", "ordered_list_close"):
                depth -= 1
                i += 1
                if depth < 0:
                    break
                continue
            if ty == "list_item_open":
                node = {"inlines": [], "level": depth, "children": []}
                items.append(node)
                stack.append(node)
                i += 1
                continue
            if ty == "list_item_close":
                if stack:
                    stack.pop()
                i += 1
                continue
            if ty == "inline":
                if stack:
                    current = stack[-1]
                    if current["inlines"]:
                        current["children"].append({"type": "paragraph", "inlines": self._inlines(tokens[i])})
                    else:
                        current["inlines"] = self._inlines(tokens[i])
                i += 1
                continue
            if ty in ("fence", "code_block"):
                if stack:
                    info = (getattr(tokens[i], "info", "") or "").strip()
                    stack[-1]["children"].append(
                        {
                            "type": "code",
                            "lang": (info.split()[0] if info else "text"),
                            "code": (tokens[i].content or "").rstrip("\n"),
                        }
                    )
                i += 1
                continue
            i += 1
        return items, i


def _trim_run(runs: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Drop the whitespace a soft line break leaves around an inline figure."""
    while runs and runs[0].get("type") == "text" and not runs[0].get("text", "").strip():
        runs.pop(0)
    while runs and runs[-1].get("type") == "text" and not runs[-1].get("text", "").strip():
        runs.pop()
    if runs and runs[0].get("type") == "text":
        runs[0] = {**runs[0], "text": runs[0]["text"].lstrip()}
    if runs and runs[-1].get("type") == "text":
        runs[-1] = {**runs[-1], "text": runs[-1]["text"].rstrip()}
    return runs


def _merge_runs(runs: Sequence[Dict[str, Any]]) -> List[Dict[str, Any]]:
    out: List[Dict[str, Any]] = []
    for run in runs:
        if (
            out
            and run.get("type") == "text"
            and out[-1].get("type") == "text"
            and {k: v for k, v in run.items() if k != "text"} == {k: v for k, v in out[-1].items() if k != "text"}
        ):
            out[-1] = {**out[-1], "text": out[-1].get("text", "") + run.get("text", "")}
        else:
            out.append(run)
    return out


# ---------------------------------------------------------------------------
# layout inference
# ---------------------------------------------------------------------------



def _infer_layout(slide: Dict[str, Any]) -> str:
    if slide.get("layout"):
        return slide["layout"]
    blocks = slide.get("blocks", [])
    kinds = [b["type"] for b in blocks]
    # a "##" chunk is a divider, unless it carries real content (table/code/figure/...)
    if slide.get("h2_section") and set(kinds) <= {"paragraph", "bullets", "subhead"}:
        return "section"
    if "column-break" in kinds:
        return "columns"
    if not kinds:
        return "section" if slide.get("title") else "section"
    if kinds == ["code"]:
        return "code"
    if kinds == ["table"]:
        return "table"
    if kinds == ["math"]:
        return "math"
    if kinds == ["quote"]:
        return "quote"
    if set(kinds) == {"image"}:
        return "image"
    if "image" in kinds and set(kinds) <= {"image", "paragraph", "bullets", "subhead", "quote"}:
        return "image-right" if len(blocks) > 1 else "image"
    if "code" in kinds and set(kinds) <= {"code", "paragraph"}:
        return "code"
    if "table" in kinds and set(kinds) <= {"table", "paragraph", "subhead"}:
        return "table"
    return "bullets"


# ---------------------------------------------------------------------------
# pagination: a blog post is not a slide deck, so keep every page within the
# height a slide actually has instead of squeezing (or dropping) content
# ---------------------------------------------------------------------------

_BODY_W = 11.63  # 13.33 - 2 * 0.85 margins
_BODY_PT = 18.5
_BODY_FONT = "Segoe UI"

TEXT_BUDGET = 4.5  # a page may shrink a little to fit; beyond that it is split
TEXT_BESIDE_IMAGE = 1.6  # a page with a figure keeps this much text at most
IMAGE_LEAD = 2.0  # ...and this much text may sit above the figure
BLOCK_GAP = 0.22  # vertical gap the renderer leaves between two blocks
_CJK_RE = re.compile(r"[\u3400-\u9fff\uf900-\ufaff]")


def _text_h(inlines: Sequence[Dict[str, Any]], size: float, width: float, spacing: float) -> float:
    text = plain_text(inlines)
    if not text:
        return 0.0
    measurer = default_measurer()
    cap = max(1.0, measurer.capacity_em(max(width, 0.6), size))
    lines = 0
    for part in text.split("\n"):
        lines += max(1, int(math.ceil(measurer.width_em(part, _BODY_FONT) / cap - 0.02)))
    return lines * size * spacing / 72.0


def _math_h(tex: str) -> float:
    """A stacked matrix/cases formula is much taller than a one-line equation."""
    rows = tex.count("\\") + 1
    if any(tag in tex for tag in ("\\begin{array}", "\\begin{matrix}", "\\begin{pmatrix}", "\\begin{bmatrix}")):
        return min(2.4, 0.9 + 0.22 * rows)
    if "\\begin{aligned}" in tex or "\\begin{align}" in tex:
        return min(2.2, 0.7 + 0.34 * rows)
    if "\\frac" in tex or "\\dfrac" in tex or "\\sqrt" in tex:
        return 1.7  # a stacked fraction is twice as tall as a flat equation
    return 1.05


def estimate_block_height(
    block: Dict[str, Any], width: float = _BODY_W, size: float = _BODY_PT
) -> float:
    """Rendered height in inches — mirrors builder._block_height closely enough
    to decide where to break a page, without building anything."""
    t = block.get("type")
    if t == "paragraph":
        return _text_h(block.get("inlines", []), size, width, 1.35) + 0.06
    if t == "subhead":
        return size * 1.3 / 72.0 + 0.16
    if t == "bullets":
        total = 0.0
        for item in block.get("items", []):
            level = int(item.get("level", 0))
            inner = width - 0.34 * (level + 1)
            total += _text_h(item.get("inlines", []), size, inner, 1.32) + 0.11
            for child in item.get("children", []):
                total += estimate_block_height(child, inner - 0.3, size * 0.92)
        return total or 0.4
    if t == "code":
        lines = (block.get("code") or "").split("\n") or [""]
        longest = max((code_line_em(ln) for ln in lines), default=10)
        code_size = min(size * 0.72, max(8.0, max(1.0, width - 0.7) * 72.0 / max(longest, 1)))
        return len(lines) * code_size * 1.42 / 72.0 + 0.52 + (0.34 if block.get("caption") else 0)
    if t == "table":
        rows = len(block.get("rows") or []) + (1 if block.get("header") else 0)
        return max(0.4, rows) * 0.44 + 0.22 + (0.46 if block.get("caption") else 0)
    if t == "quote":
        return _text_h(block.get("inlines", []), size * 1.12, width - 0.5, 1.5) + 0.35
    if t == "math":
        return _math_h(block.get("tex", ""))
    if t == "image":
        return min(width * 0.68, 4.1) + (0.32 if block.get("caption") else 0)
    return 0.3


def _paginate_blocks(blocks: Sequence[Dict[str, Any]]) -> List[List[Dict[str, Any]]]:
    pages: List[List[Dict[str, Any]]] = []
    cur: List[Dict[str, Any]] = []
    text_h = 0.0
    has_image = False

    def flush() -> None:
        nonlocal cur, text_h, has_image
        if cur:
            pages.append(cur)
        cur, text_h, has_image = [], 0.0, False

    for block in blocks:
        kind = block.get("type")
        if kind == "column-break":
            cur.append(block)
            continue
        h = estimate_block_height(block)
        if kind == "image":
            # one figure per page: a second one starts a new slide, and a figure
            # never shares a page with a listing or a table (they need full width)
            wide = any(b.get("type") in ("code", "table", "math") for b in cur)
            if has_image or wide or (cur and text_h > IMAGE_LEAD):
                flush()
            cur.append(block)
            has_image = True
            continue
        gap = BLOCK_GAP if cur else 0.0
        if has_image and (kind in ("code", "table", "math") or text_h + h + gap > TEXT_BESIDE_IMAGE):
            # listings and tables need the full width: they never fit beside a figure
            flush()
        elif not has_image and text_h + h + gap > TEXT_BUDGET:
            flush()
        cur.append(block)
        text_h += h
    flush()
    return pages


def _paginate_slides(slides: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Split slides whose content cannot fit into follow-up pages."""
    out: List[Dict[str, Any]] = []
    for slide in slides:
        blocks = slide.get("blocks") or []
        # hand-laid pages are left alone: the author already chose the layout
        if not blocks or slide.get("layout") in ("cover", "section", "end", "columns"):
            out.append(slide)
            continue
        pages = _paginate_blocks(blocks)
        if len(pages) <= 1:
            out.append(slide)
            continue
        for i, page_blocks in enumerate(pages):
            clone = dict(slide)
            clone["blocks"] = page_blocks
            # it took more than one page: this is a content page, not a divider
            clone["h2_section"] = False
            if i:
                # the follow-up page repeats the same heading verbatim — a page
                # turned over mid-section still has to say which section it is.
                # No "（续）" suffix: it is the same title, not a new one.
                clone["continued"] = True
                clone["notes"] = ""
            out.append(clone)
    for i, slide in enumerate(out, start=1):
        slide["index"] = i
    return out


# ---------------------------------------------------------------------------
# markdown entry points
# ---------------------------------------------------------------------------


def _make_md() -> MarkdownIt:
    try:
        md = MarkdownIt("gfm-like", {"html": True, "linkify": False, "typographer": False})
    except Exception:  # pragma: no cover - older markdown-it-py
        md = MarkdownIt("commonmark", {"html": True})
        md.enable("table")
        md.enable("strikethrough")
    md.enable("table")
    return md


def parse_markdown(text: str, **opts: Any) -> Dict[str, Any]:
    meta, body = split_frontmatter(text)
    body, store = extract_math(body)
    if meta.get("split"):
        opts = {**opts, "split": meta["split"]}

    chunks = split_slides(body)
    by_headings = False
    page_level = 0  # 0: pages are not split by headings, so there is no nesting
    # "###" also starts a page: a tutorial written as sections/subsections maps
    # to one page per subsection instead of piling everything on one slide
    levels: Tuple[int, ...] = (2,) if str(opts.get("split", "h3")).lower() in ("h2", "2") else (2, 3)
    if len(chunks) <= 1 and not opts.get("no_heading_split"):
        plan = None if opts.get("split") else heading_plan(body, have_title=bool(meta.get("title")))
        if plan:
            levels = plan["levels"]
            page_level = plan["page_level"]
            deck_head = plan["deck"]
            if deck_head:
                # the lone top heading titles the deck: take it out of the body so
                # the cover carries it and no page repeats it
                lines = body.split("\n")
                meta.setdefault("title", deck_head[2])
                body = "\n".join(lines[: deck_head[1]] + lines[deck_head[1] + 1 :])
            chunks = split_by_headings(body, levels)
            by_headings = True
        elif re.search(r"^#{2}\s+\S", body, re.M):
            chunks = split_by_headings(body, levels)
            by_headings = True

    md = _make_md()
    bp = _BlockParser(md, store)
    warnings: List[str] = []
    slides: List[Dict[str, Any]] = []
    # most recent heading text per level, so a nested page can say which chapter
    # it belongs to ("3. 具体安装过程 | 1. 下载")
    parents: Dict[int, str] = {}

    for idx, chunk in enumerate(chunks):
        layout = None
        notes = ""
        bg = None
        kicker = ""
        crumb = ""
        clean_lines: List[str] = []
        for line in chunk.split("\n"):
            m = _DIRECTIVE_RE.search(line)
            if m:
                key = m.group(1).lower()
                value = m.group(2).strip()
                if key == "layout":
                    layout = value.lower()
                    if layout not in LAYOUTS:
                        warnings.append(f"未知布局 `{value}`，已忽略")
                        layout = None
                elif key in ("notes", "note"):
                    notes = value
                elif key == "bg":
                    bg = value
                elif key in ("kicker", "eyebrow", "label"):
                    kicker = value
                elif key in ("crumb", "chapter"):
                    crumb = value
                elif key == "col":
                    clean_lines.append("<!-- col -->")
                elif key in ("caption", "fig", "table"):
                    # keep it for the block parser: it applies to the next table/image
                    clean_lines.append(f"<!-- caption: {value} -->")
                continue
            clean_lines.append(line)

        # A page carries its own heading only. The parent chapter used to be
        # repeated above it as a small label ("kicker"), which read as decoration
        # rather than information. A page nested one level deeper instead says
        # where it belongs in the title itself: "3. 具体安装过程 | 1. 下载".
        parsed = bp.parse_chunk("\n".join(clean_lines))
        own_title = plain_text(parsed["title"])
        if by_headings and page_level >= 2:
            head = next((ln for ln in chunk.split("\n") if _ATX_LINE_RE.match(ln)), "")
            m = _ATX_LINE_RE.match(head) if head else None
            if m:
                level = len(m.group(1))
                for deeper in [lv for lv in parents if lv >= level]:
                    del parents[deeper]
                elders = [lv for lv in parents if lv < level]
                if not crumb and level > page_level and elders:
                    crumb = parents[max(elders)]
                parents[level] = own_title
        if crumb and own_title:
            parsed["title"] = [{"type": "text", "text": f"{crumb} | ", "muted": True}] + parsed["title"]
        slide = {
            "index": len(slides) + 1,
            "layout": layout,
            "title": parsed["title"],
            "subtitle": parsed["subtitle"],
            "blocks": parsed["blocks"],
            "notes": notes,
            "bg": bg,
            "kicker": kicker,
            # when slides are split by "---", a "##" heading marks a section divider
            "h2_section": bool(not by_headings and parsed.get("title_level") == 2),
        }
        slides.append(slide)

    if meta.get("paginate", True) not in (False, "false", "no", 0, "off"):
        slides = _paginate_slides(slides)
    if not slides:
        warnings.append("没有解析到任何内容，请检查文件是否为空或格式是否正确")

    deck = _finalize(meta, slides, warnings, opts)
    return deck


def _finalize(
    meta: Dict[str, Any], slides: List[Dict[str, Any]], warnings: List[str], opts: Dict[str, Any]
) -> Dict[str, Any]:
    for slide in slides:
        slide["layout"] = _infer_layout(slide)
        slide["title_text"] = plain_text(slide.get("title") or [])
        slide["subtitle_text"] = plain_text(slide.get("subtitle") or [])

    # cover
    has_cover = any(s["layout"] == "cover" for s in slides)
    auto_cover = meta.get("cover", True) not in (False, "false", "no", 0)
    if auto_cover and not has_cover and meta.get("title"):
        cover = {
            "index": 0,
            "layout": "cover",
            "title": [{"type": "text", "text": str(meta.get("title", ""))}],
            "title_text": str(meta.get("title", "")),
            "subtitle": [{"type": "text", "text": str(meta.get("subtitle", ""))}]
            if meta.get("subtitle")
            else None,
            "subtitle_text": str(meta.get("subtitle", "") or ""),
            "blocks": [],
            "notes": "",
        }
        slides.insert(0, cover)
    elif not has_cover and slides and slides[0]["layout"] != "section":
        # a lone leading title becomes the cover
        first = slides[0]
        if first["layout"] == "bullets" and len(first["blocks"]) == 0 and first.get("title"):
            first["layout"] = "cover"

    for i, slide in enumerate(slides, start=1):
        slide["index"] = i
        if slide["layout"] == "cover":
            slide.setdefault("author", meta.get("author"))
            slide.setdefault("date", meta.get("date"))

    # remember which section each slide belongs to (used for the small eyebrow label)
    current = ""
    for slide in slides:
        if slide["layout"] == "section" and slide.get("title_text"):
            current = slide["title_text"]
        slide["section"] = current if slide["layout"] not in ("cover", "section") else ""

    deck = {
        "meta": {
            "title": str(meta.get("title", "") or ""),
            "subtitle": str(meta.get("subtitle", "") or ""),
            "author": str(meta.get("author", "") or ""),
            "date": str(meta.get("date", "") or ""),
            "footer": str(meta.get("footer", "") or ""),
            "theme": str(meta.get("theme", "") or ""),
            "lang": str(meta.get("lang", "") or ""),
        },
        "slides": slides,
        "warnings": warnings,
        "source": opts.get("source", "markdown"),
    }
    return deck


# ---------------------------------------------------------------------------
# JSON / YAML entry points
# ---------------------------------------------------------------------------


def _as_inlines(bp: _BlockParser, value: Any) -> List[Dict[str, Any]]:
    if value is None:
        return []
    if isinstance(value, list):
        out: List[Dict[str, Any]] = []
        for item in value:
            out.extend(_as_inlines(bp, item))
        return out
    if isinstance(value, dict):
        if value.get("type"):
            return [value]
        if "text" in value and "tex" in value:
            return [{"type": "math", "tex": str(value["tex"]), "display": False}]
        return bp.inline(str(value.get("text", "")))
    return bp.inline(str(value))


def _json_slide_to_ast(bp: _BlockParser, obj: Dict[str, Any], index: int) -> Dict[str, Any]:
    slide: Dict[str, Any] = {
        "index": index,
        "layout": (str(obj.get("layout") or "").lower() or None),
        "title": _as_inlines(bp, obj.get("title")),
        "subtitle": _as_inlines(bp, obj.get("subtitle")),
        "notes": str(obj.get("notes") or obj.get("speakerNotes") or ""),
        "bg": obj.get("bg"),
        "kicker": str(obj.get("kicker") or obj.get("eyebrow") or ""),
        "blocks": [],
    }
    if obj.get("author"):
        slide["author"] = str(obj["author"])
    if obj.get("date"):
        slide["date"] = str(obj["date"])

    blocks: List[Dict[str, Any]] = []

    def add_bullets(value: Any, ordered: bool = False) -> None:
        if value is None:
            return
        items = []
        for raw in value if isinstance(value, list) else [value]:
            if isinstance(raw, dict):
                items.append(
                    {
                        "inlines": _as_inlines(bp, raw.get("text") or raw.get("title") or ""),
                        "level": int(raw.get("level", 0) or 0),
                        "children": [],
                    }
                )
            else:
                items.append({"inlines": bp.inline(str(raw)), "level": 0, "children": []})
        if items:
            blocks.append({"type": "bullets", "ordered": ordered, "items": items})

    if obj.get("paragraph") or obj.get("text"):
        blocks.append({"type": "paragraph", "inlines": _as_inlines(bp, obj.get("paragraph") or obj.get("text"))})

    add_bullets(obj.get("bullets"), ordered=False)
    add_bullets(obj.get("steps"), ordered=True)

    code = obj.get("code")
    if code is not None:
        if isinstance(code, dict):
            blocks.append(
                {
                    "type": "code",
                    "lang": str(code.get("lang") or "text"),
                    "code": str(code.get("code") or code.get("content") or "").rstrip("\n"),
                    "caption": str(code.get("caption") or ""),
                }
            )
        else:
            blocks.append({"type": "code", "lang": "text", "code": str(code).rstrip("\n"), "caption": ""})

    table = obj.get("table")
    if isinstance(table, dict):
        header = [_as_inlines(bp, c) for c in (table.get("header") or table.get("columns") or [])]
        rows = [[_as_inlines(bp, c) for c in row] for row in (table.get("rows") or [])]
        blocks.append({"type": "table", "header": header, "rows": rows, "caption": str(table.get("caption") or "")})
    elif isinstance(table, list) and table:
        rows = [[_as_inlines(bp, c) for c in row] for row in table]
        header = rows[0] if obj.get("tableHeader", True) else []
        blocks.append({"type": "table", "header": header, "rows": rows[1:] if header else rows})

    image = obj.get("image")
    if isinstance(image, dict):
        blocks.append(
            {
                "type": "image",
                "src": str(image.get("src") or image.get("path") or ""),
                "alt": str(image.get("alt") or ""),
                "caption": str(image.get("caption") or ""),
            }
        )
    elif image:
        blocks.append({"type": "image", "src": str(image), "alt": "", "caption": str(obj.get("caption") or "")})

    if obj.get("math"):
        blocks.append({"type": "math", "tex": str(obj["math"]), "caption": str(obj.get("caption") or "")})

    if obj.get("quote"):
        blocks.append({"type": "quote", "inlines": _as_inlines(bp, obj["quote"]), "cite": str(obj.get("cite") or "")})

    if obj.get("columns"):
        cols = obj["columns"]
        if isinstance(cols, list):
            for ci, col in enumerate(cols):
                if ci:
                    blocks.append({"type": "column-break"})
                for raw in col if isinstance(col, list) else [col]:
                    if isinstance(raw, dict):
                        sub = _json_slide_to_ast(bp, raw, index)
                        blocks.extend(sub["blocks"])
                    else:
                        blocks.append({"type": "paragraph", "inlines": bp.inline(str(raw))})

    for extra in obj.get("blocks") or obj.get("content") or []:
        if isinstance(extra, dict):
            sub = _json_slide_to_ast(bp, extra, index)
            blocks.extend(sub["blocks"])
        elif isinstance(extra, str):
            blocks.append({"type": "paragraph", "inlines": bp.inline(extra)})

    slide["blocks"] = blocks
    return slide


def parse_json(text: str, **opts: Any) -> Dict[str, Any]:
    data = json.loads(text)
    return deck_from_data(data, **opts)


def parse_yaml(text: str, **opts: Any) -> Dict[str, Any]:
    import yaml

    data = yaml.safe_load(text)
    return deck_from_data(data, **opts)


def deck_from_data(data: Any, **opts: Any) -> Dict[str, Any]:
    md = _make_md()
    bp = _BlockParser(md, [])

    if isinstance(data, list):
        meta: Dict[str, Any] = {}
        raw_slides = data
    elif isinstance(data, dict):
        meta = dict(data.get("meta") or {})
        for key in ("title", "subtitle", "author", "date", "theme", "footer", "lang", "cover"):
            if key in data and key not in meta:
                meta[key] = data[key]
        raw_slides = data.get("slides") or data.get("pages") or []
    else:
        raise ParseError("JSON 顶层需要是数组或包含 slides 的对象")

    if not isinstance(raw_slides, list) or not raw_slides:
        raise ParseError("没有找到任何幻灯片（slides 为空）")

    slides: List[Dict[str, Any]] = []
    for i, obj in enumerate(raw_slides, start=1):
        if isinstance(obj, str):
            obj = {"title": obj}
        if not isinstance(obj, dict):
            raise ParseError(f"第 {i} 张幻灯片不是对象")
        slides.append(_json_slide_to_ast(bp, obj, i))

    meta.setdefault("cover", True)
    deck = _finalize(meta, slides, [], {**opts, "source": "json"})
    return deck


_LATEX_HINT_RE = re.compile(
    r"\\documentclass|\\begin\{document\}|\\begin\{frame\}|\\usetheme|\\frametitle"
)


def looks_like_latex(text: str) -> bool:
    """True for content that is clearly a LaTeX document rather than Markdown."""
    head = text.lstrip()[:6000]
    head = re.sub(r"```.*?```", "", head, flags=re.S)  # ignore embedded examples
    return bool(_LATEX_HINT_RE.search(head))


def parse_docx(path: str, **opts: Any) -> Dict[str, Any]:
    """Parse a Word file by importing it as Markdown first."""
    from .docx import docx_to_markdown

    raw = Path(path).read_bytes()
    try:
        markdown, imported = docx_to_markdown(raw, image_mode="data")
    except ValueError as exc:
        raise ParseError(str(exc)) from exc
    keep = bool(opts.pop("keep_markdown", False))
    opts.setdefault("source", "docx")
    deck = parse_markdown(markdown, **opts)
    deck["source"] = "docx"
    deck["warnings"] = list(imported) + list(deck.get("warnings") or [])
    if keep:
        deck["meta"]["imported_markdown"] = markdown  # what the Word file turned into
    return deck


def parse_file(path: str, **opts: Any) -> Dict[str, Any]:
    """Parse whatever the user pointed at: text formats or a Word file."""
    p = Path(path)
    if not p.exists():
        raise ParseError(f"找不到文件：{path}")
    if p.suffix.lower() in DOCX_EXT:
        return parse_docx(str(p), **opts)
    return parse_any(p.read_text(encoding="utf-8-sig"), str(p), **opts)


def parse_any(text: str, filename: str = "", **opts: Any) -> Dict[str, Any]:
    ext = Path(filename or "").suffix.lower()
    if ext in DOCX_EXT:
        raise ParseError("Word 文件请用 parse_file() 或直接交给命令行构建")
    if ext in (".json",):
        return parse_json(text, **opts)
    if ext in (".yaml", ".yml"):
        return parse_yaml(text, **opts)
    if ext in (".tex", ".latex", ".ltx"):
        from .latex import parse_latex

        return parse_latex(text, filename, **opts)
    if isinstance(text, str) and looks_like_latex(text):
        # pasted content (or a .md file that is really LaTeX): follow the content
        from .latex import parse_latex

        return parse_latex(text, filename, **opts)
    return parse_markdown(text, **opts)


def demo_markdown() -> str:
    return DECK_SAMPLE


DECK_SAMPLE = """---
title: 从 Markdown 到幻灯片
subtitle: SlideForge 使用示例
author: Your Name
date: 2026
theme: thesis
footer: SlideForge · Markdown to PPTX
---

## 基础

---

# 为什么用 Markdown 写 PPT

- **一次编写，多种输出**：预览、PPTX 都由同一份 AST 生成
- 版本管理友好：`git diff` 能看懂你的排版改动
- 公式、代码、表格都使用熟悉的语法
- 标题上方默认没有多余小字，需要时可写 `<!-- kicker: 自定义标签 -->`

# 为什么用 Markdown 写 PPT

- **一次编写，多种输出**：预览、PPTX 都由同一份 AST 生成
- 版本管理友好：`git diff` 能看懂你的排版改动
- 公式、代码、表格都使用熟悉的语法

---

# 公式：行内与独立块

行内公式写起来像这样 $E = mc^2$，混在中文里也不会破坏排版。

$$
\\frac{\\partial L}{\\partial \\theta} = \\frac{1}{N}\\sum_{i=1}^{N} \\nabla_\\theta \\ell(x_i, y_i; \\theta)
$$

矩阵也可以：

$$
A = \\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}, \\quad
\\det(A) = ad - bc
$$

---

# 代码块

```python
def build_deck(source: str, theme: str = "thesis"):
    \"\"\"解析 Markdown 并生成 pptx。\"\"\"
    deck = parse_markdown(source)
    return render(deck, theme=theme)
```

---

# 表格

| 输入格式 | 支持情况 | 备注 |
| --- | --- | --- |
| Markdown | ✅ | 支持 frontmatter、公式、代码 |
| Word .docx | ✅ | 标题分层、图片、表格、题注 |
| JSON | ✅ | 结构化、适合程序生成 |
| YAML | ✅ | 手写更舒服 |

---

# 两栏布局

左边可以是文字：

- 项目背景
- 关键假设

<!-- col -->

右边可以是公式：

$$
\\min_{w} \\|Xw - y\\|_2^2 + \\lambda \\|w\\|_1
$$

---

<!-- layout: end -->

# 开始使用

`pip install slideforge`

谢谢你看到这里。
"""


__all__ = [
    "LAYOUTS",
    "ParseError",
    "parse_markdown",
    "parse_json",
    "parse_yaml",
    "parse_any",
    "looks_like_latex",
    "deck_from_data",
    "extract_math",
    "split_slides",
    "split_frontmatter",
    "DECK_SAMPLE",
    "demo_markdown",
]
