"""Turn long prose into slide-sized bullet points.

The point of this module is not "AI writing" but fitting a real draft onto a
slide: a 600-character paragraph is fine in a report and unreadable in a 16:9
frame. Condensing happens on the Markdown, before parsing, so the user sees and
can edit the shortened text instead of getting an opaque pptx.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Sequence, Tuple

from .llm import LlmConfig, LlmError, chat, parse_json_reply

DEFAULT_MAX_CHARS = 120
DEFAULT_MAX_POINTS = 4

_LIST_RE = re.compile(r"^\s*(?:[-*+]|\d+[.)])\s+")
_FENCE_RE = re.compile(r"^\s*(```|~~~)")
_SKIP_START = ("#", "|", ">", "!", "<", "`", "~", "---", "===", "$$")
_INLINE_IMAGE_RE = re.compile(r"!\[[^\]]*\]\([^)]*\)")
_MATH_RE = re.compile(r"\$[^$\n]+\$")

SYSTEM_PROMPT = """你在帮人把讲稿压缩成幻灯片要点。

对每一段文字，改写成 2-4 条要点：
- 只保留结论、数字、专有名词和因果关系
- 删掉铺垫、举例、重复和修饰
- 每条不超过 40 个字，直接写短句，末尾不加句号
- 不要编造原文没有的信息，也不要加入评论
- 用原文的语言写；原文已经是短句时原样返回一条

只输出 JSON，不要任何解释：
{"items":[{"id":1,"points":["要点一","要点二"]}]}"""


@dataclass
class Segment:
    """A block of the source that may be worth shortening."""

    id: int
    start: int  # line index, inclusive
    end: int  # line index, exclusive
    text: str


@dataclass
class CondenseResult:
    markdown: str
    changed: int = 0
    skipped: int = 0
    warnings: List[str] = field(default_factory=list)


def _split_blocks(lines: Sequence[str]) -> List[Tuple[int, int]]:
    """Group lines into blank-line separated blocks, keeping fences intact."""
    blocks: List[Tuple[int, int]] = []
    start: Optional[int] = None
    in_fence = False

    for i, line in enumerate(lines):
        if _FENCE_RE.match(line):
            in_fence = not in_fence
        blank = not line.strip() and not in_fence
        if blank:
            if start is not None:
                blocks.append((start, i))
                start = None
            continue
        if start is None:
            start = i
    if start is not None:
        blocks.append((start, len(lines)))
    return blocks


def _text_of(lines: Sequence[str], start: int, end: int) -> str:
    return "\n".join(lines[start:end]).strip()


def _looks_like_prose(text: str) -> bool:
    first = text.lstrip()
    if first.startswith(_SKIP_START):
        return False
    if _INLINE_IMAGE_RE.search(text) or _MATH_RE.search(text):
        return False
    if any(_LIST_RE.match(line) for line in text.splitlines()):
        return False
    return True


def _strip_frontmatter(lines: Sequence[str]) -> int:
    """Index of the first body line (frontmatter is never condensed)."""
    if lines and lines[0].strip() == "---":
        for i in range(1, len(lines)):
            if lines[i].strip() in ("---", "..."):
                return i + 1
    return 0


def find_segments(markdown: str, max_chars: int = DEFAULT_MAX_CHARS) -> List[Segment]:
    """Blocks that are long enough to hurt on a slide."""
    lines = markdown.split("\n")
    body_start = _strip_frontmatter(lines)
    segments: List[Segment] = []
    for start, end in _split_blocks(lines):
        if start < body_start:
            continue
        text = _text_of(lines, start, end)
        if not text or not _looks_like_prose(text):
            continue
        plain = re.sub(r"\s+", "", text)
        if len(plain) <= max_chars:
            continue
        segments.append(Segment(id=len(segments) + 1, start=start, end=end, text=text))
    return segments


def _as_points(value) -> List[str]:
    """Accept a list, a single string, or a string with line breaks."""
    if isinstance(value, str):
        parts = [p.strip(" -•·\t") for p in value.splitlines() if p.strip()]
        return [p for p in parts if p]
    if isinstance(value, list):
        out: List[str] = []
        for item in value:
            out.extend(_as_points(item) if isinstance(item, (str, list)) else [str(item)])
        return [p for p in out if p]
    if value is None:
        return []
    return [str(value)]


def _build_prompt(segments: Sequence[Segment]) -> str:
    chunks = []
    for seg in segments:
        body = re.sub(r"\s*\n\s*", " ", seg.text).strip()
        chunks.append(f"[{seg.id}] {body}")
    return "\n\n".join(chunks)


def _clean_point(point: str, limit: int = 44) -> str:
    text = point.strip().strip("\"'“”")
    text = re.sub(r"^[\-*+•·]\s*", "", text)
    text = text.rstrip("。；;，,")
    if len(text) > limit:
        text = text[:limit].rstrip("，,、 ") + "…"
    return text


def condense_markdown(
    markdown: str,
    config: LlmConfig,
    *,
    max_chars: int = DEFAULT_MAX_CHARS,
    max_points: int = DEFAULT_MAX_POINTS,
    max_segments: int = 24,
) -> CondenseResult:
    """Rewrite over-long paragraphs as bullet points. Never touches code/tables."""
    segments = find_segments(markdown, max_chars=max_chars)
    if not segments:
        return CondenseResult(markdown=markdown)

    warnings: List[str] = []
    if len(segments) > max_segments:
        warnings.append(f"段落较多，只压缩了前 {max_segments} 段")
        segments = segments[:max_segments]

    reply = chat(
        config,
        [
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": _build_prompt(segments)},
        ],
    )
    try:
        data = parse_json_reply(reply)
    except LlmError as exc:
        return CondenseResult(markdown=markdown, warnings=[str(exc)])

    items = data.get("items") if isinstance(data, dict) else data
    if not isinstance(items, list):
        return CondenseResult(markdown=markdown, warnings=["模型没有按约定返回要点"])

    points_by_id: Dict[int, List[str]] = {}
    for item in items:
        if not isinstance(item, dict):
            continue
        try:
            key = int(item.get("id"))
        except (TypeError, ValueError):
            continue
        points = [_clean_point(p) for p in _as_points(item.get("points"))]
        points = [p for p in points if p]
        if points:
            points_by_id[key] = points[:max_points]

    lines = markdown.split("\n")
    # replace from the bottom so earlier line indexes stay valid
    replaced = 0
    for seg in sorted(segments, key=lambda s: s.start, reverse=True):
        points = points_by_id.get(seg.id)
        if not points:
            continue
        block = "\n".join("- " + p for p in points)
        lines[seg.start : seg.end] = block.split("\n")
        replaced += 1

    if not replaced:
        warnings.append("模型没有给出可用要点，原文未改动")

    return CondenseResult(
        markdown="\n".join(lines),
        changed=replaced,
        skipped=len(segments) - replaced,
        warnings=warnings,
    )
