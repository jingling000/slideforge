"""LaTeX (beamer talks and article-style papers) as an input format.

SlideForge does not ship a TeX engine for *layout*.  Instead this module
translates the subset of LaTeX that actually shows up in talks and papers into
the small Markdown dialect the rest of the pipeline already understands, then
re-uses the normal parser — so LaTeX input gets exactly the same themes,
booktabs tables, figure/equation numbering and preview as Markdown input.

Mapping in one breath:

* ``beamer``        every ``frame`` becomes a slide, ``\\section`` a divider
* ``article``       every ``\\section`` / ``\\subsection`` becomes a slide,
                    long sections are split into "（续）" pages
* lists            ``itemize`` / ``enumerate`` / ``description`` (nested too)
* tables           ``tabular`` / ``longtable`` -> pipe tables (booktabs style)
* figures          ``figure`` + ``\\includegraphics`` -> image block + caption
* maths            ``equation`` / ``align`` / ``\\[...\\]`` / ``$...$``
* code             ``lstlisting`` / ``minted`` / ``verbatim`` -> fenced code
* theorems         ``theorem`` / ``lemma`` / ``proof`` ... -> blockquote notes

What cannot be carried over (TikZ pictures, PDF figures, exotic packages) is
reported through ``warnings`` instead of breaking the deck.
"""

from __future__ import annotations

import json
import os
import re
from datetime import date
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from .parser import ParseError, parse_markdown

#: ``(kind, markdown)`` blocks produced by :func:`_blocks`
Block = Tuple[str, str]

PAGEBREAK = "pagebreak"

CODE_ENVS = ("verbatim", "verbatim*", "Verbatim", "lstlisting", "minted", "alltt")
LIST_ENVS = ("itemize", "enumerate", "description", "compactitem", "compactenum")
TABLE_ENVS = ("table", "table*", "tabular", "tabular*", "tabularx", "longtable", "tabu")
FIGURE_ENVS = ("figure", "figure*", "wrapfigure", "subfigure")
MATH_ENVS = ("equation", "equation*", "align", "align*", "gather", "gather*", "multline",
             "multline*", "eqnarray", "eqnarray*", "alignat", "alignat*", "flalign",
             "flalign*", "displaymath")
THEOREM_LABELS = {
    "theorem": "定理",
    "lemma": "引理",
    "corollary": "推论",
    "proposition": "命题",
    "definition": "定义",
    "remark": "注",
    "example": "例",
    "assumption": "假设",
    "claim": "断言",
    "conjecture": "猜想",
    "observation": "观察",
    "proof": "证明",
}
UNWRAP_ENVS = {
    "center", "flushleft", "flushright", "minipage", "small", "footnotesize",
    "scriptsize", "tiny", "normalsize", "large", "Large", "LARGE", "huge",
    "Huge", "samepage", "adjustbox", "adjustwidth", "spacing", "singlespace",
    "onehalfspace", "doublespace", "multicols", "multicols*", "tablenotes",
    "threeparttable", "landscape", "CJK", "CJK*", "otherlanguage", "shaded",
    "mdframed", "tcolorbox", "callout", "aside", "sblock", "frame", "column",
    "columns", "onlyenv", "uncoverenv", "visibleenv", "semiverbatim",
}
DROP_ENVS = {
    "tikzpicture", "pgfpicture", "pspicture", "picture", "circuitikz",
    "comment", "filecontents", "filecontents*", "titlepage", "notes",
    "acknowledgments", "appendices",
}

_ESCAPED_LITERALS = {
    "$": "\\$",
    "_": "\\_",
    "#": "\\#",
    "%": "%",
    "&": "&",
    "{": "{",
    "}": "}",
    " ": " ",
    "\\": " ",
    # spacing commands that survive outside math
    ",": " ",
    ";": " ",
    ":": " ",
    "!": "",
}

_TEXT_SYMBOLS = {
    "LaTeX": "LaTeX", "TeX": "TeX", "XeLaTeX": "XeLaTeX", "LuaLaTeX": "LuaLaTeX",
    "BibTeX": "BibTeX", "ldots": "\u2026", "dots": "\u2026",
    "textellipsis": "\u2026", "textbackslash": "\\", "textbar": "|",
    "textless": "<", "textgreater": ">", "textasciitilde": "~",
    "textasciicircum": "^", "S": "\u00a7", "P": "\u00b6",
    "copyright": "\u00a9", "textregistered": "\u00ae",
    "texttrademark": "\u2122", "textdegree": "\u00b0", "degree": "\u00b0",
    "textendash": "\u2013", "textemdash": "\u2014", "textbullet": "\u2022",
    "textperiodcentered": "\u00b7", "checkmark": "\u2713",
    "times": "\u00d7", "pm": "\u00b1", "mp": "\u2213", "div": "\u00f7",
    "cdot": "\u00b7", "leq": "\u2264", "le": "\u2264", "geq": "\u2265",
    "ge": "\u2265", "neq": "\u2260", "ne": "\u2260", "approx": "\u2248",
    "infty": "\u221e", "rightarrow": "\u2192", "to": "\u2192",
    "leftarrow": "\u2190", "Rightarrow": "\u21d2", "Leftrightarrow": "\u21d4",
    "alpha": "\u03b1", "beta": "\u03b2", "gamma": "\u03b3", "delta": "\u03b4",
    "epsilon": "\u03b5", "theta": "\u03b8", "lambda": "\u03bb", "mu": "\u03bc",
    "pi": "\u03c0", "sigma": "\u03c3", "phi": "\u03c6", "omega": "\u03c9",
    "quad": " ", "qquad": "  ", "enspace": " ", "thinspace": " ",
}

#: commands that only carry layout information
_DROP_COMMANDS = {
    "bfseries", "itshape", "ttfamily", "rmfamily", "sffamily", "scshape",
    "slshape", "upshape", "normalfont", "selectfont", "centering",
    "raggedright", "raggedleft", "noindent", "indent", "vfill", "hfill",
    "smallskip", "medskip", "bigskip", "clearpage", "newpage", "pagebreak",
    "nopagebreak", "maketitle", "titlepage", "tableofcontents",
    "listoffigures", "listoftables", "relax", "protect", "displaystyle",
    "textstyle", "scriptstyle", "limits", "nolimits", "nonumber", "notag",
    "hline", "toprule", "midrule", "bottomrule", "addlinespace",
    "arrayrulecolor", "rowcolor", "cellcolor", "columncolor", "normalcolor",
    "color", "phantom", "hphantom", "vphantom", "vspace", "hspace",
    "pause", "onslide", "temporal",
    "footnote", "footnotetext", "footnotemark", "thanks", "label", "index",
    "nocite", "bibliography", "bibliographystyle", "printbibliography",
    "institute", "inst", "email", "affil", "affiliation", "orcid",
    "and", "qquad", "medspace", "thickspace", "negthinspace", "qed", "qedsymbol",
    # beamer / preamble plumbing that occasionally leaks into the body
    "column", "framebreak", "usetheme", "usecolortheme", "usefonttheme",
    "useoutertheme", "useinnertheme", "setbeamertemplate", "setbeamercolor",
    "setbeamerfont", "logo", "title", "subtitle", "author", "date",
    "usepackage", "setlength", "setcounter", "newcommand", "renewcommand",
    "providecommand", "def", "let", "hypersetup", "captionsetup",
}

_WRAP_COMMANDS = {
    "textbf": ("**", "**"), "textit": ("*", "*"), "emph": ("*", "*"),
    "textsl": ("*", "*"), "alert": ("**", "**"), "structure": ("**", "**"),
    "texttt": ("`", "`"), "uline": ("", ""), "uwave": ("", ""),
    "sout": ("", ""), "underline": ("", ""), "textsc": ("", ""),
    "textsf": ("", ""), "textrm": ("", ""), "textup": ("", ""),
    "textnormal": ("", ""), "text": ("", ""), "mbox": ("", ""),
    "hbox": ("", ""), "textsuperscript": ("", ""), "textsubscript": ("", ""),
    "mathbf": ("", ""), "mathrm": ("", ""), "mathit": ("", ""),
    "mathsf": ("", ""), "mathtt": ("", ""), "bm": ("", ""),
    "operatorname": ("", ""), "ensuremath": ("", ""), "makebox": ("", ""),
    "fbox": ("", ""), "framebox": ("", ""), "colorbox": ("", ""),
    "raisebox": ("", ""), "scalebox": ("", ""), "resizebox": ("", ""),
    "parbox": ("", ""), "shortstack": ("", ""), "textcolor": ("", ""),
    "href": ("", ""), "hyperlink": ("", ""), "hypertarget": ("", ""),
    "multicolumn": ("", ""), "multirow": ("", ""), "makecell": ("", ""),
    "thead": ("", ""), "specialcell": ("", ""), "diagbox": ("", ""),
    # overlays: keep the content, drop the <2-> spec
    "only": ("", ""), "uncover": ("", ""), "visible": ("", ""), "alt": ("", ""),
}

#: commands that may be followed by a ``<...>`` overlay specification
_OVERLAY_COMMANDS = {"only", "uncover", "visible", "alt", "temporal", "item", "onslide"}

_BLOCK_TOKEN = re.compile(
    r"\\begin\{([A-Za-z*]+)\}"
    r"|\\end\{([A-Za-z*]+)\}"
    r"|\\(section|subsection|subsubsection|paragraph|subparagraph)\*?\s*\{"
    r"|\\(newpage|clearpage|pagebreak)\b"
    r"|\\item\b"
    r"|\\maketitle\b|\\titlepage\b|\\tableofcontents\b|\\appendix\b"
)


# ---------------------------------------------------------------------------
# small helpers
# ---------------------------------------------------------------------------


def _balanced(s: str, i: int) -> Tuple[str, int]:
    """``s[i] == '{'`` -> ``(inside, index after the closing brace)``."""
    if i >= len(s) or s[i] != "{":
        return "", i
    depth = 0
    j = i
    while j < len(s):
        ch = s[j]
        if ch == "\\":
            j += 2
            continue
        if ch == "{":
            depth += 1
        elif ch == "}":
            depth -= 1
            if depth == 0:
                return s[i + 1 : j], j + 1
        j += 1
    return s[i + 1 :], len(s)


def _skip_ws(s: str, i: int) -> int:
    while i < len(s) and s[i] in " \t\n":
        i += 1
    return i


def _read_optional(s: str, i: int, opener: str = "[", closer: str = "]") -> Tuple[str, int]:
    i = _skip_ws(s, i)
    if i >= len(s) or s[i] != opener:
        return "", i
    depth = 0
    for j in range(i, len(s)):
        if s[j] == opener:
            depth += 1
        elif s[j] == closer:
            depth -= 1
            if depth == 0:
                return s[i + 1 : j], j + 1
    return s[i + 1 :], len(s)


def _read_groups(s: str, i: int) -> Tuple[List[str], int]:
    """Read every ``[opt]``/``{arg}`` group that follows, e.g. ``\\parbox[t]{2cm}{x}``."""
    groups: List[str] = []
    while True:
        j = _skip_ws(s, i)
        if j < len(s) and s[j] == "[":
            opt, i = _read_optional(s, j)
            groups.append(opt)
            continue
        if j < len(s) and s[j] == "{":
            val, i = _balanced(s, j)
            groups.append(val)
            continue
        return groups, i


def _first_arg(text: str, command: str) -> Optional[str]:
    m = re.search(r"\\" + re.escape(command) + r"\*?\s*", text)
    if not m:
        return None
    i = _skip_ws(text, m.end())
    if i < len(text) and text[i] == "{":
        val, _ = _balanced(text, i)
        return val
    return None


def _env_body(text: str, pos: int, env: str) -> Tuple[str, int]:
    """Body of the ``env`` that starts before ``pos``, plus the end index."""
    pat = re.compile(r"\\(begin|end)\{" + re.escape(env) + r"\}")
    depth = 1
    for m in pat.finditer(text, pos):
        if m.group(1) == "begin":
            depth += 1
        else:
            depth -= 1
            if depth == 0:
                return text[pos : m.start()], m.end()
    return text[pos:], len(text)


def _pop_command(text: str, name: str) -> Tuple[str, Optional[str]]:
    """Remove ``\\name{...}`` (balanced) and return its argument."""
    m = re.search(r"\\" + re.escape(name) + r"\*?\s*\{", text)
    if not m:
        return text, None
    value, end = _balanced(text, m.end() - 1)
    return text[: m.start()] + text[end:], value


def _line(raw: str, ctx: "_Ctx") -> str:
    """Inline LaTeX -> a single line of Markdown (titles, kickers, labels)."""
    return re.sub(r"\s+", " ", _inline(raw, ctx)).strip()


def _escape_text(text: str) -> str:
    """Escape Markdown punctuation that came from literal LaTeX text."""
    out = []
    for ch in text:
        if ch in "\\*_`[]|#<>$":
            out.append("\\" + ch)
        else:
            out.append(ch)
    return "".join(out)


def _plain(md: str) -> str:
    """Strip the Markdown we generated, for frontmatter / captions / titles."""
    t = re.sub(r"`([^`]*)`", r"\1", md)
    t = t.replace("**", "").replace("*", "")
    t = re.sub(r"\\([\\*_`\[\]|#<>$])", r"\1", t)
    t = re.sub(r"!\[[^\]]*\]\(([^)]*)\)", r"\1", t)
    t = re.sub(r"\[([^\]]*)\]\([^)]*\)", r"\1", t)
    return re.sub(r"\s+", " ", t).strip()


def _comment_index(line: str) -> int:
    for i, ch in enumerate(line):
        if ch == "%" and (i == 0 or line[i - 1] != "\\"):
            return i
    return -1


def _strip_comments(text: str) -> str:
    """Drop ``%`` comments, but keep verbatim/code listings untouched."""
    out: List[str] = []
    in_code: Optional[str] = None
    for line in text.split("\n"):
        if in_code:
            out.append(line)
            if re.search(r"\\end\{" + re.escape(in_code) + r"\}", line):
                in_code = None
            continue
        m = re.search(r"\\begin\{(" + "|".join(re.escape(e) for e in CODE_ENVS) + r")\}", line)
        if m:
            in_code = m.group(1)
            out.append(line)
            continue
        idx = _comment_index(line)
        out.append(line if idx < 0 else line[:idx])
    return "\n".join(out)


class _Ctx:
    """Per-conversion state: warnings, counters, labels and placeholder stores."""

    def __init__(self, base_dir: Optional[Path] = None):
        self.base_dir = base_dir
        self.warnings: List[str] = []
        self._seen: set = set()
        self.refs: Dict[str, str] = {}
        self.counters: Dict[str, int] = {}
        self.math: List[Dict[str, Any]] = []
        self.code: List[str] = []
        self.included: set = set()

    def warn(self, message: str) -> None:
        if message in self._seen:
            return
        self._seen.add(message)
        if len(self.warnings) < 24:
            self.warnings.append(message)

    def math_placeholder(self, tex: str, display: bool) -> str:
        self.math.append({"tex": tex.strip(), "display": display})
        return "@@SFLATEXM%d@@" % (len(self.math) - 1)

    def code_placeholder(self, block: str) -> str:
        self.code.append(block)
        return "@@SFLATEXC%d@@" % (len(self.code) - 1)


# ---------------------------------------------------------------------------
# inline LaTeX -> Markdown
# ---------------------------------------------------------------------------


def _command(name: str, s: str, i: int, out: List[str], ctx: _Ctx) -> int:
    """Translate one control word; returns the index to continue from."""
    if name in _OVERLAY_COMMANDS:
        # \item<2-> / \only<2>{...}: the overlay itself has no meaning in a static deck
        _overlay, i = _read_optional(s, i, "<", ">")
        if name == "onslide":
            return i
    if name in ("par",):
        out.append("\n\n")
        return i
    if name in ("newline", "linebreak", "break"):
        out.append("  \n")
        return i
    if name in _DROP_COMMANDS:
        groups, i = _read_groups(s, i)
        # ``\institute{}`` / ``\affil{}`` text is intentionally discarded, but
        # ``\and`` separates author names and must survive.
        if name == "and":
            out.append(" \u00b7 ")
        return i
    if name in _WRAP_COMMANDS:
        groups, i = _read_groups(s, i)
        if not groups:
            return i
        content = _inline(groups[-1], ctx)
        if name == "href":
            url = groups[0] if len(groups) > 1 else content
            out.append("[%s](%s)" % (content or url, url))
            return i
        if name == "texttt":
            out.append("`%s`" % content.replace("`", "'"))
            return i
        before, after = _WRAP_COMMANDS[name]
        out.append(before + content + after)
        return i
    if name in _TEXT_SYMBOLS:
        out.append(_TEXT_SYMBOLS[name])
        return i
    if name == "verb":
        if i < len(s):
            delim = s[i]
            end = s.find(delim, i + 1)
            if end < 0:
                end = len(s)
            out.append("`%s`" % s[i + 1 : end].replace("`", "'"))
            return min(len(s), end + 1)
        return i
    if name in ("cite", "citep", "citet", "citeauthor", "citeyear", "parencite",
                "textcite", "autocite", "supercite", "footcite", "citestyle"):
        groups, i = _read_groups(s, i)
        if groups:
            out.append("[" + groups[-1].replace(",", ", ") + "]")
        return i
    if name in ("ref", "eqref", "autoref", "cref", "Cref", "pageref", "nameref"):
        groups, i = _read_groups(s, i)
        if groups:
            key = groups[-1].strip()
            num = ctx.refs.get(key) or ctx.refs.get(key.split(":")[-1])
            if num is None:
                ctx.warn(f"找不到引用标签 `{key}`，已保留为原文")
                num = "??"
            out.append("(%s)" % num if name == "eqref" else num)
        return i
    if name == "url":
        groups, i = _read_groups(s, i)
        if groups:
            out.append("[%s](%s)" % (groups[-1], groups[-1]))
        return i
    if name == "today":
        out.append(date.today().strftime("%Y-%m-%d"))
        return i
    if name == "includegraphics":
        _opt, i = _read_optional(s, i)
        groups, i = _read_groups(s, i)
        if groups:
            out.append("![%s](%s)" % ("", _image_path(groups[-1], ctx)))
        return i
    # unknown command: keep its arguments as plain text, warn once
    ctx.warn(f"未识别的 LaTeX 命令 `\\{name}`，已按文本保留")
    groups, j = _read_groups(s, i)
    if groups:
        out.append(_inline(groups[-1], ctx))
        return j
    return i


def _inline(s: str, ctx: _Ctx) -> str:
    """Convert inline LaTeX to Markdown (emphasis, links, citations, maths...)."""
    out: List[str] = []
    buf: List[str] = []
    i, n = 0, len(s)

    def flush() -> None:
        if buf:
            out.append(_escape_text("".join(buf)))
            buf.clear()

    while i < n:
        ch = s[i]
        if ch == "\\":
            m = re.match(r"\\([A-Za-z@]+)", s[i:])
            if m:
                name = m.group(1)
                j = i + m.end()
                flush()
                if j < n and s[j] == "*":
                    j += 1
                i = _command(name, s, j, out, ctx)
                if i < n and s[i] == " ":
                    out.append(" ")
                    i += 1
                continue
            nxt = s[i + 1] if i + 1 < n else ""
            if nxt == "\\":
                flush()
                out.append("  \n")
                i += 2
                continue
            if nxt in _ESCAPED_LITERALS:
                flush()
                out.append(_ESCAPED_LITERALS[nxt])
                i += 2
                continue
            if nxt in ("-", "/", "@"):
                i += 2
                continue
            i += 2 if nxt else 1
            continue
        if ch == "{":
            content, nxt_i = _balanced(s, i)
            flush()
            out.append(_inline(content, ctx))
            i = nxt_i
            continue
        if ch == "}":
            i += 1
            continue
        if ch == "~":
            flush()
            out.append(" ")
            i += 1
            continue
        buf.append(ch)
        i += 1
    flush()
    return "".join(out)


def _image_path(raw: str, ctx: "_Ctx") -> str:
    path = _clean_path(raw)
    if path.lower().endswith(".pdf"):
        ctx.warn(f"PDF 图片 `{path}` 无法直接嵌入，请先导出为 PNG")
    return path


def _clean_path(raw: str) -> str:
    path = raw.strip().strip('"').strip("'").replace("\\", "/")
    while path.startswith("./"):
        path = path[2:]
    return path


def _has_cjk(text: str) -> bool:
    return bool(re.search(r"[\u4e00-\u9fff]", text))


# ---------------------------------------------------------------------------
# document level: preamble, comments, includes, labels
# ---------------------------------------------------------------------------


def _expand_inputs(text: str, ctx: _Ctx, depth: int = 0) -> str:
    if depth > 6 or ctx.base_dir is None:
        return text
    pattern = re.compile(r"\\(input|include|subfile)\s*\{([^}]*)\}")

    def repl(m: "re.Match[str]") -> str:
        raw = m.group(2).strip()
        if not raw:
            return ""
        candidate = Path(raw)
        if candidate.suffix == "":
            candidate = candidate.with_suffix(".tex")
        try:
            path = (ctx.base_dir / candidate).resolve()
            root = ctx.base_dir.resolve()
            inside = os.path.commonpath([str(path), str(root)]) == str(root)
        except Exception:
            inside = False
            path = candidate
        if not inside or not path.exists():
            ctx.warn(f"找不到 \\{m.group(1)} 的文件：`{raw}`")
            return ""
        if path in ctx.included:
            return ""
        ctx.included.add(path)
        try:
            sub = path.read_text(encoding="utf-8", errors="replace")
        except OSError as exc:
            ctx.warn(f"读取 `{raw}` 失败：{exc}")
            return ""
        return _expand_inputs(sub, ctx, depth + 1)

    return pattern.sub(repl, text)


def _split_document(text: str) -> Tuple[str, str]:
    m = re.search(r"\\begin\{document\}", text)
    if not m:
        return "", text
    body = text[m.end() :]
    end = body.find("\\end{document}")
    if end >= 0:
        body = body[:end]
    return text[: m.start()], body


_SETUP_COMMANDS = (
    "documentclass", "usepackage", "RequirePackage", "title", "subtitle", "author",
    "date", "institute", "thanks", "newcommand", "renewcommand", "providecommand",
    "def", "let", "setlength", "setbeamertemplate", "usetheme", "usecolortheme",
    "usefonttheme", "hypersetup", "graphicspath", "captionsetup",
    "bibliographystyle", "bibliography", "pgfplotsset", "tikzset",
)


def _strip_setup(text: str) -> str:
    """Remove preamble commands from a fragment that has no ``\\begin{document}``."""
    for name in _SETUP_COMMANDS:
        while True:
            m = re.search(r"\\" + re.escape(name) + r"(?![A-Za-z])", text)
            if not m:
                break
            _groups, end = _read_groups(text, m.end())
            text = text[: m.start()] + text[end:]
    return text


def _is_beamer(preamble: str, body: str) -> bool:
    m = re.search(r"\\documentclass\s*(?:\[[^\]]*\])?\s*\{([^}]*)\}", preamble)
    if m and "beamer" in m.group(1):
        return True
    return bool(re.search(r"\\begin\{frame\}", body))


def _collect_refs(text: str, ctx: _Ctx) -> None:
    """Number figures / tables / equations in document order for ``\\ref``."""
    counters = {"figure": 0, "table": 0, "equation": 0}
    pattern = re.compile(
        r"\\begin\{(figure\*?|table\*?|equation\*?|align\*?|gather\*?|multline\*?)\}(.*?)\\end\{\1\}",
        re.S,
    )
    for m in pattern.finditer(text):
        env = m.group(1).rstrip("*")
        if env == "table" and "\\begin{tabular" not in m.group(2):
            continue
        kind = "equation" if env in ("equation", "align", "gather", "multline") else env
        counters[kind] += 1
        label = re.search(r"\\label\{([^}]*)\}", m.group(2))
        if label:
            ctx.refs.setdefault(label.group(1).strip(), str(counters[kind]))


def _metadata(preamble: str, ctx: _Ctx) -> Dict[str, str]:
    def clean(cmd: str) -> str:
        raw = _first_arg(preamble, cmd)
        return _plain(_inline(raw, ctx)) if raw else ""

    title = clean("title")
    date_text = clean("date")
    if not date_text:
        date_text = ""
    return {
        "title": title,
        "subtitle": clean("subtitle"),
        "author": re.sub(r"\s*·\s*$", "", clean("author")),
        "date": date_text,
    }


# ---------------------------------------------------------------------------
# environments
# ---------------------------------------------------------------------------


def _split_items(body: str) -> List[Tuple[str, str]]:
    """Split a list body into ``(optional label, content)`` items."""
    marks: List[Tuple[int, int]] = []
    depth = 0
    for m in re.finditer(r"\\begin\{|\\end\{|\\item\b", body):
        tok = m.group(0)
        if tok.startswith("\\begin"):
            depth += 1
        elif tok.startswith("\\end"):
            depth = max(0, depth - 1)
        elif depth == 0:
            marks.append((m.start(), m.end()))
    items: List[Tuple[str, str]] = []
    for idx, (start, end) in enumerate(marks):
        nxt = marks[idx + 1][0] if idx + 1 < len(marks) else len(body)
        content = body[end:nxt]
        label = ""
        probe = body[end:end + 64]
        lead = len(probe) - len(probe.lstrip())
        if end + lead < len(body) and body[end + lead] == "[":
            label, after = _read_optional(body, end + lead)
            content = body[after:nxt]
        _overlay, after_overlay = _read_optional(content.lstrip(), 0, "<", ">")
        content = content.lstrip()[after_overlay:]
        items.append((label.strip(), content.strip()))
    return items


def _list_md(body: str, ordered: bool, ctx: _Ctx, depth: int) -> Tuple[str, str]:
    items = _split_items(body)
    lines: List[str] = []
    for idx, (label, text) in enumerate(items, start=1):
        marker = f"{idx}. " if ordered else "- "
        blocks = _blocks(text, ctx, depth + 1) if text else []
        first = ""
        rest: Sequence[Block] = blocks
        if blocks and blocks[0][0] == "p":
            first = blocks[0][1]
            rest = blocks[1:]
        if label:
            head = f"**{_inline(label, ctx)}**："
            first = head + first if first else head.rstrip("：")
        if not first and not rest:
            continue
        lines.append((marker + first).rstrip())
        pad = " " * len(marker)
        for _kind, md in rest:
            for line in md.split("\n"):
                lines.append(pad + line if line.strip() else "")
    return ("list", "\n".join(lines))


_RULE_RE = re.compile(
    r"\\(?:hline|toprule|midrule|bottomrule|addlinespace|specialrule|"
    r"cmidrule(?:\([^)]*\))?|cline|arrayrulecolor|rowcolor|cellcolor|"
    r"caption|label)\s*(?:\[[^\]]*\])?\s*(?:\{[^}]*\})?"
)


def _split_top_level(text: str, sep: str) -> List[str]:
    """Split on ``sep`` outside braces and nested environments."""
    parts: List[str] = []
    buf: List[str] = []
    depth = 0
    env = 0
    i, n = 0, len(text)
    while i < n:
        if text.startswith("\\begin{", i):
            env += 1
        elif text.startswith("\\end{", i):
            env = max(0, env - 1)
        ch = text[i]
        if ch == "{":
            depth += 1
        elif ch == "}":
            depth = max(0, depth - 1)
        if depth == 0 and env == 0 and text.startswith(sep, i):
            parts.append("".join(buf))
            buf = []
            i += len(sep)
            continue
        buf.append(ch)
        i += 1
    parts.append("".join(buf))
    return parts


def _strip_tabular_spec(body: str, env: str) -> str:
    """Drop ``[pos]{colspec}`` (and the width argument of tabularx/tabular*)."""
    i = _skip_ws(body, 0)
    if i < len(body) and body[i] == "[":
        _pos, i = _read_optional(body, i)
    groups = 2 if env.rstrip("*") in ("tabularx", "tabular*") else 1
    for _ in range(groups):
        i = _skip_ws(body, i)
        if i < len(body) and body[i] == "{":
            _spec, i = _balanced(body, i)
        else:
            break
    return body[i:]


def _tabular_rows(body: str, ctx: _Ctx) -> List[List[str]]:
    body = _RULE_RE.sub("", body)
    body = re.sub(r"\\begin\{tabular\*?\}(\[[^\]]*\])?\{[^}]*\}", "", body)
    body = re.sub(r"\\end\{tabular\*?\}", "", body)
    body = re.sub(r"\\tabularnewline", r"\\\\", body)
    rows: List[List[str]] = []
    for raw in _split_top_level(body, "\\\\"):
        row = raw.strip()
        # \\[2pt] and friends: the optional spacing belongs to the row break
        if row.startswith("["):
            _opt, after = _read_optional(row, 0)
            row = row[after:].strip()
        if not row or not re.sub(r"\\[a-zA-Z]+|[{}\s]", "", row):
            continue
        cells = [c.strip() for c in _split_top_level(row, "&")]
        rows.append([_inline(c, ctx).replace("  \n", " ").strip() for c in cells])
    return rows


def _table_blocks(env: str, body: str, ctx: _Ctx) -> List[Block]:
    caption = ""
    cap_raw = _first_arg(body, "caption")
    if cap_raw:
        caption = _plain(_inline(cap_raw, ctx))
    base = env.rstrip("*")
    if base.startswith("tabular") or base in ("longtable", "tabu"):
        tabular_body, tab_env = body, env
    else:
        m = re.search(r"\\begin\{(tabular\*?|tabularx|longtable)\}", body)
        if not m:
            ctx.warn("表格环境中没有找到 tabular，已跳过")
            return []
        tabular_body, _ = _env_body(body, m.end(), m.group(1))
        tab_env = m.group(1)
    tabular_body = _strip_tabular_spec(tabular_body, tab_env)
    rows = [r for r in _tabular_rows(tabular_body, ctx) if any(c.strip() for c in r)]
    if not rows:
        return []
    width = max(len(r) for r in rows)
    rows = [r + [""] * (width - len(r)) for r in rows]
    header, body_rows = rows[0], rows[1:]
    lines = ["| " + " | ".join(c or " " for c in header) + " |"]
    lines.append("| " + " | ".join(["---"] * width) + " |")
    for r in body_rows:
        lines.append("| " + " | ".join(c or " " for c in r) + " |")
    out: List[Block] = []
    if caption:
        out.append(("caption", f"<!-- caption: {caption} -->"))
    out.append(("table", "\n".join(lines)))
    return out


def _figure_blocks(body: str, ctx: _Ctx) -> List[Block]:
    caption = ""
    cap_raw = _first_arg(body, "caption")
    if cap_raw:
        caption = _plain(_inline(cap_raw, ctx))
    images: List[str] = []
    for m in re.finditer(r"\\includegraphics\s*(\[[^\]]*\])?\s*\{([^}]*)\}", body):
        path = _image_path(m.group(2), ctx)
        if path:
            images.append(path)
    if not images:
        if "tikz" in body or "pgfplots" in body:
            ctx.warn("TikZ/pgfplots 图形无法转换，请导出为图片后在 Markdown 中插入")
        return []
    out: List[Block] = []
    if caption:
        out.append(("caption", f"<!-- caption: {caption} -->"))
    for path in images:
        out.append(("image", f"![{caption}]({path})"))
    return out


def _theorem_md(env: str, body: str, ctx: _Ctx) -> Block:
    title, i = _read_optional(body, 0)
    body = body[i:]
    label = THEOREM_LABELS.get(env, env)
    if env == "proof":
        head = f"**{label}.**"
    else:
        ctx.counters[env] = ctx.counters.get(env, 0) + 1
        num = ctx.counters[env]
        head = f"**{label} {num}" + (f"（{_line(title, ctx)}）" if title else "") + ".**"
    text = re.sub(r"\s+", " ", _inline(body, ctx)).strip()
    return ("quote", f"> {head} {text}".rstrip())


def _quote_md(body: str, ctx: _Ctx) -> Block:
    text = _join(_blocks(body, ctx, 1))
    quoted = "\n".join("> " + line if line.strip() else ">" for line in text.split("\n"))
    return ("quote", quoted)


def _bibliography_md(body: str, ctx: _Ctx) -> Block:
    entries = re.split(r"\\bibitem", body)[1:]
    lines = []
    for entry in entries:
        label, i = _read_optional(entry.strip(), 0)
        text = entry[i:] if label else entry
        text = re.sub(r"\s+", " ", _inline(text, ctx)).strip()
        if text:
            lines.append("- " + text)
    return ("list", "\n".join(lines))


def _columns_md(body: str, ctx: _Ctx, depth: int) -> List[Block]:
    parts: List[str] = []
    pos = 0
    for m in re.finditer(r"\\begin\{column\}", body):
        parts.append(body[pos : m.start()])
        col_body, end = _env_body(body, m.end(), "column")
        # skip the width argument of \begin{column}{0.48\textwidth}
        width = re.match(r"\s*(\[[^\]]*\])?\s*\{[^}]*\}", col_body)
        if width:
            col_body = col_body[width.end() :]
        parts.append(col_body)
        pos = end
    parts.append(body[pos:])
    columns = [blocks for blocks in (_blocks(part, ctx, depth + 1) for part in parts) if blocks]
    out: List[Block] = []
    for idx, blocks in enumerate(columns):
        if idx:
            out.append(("colbreak", "<!-- col -->"))
        out.extend(blocks)
    return out


def _env_blocks(env: str, body: str, ctx: _Ctx, depth: int) -> List[Block]:
    base = env.rstrip("*")
    if base in LIST_ENVS:
        return [_list_md(body, base in ("enumerate", "compactenum"), ctx, depth)]
    if base == "columns":
        return _columns_md(body, ctx, depth)
    if base in ("column", "multicols"):
        return _blocks(body, ctx, depth)
    if base in TABLE_ENVS:
        return _table_blocks(env, body, ctx)
    if base in FIGURE_ENVS:
        return _figure_blocks(body, ctx)
    if base in THEOREM_LABELS:
        return [_theorem_md(base, body, ctx)]
    if base in ("block", "alertblock", "exampleblock", "beamercolorbox"):
        title, i = _read_optional(body, 0)
        title_raw, j = "", i
        if _skip_ws(body, i) < len(body) and body[_skip_ws(body, i)] == "{":
            title_raw, j = _balanced(body, _skip_ws(body, i))
        out: List[Block] = []
        if title_raw:
            out.append(("subhead", "### " + _line(title_raw, ctx)))
        out.extend(_blocks(body[j:], ctx, depth + 1))
        return out
    if base in ("quote", "quotation", "verse"):
        return [_quote_md(body, ctx)]
    if base == "abstract":
        return [_quote_md(body, ctx)]
    if base == "thebibliography":
        return [_bibliography_md(body, ctx)]
    if base in DROP_ENVS:
        ctx.warn(f"LaTeX 环境 `{env}` 无法转换为幻灯片，已跳过")
        return []
    if base in MATH_ENVS:
        return _math_block(body, base, ctx)
    if base in UNWRAP_ENVS:
        return _blocks(body, ctx, depth)
    if base == "frame":
        ctx.warn("嵌套 frame 已按普通内容展开")
        return _blocks(body, ctx, depth)
    ctx.warn(f"未支持的 LaTeX 环境 `{env}`，已按普通内容展开")
    return _blocks(body, ctx, depth)


def _math_block(body: str, env: str, ctx: _Ctx) -> List[Block]:
    tex = re.sub(r"\\label\{[^}]*\}", "", body).strip()
    if env in ("align", "align*", "alignat", "alignat*", "flalign", "flalign*", "eqnarray", "eqnarray*"):
        tex = "\\begin{aligned}\n%s\n\\end{aligned}" % tex
    elif env in ("gather", "gather*", "multline", "multline*"):
        tex = "\\begin{gathered}\n%s\n\\end{gathered}" % tex
    return [("math", ctx.math_placeholder(tex, True))]


# ---------------------------------------------------------------------------
# block level
# ---------------------------------------------------------------------------


def _paragraph(md: str) -> Optional[Block]:
    md = md.strip()
    if not md:
        return None
    if re.match(r"^([#>+\-*]|\d+\.)\s", md):
        md = "\\" + md
    return ("p", md)


def _flush(buf: List[str], out: List[Block], ctx: _Ctx, single: bool = False) -> None:
    if not buf:
        return
    raw = "".join(buf)
    buf.clear()
    chunks = [raw] if single else re.split(r"\n\s*\n", raw)
    for chunk in chunks:
        if not chunk.strip():
            continue
        block = _paragraph(_inline(chunk.strip(), ctx))
        if block:
            out.append(block)


def _blocks(text: str, ctx: _Ctx, depth: int = 0) -> List[Block]:
    blocks: List[Block] = []
    buf: List[str] = []
    i = 0
    while True:
        m = _BLOCK_TOKEN.search(text, i)
        if not m:
            buf.append(text[i:])
            break
        buf.append(text[i : m.start()])
        _flush(buf, blocks, ctx)
        if m.group(1):  # \begin{env}
            env = m.group(1)
            body, end = _env_body(text, m.end(), env)
            blocks.extend(_env_blocks(env, body, ctx, depth))
            i = end
        elif m.group(2):  # stray \end{}
            i = m.end()
        elif m.group(3):  # \section{...}
            raw, end = _balanced(text, m.end() - 1)
            level = {"section": 2, "subsection": 3, "subsubsection": 4,
                     "paragraph": 4, "subparagraph": 5}[m.group(3)]
            blocks.append(("subhead", "#" * level + " " + _line(raw, ctx)))
            i = end
        elif m.group(4):  # page break
            blocks.append((PAGEBREAK, ""))
            i = m.end()
        elif m.group(0) == "\\item":
            line_end = text.find("\n", m.end())
            if line_end < 0:
                line_end = len(text)
            item = text[m.end() : line_end].strip()
            _overlay, after_overlay = _read_optional(item, 0, "<", ">")
            item = item[after_overlay:]
            blocks.append(("list", "- " + _inline(item, ctx).strip()))
            i = line_end
        else:  # \maketitle / \titlepage / \tableofcontents / \appendix
            i = m.end()
    _flush(buf, blocks, ctx)
    return [b for b in blocks if b[1].strip() or b[0] == PAGEBREAK]


def _join(blocks: Sequence[Block]) -> str:
    return "\n\n".join(md for kind, md in blocks if md.strip())


# ---------------------------------------------------------------------------
# slides
# ---------------------------------------------------------------------------


def _promote_math(blocks: Sequence[Block], ctx: _Ctx) -> List[Block]:
    """A page whose only content is one formula gets the dedicated math layout."""
    if len(blocks) == 1 and blocks[0][0] == "p":
        m = re.fullmatch(r"@@SFLATEXM(\d+)@@", blocks[0][1].strip())
        if m:
            ctx.math[int(m.group(1))]["display"] = True
            return [("math", blocks[0][1])]
    return list(blocks)


def _slide_md(
    title: str,
    blocks: Sequence[Block],
    *,
    layout: str = "",
    kicker: str = "",
    notes: str = "",
    subtitle: str = "",
    ctx: Optional[_Ctx] = None,
) -> str:
    if ctx is not None:
        blocks = _promote_math(blocks, ctx)
    lines: List[str] = []
    if layout:
        lines.append(f"<!-- layout: {layout} -->")
    if kicker:
        lines.append(f"<!-- kicker: {kicker} -->")
    if notes:
        lines.append("<!-- notes: %s -->" % notes.replace("\n", " ").strip())
    if title:
        lines.append("# " + title)
    if subtitle:
        lines.append("*" + subtitle + "*")
    body = _join(blocks)
    head = "\n".join(lines)
    return head + ("\n\n" + body if body else "")


def _frame_slides(inner: str, ctx: _Ctx) -> List[str]:
    """One beamer frame -> zero or one slide."""
    _angle, i = _read_optional(inner, 0, "<", ">")
    _opts, i = _read_optional(inner, i, "[", "]")
    args: List[str] = []
    while len(args) < 2:
        j = _skip_ws(inner, i)
        if j < len(inner) and inner[j] == "{":
            val, i = _balanced(inner, j)
            args.append(val)
        else:
            break
    rest = inner[i:]

    if re.search(r"\\titlepage\b|\\maketitle\b", rest):
        return []  # the normal cover slide already carries \\title \\author \\date

    notes = ""
    m = re.search(r"\\note\s*\{", rest)
    if m:
        notes_raw, end = _balanced(rest, m.end() - 1)
        notes = _plain(_inline(notes_raw, ctx))
        rest = rest[: m.start()] + rest[end:]
    m = re.search(r"\\begin\{notes\}", rest)
    if m:
        note_body, end = _env_body(rest, m.end(), "notes")
        notes = (notes + " " + _plain(_inline(note_body, ctx))).strip()
        rest = rest[: m.start()] + rest[end:]

    title_raw = _first_arg(rest, "frametitle")
    if title_raw is not None:
        rest, _ = _pop_command(rest, "frametitle")
    elif args:
        title_raw = args[0]
    sub_raw = _first_arg(rest, "framesubtitle")
    if sub_raw is not None:
        rest, _ = _pop_command(rest, "framesubtitle")
    elif len(args) > 1:
        sub_raw = args[1]

    blocks = _blocks(rest, ctx)
    title = _line(title_raw, ctx) if title_raw else ""
    subtitle = _line(sub_raw, ctx) if sub_raw else ""
    if not title and not blocks:
        return []
    return [_slide_md(title, blocks, notes=notes, subtitle=subtitle, ctx=ctx)]


def _beamer_slides(body: str, ctx: _Ctx) -> List[str]:
    chunks: List[str] = []
    pos = 0
    pattern = re.compile(
        r"\\begin\{frame\}|\\frame\s*(?=\{)|\\(section|subsection)\*?\s*\{"
        r"|\\titlepage\b|\\maketitle\b"
    )
    while pos < len(body):
        m = pattern.search(body, pos)
        if not m:
            break
        tok = m.group(0)
        if tok.startswith("\\begin{frame}"):
            inner, end = _env_body(body, m.end(), "frame")
            chunks.extend(_frame_slides(inner, ctx))
            pos = end
            continue
        if tok.startswith("\\frame"):
            j = _skip_ws(body, m.end())
            if j < len(body) and body[j] == "{":
                inner, end = _balanced(body, j)
                chunks.extend(_frame_slides(inner, ctx))
                pos = end
                continue
            pos = m.end()
            continue
        if m.group(1):  # \section / \subsection
            raw, end = _balanced(body, m.end() - 1)
            if m.group(1) == "section":
                name = _line(raw, ctx)
                chunks.append(_slide_md(name, [], layout="section"))
            pos = end
            continue
        pos = m.end()  # standalone \titlepage / \maketitle
    return chunks


def _split_sections(text: str, command: str = "section") -> List[Dict[str, str]]:
    pattern = re.compile(r"\\" + command + r"\*?\s*\{")
    matches = list(pattern.finditer(text))
    if not matches:
        return [{"title": "", "raw": text}] if text.strip() else []
    parts: List[Dict[str, str]] = []
    if text[: matches[0].start()].strip():
        parts.append({"title": "", "raw": text[: matches[0].start()]})
    for idx, m in enumerate(matches):
        raw_title, end = _balanced(text, m.end() - 1)
        nxt = matches[idx + 1].start() if idx + 1 < len(matches) else len(text)
        parts.append({"title": raw_title, "raw": text[end:nxt]})
    return parts


def _chunk(blocks: Sequence[Block], limit_chars: int = 820, limit_blocks: int = 5) -> List[List[Block]]:
    pages: List[List[Block]] = [[]]
    size = 0
    for kind, md in blocks:
        if kind == PAGEBREAK:
            if pages[-1]:
                pages.append([])
                size = 0
            continue
        cost = len(md) + 40
        if pages[-1] and (size + cost > limit_chars or len(pages[-1]) >= limit_blocks):
            pages.append([])
            size = 0
        pages[-1].append((kind, md))
        size += cost
    return [p for p in pages if p]


def _article_slides(body: str, ctx: _Ctx, meta: Dict[str, str]) -> List[str]:
    chunks: List[str] = []
    sample = (meta.get("title", "") or "") + (meta.get("subtitle", "") or "") + body[:400]
    cont = "（续）" if _has_cjk(sample) else " (cont.)"

    # abstract first, as its own intro slide
    m = re.search(r"\\begin\{abstract\}", body)
    if m:
        abstract, end = _env_body(body, m.end(), "abstract")
        blocks = _blocks(abstract, ctx)
        if blocks:
            head = "摘要" if _has_cjk(body) else "Abstract"
            chunks.append(_slide_md(head, blocks, ctx=ctx))
        body = body[: m.start()] + body[end:]

    sections = _split_sections(body, "section")
    for section in sections:
        title_raw = section["title"]
        raw = section["raw"]
        sections_title = _line(title_raw, ctx) if title_raw else ""
        if not sections_title:
            # content before the first \section: keep it as an "overview" page
            blocks = _blocks(raw, ctx)
            for idx, page in enumerate(_chunk(blocks)):
                head = "概述" if _has_cjk(raw) else "Overview"
                chunks.append(_slide_md(head + (cont if idx else ""), page, ctx=ctx))
            continue

        subs = _split_sections(raw, "subsection") if "\\subsection" in raw else [{"title": "", "raw": raw}]
        real_subs = [s for s in subs if s["title"]]
        lead_raw = subs[0]["raw"] if subs and not subs[0]["title"] else ""
        lead_blocks = _blocks(lead_raw, ctx) if lead_raw.strip() else []

        if real_subs:
            if lead_blocks:
                for idx, page in enumerate(_chunk(lead_blocks)):
                    chunks.append(_slide_md(sections_title + (cont if idx else ""), page, ctx=ctx))
            else:
                chunks.append(_slide_md(sections_title, [], layout="section"))
            for sub in real_subs:
                sub_title = _line(sub["title"], ctx)
                blocks = _blocks(sub["raw"], ctx)
                if not blocks:
                    continue
                for idx, page in enumerate(_chunk(blocks)):
                    chunks.append(
                        _slide_md(
                            sub_title + (cont if idx else ""),
                            page,
                            kicker=sections_title,
                            ctx=ctx,
                        )
                    )
        else:
            blocks = _blocks(raw, ctx)
            for idx, page in enumerate(_chunk(blocks)):
                chunks.append(_slide_md(sections_title + (cont if idx else ""), page, ctx=ctx))
    return chunks


# ---------------------------------------------------------------------------
# placeholders
# ---------------------------------------------------------------------------


def _extract_code(text: str, ctx: _Ctx) -> str:
    pattern = re.compile(
        r"\\begin\{(" + "|".join(re.escape(e) for e in CODE_ENVS) + r")\}(\[[^\]]*\])?(\{[^}]*\})?"
        r"(.*?)\\end\{\1\}",
        re.S,
    )

    def repl(m: "re.Match[str]") -> str:
        env, opts, arg, body = m.group(1), m.group(2) or "", m.group(3) or "", m.group(4)
        lang = ""
        caption = ""
        for raw in (opts.strip("[]"), arg.strip("{}")):
            if not raw:
                continue
            km = re.search(r"(?:language|lang)\s*=\s*([A-Za-z0-9+#-]+)", raw)
            if km:
                lang = km.group(1)
            elif env == "minted" and re.fullmatch(r"[A-Za-z0-9+#-]+", raw.strip()):
                lang = raw.strip()
            cm = re.search(r"caption\s*=\s*(?:\{([^}]*)\}|([^,\]]+))", raw)
            if cm:
                caption = (cm.group(1) or cm.group(2) or "").strip()
        if env == "minted" and not lang and arg:
            lang = arg.strip("{}")
        body = body.strip("\n")
        fence = "```"
        block = (f"<!-- caption: {caption} -->\n\n" if caption else "") + f"{fence}{lang.lower()}\n{body}\n{fence}"
        return "\n\n" + ctx.code_placeholder(block) + "\n\n"

    return pattern.sub(repl, text)


def _extract_math(text: str, ctx: _Ctx) -> str:
    # display environments
    pattern = re.compile(
        r"\\begin\{(" + "|".join(re.escape(e) for e in MATH_ENVS) + r")\}(.*?)\\end\{\1\}",
        re.S,
    )

    def env_repl(m: "re.Match[str]") -> str:
        env = m.group(1).rstrip("*")
        tex = re.sub(r"\\label\{[^}]*\}", "", m.group(2)).strip()
        if env in ("align", "alignat", "flalign", "eqnarray"):
            tex = "\\begin{aligned}\n%s\n\\end{aligned}" % tex
        elif env in ("gather", "multline"):
            tex = "\\begin{gathered}\n%s\n\\end{gathered}" % tex
        return "\n\n" + ctx.math_placeholder(tex, True) + "\n\n"

    text = pattern.sub(env_repl, text)
    text = re.sub(r"\\\[(.*?)\\\]", lambda m: "\n\n" + ctx.math_placeholder(m.group(1), True) + "\n\n", text, flags=re.S)
    text = re.sub(r"\$\$(.*?)\$\$", lambda m: "\n\n" + ctx.math_placeholder(m.group(1), True) + "\n\n", text, flags=re.S)
    text = re.sub(r"\\\((.*?)\\\)", lambda m: ctx.math_placeholder(m.group(1), False), text, flags=re.S)
    # inline $...$ (leave escaped \$ alone)
    text = re.sub(r"(?<!\\)\$(?!\s)((?:\\.|[^$\\])+?)(?<!\s)\$", lambda m: ctx.math_placeholder(m.group(1), False), text)
    return text


def _restore(md: str, ctx: _Ctx) -> str:
    block_math = re.compile(r"(?m)^([ \t]*)@@SFLATEXM(\d+)@@[ \t]*$")
    block_code = re.compile(r"(?m)^([ \t]*)@@SFLATEXC(\d+)@@[ \t]*$")

    def math_block(m: "re.Match[str]") -> str:
        pad, item = m.group(1), ctx.math[int(m.group(2))]
        if not item["display"]:
            return f"{pad}${item['tex']}$"
        body = "\n".join(pad + line for line in item["tex"].split("\n"))
        return f"{pad}$$\n{body}\n{pad}$$"

    def code_block(m: "re.Match[str]") -> str:
        pad, block = m.group(1), ctx.code[int(m.group(2))]
        return "\n".join(pad + line if line else line for line in block.split("\n"))

    def inline_math(m: "re.Match[str]") -> str:
        item = ctx.math[int(m.group(1))]
        if item["display"]:
            return f"${item['tex']}$"
        return f"${item['tex']}$"

    md = block_math.sub(math_block, md)
    md = block_code.sub(code_block, md)
    md = re.sub(r"@@SFLATEXM(\d+)@@", inline_math, md)
    md = re.sub(r"@@SFLATEXC(\d+)@@", lambda m: "`%s`" % ctx.code[int(m.group(1))].split("\n")[0], md)
    return md


# ---------------------------------------------------------------------------
# public API
# ---------------------------------------------------------------------------


def latex_to_markdown(text: str, base_dir: Optional[Path] = None) -> Tuple[str, List[str]]:
    """Translate LaTeX into SlideForge's Markdown dialect."""
    ctx = _Ctx(Path(base_dir) if base_dir else None)
    text = (text or "").replace("\r\n", "\n").replace("\r", "\n").lstrip("\ufeff")
    text = _expand_inputs(text, ctx)
    preamble, body = _split_document(text)
    if preamble or "\\begin{document}" in text:
        meta = _metadata(preamble, ctx)
    else:
        # a fragment (no preamble): read metadata from the whole text, drop setup lines
        meta = _metadata(text, ctx)
        body = _strip_setup(body)
    beamer = _is_beamer(preamble, body)
    body = _strip_comments(body)
    _collect_refs(body, ctx)
    body = _extract_code(body, ctx)
    body = _extract_math(body, ctx)
    body = re.sub(r"\\begin\{comment\}.*?\\end\{comment\}", "", body, flags=re.S)

    if beamer:
        chunks = _beamer_slides(body, ctx)
    else:
        chunks = _article_slides(body, ctx, meta)

    front: List[str] = []
    for key in ("title", "subtitle", "author", "date"):
        if meta.get(key):
            front.append(f"{key}: {json.dumps(meta[key], ensure_ascii=False)}")
    head = ("---\n" + "\n".join(front) + "\n---\n\n") if front else ""
    md = head + "\n\n---\n\n".join(chunks) + "\n"
    return _restore(md, ctx), ctx.warnings


def parse_latex(text: str, filename: str = "", **opts: Any) -> Dict[str, Any]:
    """Parse a ``.tex`` file into the same deck AST as Markdown input."""
    base_dir = Path(filename).resolve().parent if filename else None
    md, warnings = latex_to_markdown(text, base_dir=base_dir)
    deck = parse_markdown(md, **{**opts, "source": "latex"})
    if warnings:
        deck["warnings"] = warnings + list(deck.get("warnings") or [])
    if not deck.get("slides"):
        raise ParseError("没有从 LaTeX 中解析出任何幻灯片（只支持 beamer frame 或 section 结构）")
    return deck


LATEX_SAMPLE = r"""\documentclass[11pt,aspectratio=169]{beamer}
\title{从 LaTeX 到幻灯片}
\subtitle{SlideForge 的 .tex 输入}
\author{Your Name}
\date{2026}

\begin{document}

\begin{frame}
  \titlepage
\end{frame}

\section{基础}

\begin{frame}{一页一个 frame}
  \begin{itemize}
    \item 把 \texttt{.tex} 拖进来就能实时预览
    \item \textbf{加粗}、\emph{斜体}、行内公式 $E = mc^2$ 都会保留
    \item \texttt{lstlisting} 里的代码会按语言高亮
  \end{itemize}

  \begin{block}{小提示}
    beamer 按 frame 分页；普通 article 按 section / subsection 分页。
  \end{block}
\end{frame}

\begin{frame}[fragile]{公式与定理}
  最小二乘的目标是
  \begin{equation}
    \mathcal{L}(\theta) = \frac{1}{N}\sum_{i=1}^{N}\big(y_i - f_\theta(x_i)\big)^2
    \label{eq:loss}
  \end{equation}

  \begin{theorem}[收敛性]
    在凸且 $L$-平滑的假设下，梯度下降以 $\mathcal{O}(1/t)$ 收敛。
  \end{theorem}
\end{frame}

\begin{frame}[fragile]{代码块}
  \begin{lstlisting}[language=Python]
loss = ((y - model(x)) ** 2).mean()
grad = 2 * x.T @ (model(x) - y) / len(y)
  \end{lstlisting}
\end{frame}

\section{进阶}

\begin{frame}{表格、分栏与引用}
  \begin{columns}
    \begin{column}{0.52\textwidth}
      \begin{table}
        \centering
        \caption{两种配置的对比}
        \begin{tabular}{lcc}
          \toprule
          配置 & 精度 & 耗时 \\
          \midrule
          本文 & 0.91 & 12\,ms \\
          基线 & 0.88 & 20\,ms \\
          \bottomrule
        \end{tabular}
      \end{table}
    \end{column}
    \begin{column}{0.44\textwidth}
      右栏可以放结论：
      \begin{itemize}
        \item 见式~\eqref{eq:loss}
        \item 引用写作 \cite{zhang2024}
      \end{itemize}
    \end{column}
  \end{columns}
\end{frame}

\end{document}
"""


def demo_latex() -> str:
    """A small beamer deck used by the web workbench and ``slideforge demo``."""
    return LATEX_SAMPLE


__all__ = ["latex_to_markdown", "parse_latex", "demo_latex", "LATEX_SAMPLE"]
