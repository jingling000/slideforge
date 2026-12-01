"""A tiny, dependency-free syntax highlighter for code blocks.

This is *not* a real parser: it is a hand written scanner that recognises
comments, strings, numbers, keywords and call sites. That is plenty for
slides, and it keeps the tool free of Pygments.
"""

from __future__ import annotations

import re
from typing import Dict, List, Tuple

Token = Tuple[str, str]  # (text, kind) where kind in {plain,kw,str,num,com,fn,op,type}

_SPECS: Dict[str, dict] = {
    "python": {
        "comments": ["#"],
        "strings": ['"""', "'''", '"', "'"],
        "keywords": set(
            "def class return if elif else for while in not and or is None True False import from as with try except "
            "finally raise lambda yield global nonlocal pass break continue assert del async await match case self".split()
        ),
        "types": set("int float str bool list dict tuple set bytes object Exception".split()),
    },
    "javascript": {
        "comments": ["//"],
        "block": ("/*", "*/"),
        "strings": ['"', "'", "`"],
        "keywords": set(
            "const let var function return if else for while do switch case break continue new class extends super "
            "import export default from as try catch finally throw typeof instanceof async await yield null undefined true false this".split()
        ),
        "types": set("Number String Boolean Object Array Promise Map Set".split()),
    },
    "typescript": {
        "comments": ["//"],
        "block": ("/*", "*/"),
        "strings": ['"', "'", "`"],
        "keywords": set(
            "const let var function return if else for while do switch case break continue new class extends super "
            "import export default from as try catch finally throw typeof instanceof async await yield null undefined "
            "true false this interface type enum implements public private protected readonly namespace declare".split()
        ),
        "types": set("number string boolean object any unknown never void Array Promise Record Partial".split()),
    },
    "java": {
        "comments": ["//"],
        "block": ("/*", "*/"),
        "strings": ['"', "'"],
        "keywords": set(
            "public private protected class interface extends implements static final void new return if else for while "
            "do switch case break continue try catch finally throw throws import package this super null true false "
            "abstract synchronized volatile transient native instanceof enum record".split()
        ),
        "types": set("int long double float boolean char byte short String List Map Set Integer Double".split()),
    },
    "go": {
        "comments": ["//"],
        "block": ("/*", "*/"),
        "strings": ['"', "`", "'"],
        "keywords": set(
            "package import func var const type struct interface map chan go defer return if else for range switch "
            "case break continue default select nil true false make new len cap append".split()
        ),
        "types": set("int int64 float64 string bool byte rune error".split()),
    },
    "rust": {
        "comments": ["//"],
        "block": ("/*", "*/"),
        "strings": ['"', "'"],
        "keywords": set(
            "fn let mut const static struct enum impl trait pub use mod crate return if else match for while loop "
            "in as where self Self super dyn move ref async await unsafe true false Some None Ok Err".split()
        ),
        "types": set("i32 i64 u32 u64 f32 f64 usize str String Vec Option Result Box".split()),
    },
    "c": {
        "comments": ["//"],
        "block": ("/*", "*/"),
        "strings": ['"', "'"],
        "keywords": set(
            "int char float double void struct union enum typedef static extern const unsigned signed return if else "
            "for while do switch case break continue goto sizeof include define".split()
        ),
        "types": set("size_t uint8_t uint32_t int32_t FILE bool".split()),
    },
    "cpp": {
        "comments": ["//"],
        "block": ("/*", "*/"),
        "strings": ['"', "'"],
        "keywords": set(
            "int char float double void struct class union enum typedef static extern const constexpr unsigned signed "
            "return if else for while do switch case break continue goto sizeof template typename namespace using public "
            "private protected virtual override new delete nullptr true false auto".split()
        ),
        "types": set("size_t std string vector map set unique_ptr shared_ptr".split()),
    },
    "sql": {
        "comments": ["--"],
        "block": ("/*", "*/"),
        "strings": ["'", '"'],
        "keywords": set(
            "select from where group by order having limit offset insert into values update set delete create table "
            "alter drop index join left right inner outer on as and or not null distinct union all case when then else end".split()
        ),
        "types": set("int integer bigint varchar text date timestamp boolean decimal float".split()),
    },
    "bash": {
        "comments": ["#"],
        "strings": ['"', "'"],
        "keywords": set(
            "if then else elif fi for while do done case esac function return export local echo cd mkdir rm cp mv sudo "
            "pip npm git python node curl wget".split()
        ),
        "types": set(),
    },
    "json": {
        "comments": [],
        "strings": ['"'],
        "keywords": set("true false null".split()),
        "types": set(),
    },
    "yaml": {
        "comments": ["#"],
        "strings": ['"', "'"],
        "keywords": set("true false null yes no on off".split()),
        "types": set(),
    },
    "markdown": {"comments": [], "strings": ["`"], "keywords": set(), "types": set()},
    "html": {"comments": [], "strings": ['"'], "keywords": set(), "types": set()},
    "css": {
        "comments": [],
        "block": ("/*", "*/"),
        "strings": ['"', "'"],
        "keywords": set(),
        "types": set(),
    },
}

_ALIASES = {
    "py": "python",
    "python3": "python",
    "js": "javascript",
    "jsx": "javascript",
    "ts": "typescript",
    "tsx": "typescript",
    "sh": "bash",
    "shell": "bash",
    "zsh": "bash",
    "console": "bash",
    "c++": "cpp",
    "cs": "java",
    "csharp": "java",
    "golang": "go",
    "yml": "yaml",
    "rs": "rust",
    "plaintext": "text",
    "text": "text",
    "": "text",
}

_ID_RE = re.compile(r"[A-Za-z_$][A-Za-z0-9_$]*")
_NUM_RE = re.compile(r"(?:0[xXbBoO][0-9a-fA-F]+|\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)")


def normalize_lang(lang: str) -> str:
    key = (lang or "").strip().lower().split()[0] if (lang or "").strip() else ""
    key = _ALIASES.get(key, key)
    return key if key in _SPECS else ("text" if key in ("text", "") else key)


def tokenize(code: str, lang: str = "") -> List[Token]:
    key = normalize_lang(lang)
    spec = _SPECS.get(key)
    if spec is None:
        return [(code, "plain")]

    comments = spec.get("comments", [])
    block = spec.get("block")
    strings = sorted(spec.get("strings", []), key=len, reverse=True)
    keywords = spec.get("keywords", set())
    types = spec.get("types", set())

    out: List[Token] = []

    def push(text: str, kind: str) -> None:
        if not text:
            return
        if out and out[-1][1] == kind:
            out[-1] = (out[-1][0] + text, kind)
        else:
            out.append((text, kind))

    i, n = 0, len(code)
    while i < n:
        ch = code[i]

        # line comments
        hit = None
        for pref in comments:
            if code.startswith(pref, i):
                hit = pref
                break
        if hit:
            j = code.find("\n", i)
            j = n if j < 0 else j
            push(code[i:j], "com")
            i = j
            continue

        # block comments
        if block and code.startswith(block[0], i):
            j = code.find(block[1], i + len(block[0]))
            j = n if j < 0 else j + len(block[1])
            push(code[i:j], "com")
            i = j
            continue

        # strings
        q = next((s for s in strings if code.startswith(s, i)), None)
        if q:
            j = i + len(q)
            while j < n:
                if code[j] == "\\" and len(q) == 1:
                    j += 2
                    continue
                if code.startswith(q, j):
                    j += len(q)
                    break
                if code[j] == "\n" and len(q) == 1:
                    break
                j += 1
            push(code[i:j], "str")
            i = j
            continue

        # numbers
        m = _NUM_RE.match(code, i)
        if m and (ch.isdigit() or (ch == "." and i + 1 < n and code[i + 1].isdigit())):
            push(m.group(0), "num")
            i = m.end()
            continue

        # identifiers / keywords
        m = _ID_RE.match(code, i)
        if m:
            word = m.group(0)
            rest = code[m.end() :]
            kind = "plain"
            if word in keywords:
                kind = "kw"
            elif word in types:
                kind = "type"
            elif rest.lstrip().startswith("("):
                kind = "fn"
            push(word, kind)
            i = m.end()
            continue

        # operators / punctuation
        if ch in "=+-*/%<>!&|^~?:.":
            push(ch, "op")
            i += 1
            continue

        push(ch, "plain")
        i += 1

    return out
