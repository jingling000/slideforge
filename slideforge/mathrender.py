"""LaTeX / math rendering to transparent PNG images.

Two engines are supported:

* ``latex``    – real LaTeX via ``latex`` + ``dvipng`` (best quality, needs TeX)
* ``mathtext`` – matplotlib's built-in mathtext (works everywhere, no TeX)

On top of a single formula we also understand the constructs mathtext cannot
draw by itself: ``\\\\`` line breaks, ``aligned`` blocks, and matrix/cases
environments, which are composed from individual cell images.
"""

from __future__ import annotations

import os
import re
import shutil
import subprocess
import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

from .utils import (
    hex_to_mpl_color,
    hex_to_rgb_tuple,
    short_hash,
    split_rows,
    split_top_level,
)

_CJK_RE = re.compile(r"[\u3000-\u303f\u3400-\u4dbf\u4e00-\u9fff\uff00-\uffef]")
_CJK_FONT_CANDIDATES = (
    "Microsoft YaHei",
    "PingFang SC",
    "Noto Sans CJK SC",
    "Source Han Sans SC",
    "WenQuanYi Zen Hei",
    "SimHei",
    "DengXian",
)

MATRIX_ENVS = ("matrix", "pmatrix", "bmatrix", "Bmatrix", "vmatrix", "Vmatrix", "cases")

_CACHE_VERSION = 3
_CACHE_DIR = Path(tempfile.gettempdir()) / "slideforge-math-cache"

#: LaTeX macros that mathtext does not know but that have close equivalents.
_MACRO_ALIASES = {
    r"\text": r"\mathrm",
    r"\textrm": r"\mathrm",
    r"\textnormal": r"\mathrm",
    r"\textup": r"\mathrm",
    r"\textbf": r"\mathbf",
    r"\textit": r"\mathit",
    r"\textsf": r"\mathsf",
    r"\texttt": r"\mathtt",
    r"\operatorname": r"\mathrm",
    r"\dfrac": r"\frac",
    r"\tfrac": r"\frac",
    r"\cfrac": r"\frac",
    r"\bm": r"\mathbf",
    r"\boldsymbol": r"\mathbf",
    r"\displaystyle": "",
    r"\textstyle": "",
    r"\nonumber": "",
    r"\notag": "",
    r"\centering": "",
    r"\hfill": "",
    r"\noindent": "",
    r"\limits": "",
    r"\nolimits": "",
    r"\big": "",
    r"\Big": "",
    r"\bigg": "",
    r"\Bigg": "",
    r"\bigl": "",
    r"\bigr": "",
    r"\Bigl": "",
    r"\Bigr": "",
    r"\le": r"\leq",
    r"\ge": r"\geq",
    r"\ne": r"\neq",
    r"\to": r"\rightarrow",
    r"\gets": r"\leftarrow",
    r"\iff": r"\Leftrightarrow",
    r"\implies": r"\Rightarrow",
    r"\lVert": r"\|",
    r"\rVert": r"\|",
    r"\lvert": "|",
    r"\rvert": "|",
    r"\vert": "|",
    r"\mid": "|",
    r"\colon": ":",
    r"\degree": r"^{\circ}",
    r"\argmax": r"\mathrm{arg\,max}",
    r"\argmin": r"\mathrm{arg\,min}",
    r"\eqref": r"\mathrm",
    r"\ref": r"\mathrm",
    r"\bmod": r"\mathrm{mod}",
    r"\pmod": r"\ (\mathrm{mod}\ ",
}

#: fallback characters used when a macro survives mathtext sanitising
_UNICODE_FALLBACK = {
    r"\le": "\u2264",
    r"\ge": "\u2265",
    r"\ne": "\u2260",
    r"\times": "\u00d7",
    r"\cdot": "\u00b7",
    r"\pm": "\u00b1",
    r"\infty": "\u221e",
    r"\partial": "\u2202",
    r"\nabla": "\u2207",
    r"\sum": "\u2211",
    r"\prod": "\u220f",
    r"\int": "\u222b",
    r"\alpha": "\u03b1",
    r"\beta": "\u03b2",
    r"\gamma": "\u03b3",
    r"\delta": "\u03b4",
    r"\epsilon": "\u03b5",
    r"\theta": "\u03b8",
    r"\lambda": "\u03bb",
    r"\mu": "\u03bc",
    r"\pi": "\u03c0",
    r"\sigma": "\u03c3",
    r"\phi": "\u03c6",
    r"\omega": "\u03c9",
    r"\rightarrow": "\u2192",
    r"\leftarrow": "\u2190",
}


@dataclass
class RenderedMath:
    path: str
    width: int
    height: int
    ok: bool = True

    @property
    def aspect(self) -> float:
        if not self.height:
            return 1.0
        return self.width / float(self.height)


def _strip_delimiters(tex: str) -> str:
    t = (tex or "").strip()
    if t.startswith("$$") and t.endswith("$$") and len(t) > 4:
        t = t[2:-2]
    elif t.startswith("$") and t.endswith("$") and len(t) > 2:
        t = t[1:-1]
    elif t.startswith(r"\[") and t.endswith(r"\]"):
        t = t[2:-2]
    elif t.startswith(r"\(") and t.endswith(r"\)"):
        t = t[2:-2]
    return t.strip()


def _has_executable(name: str) -> bool:
    return shutil.which(name) is not None


def detect_engine() -> str:
    """``latex`` when a TeX installation is usable, otherwise ``mathtext``."""
    if _has_executable("latex") and _has_executable("dvipng"):
        return "latex"
    return "mathtext"


def _strip_environments(tex: str) -> str:
    t = tex
    for env in ("aligned", "align*", "align", "gathered", "gather*", "gather", "split", "equation*", "equation"):
        t = t.replace(r"\begin{%s}" % env, "").replace(r"\end{%s}" % env, "")
    return t


def _replace_macro(text: str, src: str, dst: str) -> str:
    """Replace a macro only when it is not the prefix of a longer macro."""
    return re.sub(re.escape(src) + r"(?![A-Za-z])", lambda _m: dst, text)


def sanitize_for_mathtext(tex: str) -> str:
    """Best-effort rewrite of LaTeX so matplotlib's mathtext accepts it."""
    t = _strip_environments(tex)
    t = re.sub(r"\\mathbb\{([A-Za-z])\}", r"\\mathbf{\1}", t)
    t = re.sub(r"\\mathscr\{([A-Za-z])\}", r"\\mathcal{\1}", t)
    for src, dst in _MACRO_ALIASES.items():
        t = _replace_macro(t, src, dst)
    t = re.sub(r"\\label\{[^}]*\}", "", t)
    t = re.sub(r"\\tag\{[^}]*\}", "", t)
    t = re.sub(r"\\hspace\*?\{[^}]*\}", r"\\;", t)
    t = re.sub(r"\\vspace\*?\{[^}]*\}", "", t)
    t = t.replace("&", "")
    t = t.replace(r"\!", " ")
    t = re.sub(r"\\[,;:]", " ", t)
    # \text{...} text mode commands that survived inside \mathrm are fine;
    # unsupported \mathbb etc. are left alone and trigger the fallback.
    t = re.sub(r"\s+", " ", t).strip()
    return t


class MathRenderer:
    """Render formulas to PNG, with an on-disk cache keyed by content."""

    def __init__(self, engine: str = "auto", dpi: int = 220, cache_dir: Optional[str] = None):
        self.engine = detect_engine() if engine in ("auto", None) else engine
        self.dpi = dpi
        self.cache_dir = Path(cache_dir) if cache_dir else _CACHE_DIR
        self.cache_dir.mkdir(parents=True, exist_ok=True)
        self.warnings: List[str] = []
        self._mpl_ready = False
        self._cjk: Optional[str] = None
        self.cjk_mono = "Consolas"
        self._memory: Dict[str, RenderedMath] = {}

    # -- public -----------------------------------------------------------
    def render(self, tex: str, color: str = "#111111", font_size: float = 32.0) -> RenderedMath:
        src = _strip_delimiters(tex)
        if not src:
            return RenderedMath("", 0, 0, ok=False)
        key = short_hash(src, color, font_size, self.engine, _CACHE_VERSION)
        if key in self._memory:
            return self._memory[key]
        out = self.cache_dir / f"{key}.png"
        if out.exists():
            res = self._load(out)
        else:
            try:
                res = self._render_formula(src, color, font_size, out)
            except Exception as exc:  # pragma: no cover - defensive
                self.warnings.append(f"公式渲染失败：{src[:60]}… ({exc})")
                res = self._render_fallback(src, color, font_size, out)
        self._memory[key] = res
        return res

    # -- internals --------------------------------------------------------
    def _load(self, path: Path) -> RenderedMath:
        try:
            from PIL import Image

            with Image.open(path) as im:
                return RenderedMath(str(path), im.width, im.height)
        except Exception:
            return RenderedMath(str(path), 800, 200)

    def _render_formula(self, src: str, color: str, size: float, out: Path) -> RenderedMath:
        parts = self._split_display(src)
        if len(parts) == 1:
            return self._render_one(parts[0], color, size, out)
        images = []
        for idx, row in enumerate(parts):
            p = out.with_name(f"{out.stem}-r{idx}.png")
            images.append(self._render_one(row, color, size, p))
        return self._compose(images, out, gap=int(size * self.dpi / 72 * 0.45), vertical=True)

    def _split_display(self, src: str) -> List[str]:
        """Split on top-level ``\\\\`` while keeping matrix environments whole."""
        rows: List[str] = []
        buf: List[str] = []
        i, n = 0, len(src)
        env_depth = 0
        while i < n:
            if src.startswith(r"\begin{", i):
                if src[i + 7 :].startswith(tuple(MATRIX_ENVS)):
                    env_depth += 1
            elif src.startswith(r"\end{", i):
                if src[i + 5 :].startswith(tuple(MATRIX_ENVS)):
                    env_depth = max(0, env_depth - 1)
            if src[i : i + 2] == "\\\\" and env_depth == 0:
                rows.append("".join(buf))
                buf = []
                i += 2
                continue
            buf.append(src[i])
            i += 1
        rows.append("".join(buf))
        rows = [r.strip() for r in rows if r.strip()]
        return rows or [src]

    def _render_one(self, src: str, color: str, size: float, out: Path) -> RenderedMath:
        src = _strip_environments(src).strip()
        if not src:
            return RenderedMath(str(out), 0, 0, ok=False)
        m = re.search(r"\\begin\{(%s)\}(.*?)\\end\{\1\}" % "|".join(MATRIX_ENVS), src, re.S)
        if m:
            return self._render_with_env(src, m, color, size, out)
        m = re.search(
            r"\\begin\{(aligned|align\*?|split|gathered|gather\*?|array)\}(.*?)\\end\{\1\}", src, re.S
        )
        if m:
            return self._render_with_env(src, m, color, size, out)
        return self._render_single(src, color, size, out)

    # -- plain single expression -----------------------------------------
    def _render_single(self, tex: str, color: str, size: float, out: Path) -> RenderedMath:
        if self.engine == "latex":
            try:
                return self._latex(tex, color, size, out)
            except Exception as exc:
                self.warnings.append(f"LaTeX 编译失败，回退到 mathtext：{exc}")
                self.engine = "mathtext"
        return self._mathtext(tex, color, size, out)

    def _mathtext(self, tex: str, color: str, size: float, out: Path) -> RenderedMath:
        self._init_mpl()
        from matplotlib import pyplot as plt
        from matplotlib.font_manager import FontProperties
        from matplotlib.mathtext import math_to_image

        clean = sanitize_for_mathtext(tex)
        rc = {"mathtext.fontset": "cm", "font.family": "DejaVu Sans"}
        cjk = self._cjk_font() if _CJK_RE.search(clean) else None
        if cjk:
            # Chinese labels inside a formula need a CJK-capable math font
            rc.update(
                {
                    "mathtext.fontset": "custom",
                    "mathtext.rm": cjk,
                    "mathtext.it": f"{cjk}:italic",
                    "mathtext.bf": f"{cjk}:bold",
                    "mathtext.sf": cjk,
                    "mathtext.cal": cjk,
                    "mathtext.tt": self.cjk_mono,
                    "mathtext.fallback": "cm",
                }
            )

        for attempt in (clean, _mathtext_ascii_fallback(clean)):
            tmp = out.with_suffix(".raw.png")
            try:
                with plt.rc_context(rc):
                    math_to_image(
                        f"${attempt}$",
                        str(tmp),
                        prop=FontProperties(size=size),
                        dpi=self.dpi,
                        format="png",
                        color="#000000",
                    )
                self._recolor(tmp, out, color)
                try:
                    tmp.unlink()
                except OSError:
                    pass
                if out.exists() and out.stat().st_size > 0:
                    return self._load(out)
            except Exception:
                try:
                    plt.close("all")
                except Exception:
                    pass
        raise RuntimeError("mathtext could not render the formula")

    def _cjk_font(self) -> Optional[str]:
        if self._cjk is not None:
            return self._cjk or None
        self._cjk = ""
        try:
            from matplotlib import font_manager

            available = {f.name for f in font_manager.fontManager.ttflist}
            for name in _CJK_FONT_CANDIDATES:
                if name in available:
                    self._cjk = name
                    break
        except Exception:
            pass
        return self._cjk or None

    def _init_mpl(self) -> None:
        if self._mpl_ready:
            return
        import matplotlib

        matplotlib.use("Agg", force=True)
        from matplotlib import pyplot as plt

        plt.rcParams.update(
            {
                "mathtext.fontset": "cm",
                "font.family": "DejaVu Sans",
                "svg.fonttype": "none",
            }
        )
        self._mpl_ready = True

    def _recolor(self, src: Path, dst: Path, color: str) -> None:
        """Paint a black glyph image with ``color``, on a transparent canvas."""
        try:
            import numpy as np
            from PIL import Image

            rgb = hex_to_rgb_tuple(color)
            with Image.open(src) as im:
                arr = np.array(im.convert("RGBA"))
            alpha = arr[..., 3]
            if alpha.size == 0:
                raise RuntimeError("empty image")
            if int(alpha.min()) > 250:
                # opaque background (matplotlib's math_to_image): derive coverage
                luma = 0.299 * arr[..., 0] + 0.587 * arr[..., 1] + 0.114 * arr[..., 2]
                alpha = (255.0 - luma).clip(0, 255).astype("uint8")
            out = np.zeros_like(arr)
            out[..., 0] = rgb[0]
            out[..., 1] = rgb[1]
            out[..., 2] = rgb[2]
            out[..., 3] = alpha
            Image.fromarray(out, "RGBA").save(dst)
        except Exception:
            shutil.copyfile(src, dst)

    # -- matrices / cases / aligned ---------------------------------------
    def _render_with_env(self, src, match, color, size, out):
        env = match.group(1)
        body = match.group(2)
        prefix = src[: match.start()].strip()
        suffix = src[match.end() :].strip()

        rows = split_rows(body) or [""]
        grid = [[c.strip() for c in split_top_level(row, "&")] for row in rows]
        ncols = max(len(r) for r in grid) if grid else 1
        for r in grid:
            while len(r) < ncols:
                r.append("")

        cell_size = max(10.0, size * (0.92 if env in MATRIX_ENVS else 1.0))
        cell_imgs = []
        for ri, row in enumerate(grid):
            line = []
            for ci, cell in enumerate(row):
                p = out.with_name(f"{out.stem}-c{ri}-{ci}.png")
                if cell:
                    line.append(self._render_single(cell, color, cell_size, p))
                else:
                    line.append(RenderedMath(str(p), 0, 0, False))
            cell_imgs.append(line)

        composed = self._compose_grid(
            cell_imgs,
            out,
            delimiters=env if env in MATRIX_ENVS else None,
            color=color,
            cell_size=cell_size,
        )
        if prefix or suffix:
            pieces = []
            if prefix:
                p = out.with_name(f"{out.stem}-pre.png")
                pieces.append(self._render_single(prefix, color, size, p))
            pieces.append(composed)
            if suffix:
                p = out.with_name(f"{out.stem}-suf.png")
                pieces.append(self._render_single(suffix, color, size, p))
            return self._compose(pieces, out, gap=int(size * self.dpi / 72 * 0.25), vertical=False)
        return composed

    def _compose_grid(self, cell_imgs, out, delimiters, color, cell_size):
        from PIL import Image, ImageDraw

        ncols = max(len(line) for line in cell_imgs) if cell_imgs else 1
        gap = int(cell_size * self.dpi / 72 * (0.35 if delimiters is None else 0.55))
        col_w = [0] * ncols
        row_h = [0] * len(cell_imgs)
        for ri, line in enumerate(cell_imgs):
            for ci, img in enumerate(line):
                col_w[ci] = max(col_w[ci], img.width)
                row_h[ri] = max(row_h[ri], img.height)
        fallback = int(cell_size * self.dpi / 72 * 1.4)
        col_w = [w if w > 0 else fallback for w in col_w]
        row_h = [h if h > 0 else fallback for h in row_h]

        pad = int(cell_size * self.dpi / 72 * 0.18)
        body_w = sum(col_w) + gap * (ncols - 1)
        body_h = sum(row_h) + gap * (len(cell_imgs) - 1)
        bracket = delimiters is not None
        bracket_w = int(max(10, body_h * 0.09)) if bracket else 0
        total_w = body_w + 2 * (bracket_w + (pad if bracket else 0))
        total_h = body_h + 2 * pad

        canvas = Image.new("RGBA", (max(1, total_w), max(1, total_h)), (0, 0, 0, 0))
        left = bracket_w + (pad if bracket else 0)
        top = pad
        for ri, line in enumerate(cell_imgs):
            x = left
            for ci, img in enumerate(line):
                if img.width:
                    with Image.open(img.path) as cell:
                        cell = cell.convert("RGBA")
                        y = top + (row_h[ri] - cell.height) // 2
                        if delimiters is None and ci == 0:
                            xoff = x + (col_w[ci] - cell.width)  # right align, like a & b
                        elif delimiters is None:
                            xoff = x
                        elif delimiters == "cases":
                            xoff = x
                        else:
                            xoff = x + (col_w[ci] - cell.width) // 2
                        canvas.alpha_composite(cell, (max(0, xoff), max(0, y)))
                x += col_w[ci] + gap
            top += row_h[ri] + gap

        if bracket:
            rgb = hex_to_rgb_tuple(color)
            draw = ImageDraw.Draw(canvas)
            lw = max(2, int(body_h * 0.012))
            lx = bracket_w // 2 + pad // 2
            rx = total_w - lx
            y0, y1 = pad // 2, total_h - pad // 2
            if delimiters in ("pmatrix", "matrix"):
                draw.arc([lx - bracket_w, y0, lx + bracket_w, y1], 270, 90, fill=rgb, width=lw)
                draw.arc([rx - bracket_w, y0, rx + bracket_w, y1], 90, 270, fill=rgb, width=lw)
            elif delimiters == "cases":
                x = lx
                seg = (y1 - y0) / 6.0
                draw.line(
                    [(x + bracket_w * 0.8, y0), (x, y0 + seg * 0.6), (x, y1 - seg * 0.6), (x + bracket_w * 0.8, y1)],
                    fill=rgb,
                    width=lw,
                )
            else:
                for xx in (lx, rx):
                    draw.line([(xx, y0), (xx, y1)], fill=rgb, width=lw)
                    if delimiters in ("bmatrix", "Bmatrix"):
                        tick = bracket_w * 0.55
                        draw.line([(xx, y0), (xx + (tick if xx == lx else -tick), y0)], fill=rgb, width=lw)
                        draw.line([(xx, y1), (xx + (tick if xx == lx else -tick), y1)], fill=rgb, width=lw)

        canvas.save(out)
        return self._load(out)

    # -- composing --------------------------------------------------------
    def _compose(self, images: Sequence[RenderedMath], out: Path, gap: int, vertical: bool) -> RenderedMath:
        from PIL import Image

        valid = [im for im in images if im.width and im.height and os.path.exists(im.path)]
        if not valid:
            return RenderedMath(str(out), 0, 0, ok=False)
        if len(valid) == 1:
            shutil.copyfile(valid[0].path, out)
            return self._load(out)

        if vertical:
            width = max(im.width for im in valid)
            height = sum(im.height for im in valid) + gap * (len(valid) - 1)
        else:
            width = sum(im.width for im in valid) + gap * (len(valid) - 1)
            height = max(im.height for im in valid)

        canvas = Image.new("RGBA", (width, height), (0, 0, 0, 0))
        x = y = 0
        for im in valid:
            with Image.open(im.path) as el:
                el = el.convert("RGBA")
                if vertical:
                    canvas.alpha_composite(el, ((width - el.width) // 2, y))
                    y += el.height + gap
                else:
                    canvas.alpha_composite(el, (x, (height - el.height) // 2))
                    x += el.width + gap
        canvas.save(out)
        return self._load(out)

    # -- engines ----------------------------------------------------------
    def _latex(self, tex: str, color: str, size: float, out: Path) -> RenderedMath:
        r, g, b = hex_to_rgb_tuple(color)
        work = Path(tempfile.mkdtemp(prefix="slideforge-tex-"))
        doc = (
            "\\documentclass[12pt,border=1pt]{standalone}\n"
            "\\usepackage{amsmath,amssymb}\n"
            "\\usepackage{xcolor}\n"
            "\\begin{document}\n"
            "\\fontsize{%s}{%s}\\selectfont\n"
            "$\\color[rgb]{%s,%s,%s} %s$\n"
            "\\end{document}\n"
            % (size, size * 1.2, r / 255.0, g / 255.0, b / 255.0, tex)
        )
        texfile = work / "f.tex"
        texfile.write_text(doc, encoding="utf-8")
        subprocess.run(
            ["latex", "-interaction=nonstopmode", "-halt-on-error", "f.tex"],
            cwd=str(work),
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=60,
            check=True,
        )
        subprocess.run(
            ["dvipng", "-D", str(int(self.dpi * 72 / 72 * 3)), "-T", "tight", "-bg", "Transparent", "f.dvi", "-o", "f.png"],
            cwd=str(work),
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=60,
            check=True,
        )
        png = work / "f.png"
        if not png.exists():
            raise RuntimeError("dvipng produced no output")
        shutil.copyfile(png, out)
        shutil.rmtree(work, ignore_errors=True)
        return self._load(out)

    def _render_fallback(self, tex: str, color: str, size: float, out: Path) -> RenderedMath:
        """Last resort: draw the raw source in a monospace font."""
        try:
            self._init_mpl()
            from matplotlib import pyplot as plt

            fig = plt.figure(figsize=(0.01, 0.01), dpi=self.dpi)
            fig.patch.set_alpha(0)
            fig.text(
                0,
                0,
                tex,
                fontsize=size * 0.8,
                color=hex_to_mpl_color(color),
                family="monospace",
            )
            fig.savefig(str(out), dpi=self.dpi, transparent=True, bbox_inches="tight", pad_inches=0.04)
            plt.close(fig)
            return self._load(out)
        except Exception:
            return RenderedMath("", 0, 0, ok=False)


def _mathtext_ascii_fallback(tex: str) -> str:
    """Drop constructs mathtext chokes on, keeping the readable parts."""
    t = tex
    for src, dst in _UNICODE_FALLBACK.items():
        t = _replace_macro(t, src, dst)
    t = re.sub(r"\\mathbb\{([A-Za-z])\}", r"\1", t)
    t = re.sub(r"\\mathcal\{([A-Za-z])\}", r"\1", t)
    t = re.sub(r"\\mathbf\{([^{}]*)\}", r"\1", t)
    t = re.sub(r"\\mathrm\{([^{}]*)\}", r"\1", t)
    t = re.sub(r"\\text\{([^{}]*)\}", r"\1", t)
    t = re.sub(r"\\operatorname\{([^{}]*)\}", r"\1", t)
    t = re.sub(r"\\(?:color|textcolor)\{[^}]*\}", "", t)
    t = re.sub(r"\\[a-zA-Z]+", lambda m: "" if m.group(0) not in ("\\frac", "\\sqrt", "\\sum", "\\int", "\\prod") else m.group(0), t)
    return t
