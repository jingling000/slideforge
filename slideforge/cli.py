"""Command line interface: ``slideforge build|parse|serve|themes|demo``."""

from __future__ import annotations

import argparse
import json
import os
import sys
import webbrowser
from pathlib import Path
from typing import List, Optional

from . import __version__
from .builder import build_deck
from .condense import DEFAULT_MAX_CHARS, condense_markdown
from .docx import docx_to_markdown
from .latex import demo_latex
from .llm import DEFAULT_BASE_URL, DEFAULT_MODEL, LlmConfig, LlmError
from .parser import DECK_SAMPLE, LEGACY_DOC_EXT, ParseError, parse_any, parse_file
from .themes import (
    DEFAULT_THEME_NAME,
    STYLE_PRESETS,
    THEME_ORDER,
    load_theme,
    resolve_style,
    style_summary,
    theme_summary,
)


def _load_deck(path: str, keep_markdown: bool = False) -> dict:
    """Read any supported source: .md/.tex/.json/.yaml/.docx."""
    p = Path(path)
    if not p.exists():
        raise SystemExit(f"找不到文件：{path}")
    if p.suffix.lower() in LEGACY_DOC_EXT:
        raise ParseError("旧版 .doc 不支持，请在 Word 里「另存为 .docx」后重试")
    return parse_file(path, keep_markdown=keep_markdown)


CONDENSE_EXT = (".md", ".markdown", ".mdx", ".txt", ".docx")


def _llm_config(args: argparse.Namespace) -> Optional[LlmConfig]:
    key = (getattr(args, "api_key", None) or "").strip()
    if key:
        return LlmConfig(
            api_key=key,
            base_url=(getattr(args, "base_url", None) or DEFAULT_BASE_URL).strip(),
            model=(getattr(args, "model", None) or DEFAULT_MODEL).strip(),
        )
    return LlmConfig.from_env()


def _condense_file(args: argparse.Namespace, path: str):
    """Return ``(markdown, result)`` after shortening, or ``None`` on failure."""
    config = _llm_config(args)
    if config is None:
        print(
            "概括需要一个大模型 API Key：设置环境变量 SLIDEFORGE_LLM_KEY，或加 --api-key。\n"
            "智谱的 glm-4.7-flash 目前免费，注册后即可创建：https://open.bigmodel.cn",
            file=sys.stderr,
        )
        return None

    p = Path(path)
    ext = p.suffix.lower()
    if ext not in CONDENSE_EXT:
        print(f"概括目前支持 {' / '.join(CONDENSE_EXT)}，不支持 {ext}", file=sys.stderr)
        return None
    text = docx_to_markdown(p.read_bytes())[0] if ext == ".docx" else p.read_text(encoding="utf-8-sig")

    try:
        result = condense_markdown(text, config, max_chars=args.max_chars)
    except LlmError as exc:
        print(f"概括失败：{exc}", file=sys.stderr)
        return None
    for warning in result.warnings:
        print(f"   ⚠️  {warning}")
    return result.markdown, result


def _utf8_console() -> None:
    """Make stdout/stderr UTF-8 so ``✅`` and Chinese never raise on a cp1252 console."""
    if os.name == "nt":
        try:
            import ctypes

            ctypes.windll.kernel32.SetConsoleOutputCP(65001)
            ctypes.windll.kernel32.SetConsoleCP(65001)
        except Exception:
            pass
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
        except Exception:
            pass


def cmd_build(args: argparse.Namespace) -> int:
    base_dir = str(Path(args.input).resolve().parent)
    try:
        if getattr(args, "condense", False):
            condensed = _condense_file(args, args.input)
            if condensed is None:
                return 2
            deck = parse_any(condensed[0], args.input)
        else:
            deck = _load_deck(args.input)
    except ParseError as exc:
        print(f"解析失败：{exc}", file=sys.stderr)
        return 2

    theme_name = args.theme or deck["meta"].get("theme") or DEFAULT_THEME_NAME
    if getattr(args, "style", None):
        theme_name = resolve_style(args.style)
    try:
        theme = load_theme(theme_name)
    except Exception as exc:
        print(f"主题加载失败（{theme_name}）：{exc}", file=sys.stderr)
        return 2

    if args.accent:
        theme["colors"]["accent"] = args.accent
    if args.bg:
        theme["colors"]["bg"] = args.bg

    prs, warnings = build_deck(
        deck,
        theme,
        page_numbers=not args.no_page_numbers,
        footer_text=args.footer,
        math_engine=args.math_engine,
        base_dir=base_dir,
    )
    out = Path(args.output or (Path(args.input).with_suffix(".pptx")))
    if out.parent and not out.parent.exists():
        out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))

    print(f"✅ 已生成 {out}  （{len(deck['slides'])} 页 · 主题 {theme.get('label', theme_name)}）")
    for w in warnings:
        print(f"   ⚠️  {w}")
    return 0


def cmd_parse(args: argparse.Namespace) -> int:
    try:
        deck = _load_deck(args.input, keep_markdown=True)
    except ParseError as exc:
        print(f"解析失败：{exc}", file=sys.stderr)
        return 2
    data = json.dumps(deck, ensure_ascii=False, indent=2)
    if args.output:
        Path(args.output).write_text(data, encoding="utf-8")
        print(f"已写入 {args.output}")
    else:
        print(data)
    return 0


def cmd_condense(args: argparse.Namespace) -> int:
    condensed = _condense_file(args, args.input)
    if condensed is None:
        return 2
    markdown, result = condensed
    src = Path(args.input)
    if args.output:
        out = Path(args.output)
    elif src.suffix.lower() == ".docx":
        out = src.with_suffix(".md")
    else:
        out = src.with_name(src.stem + ".short" + src.suffix)
    if out.parent and not out.parent.exists():
        out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(markdown, encoding="utf-8")
    print(f"✅ 已概括 {result.changed} 段 → {out}")
    if result.changed == 0:
        print(f"   没有超过 {args.max_chars} 字的段落，可以加 --max-chars 40 再试")
    return 0


def cmd_themes(args: argparse.Namespace) -> int:
    print("风格预设（--style）")
    for st in style_summary():
        print(f"  {st['id']:<8} {st['label']:<10} → {st['theme']:<10} {st['description']}")
    print("\n全部主题（-t/--theme）")
    for t in theme_summary():
        mark = "*" if t["name"] == DEFAULT_THEME_NAME else " "
        print(f"{mark} {t['name']:<10} {t['label']:<16} {t['description']}")
    return 0


def cmd_demo(args: argparse.Namespace) -> int:
    fmt = (getattr(args, "format", None) or "md").lower()
    if fmt in ("tex", "latex"):
        out = Path(args.output or "demo.tex")
        out.write_text(demo_latex(), encoding="utf-8")
    else:
        out = Path(args.output or "demo.md")
        out.write_text(DECK_SAMPLE, encoding="utf-8")
    print(f"已写入示例：{out}")
    return 0


def cmd_serve(args: argparse.Namespace) -> int:
    try:
        import uvicorn
    except ImportError:
        print("需要安装 uvicorn：pip install 'uvicorn[standard]'", file=sys.stderr)
        return 2
    host, port = args.host, args.port
    url = f"http://{'127.0.0.1' if host in ('0.0.0.0', '') else host}:{port}/"
    print(f"SlideForge 工作台已启动：{url}")
    if args.open:
        try:
            webbrowser.open(url)
        except Exception:
            pass
    uvicorn.run("slideforge.server:app", host=host, port=port, reload=args.reload, log_level="info")
    return 0


def _add_llm_args(p: argparse.ArgumentParser) -> None:
    p.add_argument("--api-key", help="大模型 API Key（也可用环境变量 SLIDEFORGE_LLM_KEY）")
    p.add_argument("--base-url", help=f"OpenAI 兼容接口地址，默认 {DEFAULT_BASE_URL}")
    p.add_argument("--model", help=f"模型名，默认 {DEFAULT_MODEL}")
    p.add_argument(
        "--max-chars",
        type=int,
        default=DEFAULT_MAX_CHARS,
        help="超过这个字数的段落才概括（默认 %(default)s）",
    )


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="slideforge",
        description="把 Markdown / LaTeX / Word / JSON / YAML 变成漂亮的 PPTX（支持公式、代码、表格）。",
    )
    p.add_argument("-V", "--version", action="version", version=f"slideforge {__version__}")
    sub = p.add_subparsers(dest="command")

    b = sub.add_parser("build", help="生成 pptx")
    b.add_argument("input", help="输入的 .md / .tex / .docx / .json / .yaml 文件")
    b.add_argument("-o", "--output", help="输出 .pptx 路径")
    b.add_argument("-t", "--theme", help=f"主题名：{', '.join(THEME_ORDER)} 或主题 JSON 路径")
    b.add_argument(
        "--style",
        choices=[p["id"] for p in STYLE_PRESETS],
        help="风格预设：" + " / ".join(f"{p['id']}={p['label']}" for p in STYLE_PRESETS),
    )
    b.add_argument("--accent", help="覆盖强调色，例如 #4F9CF9")
    b.add_argument("--bg", help="覆盖背景色")
    b.add_argument("--footer", help="页脚文字（默认取 frontmatter 的 footer/author）")
    b.add_argument("--no-page-numbers", action="store_true", help="不显示页码")
    b.add_argument(
        "--math-engine",
        choices=["auto", "mathtext", "latex"],
        default="auto",
        help="公式渲染引擎；auto 会在检测到 TeX 时使用 latex",
    )
    b.add_argument(
        "--condense",
        action="store_true",
        help="先用大模型把过长段落改写成要点，再排版（只影响这次生成，不改源文件）",
    )
    _add_llm_args(b)
    b.set_defaults(func=cmd_build)

    cd = sub.add_parser("condense", help="把稿子里过长的段落改写成要点，输出一份较短的稿子")
    cd.add_argument("input", help=".md / .markdown / .txt / .docx")
    cd.add_argument("-o", "--output", help="输出文件（默认 原名.short.md；Word 默认 同名.md）")
    _add_llm_args(cd)
    cd.set_defaults(func=cmd_condense)

    pa = sub.add_parser("parse", help="只解析，输出中间 AST(JSON)，便于调试与二次开发")
    pa.add_argument("input")
    pa.add_argument("-o", "--output")
    pa.set_defaults(func=cmd_parse)

    th = sub.add_parser("themes", help="列出内置主题")
    th.set_defaults(func=cmd_themes)

    d = sub.add_parser("demo", help="导出一份示例（Markdown 或 LaTeX）")
    d.add_argument("-o", "--output")
    d.add_argument(
        "--format",
        choices=["md", "tex"],
        default="md",
        help="示例格式：md（默认）或 tex（beamer）",
    )
    d.set_defaults(func=cmd_demo)

    s = sub.add_parser("serve", help="启动本地 Web 工作台")
    s.add_argument("--host", default="127.0.0.1")
    s.add_argument("--port", type=int, default=8000)
    s.add_argument("--no-open", dest="open", action="store_false", help="不自动打开浏览器")
    s.add_argument("--reload", action="store_true", help="开发模式热重载")
    s.set_defaults(func=cmd_serve, open=True)
    return p


def main(argv: Optional[List[str]] = None) -> int:
    _utf8_console()
    parser = build_parser()
    args = parser.parse_args(argv)
    if not getattr(args, "command", None):
        parser.print_help()
        return 1
    return args.func(args)


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())
