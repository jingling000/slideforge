"""FastAPI app: the local "workbench" (upload / edit / preview / export)."""

from __future__ import annotations

import shutil
import tempfile
import urllib.parse
import uuid
from pathlib import Path
from typing import List, Optional

from fastapi import BackgroundTasks, FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

from . import __version__
from .assets import embed_data_uris
from .builder import build_deck
from .condense import DEFAULT_MAX_CHARS, condense_markdown
from .docx import docx_to_markdown
from .latex import demo_latex
from .llm import DEFAULT_BASE_URL, DEFAULT_MODEL, LlmConfig, LlmError
from .parser import DECK_SAMPLE, ParseError, parse_any, parse_docx
from .themes import DEFAULT_THEME_NAME, THEME_ORDER, load_theme, resolve_style, style_summary, theme_summary

PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
SOURCE_EXT = {".md", ".markdown", ".mdx", ".txt", ".json", ".yaml", ".yml", ".tex", ".latex", ".ltx"}
BINARY_EXT = {".docx"}


def _safe_relpath(name: str) -> str:
    """Keep the folder structure of an upload, but drop anything unsafe."""
    raw = (name or "").replace("\\", "/").strip()
    parts = [p.strip() for p in raw.split("/") if p.strip() and p.strip() not in {".", ".."}]
    cleaned = []
    for part in parts:
        cleaned.append("".join(c for c in part if c not in '<>:"|?*').strip() or "asset")
    return "/".join(cleaned) or "asset"


def _ascii_filename(name: str) -> str:
    """Latin-1 safe fallback for Content-Disposition (Chinese names break headers)."""
    path = Path(name)
    stem = "".join(
        c if (c.isascii() and (c.isalnum() or c in "._-")) else "_" for c in path.stem
    ).strip("._-")
    return f"{stem or 'deck'}{path.suffix}"


def _collect_srcs(node, out: List[str]) -> None:
    """Every image src mentioned in the deck, at any nesting depth."""
    if isinstance(node, dict):
        if node.get("type") in ("image", "image-right") and isinstance(node.get("src"), str):
            out.append(node["src"])
        for value in node.values():
            _collect_srcs(value, out)
    elif isinstance(node, list):
        for value in node:
            _collect_srcs(value, out)


def _find_web_dir() -> Optional[Path]:
    here = Path(__file__).resolve()
    for candidate in (here.parent / "web", here.parent.parent / "web", Path.cwd() / "web"):
        if candidate.is_dir() and (candidate / "index.html").exists():
            return candidate
    return None


WEB_DIR = _find_web_dir()

app = FastAPI(title="SlideForge", version=__version__, docs_url="/api/docs")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

if WEB_DIR:
    app.mount("/static", StaticFiles(directory=str(WEB_DIR)), name="static")


class PreviewRequest(BaseModel):
    content: str = ""
    filename: str = "deck.md"
    theme: Optional[str] = None


def _theme_payload(theme_name: Optional[str], deck: Optional[dict] = None) -> dict:
    name = theme_name or (deck or {}).get("meta", {}).get("theme") or DEFAULT_THEME_NAME
    name = resolve_style(name)
    try:
        theme = load_theme(name)
    except Exception:
        theme = load_theme(DEFAULT_THEME_NAME)
    return theme


def _parse(content: str, filename: str, base_dir: str, path: Optional[str] = None) -> dict:
    if not path and not content.strip():
        raise HTTPException(status_code=400, detail="内容为空")
    try:
        if path:
            return parse_docx(path)
        return parse_any(content, filename)
    except ParseError as exc:
        raise HTTPException(status_code=422, detail=str(exc))
    except Exception as exc:  # noqa: BLE001
        raise HTTPException(status_code=422, detail=f"解析失败：{exc}")


@app.get("/api/health")
def health() -> dict:
    return {
        "ok": True,
        "version": __version__,
        "themes": list(THEME_ORDER),
        "llm": {"configured": LlmConfig.from_env() is not None, "default_model": DEFAULT_MODEL},
    }


@app.get("/api/themes")
def get_themes() -> dict:
    return {"themes": theme_summary(), "styles": style_summary(), "default": DEFAULT_THEME_NAME}


@app.get("/api/sample")
def get_sample(format: str = "md") -> dict:
    if format.lower() in ("tex", "latex"):
        return {"content": demo_latex(), "filename": "demo.tex"}
    return {"content": DECK_SAMPLE, "filename": "demo.md"}


@app.post("/api/import")
async def import_docx(file: UploadFile = File(...)) -> dict:
    """Word -> Markdown, so the workbench can keep editing what it imported."""
    data = await file.read()
    try:
        markdown, warnings = docx_to_markdown(data, image_mode="data")
    except ValueError as exc:
        raise HTTPException(status_code=422, detail=str(exc))
    except Exception as exc:  # noqa: BLE001
        raise HTTPException(status_code=422, detail=f"读取 Word 失败：{exc}")
    stem = Path(file.filename or "deck.docx").stem or "deck"
    return {"content": markdown, "filename": f"{stem}.md", "warnings": warnings}


class CondenseRequest(BaseModel):
    content: str = ""
    max_chars: int = DEFAULT_MAX_CHARS
    api_key: str = ""
    base_url: str = ""
    model: str = ""


@app.get("/api/condense/config")
def condense_config() -> dict:
    """What the workbench needs to explain the feature before the first click."""
    env = LlmConfig.from_env()
    return {
        "configured": env is not None,
        "base_url": DEFAULT_BASE_URL,
        "model": DEFAULT_MODEL,
        "max_chars": DEFAULT_MAX_CHARS,
    }


@app.post("/api/condense")
def condense(req: CondenseRequest) -> dict:
    """Rewrite over-long paragraphs as bullet points, on the Markdown itself."""
    if not req.content.strip():
        raise HTTPException(status_code=400, detail="内容为空")
    config = LlmConfig.from_env()
    if req.api_key.strip():
        # a key typed in the workbench wins; it is never written to disk
        config = LlmConfig(
            api_key=req.api_key.strip(),
            base_url=(req.base_url or DEFAULT_BASE_URL).strip(),
            model=(req.model or DEFAULT_MODEL).strip(),
        )
    if config is None:
        raise HTTPException(
            status_code=400,
            detail="还没有配置模型：点「精简长文」填一个 API Key（智谱 glm-4.7-flash 免费），精简是可选功能，不填也能正常生成",
        )
    try:
        result = condense_markdown(req.content, config, max_chars=max(40, req.max_chars))
    except LlmError as exc:
        raise HTTPException(status_code=502, detail=str(exc))
    return {
        "content": result.markdown,
        "changed": result.changed,
        "skipped": result.skipped,
        "warnings": result.warnings,
    }


@app.post("/api/preview")
def preview(req: PreviewRequest) -> JSONResponse:
    deck = _parse(req.content, req.filename, ".")
    theme = _theme_payload(req.theme, deck)
    embed_data_uris(deck, str(Path.cwd()), allow_remote=True)
    return JSONResponse(
        {
            "deck": deck,
            "theme": theme,
            "themes": theme_summary(),
            "styles": style_summary(),
            "activeTheme": theme.get("name", "midnight"),
        }
    )


@app.post("/api/convert")
async def convert(
    background: BackgroundTasks,
    files: List[UploadFile] = File(default=[]),
    content: str = Form(default=""),
    filename: str = Form(default=""),
    theme: str = Form(default=""),
    math_engine: str = Form(default="auto"),
) -> FileResponse:
    workdir = Path(tempfile.mkdtemp(prefix="slideforge-job-"))
    source_text = content
    source_name = filename or "deck.md"
    source_path: Optional[Path] = None
    by_basename: dict = {}

    for upload in files or []:
        rel = _safe_relpath(upload.filename or "asset")
        target = workdir / rel
        target.parent.mkdir(parents=True, exist_ok=True)
        with target.open("wb") as fh:
            shutil.copyfileobj(upload.file, fh)
        by_basename.setdefault(Path(rel).name.lower(), target)
        suffix = Path(rel).suffix.lower()
        if source_path is None and suffix in BINARY_EXT and not source_text.strip():
            source_path = target
            source_name = Path(rel).name
        elif not source_text.strip() and suffix in SOURCE_EXT:
            source_text = target.read_text(encoding="utf-8-sig", errors="replace")
            source_name = Path(rel).name

    if not source_text.strip() and source_path is None:
        raise HTTPException(status_code=400, detail="请上传 .md / .tex / .docx / .json 文件，或直接粘贴内容")

    try:
        deck = _parse(source_text, source_name, str(workdir), path=str(source_path) if source_path else None)
        # a dropped folder may lose its top-level dir ("assets/x.png" -> "demo/assets/x.png"),
        # so fill missing relative paths from matching basenames before rendering
        refs: List[str] = []
        _collect_srcs(deck.get("slides", []), refs)
        for ref in refs:
            if ref.startswith(("data:", "http://", "https://")):
                continue
            local = workdir / _safe_relpath(ref)
            if local.exists():
                continue
            match = by_basename.get(Path(_safe_relpath(ref)).name.lower())
            if match and match != local:
                local.parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(match, local)
        theme_obj = _theme_payload(theme, deck)
        prs, warnings = build_deck(deck, theme_obj, math_engine=math_engine, base_dir=str(workdir))
        stem = Path(source_name).stem or f"deck-{uuid.uuid4().hex[:6]}"
        out = workdir / f"{stem}.pptx"
        prs.save(str(out))
    except HTTPException:
        shutil.rmtree(workdir, ignore_errors=True)
        raise
    except Exception as exc:  # noqa: BLE001
        shutil.rmtree(workdir, ignore_errors=True)
        raise HTTPException(status_code=500, detail=f"生成失败：{exc}")

    background.add_task(shutil.rmtree, workdir, True)
    # header values must be latin-1 safe: keep an ASCII fallback name plus the RFC 5987 one
    ascii_name = _ascii_filename(out.name)
    quoted = urllib.parse.quote(out.name)
    headers = {
        "Content-Disposition": f"attachment; filename=\"{ascii_name}\"; filename*=UTF-8''{quoted}",
        "X-Slide-Count": str(len(deck["slides"])),
        "X-Warnings": urllib.parse.quote(" | ".join(warnings[:6])),
    }
    return FileResponse(str(out), media_type=PPTX_MIME, headers=headers)


@app.get("/")
def index():
    if not WEB_DIR:
        return JSONResponse(
            {
                "message": "Web UI 未找到，但 API 可用。",
                "docs": "/api/docs",
            }
        )
    return FileResponse(str(WEB_DIR / "index.html"))
