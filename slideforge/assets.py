"""Image resolution: local files, data URIs, remote URLs and placeholders."""

from __future__ import annotations

import base64
import hashlib
import mimetypes
import os
import re
import tempfile
import urllib.parse
import urllib.request
from pathlib import Path
from typing import Dict, Optional, Tuple

MAX_REMOTE_BYTES = 12 * 1024 * 1024
_DATA_URI_RE = re.compile(r"^data:(image/[a-zA-Z0-9.+-]+);base64,(.*)$", re.S)


class AssetResolver:
    """Turn whatever an author wrote into a usable local image file."""

    def __init__(self, base_dir: str = ".", allow_remote: bool = True, cache_dir: Optional[str] = None):
        self.base_dir = Path(base_dir or ".").resolve()
        self.allow_remote = allow_remote
        self.cache_dir = Path(cache_dir) if cache_dir else Path(tempfile.gettempdir()) / "slideforge-assets"
        self.cache_dir.mkdir(parents=True, exist_ok=True)
        self.warnings: list[str] = []
        self._memo: Dict[str, Optional[str]] = {}

    # -- public ---------------------------------------------------------
    def resolve(self, src: str) -> Optional[str]:
        key = (src or "").strip()
        if key in self._memo:
            return self._memo[key]
        path = self._ensure_pptx_format(self._resolve(key))
        self._memo[key] = path
        return path

    def _ensure_pptx_format(self, path: Optional[str]) -> Optional[str]:
        """WebP / SVG / AVIF cannot be embedded by python-pptx: cache a PNG copy."""
        if not path:
            return path
        try:
            from PIL import Image

            with Image.open(path) as im:
                fmt = (im.format or "").upper()
                if fmt in ("PNG", "JPEG", "GIF", "BMP", "TIFF", "WMF", "EMF"):
                    return path
                out = self.cache_dir / f"{Path(path).stem}-{hashlib.sha1(path.encode()).hexdigest()[:8]}.png"
                if not out.exists():
                    frame = im.convert("RGBA") if im.mode in ("RGBA", "LA", "P") else im.convert("RGB")
                    if frame.mode == "RGBA":  # flatten transparency onto white
                        from PIL import Image as _Image

                        flat = _Image.new("RGB", frame.size, (255, 255, 255))
                        flat.paste(frame, mask=frame.split()[-1])
                        frame = flat
                    frame.save(out, "PNG")
                return str(out)
        except Exception:
            return path

    def size(self, path: str) -> Tuple[int, int]:
        try:
            from PIL import Image

            with Image.open(path) as im:
                return im.width, im.height
        except Exception:
            return 1280, 720

    # -- internals ------------------------------------------------------
    def _resolve(self, src: str) -> Optional[str]:
        if not src:
            return None
        if src.startswith("data:"):
            return self._from_data_uri(src)
        if src.startswith(("http://", "https://")):
            return self._from_url(src)
        if src.startswith("file://"):
            src = urllib.parse.unquote(src[7:])
        candidate = Path(src)
        if not candidate.is_absolute():
            candidate = (self.base_dir / src).resolve()
        if candidate.exists() and candidate.is_file():
            return str(candidate)
        self.warnings.append(f"找不到图片：{src}")
        return self._placeholder(src)

    def _from_data_uri(self, src: str) -> Optional[str]:
        m = _DATA_URI_RE.match(src)
        if not m:
            return None
        mime, b64 = m.group(1), m.group(2)
        ext = mimetypes.guess_extension(mime) or ".png"
        try:
            blob = base64.b64decode(b64)
        except Exception:
            return None
        out = self.cache_dir / f"{hashlib.sha1(blob).hexdigest()[:16]}{ext}"
        if not out.exists():
            out.write_bytes(blob)
        return str(out)

    def _from_url(self, url: str) -> Optional[str]:
        if not self.allow_remote:
            self.warnings.append(f"已禁用远程图片：{url}")
            return self._placeholder(url)
        ext = Path(urllib.parse.urlparse(url).path).suffix or ".png"
        out = self.cache_dir / f"{hashlib.sha1(url.encode()).hexdigest()[:16]}{ext}"
        if out.exists():
            return str(out)
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "SlideForge/0.1"})
            with urllib.request.urlopen(req, timeout=12) as resp:
                data = resp.read(MAX_REMOTE_BYTES + 1)
            if len(data) > MAX_REMOTE_BYTES:
                raise ValueError("image too large")
            out.write_bytes(data)
            return str(out)
        except Exception as exc:
            self.warnings.append(f"图片下载失败：{url} ({exc})")
            return self._placeholder(url)

    def _placeholder(self, src: str, width: int = 1280, height: int = 720) -> str:
        key = hashlib.sha1(("ph:" + src).encode()).hexdigest()[:16]
        out = self.cache_dir / f"placeholder-{key}.png"
        if out.exists():
            return str(out)
        try:
            from PIL import Image, ImageDraw

            img = Image.new("RGBA", (width, height), (0, 0, 0, 0))
            draw = ImageDraw.Draw(img)
            fg = (150, 158, 170, 255)
            draw.rounded_rectangle([8, 8, width - 8, height - 8], radius=24, outline=fg, width=4)
            for i in range(0, width + height, 28):  # diagonal hatch, top-left corner only
                draw.line([(i, 0), (i - height, height)], fill=(150, 158, 170, 40), width=1)
            label = "IMAGE NOT FOUND"
            sub = os.path.basename(src.split("?")[0])[:48] or src[:48]
            draw.text((width / 2 - 105, height / 2 - 24), label, fill=fg)
            draw.text((width / 2 - len(sub) * 3, height / 2 + 4), sub, fill=fg)
            img.save(out)
        except Exception:
            return ""
        return str(out)


def embed_data_uris(deck: dict, base_dir: str, allow_remote: bool = True, max_bytes: int = 3_000_000) -> dict:
    """Inline local images as data URIs so a browser preview can show them."""
    resolver = AssetResolver(base_dir, allow_remote=allow_remote)
    for slide in deck.get("slides", []):
        for block in slide.get("blocks", []):
            if block.get("type") != "image":
                continue
            path = resolver.resolve(block.get("src", ""))
            if not path:
                continue
            try:
                p = Path(path)
                mime = mimetypes.guess_type(p.name)[0] or "image/png"
                if p.stat().st_size > max_bytes:
                    block["src"] = ""
                    block["placeholder"] = p.name
                    continue
                blob = base64.b64encode(p.read_bytes()).decode("ascii")
                block["src"] = f"data:{mime};base64,{blob}"
            except Exception:
                block["src"] = ""
    return deck
