"""Entry point for the standalone desktop build (PyInstaller).

Starts the same FastAPI workbench the CLI serves, on a free local port, and
opens the default browser. Everything runs offline except remote images.
"""

from __future__ import annotations

import os
import socket
import sys
import threading
import webbrowser

BANNER = """
  SlideForge 工作台
  --------------------------------------------------------------
  浏览器里拖进 .md / .tex / .json → 选风格 → 生成 PPTX
  关闭这个窗口就退出（PPT 已经下载到浏览器默认目录）
"""


def _setup_console() -> None:
    """UTF-8 everywhere: a double-clicked exe has no PYTHONIOENCODING set."""
    if os.name == "nt":
        try:
            import ctypes

            ctypes.windll.kernel32.SetConsoleOutputCP(65001)
            ctypes.windll.kernel32.SetConsoleCP(65001)
        except Exception:
            pass
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def _emit(text: str = "") -> None:
    """Write UTF-8 bytes directly, so the banner never turns into mojibake."""
    buffer = getattr(sys.stdout, "buffer", None)
    if buffer is None:
        print(text, flush=True)
        return
    try:
        buffer.write((text + "\n").encode("utf-8"))
        buffer.flush()
    except Exception:
        print(text, flush=True)


def _free_port(preferred: int = 8765) -> int:
    for port in (preferred, 0):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            try:
                sock.bind(("127.0.0.1", port))
            except OSError:
                continue
            return sock.getsockname()[1]
    return preferred


def main() -> int:
    _setup_console()

    import uvicorn

    from slideforge.server import app

    port = _free_port()
    url = f"http://127.0.0.1:{port}/"
    _emit(BANNER)
    _emit(f"  地址：{url}\n")
    threading.Timer(1.5, lambda: webbrowser.open(url)).start()
    try:
        uvicorn.run(app, host="127.0.0.1", port=port, log_level="warning")
    except KeyboardInterrupt:
        pass
    except Exception as exc:  # pragma: no cover - only on a broken port
        _emit(f"启动失败：{exc}")
        input("按回车键关闭窗口…")
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
