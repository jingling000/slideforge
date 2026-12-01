"""Double-click launcher: prepare a virtualenv, then start the workbench.

Run this directly (``python launch.py``) or through ``start.bat`` /
``start.command`` / ``start.sh``. It is safe to run repeatedly: the first run
installs everything, later runs just open the browser.

Nothing here is required for the ``slideforge`` CLI — it only exists so people
who are not Python users can double-click once and get a browser window.
"""

from __future__ import annotations

import os
import subprocess
import sys
import venv
from pathlib import Path

ROOT = Path(__file__).resolve().parent
VENV = ROOT / ".venv"
STAMP = VENV / ".slideforge-ready"
MIN_PYTHON = (3, 9)


def _venv_python() -> Path:
    return VENV / ("Scripts/python.exe" if os.name == "nt" else "bin/python")


def _utf8_console() -> None:
    """Chinese text in a Windows console: switch the code page, then re-encode."""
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


def _say(message: str) -> None:
    print(message, flush=True)


def _fail(message: str) -> int:
    print("\n" + message, flush=True)
    try:
        input("按回车键关闭窗口…")
    except EOFError:
        pass
    return 1


def _bootstrap() -> int:
    if sys.version_info < MIN_PYTHON:
        return _fail(
            "需要 Python 3.9 或更高版本，当前是 %d.%d。\n"
            "请到 https://www.python.org/downloads/ 下载新版本后重试。"
            % sys.version_info[:2]
        )

    if not _venv_python().exists():
        _say("第一次运行，正在创建运行环境（约 30 秒，只需一次）…")
        try:
            venv.EnvBuilder(with_pip=True, clear=False).create(str(VENV))
        except Exception as exc:  # pragma: no cover - depends on the machine
            return _fail(f"创建虚拟环境失败：{exc}")

    python = str(_venv_python())
    if not STAMP.exists():
        # editable while working on the source, plain when run from a downloaded zip
        editable = (ROOT / ".git").exists()
        _say("正在准备依赖（首次约 1–3 分钟，取决于网速）…")
        pip_cmd = [python, "-m", "pip", "install", "--upgrade", "pip", "-q"]
        if subprocess.run(pip_cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL).returncode != 0:
            return _fail("升级 pip 失败，请检查网络或代理设置。")
        install_cmd = [python, "-m", "pip", "install"]
        install_cmd += ["-e", ".[web]"] if editable else [".[web]"]
        # pip and the build backend are noisy: keep a log, show it only on failure
        log_path = VENV / "install.log"
        with log_path.open("wb") as log:
            code = subprocess.run(install_cmd, cwd=str(ROOT), stdout=log, stderr=subprocess.STDOUT).returncode
        if code != 0:
            tail = log_path.read_text(encoding="utf-8", errors="replace").strip().splitlines()[-15:]
            print("\n".join(tail))
            return _fail(
                "安装依赖失败，请检查网络连接后重试（完整日志见 .venv/install.log）。\n"
                "如果公司网络需要代理，可以先设置 HTTPS_PROXY 再运行。"
            )
        STAMP.write_text("ok", encoding="utf-8")
        _say("依赖安装完成。")

    _say("环境就绪，正在打开工作台。浏览器没自动弹出就手动访问下面这个地址。")
    _say("用法：拖进 .md / .tex / .json → 选风格 → 生成 PPTX。关闭本窗口即退出。\n")
    cmd = [python, "-m", "slideforge", "serve", *sys.argv[1:]]
    try:
        return subprocess.call(cmd, cwd=str(ROOT))
    except KeyboardInterrupt:
        return 0


if __name__ == "__main__":
    raise SystemExit(_bootstrap())
