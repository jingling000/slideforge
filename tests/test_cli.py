"""CLI 冒烟测试。

重点是 Windows：GitHub Actions 的 Windows runner 用 cp1252 作为标准输出编码，
``print("✅ …")`` 会直接抛 UnicodeEncodeError，命令以退出码 1 结束。
"""

import os
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


def test_build_survives_non_utf8_console(tmp_path):
    env = dict(os.environ, PYTHONIOENCODING="cp1252")
    out = tmp_path / "demo.pptx"
    proc = subprocess.run(
        [
            sys.executable,
            "-m",
            "slideforge",
            "build",
            str(ROOT / "examples" / "demo.md"),
            "-o",
            str(out),
        ],
        capture_output=True,
        env=env,
        cwd=str(ROOT),
    )
    assert proc.returncode == 0, proc.stderr.decode("utf-8", "replace")[-800:]
    assert out.exists()
