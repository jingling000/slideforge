# 参与贡献

欢迎 issue 和 PR。提问前请先搜一下已有 issue，报 bug 时尽量附上能复现的最小输入文件。

## 本地开发

```bash
git clone https://github.com/jingling000/slideforge.git
cd slideforge
python -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
pip install -e ".[web,dev]"
pytest -q                          # 全量测试
ruff check slideforge tests        # 风格检查
```

首次渲染公式会加载 matplotlib（1–2 秒），之后走磁盘缓存。装了 TeX 会更早地走 `latex` 引擎：

```bash
# macOS: brew install --cask mactex-no-gui
# Ubuntu: sudo apt install texlive-latex-extra dvipng
```

## 目录速览

```
slideforge/
├─ parser.py      Markdown / JSON / YAML → 幻灯片 AST（分页、frontmatter、公式占位、版式推断）
├─ latex.py       LaTeX（beamer / article）→ 同一套 Markdown 方言
├─ themes.py      主题字典、尺寸表、风格预设
├─ builder.py     AST → python-pptx
├─ mathrender.py  公式 → 透明 PNG（mathtext / TeX）
├─ highlight.py   轻量代码高亮
├─ metrics.py     文本度量与换行估算
└─ web/           本地工作台（原生 JS，无构建步骤）
```

## 约定

- **新增版式**要在三处同步：`parser.LAYOUTS`（可指定的名字）、`builder._layout_*`（pptx 排版）、前端 `renderSlide`（预览）。漏掉前端会导致「导出正常但预览空白」。
- 改了缓存文件格式（公式 PNG 的命名或尺寸）请递增 `mathrender._CACHE_VERSION`，否则老缓存会被误用。
- 排版改动请用 `tools/pptx_preview.py` 把产物渲染成 PNG 看一眼，不要只跑测试：

  ```bash
  slideforge build examples/paper.md -o out.pptx --style paper
  python tools/pptx_preview.py out.pptx -o previews
  ```

- 新增语法请同时补测试，尽量用「输入 → AST 断言」而不是快照，方便以后改版式。
- 不要提交 `.pptx`、预览图、`.venv`（已在 `.gitignore` 里）。

## 提交信息

用 `feat:` / `fix:` / `docs:` / `test:` / `refactor:` / `ci:` 前缀，一句话说清做了什么，正文可以写为什么。中文、英文都行。

## PR

- 一个 PR 只做一件事，说明动机和效果；版式相关请附改前 / 改后截图。
- CI 会在 Ubuntu 与 Windows、Python 3.9 与 3.12 上跑 `pytest`，并把 `examples/` 里的示例全部构建一遍。
- 提 PR 即表示同意以 MIT 许可证发布你的贡献。
