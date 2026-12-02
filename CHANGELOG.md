# Changelog

本项目遵循 [语义化版本](https://semver.org/lang/zh-CN/)，格式参考 [Keep a Changelog](https://keepachangelog.com/zh-CN/1.1.0/)。

## [0.4.1] - 2026-12-02

### 变更

- **子页标题带上所属章节**：`### 1. 下载` 写在 `## 3. 具体安装过程` 下面时，这一页标题变成「3. 具体安装过程 | 1. 下载」，章节名用浅灰细体，翻到任何一页都知道自己在哪一部分。层级由标题自己决定，只在真的差一层时加，`#` + `###` 这种平铺笔记不受影响；Word 的标题 1/2、LaTeX 的 section/subsection 同步，也可手写 `<!-- crumb: 章节名 -->`。
- **长文精简改成可选项**：工作台的「精简长文」弹层里新增「生成 PPTX 时先自动精简」勾选框，**默认关闭**，不勾就不会把稿子发给任何模型；勾上后点「生成 PPTX」会先精简再生成，失败则按原文照常生成。命令行仍是显式的 `--condense` / `slideforge condense`。
- **标题上方不再自动挂章节小字**。以前「论文白」主题会把上一级章节名印在每页标题上方（蓝色小字），看起来像装饰；现在默认不画，只保留标题本身。确实想要时，写 `<!-- kicker: 标签 -->` 显式指定。Markdown、Word、LaTeX 三条输入管线同步。

## [0.4.0] - 2026-12-02

### 新增

- **长文压缩**：`slideforge condense 稿件.md`，或工作台右上角「精简长文」。
  - 把超过阈值（默认 120 字）的段落改写成 2–4 条要点，结果写回稿子里，可继续编辑、可撤销。
  - 默认接智谱 `glm-4.7-flash`（免费），也支持任意 OpenAI 兼容服务（Ollama、SiliconFlow 等）。
  - 只改普通段落：代码块、表格、图片、公式、引用、已有列表和 frontmatter 都不动。
  - 纯标准库实现（`urllib`），不新增依赖，免安装包体积不变。

### 变更

- **分页后的续页沿用本节标题**。续页和上一页标题完全一致，不再加「（续）」：翻到代码页、长文页时仍然知道自己在哪一节。LaTeX（article）同步。
- **分页的标题层级改成按文档自己判断**。以前写死「`##` 一页、`###` 一页」，随手记的笔记（`#` 是总标题、`###` 是小节）会把总标题当成第一页标题，而真正的小节标题退化成了页内小蓝字。现在：顶格只有一个 `#` 就当封面标题（不再出现在正文页），剩下最浅的一级才是每页标题——`#`+`###`、`#`+`##`、只有 `##`、只有 `###` 都能正确分页。
- 没有标题也没有章节小字的页面（笔记开头那段「事情是这样的……」）不再从正文边距往下掉，改为靠近页面上沿排版。
- **代码块不再跑出灰底面板**：以前按散文的逐字宽度表估算，`i`、`.`、`(` 都被算得比等宽字体窄，长大段中文注释的行会越出右边界；现在按等宽字体的固定字宽（Consolas 0.55 em，其余等宽字体 0.60 em）计算并留出右侧留白，PowerPoint、WPS、网页预览里都落在框内。顺带修掉「刚好装满一页的代码块丢掉最后一行、末尾显示 …」的舍入问题。

## [0.3.0] - 2026-12-01

### 新增

- **Word 输入（.docx）**：`slideforge build 报告.docx`，或在工作台把 Word 拖进去。
  - 直接读 OOXML（`zipfile` + `ElementTree`），不引入 `python-docx` / `lxml`，免安装包体积基本不变。
  - 标题 1/2/3（含中文样式名与 `outlineLvl`）→ 章节页 / 页面标题 / 页内小标题；Title、Subtitle 样式 → 封面。
  - 列表（含 `ilvl` 层级、`numFmt` 区分项目符号与编号）、加粗 / 斜体 / 删除线 / 等宽字体、超链接、内嵌图片、题注（Caption）、表格（合并单元格）、引用样式全部映射到 Markdown。
  - 工作台新增 `POST /api/import`：把 Word 转成 Markdown **放进编辑器**，导入后仍可继续编辑、换主题、导出，而不是只能拿一个黑盒 pptx。
  - 图片：CLI 抽到 `<文件名>-media/` 并按路径引用；工作台内联为 data URI。单图 > 2.5 MB 或总量 > 12 MB 会跳过并提示。
  - OMML 公式、SmartArt、图表、页眉页脚、批注按纯文本或忽略处理，并给出警告；旧版 `.doc` 提示「另存为 .docx」。

### 变更

- 自动封面只认 `title`：只有 `author` 的稿子不再生成一个没有标题的空白封面。
- 续页标题为空时不再输出「（续）」孤零零两个字。

## [0.2.0] - 2026-12-01

### 新增

- **LaTeX 输入**：`slideforge build talk.tex`，或在工作台把 `.tex` 拖进去。
  - beamer：一个 `frame` 一页，`\section` 单独成章节页；article：`section` / `subsection` 各成一页，过长自动拆「（续）」页。
  - 覆盖 `itemize` / `enumerate` / `description`（含嵌套）、`tabular` / `tabularx` / `longtable`、`figure` + `\includegraphics`、`equation` / `align`、`lstlisting` / `minted` / `verbatim`、`theorem` 家族、`columns` / `block`、`\note` 备注、`\input` / `\include` 递归展开。
  - 行内宏：`\textbf` `\emph` `\texttt` `\href` `\cite` `\ref` `\eqref`；`\pause`、`\only<2>{…}`、`\item<1->` 展开为静态内容。
  - 内容嗅探：即使文件是 `.md`，只要含 `\documentclass` / `\begin{frame}` 也按 LaTeX 解析。
  - 无法还原的部分（TikZ / pgfplots、PDF 插图、未知环境）给出警告而不是静默失败，警告同时出现在 CLI、工作台和 `X-Warnings` 响应头。
- **两套风格预设**：`--style paper`（论文白）与 `--style dark`（夜幕深色），CLI、HTTP API、工作台共用同一份 `STYLE_PRESETS`。
- **「论文白 Thesis」主题**：白底、克制的深灰正文、章节小标签、细分割线，作为默认主题。
- **三线表（booktabs）**：表格改为无填充、头尾粗线，数字列自动右对齐，表注置于表上方。
- **图表与公式编号**：图片、表格、公式自动编号（图 1 / 表 1 / (1)），`\ref`、`\eqref` 会自动对上；已有编号不会重复加。
- **代码图注**：`lstlisting` 的 `caption=` 与 `<!-- caption: … -->` 指令都会变成代码块下方的小注。
- **工作台**：新增 LaTeX 标签页、风格卡片、`?mode=tex` 深链。
- **自动分页**：一页放不下时按内容拆成「（续）」页，不再压缩到文字互相压住。
  - 没有 `---` 的文档按标题分页，`###` 也单独成页，父级 `##` 变成标题上方的小标签；
  - 一页一张图，截图跟随它前面的说明文字；超宽截图（宽高比 > 3.2）改为通栏、文字置于图下；
  - `paginate: false` 关闭自动拆分，`split: h2` 只在 `##` 处分页。
- **开箱即用的图形界面**：`start.bat`（Windows）/ `start.command`（macOS）/ `start.sh`（Linux）双击运行，自动建虚拟环境、装依赖并打开工作台，不用记命令。
- **免安装版本**：`packaging/` 提供 PyInstaller 入口与 spec，`.github/workflows/release.yml` 在打 tag 时构建 Windows / macOS / Linux 单文件程序并挂到 Release，使用者双击即用、无需 Python。
- **真实稿件示例** `examples/blog-post.md`：一篇按博客写的 Zotero 插件教程（无 `---`、7 张截图），原样构建得到 10 页，作为「不是幻灯片也能用」的回归样本。
- **文档改版**：README 变成一页版（是什么 → 下载 → 双击 → 拖文件 → 导出，只留一条 CI 徽章与一行版本信息），完整说明移到 `docs/GUIDE.md`；「为什么做这个」改成「特点」。

### 变更

- **论文白的标题区重排**：标题上移（`title_top` 1.52 → 0.80），标题下新增一条深蓝分隔线（默认半宽 `title_rule: "half"`、0.05 英寸粗、`#1E40AF`），标题与正文的间距重新分配，页面第一屏更像论文版面。
- 主题新增 `title_rule`（`"half"` 半宽 / `"full"` 通栏 / `true` 短色块 / `false` 无）、`title_rule_width`、`title_rule_thickness` 与配色项 `colors.title_rule`；其他主题保持原来的短色块。
- 工作台预览与导出共用同一套标题线几何（长度、粗细、颜色），不再只画一条固定的小色块。

### 修复

- **CI**：Windows 上 `slideforge build ... -o /tmp/x.pptx` 会写到一个不存在的 `C://tmp`，改为写入 `output/`；`ubuntu-latest` 已升级到 26.04 且不再提供 Python 3.9，3.9 固定跑在 `ubuntu-22.04`。
- **Windows 命令行**：标准输出不是 UTF-8 时（`cp1252` 等），`slideforge build` 打印「✅ 已生成 …」会抛 `UnicodeEncodeError` 直接退出；现在启动时把 stdout/stderr 切到 UTF-8 并把控制台代码页设成 65001。
- **README 徽章**：顶部的版本 / 许可 / Python / 输出四项改为仓库内的 SVG（`docs/badges/`，由 `tools/make_badges.py` 生成）。此前用 shields.io，网络不通时会露出「License: MIT」这类 alt 文字。

- 一页多图时只画第一张、其余静默丢弃；现在会继续往后分页，图片一张不少。
- 整页超量时只压缩高度不缩字，导致文字互相压住；现在优先缩小图片与公式，正文保持原高。
- 内容多的页面文字压到页脚，页码被正文盖住。
- WebP / AVIF 图片会抛 `unsupported image format`；现在自动转成 PNG 再嵌入。
- 代码块前面的说明文字被硬限制在 1.3 英寸，文字多时溢出到代码上；改为按实际高度预留。
- 代码块后面的文字此前会被排到代码上方，现在按 before / after 分段。
- 行内公式所在行宽偏紧，PowerPoint 会二次换行导致缩进错位；现在留出余量。
- 表格实际高度超出预留高度时，表格会压到页脚 / 与上方段落重叠。
- 单公式页被误判为「内容偏多」。
- 开发用预览工具只按空格换行，长英文标题会从单词中间断开，与 PowerPoint 的表现不符；现在优先在连字符、斜杠之后断行。

## [0.1.0] - 2026-12-01

### 新增

- Markdown（含 YAML frontmatter）、JSON、YAML 输入，输出 16:9 可编辑 `.pptx`。
- 11 种版式：封面、章节页、要点、代码、表格、图片、图文左右、引用、公式、两栏、结束页。
- 公式：matplotlib mathtext 渲染为透明 PNG（装了 TeX 自动切 `latex + dvipng`），支持矩阵、`cases`、`aligned` 多行与中文标签。
- 代码：自带轻量语法高亮，覆盖 Python / JS / TS / Java / Go / Rust / C / C++ / SQL / Bash / JSON / YAML。
- 自适应排版：内容少时放大并垂直居中，内容多时逐级收缩，极端情况压缩并给出「内容偏多」警告。
- 本地 Web 工作台（FastAPI + 原生 JS）：拖拽上传、实时预览、一键下载。
- 六个内置主题 + 自定义主题 JSON，CLI 与 HTTP API 共用。
- 89 项测试，GitHub Actions 在 Ubuntu / Windows × Python 3.9 / 3.12 上跑通。

[0.2.0]: https://github.com/jingling000/slideforge/compare/v0.1.0...v0.2.0
[0.1.0]: https://github.com/jingling000/slideforge/releases/tag/v0.1.0
