# SlideForge 详细文档

> 第一次用建议先看 [README](../README.md)；这里是从写法到实现细节的完整说明。

**把 Markdown / LaTeX / JSON 变成一份能直接讲、也能直接改的 PPTX。**

[![CI](https://github.com/jingling000/slideforge/actions/workflows/ci.yml/badge.svg)](https://github.com/jingling000/slideforge/actions/workflows/ci.yml) [![release](badges/release.svg)](https://github.com/jingling000/slideforge/releases) ![license](badges/license.svg) ![python](badges/python.svg) ![output](badges/output.svg)

写 Markdown 或丢进一份 `.tex`，导出 PowerPoint。公式、代码、表格、图片、分栏都由同一份内容生成，**生成的 pptx 里每一段文字都是可编辑的文本框**，不是一张张截图。

两种风格，一句话切换：**论文白**（白底、三线表、图注编号、公式编号，科研报告与答辩直接用）和**夜幕深色**（深底冷蓝、渐变封面，适合技术分享）。再往下还有四套配色可以挑。

![SlideForge 生成的幻灯片：上方论文白，下方夜幕深色](preview.png)

---

## 特点

**每段字都能改。** 生成的 pptx 里没有一张整页截图：标题、正文、列表、表格都是原生文本框与表格，措辞、字号、配色能在 PowerPoint / WPS 里直接改，改完就交，不用回源码重出一遍。

**排版不用你操心。** 标题层级、行距、页边距、字号自适应都由渲染器算。一页装不下时按真实字体度量自动拆页（续页沿用本节标题，不加「（续）」），而不是把字压在一起；内容少时自动放大并垂直居中，不会留半页空白。

**公式不是占位符。** 行内、独立、矩阵、`cases`、多行 `aligned`、`\text{中文}` 都能画，独立公式右侧自动编号（图 1 / 表 1 同理）。默认用无需装 TeX 的 mathtext，检测到 `latex + dvipng` 会自动切过去。

**不是按幻灯片写的稿子也能直接用。** 博客、周报、论文草稿没有 `---`，就按标题自动分页；一张图占一页，超宽截图改成通栏。一篇 28 行、7 张截图的博客原文原样丢进去，出来就是封面加 10 页。

**一份内容，两条渲染路径。** Markdown / LaTeX / JSON → 中间 AST → ① python-pptx 出原生 PPTX ② 浏览器实时预览。两者共用同一份分页结果，**预览页数和导出页数永远一致**。

### 功能一览

- **输入**：Markdown（含 YAML frontmatter）、LaTeX（beamer / article）、Word（`.docx`）、JSON、YAML
- **输出**：16:9 `.pptx`，文字可编辑，支持备注（演讲者视图可直接看到）
- **公式**：行内 `$...$`、独立 `$$...$$`；矩阵 `pmatrix/bmatrix/vmatrix`、`cases`、`aligned` 多行；公式里可以写中文（`\text{毛利率}`）
- **代码**：自带轻量高亮（Python / JS / TS / Java / Go / Rust / C / C++ / SQL / Bash / JSON / YAML），不依赖 Pygments
- **表格**：三线表（论文风）或斑马纹表，按内容分配列宽，纯数字列自动右对齐
- **版式**：封面、章节页、要点、代码、表格、图片、图文左右、引用、公式、两栏、结束页
- **两种风格**：`--style paper`（论文白：白底、三线表、图注编号）与 `--style dark`（夜幕深色），另附 4 套主题与自定义主题 JSON
- **自适应**：内容少时自动放大字号并垂直居中，内容多时逐级收缩，极端情况下压缩排版并给出警告
- **自动分页**：一页放不下就接着往下排（续页沿用同一标题），而不是把文字压在一起或丢掉截图；一张图占一页，超宽截图自动满宽
- **两种用法**：免安装的图形界面（拖拽上传 → 实时预览 → 一键下载），或命令行 `slideforge build`

---

## 下载与安装

### 方式一：下载免安装版（推荐，不用装 Python）

| 系统 | 下载哪个文件 |
| --- | --- |
| Windows 10 / 11（64 位） | `SlideForge-windows-x64.exe` |
| macOS（Apple Silicon，M1 及以上） | `SlideForge-macos-arm64` |
| Linux（x86_64） | `SlideForge-linux-x64` |

1. 打开 [Releases](https://github.com/jingling000/slideforge/releases)，下载上面表格里对应系统的那个文件。
2. 双击运行。单个文件要先解压到临时目录，等几秒，浏览器会自动打开工作台（终端里会打印地址，通常是 `http://127.0.0.1:8765`；端口被占用时自动换一个）。
3. 把 `.md` 拖到左边，右边看预览，右上角点「生成 PPTX」下载。

- 不用装 Python、不用联网、不用装任何依赖；关掉窗口就退出，不会常驻后台。
- Windows 第一次可能弹 SmartScreen（未做代码签名）：点「更多信息」→「仍要运行」。
- macOS 如果提示「无法验证开发者」：右键 → 打开；或在终端执行 `xattr -dr com.apple.quarantine SlideForge`。

### 方式二：双击启动脚本（有源码，机器上有 Python 3.9+）

把仓库下载或克隆下来，直接双击 `start.bat`（Windows）/ `start.command`（macOS）/ `start.sh`（Linux）。脚本会自己建 `.venv`、装依赖、打开浏览器：第一次约 1–3 分钟（看网速），之后秒开。安装过程不刷屏，日志写在 `.venv/install.log`，只在失败时回显末尾几行。

### 方式三：pip 安装（命令行与二次开发）

```bash
git clone https://github.com/jingling000/slideforge.git
cd slideforge
pip install -e ".[web]"      # 只要命令行可以去掉 [web]
```

需要 Python 3.9+。首次渲染公式会加载 matplotlib，大约 1–2 秒，之后有磁盘缓存。

三种方式用的是同一份代码，界面和生成的 pptx 完全一样。

## 工作台怎么用

工作台就是一个本地网页：左边拖进文件（或者直接粘贴内容），右边实时预览，顶部点风格，右上角「生成 PPTX」下载。上面三种安装方式打开的都是它——`slideforge serve` 也可以，默认 `http://127.0.0.1:8000`。

![Web 工作台](workbench.png)

界面里能做的事：

- 四个输入标签页：**Markdown / LaTeX / JSON·YAML**，粘一段 `\documentclass…` 进去会自动按 LaTeX 解析；
- 把 `.md` 和它的 `assets/` 一起拖进来（子目录会保留），找不到图时会在提示条里告诉你；
- 两张风格卡「论文白 / 夜幕深色」一点就换，实时预览按 16:9 画，**页数和导出完全一致**；
- 右上角「生成 PPTX」直接下载，页数写在按钮旁边；缺图、公式降级这类警告显示在底部；
- 「示例」按钮可以一键载入 demo，先看效果再动手。

关掉那个终端窗口（或 `Ctrl+C`，免安装版直接关窗口）就退出，不会常驻后台。

## 命令行快速开始

```bash
slideforge demo -o demo.md                      # 生成一份 Markdown 示例
slideforge build demo.md                        # 得到 demo.pptx
slideforge build examples/paper.md              # 科研报告示例（白底 + 章节标签 + 公式 + 图表）
slideforge build examples/gnn-talk.tex          # 同一份内容的 LaTeX / beamer 版本
slideforge build examples/blog-post.md          # 一篇没有分页的博客原文，自动拆成 11 页
slideforge serve                                # 打开本地工作台 http://127.0.0.1:8000
```

也可以在 Python 里用：

```python
from slideforge import render

render(open("demo.md", encoding="utf-8").read(), "demo.pptx", filename="demo.md", theme="thesis")
```

## Markdown 怎么写

### 文件结构

```markdown
---
title: 检索增强生成（RAG）
subtitle: 从检索到生成的工程实践
author: 张三 · 算法团队
date: 2026 年 12 月
theme: thesis           # 换成 midnight / paper / academic / ocean / forest
footer: RAG 技术分享      # 页脚文字，不填则用 author
cover: true              # 是否自动生成封面页（默认 true）
---

# 第一页标题

正文……

---

# 第二页标题

- 要点一
- 要点二
```

- `---` 是**分页符**（写在代码块里不会被误判）；
- 一页里的第一个 `#`/`##`/`###` 标题会被当作本页标题，更深的标题变成小标题；
- 如果整篇没有 `---`，会自动按标题分页：**哪一级算「一页」由你的文档自己决定**——最上面那级标题只有一个时，它是整份稿子的标题（生成封面，不会出现在每一页）；剩下的标题里最浅的一级就是每页的标题。所以 `#` + `###`、`#` + `##`、只写 `##`、只写 `###` 都能正确分页。
- 标题有两级时（`##` 章节 + `###` 小节），小节页的标题会带上章节：`### 1. 下载` 写在 `## 3. 具体安装过程` 下面，这一页的标题就是「3. 具体安装过程 | 1. 下载」，章节名用浅灰细体，一眼看出属于哪一部分。

### 指定版式

在页内任意位置写注释即可覆盖自动推断：

```markdown
<!-- layout: code -->
<!-- layout: section -->
<!-- layout: two-column -->   <!-- 也可写 columns -->
```

完整清单：`cover` `section` `bullets` `code` `table` `image` `image-right` `quote` `math` `columns` `end`。

不写也可以，渲染器会根据内容猜：只有代码块 → `code`，只有表格 → `table`，只有一张图 → `image`，图片+文字 → `image-right`，其余按要点流式排版。

### 章节页与小标签

用 `---` 分页时，`#` 是页面标题，`##` 是章节页（单独一页，大字）。

标题上方**默认没有**那行章节小字：它只是把这一节的标题又重复一遍，看起来像装饰。确实需要在标题上方放一行小标签时，写一行指令：

```markdown
<!-- kicker: 实验设置 3.2 -->
```

标签对纯英文会自动转大写并加字距（`METHOD`），中文保持原样。只有主题里开着 `kicker`（`thesis` 论文白默认开着）才会画出来，换主题后自动不显示。

想让这一页的标题带上所属章节（`章节 | 页`，章节名浅灰细体），写 `<!-- crumb: 章节名 -->`：

```markdown
<!-- crumb: 3. 具体安装过程 -->
# 1. 下载
```

标题就是「3. 具体安装过程 | 1. 下载」。按标题分页的稿子（`##` 章节 + `###` 小节）会自动加，不用手写；Word 的标题 1/2、LaTeX 的 section/subsection 也一样。

### 分栏、备注、背景

```markdown
# 两栏布局

左边的内容（要点、段落都行）

<!-- col -->

$$
\min_{w}\ \|Xw-y\|_2^2 + \lambda\|w\|_1
$$

<!-- notes: 这一段放进 PPT 的演讲者备注里 -->
<!-- bg: #0B1220 -->
```

### 公式

```markdown
行内：损失函数 $L(\theta) = -\sum_i \log p(y_i|x_i)$ 越小越好。

$$
\begin{aligned}
\nabla_\theta L &= \frac{1}{N}\sum_{i=1}^{N}\nabla_\theta \ell(x_i,y_i;\theta) \\
\theta &\leftarrow \theta - \eta \nabla_\theta L
\end{aligned}
$$

$$
A=\begin{pmatrix} a & b \\ c & d \end{pmatrix},\quad
f(x)=\begin{cases} x^2 & x>0 \\ -x & x\le 0 \end{cases}
$$
```

- 默认用 **matplotlib mathtext**（无需装 TeX，覆盖绝大多数常用语法）；
- 检测到本机有 `latex` + `dvipng` 时自动改用真 LaTeX（`--math-engine latex` 可强制）；
- `\text{中文}` 会自动切到中文字体渲染，做了常见宏的等价替换（`\le`→`\leq`、`\dfrac`→`\frac`、`\mathbb{R}`→`\mathbf{R}` 等）。

### 代码

````markdown
```python
def build_deck(source: str, theme: str = "thesis"):
    deck = parse_markdown(source)
    return render(deck, theme=theme)
```
````

### 表格

```markdown
<!-- caption: 各输入格式的支持情况 -->

| 输入格式 | 支持情况 | 备注 |
| --- | --- | --- |
| Markdown | ✅ | 支持 frontmatter、公式、代码 |
| JSON | ✅ | 结构化，适合程序生成 |
```

- `<!-- caption: … -->` 写在表格**前一行**，会成为表题，并自动编号为「表 1」「表 2」；
- 论文白主题下表格渲染成**三线表**：顶线、表头下线、底线，没有竖线与底纹；纯数字列自动右对齐；
- JSON 里也可以直接给 `table.caption`。

### 不是按幻灯片写的内容

博客、笔记、论文草稿通常没有分页。直接丢进来也能看，规则是这样：

- 有 `---` 就按 `---` 分页；
- 没有 `---` 时按标题分页，层级由文档自己决定：
  - 顶格只有一个 `#`：它是**封面标题**，正文里不会再出现；
  - 剩下的标题里最浅的一级 = 每页的标题，比它深一级 = 页内小标题；
  - 所以「`#` 总标题 + 一堆 `###` 小节」这种随手写的笔记，出来就是「封面 + 每个小节一页」；
- 一页写太多时**自动往下拆**：续页沿用本节标题（不会变成「标题（续）」），翻到代码页、长文页也知道自己在哪一节，不会压缩到文字重叠，也不会丢图；
- 图多时**一页一张**：之后的图另起一页，跟随在它前面的说明文字；
- 太宽的截图（宽高比 > 3.2，比如裁出来的一行表格、一条工具栏）会改成通栏，文字放到图下面。

[`examples/blog-post.md`](../examples/blog-post.md) 就是一篇照博客写的原文：28 行、7 张截图、一个 `---` 都没有。原样 `slideforge build` 出来是 11 页——封面一页，每个小节一页，截图各自独占一页并带上「图 n」编号，写满的地方往后拆页，不需要为它改一个字。

![一篇博客原文生成的 11 页中的 4 页](blog-post.png)

不想要自动拆分可以关掉：

```markdown
---
paginate: false     # 严格按 --- 分页，内容多了交给自适应压缩
split: h2           # 只在 ## 处分页，### 保持为页内小标题
---
```

### 图片

```markdown
<!-- caption: 图 1 是自动编号，不写这一行也会用下面的说明文字 -->

![不同方案的召回率对比](assets/benchmark.png)
```

- 相对路径按**源文件所在目录**解析；也可以写 `https://…`（可用 `SLIDEFORGE_ALLOW_REMOTE=0` 关闭）或 `data:image/...`；
- 在 Web 工作台里把图片和 `.md` 一起拖进去即可：上传会保留子目录（`assets/benchmark.png` 还是原来的位置），整目录拖进来丢了上层目录时，也会按文件名自动补到对应路径；
- `![说明](src)` 里的说明就是图注；论文白主题会自动加上「图 1」这样的编号（自己写了编号就不重复加）；
- 找不到图片时会插入一个占位框并给出警告，不会报错退出；导出完成时工作台会把第一条警告显示在提示条里；
- WebP / AVIF / SVG 这类 python-pptx 不能直接嵌入的格式，会先转成 PNG 再放进 pptx。

---

## LaTeX 输入

`.tex` 可以直接拖进工作台，也可以 `slideforge build talk.tex`。beamer 和 article 两种写法都支持：内部先把 LaTeX 翻译成同一套 Markdown 方言，再走原有的渲染管线，所以主题、三线表、图注编号、公式编号、实时预览完全一致。

```bash
slideforge demo --format tex -o demo.tex            # 一份 beamer 示例
slideforge build examples/gnn-talk.tex --style paper # 14 页组会报告
```

| LaTeX 写法 | 变成什么 |
| --- | --- |
| `\section{}`、`\begin{frame}` | beamer：一个 frame 一页，section 单独成章节页；article：section / subsection 各成一页，过长自动拆页并沿用同一标题 |
| `itemize` / `enumerate` / `description` | 项目符号 / 编号列表 / `**术语**：解释`，支持嵌套 |
| `\textbf` `\emph` `\texttt` `\href` `\cite` `\ref` `\eqref` | 加粗、斜体、行内代码、链接、`[key]`、图表与公式编号（「图 1」「式 (2)」） |
| `equation` / `align` / `\[...\]` / `$...$` | 独立公式（自动编号）、对齐多行、行内公式 |
| `tabular` + `\toprule`/`\midrule`/`\bottomrule` | 三线表，`\caption` 变成表注，数字列右对齐 |
| `figure` + `\includegraphics` | 图片 + 图注，`\ref` 指向的编号会自动对上 |
| `lstlisting` / `minted` / `verbatim` | 代码块（按语言高亮），`caption=` 变成代码注 |
| `theorem` / `lemma` / `proof` … | 引用块 + 自动编号的「定理 1（名称）」 |
| `columns` / `column` | 两栏布局 |
| `block` / `alertblock` | 小标题 + 正文 |
| `\note{}`、`notes` 环境 | 演讲者备注 |
| `\input{}` / `\include{}` | 递归展开同目录子文件（找不到会提示） |

`\pause`、`\only<2>{…}`、`\item<1->` 这类 overlay 语法会被展开成静态内容；`\titlepage` 的 frame 会合并到封面，避免重复。

**不支持**的部分会明确警告而不是静默出错：TikZ / pgfplots 图形、PDF 格式的插图（先导出为 PNG）、宏包自己画的特殊排版。警告会出现在命令行输出、工作台提示和 `X-Warnings` 响应头里。

即使文件名是 `.md`，只要内容里有 `\documentclass`、`\begin{frame}` 之类的特征，也会自动按 LaTeX 解析——直接粘贴一段 `.tex` 到编辑器里就能看到效果。

## Word 输入

把 `.docx` 直接交给 SlideForge，它会先转成 Markdown 再排成幻灯片——所以你在工作台里看到的是一份**可继续编辑的稿子**，而不是黑盒结果。

```bash
slideforge build 报告.docx                  # -> 报告.pptx
slideforge build 报告.docx --style dark
slideforge parse 报告.docx -o 报告.json      # 看看它转成了什么
```

转换规则：

| Word | 变成 |
| --- | --- |
| Title / Subtitle（或「标题」「副标题」样式） | 封面（frontmatter 的 title / subtitle / author） |
| 标题 1 / 标题 2 / 标题 3（含 `outlineLvl`） | 章节页 / 页面标题 / 页内小标题 |
| 项目符号、编号列表（含缩进层级） | `-` / `1.`，层级按 `ilvl` 折算 |
| 加粗 / 斜体 / 删除线 / 等宽字体 / 超链接 | `**` / `*` / `~~` / 反引号 / `[文字](链接)` |
| 内嵌图片 | `![](…)`，题注（Caption 样式）自动变成 `<!-- caption: … -->` |
| 表格 | 三线表（首个非空行当表头，合并单元格按上格填） |
| 引用样式 | 引用块 |
| `w:br type="page"` | 忽略（标题本来就分页） |

几点说明：

- 只有一种标题级别时，每个标题各成一页；同时有「标题 1 + 标题 2」时，标题 1 变成章节页、标题 2 变成内容页，并把章节名放在标题上方的小标签里。
- 章节页上如果还跟着一段不长的引言，会排成章节页的副文案；太长就退回普通页面，避免被截断。
- 插图在本地（CLI）会抽到 `报告-media/` 目录并按路径引用；在工作台里则以 data URI 内联，不落盘。单图超过 2.5 MB、总量超过 12 MB 会跳过并提示。
- **公式**是 Word 私有的 OMML 格式，目前按纯文本导入并给出警告；需要公式就改写为 `$…$`。
- 旧版 `.doc`（Word 97-2003）不支持，请在 Word 里「另存为 .docx」。
- 不做的：页眉页脚、批注、修订痕迹、SmartArt、图表对象、文本框里的复杂排版。

---

## 内容太长怎么办

一页 16:9 大约放得下两百多字。一份报告直接丢进来，一页常常塞不下六百字。两条路：

**让它自动分页（默认）**：内容超出一页就接着往下排，续页沿用本节标题，不会把字压在一起。

**先精简再排（可选，默认关闭）**：把过长的段落改写成要点，再生成。不开就不会把稿子发给任何模型服务。

工作台：点右上角「精简长文」，勾上「生成 PPTX 时先自动精简」，之后点「生成 PPTX」会先精简再生成；也可以先点「精简长文」看效果、不满意就撤销。第一次要在弹层里填一次 API Key（只存在本机浏览器），结果直接替换编辑器里的稿子，状态栏旁的「撤销压缩」能还原。

命令行：

```bash
slideforge condense 稿件.md                # -> 稿件.short.md
slideforge condense 报告.docx -o 报告.md    # Word 先转 Markdown 再压缩
slideforge build 稿件.md --condense        # 只影响这次生成，不动源文件
```

默认用智谱的 `glm-4.7-flash`，目前免费，在 [open.bigmodel.cn](https://open.bigmodel.cn) 注册后创建 Key。也可以放进环境变量：

```bash
export SLIDEFORGE_LLM_KEY=...
export SLIDEFORGE_LLM_BASE=https://open.bigmodel.cn/api/paas/v4   # 可换
export SLIDEFORGE_LLM_MODEL=glm-4.7-flash                         # 可换
```

任何 OpenAI 兼容服务都能接，比如本机 Ollama：

```bash
slideforge condense 稿件.md --base-url http://127.0.0.1:11434/v1 --model qwen3:8b
```

规则：

- 只改「超过 `--max-chars`（默认 120）字的普通段落」，每段改成 2–4 条要点；
- 代码块、表格、图片、公式、引用、已有的列表一律不动，frontmatter 也不动；
- 没配 Key 时会明确提示，不会静默失败；
- 模型返回的内容只当作文字替换，不会改动文档结构。

---

## JSON / YAML 输入

适合「用脚本批量生成 PPT」的场景：

```json
{
  "meta": { "title": "季度业务复盘", "author": "增长团队", "theme": "ocean" },
  "slides": [
    { "layout": "section", "title": "关键结论" },
    {
      "layout": "bullets",
      "title": "三件事",
      "bullets": ["获客成本下降 18%", { "text": "留存未同步改善", "level": 1 }],
      "notes": "开场先给结论"
    },
    { "layout": "code", "title": "口径", "code": { "lang": "sql", "code": "SELECT 1" } },
    { "layout": "table", "title": "分渠道", "table": { "header": ["渠道"], "rows": [["自然搜索"]] } },
    { "layout": "math", "title": "LTV/CAC", "math": "\\frac{LTV}{CAC} \\ge 3" },
    { "layout": "columns", "title": "下一步", "columns": [["左侧"], [{ "bullets": ["右侧"] }]] }
  ]
}
```

每页支持的简写字段：`title`、`subtitle`、`paragraph`/`text`、`bullets`、`steps`（有序）、`code`、`table`、`image`、`math`、`quote`、`columns`、`blocks`/`content`（数组，按顺序追加）、`notes`、`bg`。字符串里的 `**加粗**`、`$公式$` 一样生效。YAML 用同样的结构即可（`slideforge build deck.yaml`）。

## 风格与主题

先在两种风格里选一个：

```bash
slideforge build demo.md --style paper    # 论文白：白底、三线表、图表编号（默认）
slideforge build demo.md --style dark     # 夜幕深色：深底、冷蓝、渐变封面
```

工作台顶部同样只有这两个大卡，点一下就切换，实时预览同步变化。

| 风格 | 主题名 | 观感 | 适合 |
| --- | --- | --- | --- |
| `paper` 论文白 | `thesis` | 纯白底、深墨标题、三线表、图注编号 | 科研报告、答辩、项目评审（默认） |
| `dark` 夜幕深色 | `midnight` | 深色底 + 冷蓝强调，封面有渐变与同心圆 | 技术分享、产品发布、线上直播 |

想要别的味道，再用 `-t` 指定更细的主题：

```bash
slideforge themes                      # 列出全部主题
slideforge build demo.md -t sepia      # 暖白纸感 + 朱砂
slideforge build demo.md --accent "#FF0066" --bg "#0B1220"
```

| 主题 | 观感 | 适合 |
| --- | --- | --- |
| `sepia` 暖白 | 暖白纸感 + 朱砂，衬线字体 | 中文长文、人文类汇报 |
| `academic` 学术 | 靛蓝 + 衬线，接近论文模板 | 学位答辩 |
| `ocean` 海湾 | 浅蓝底 + 青色 | 数据分析、教学 |
| `forest` 森林 | 墨绿底 + 荧光绿 | 环保、生物、可持续 |

论文白把「期刊排版」的几件事做成了开关（其他主题保持原样）：

| 键 | `thesis` | 其他主题 | 作用 |
| --- | --- | --- | --- |
| `table_style` | `booktabs` | `banded` | 三线表（无边线、无底纹）或斑马纹表 |
| `number_captions` | `true` | `false` | 图注/表注自动编号：图 1、表 2 |
| `equation_numbers` | `true` | `false` | 独立公式右侧加 `(1)` |
| `caption_from_alt` | `true` | `false` | 把 `![说明](x.png)` 的说明当图注 |
| `caption_labels` | `{figure: 图, table: 表}` | 同左 | 编号前缀，英文可换成 `Figure`/`Table` |
| `title_top` | `0.8` | `0.62` | 标题起始位置（英寸），越小标题越靠上 |
| `body_gap` | `0.3` | `0.32` | 标题与正文的间距 |
| `title_rule` | `"half"` | `true` | 标题下的线：`"half"` 半宽、`"full"` 通栏、`true` 短色块、`false` 不要 |
| `title_rule_width` | `0.42` | `0.42` | 半宽线占版心的比例（>1 时按英寸算） |
| `title_rule_thickness` | `0.05` | `0.05` | 线的粗细（英寸） |
| `decor` | `false` | `true` | 封面/章节页是否要装饰图形与渐变 |
| `kicker` | `true` | `true` | 写了 `<!-- kicker: -->` 时是否显示标题上方的小标签 |
| `kicker_from_section` | `false` | `false` | 没写标签时是否沿用当前章节名（默认关，避免重复标题） |
| `image_border` | `true` | `false` | 图片是否加一圈细边（截图浮在白底上会散） |

自定义主题：写一个 JSON，只覆盖想改的部分，其余从 `thesis`（或 `-t` 指定的基础主题）继承。比如想把标题线换成通栏，加一行 `"title_rule": "full"` 就够了。

```json
{
  "name": "brand",
  "label": "公司蓝",
  "fonts": { "title": "Segoe UI", "body": "Segoe UI", "ea": "Microsoft YaHei", "mono": "Consolas" },
  "colors": {
    "bg": "#FFFFFF", "title": "#0B2545", "text": "#33415C",
    "accent": "#1D4ED8", "accent2": "#0EA5E9",
    "code_bg": "#0F172A", "table_header_bg": "#0B2545"
  },
  "sizes": { "title": 30, "body": 19, "code": 13 },
  "title_rule": "full", "title_rule_thickness": 0.035
}
```

```bash
slideforge build demo.md -t my-theme.json
```

## 命令行

| 命令 | 说明 |
| --- | --- |
| `slideforge build <file> [-o out.pptx] [--style paper\|dark] [-t 主题] [--accent #hex] [--bg #hex] [--footer 文本] [--no-page-numbers] [--math-engine auto\|mathtext\|latex]` | 生成 pptx |
| `slideforge parse <file> [-o ast.json]` | 只解析，输出中间 AST，方便调试或二次开发 |
| `slideforge serve [--host] [--port] [--no-open]` | 启动本地 Web 工作台 |
| `slideforge themes` | 列出内置主题 |
| `slideforge demo [-o demo.md] [--format md\|tex]` | 导出示例（Markdown 或 beamer） |

也可用 `python -m slideforge …`。

### HTTP 接口

工作台本身是 FastAPI 应用，也可以直接调：

- `POST /api/preview` → `{content, filename, theme}` 返回 AST + 主题（用于实时预览）
- `POST /api/convert` → multipart（`files` 可多个、`content`、`filename`、`theme`）返回 `.pptx`；
  响应头里 `X-Slide-Count` 是页数、`X-Warnings` 是 URL 编码的警告（缺图、公式降级等），
  文件名同时给 ASCII 兜底和 RFC 5987 编码，中文名不会乱码
- `GET /api/themes` → 全部主题 + 两个风格预设 `styles`（`paper` / `dark`）
- `GET /api/sample[?format=tex]`、`GET /api/health`，`/api/docs` 是自动生成的 Swagger

## 项目结构

```
slideforge/
├─ slideforge/
│  ├─ parser.py      Markdown/JSON → 幻灯片 AST（分页、frontmatter、公式占位、版式推断）
│  ├─ latex.py       LaTeX（beamer/article）→ 同一套 Markdown 方言
│  ├─ docx.py        Word（.docx）→ 同一套 Markdown 方言（直接读 OOXML，不依赖 python-docx）
│  ├─ builder.py     AST → pptx（11 种版式、自适应排版、页脚页码）
│  ├─ pptx_kit.py    python-pptx 的补丁层（项目符号、边框、圆角、渐变、图片适配）
│  ├─ mathrender.py  LaTeX → 透明 PNG（mathtext / latex，矩阵与多行合成）
│  ├─ metrics.py     用真实字体文件量文字宽度，估算换行与高度
│  ├─ highlight.py   轻量语法高亮
│  ├─ assets.py      图片解析（本地/远程/data URI/占位图）
│  ├─ themes.py      内置主题与主题合并
│  ├─ server.py      FastAPI 工作台
│  ├─ cli.py         命令行
│  └─ web/           前端（原生 HTML/CSS/JS，KaTeX + highlight.js 走 CDN）
├─ examples/         paper.md / gnn-talk.tex（同一份科研报告）/ blog-post.md（博客原文）/ demo.md / demo.json / 配图
├─ packaging/        PyInstaller 入口与 spec（打单文件免安装版）
├─ launch.py         start.bat / start.command 调用的引导脚本
├─ README.md         一页版：这是什么 + 下载 → 双击 → 拖文件 → 导出
├─ docs/GUIDE.md     详细文档（本文件）
├─ docs/             README 用的截图（由 tools/pptx_preview.py 与浏览器截取）、docs/badges/ 本地徽章
├─ tools/            pptx_preview.py：把 pptx 近似渲染成 PNG；make_badges.py：生成 README 顶部徽章
└─ tests/            pytest
```

## 已知限制

- **字体**：pptx 只记录字体名，渲染效果取决于打开它的机器。内置主题用 Segoe UI / Georgia + 微软雅黑，跨平台会做替换；想完全一致就把字体换成两端都装了的。
- **公式**：mathtext 不支持 `\begin{array}`、`\overbrace` 等少数写法，会退化成本文渲染并在控制台提示；装了 TeX 后走 `latex` 引擎就没这个问题。公式在 pptx 里是图片，不可编辑（这是 OMML 之外的通病）。
- **emoji**：会随系统字体渲染，部分环境是黑白或方框。
- **自动排版是估算**：程序用真实字体度量换行，但 PowerPoint 的断行/字距不可能 100% 复刻。文字量特别大的页面建议手动拆页——`slideforge build` 会提示「内容偏多」。
- **预览与导出**：两者共用同一份分页结果，页数一致；个别版式细节（超宽截图满宽、代码块前后的文字位置）以导出的 pptx 为准。
- **LaTeX**：只做了「讲稿/论文 → 幻灯片」需要的子集，不是完整的 TeX 引擎。TikZ、`pgfplots`、PDF 插图、自定义宏包的特殊排版无法还原；未知命令会尽量保留文字内容并给出警告。`align` 的对齐点（`&`）在 mathtext 引擎下会被忽略，装了 TeX 后由 `latex` 引擎负责对齐。
- **远程图片**：默认允许下载（12 MB 上限、12 秒超时）。如果要把它部署成公网服务，请设置 `SLIDEFORGE_ALLOW_REMOTE=0`，避免 SSRF。

## 参与贡献

欢迎 issue 和 PR。报 bug 请附上能复现问题的最小输入——一段 Markdown 或 `.tex` 就够了，不需要整份稿子。开发环境、目录约定和 PR 自检清单见 [CONTRIBUTING.md](../CONTRIBUTING.md)。

```bash
python -m venv .venv && source .venv/bin/activate       # Windows: .venv\Scripts\activate
pip install -e ".[web,dev]"
pytest -q
python tools/pptx_preview.py out.pptx -o previews       # 把产物渲染成 PNG 检查版面
```

约定：新增版式请在 `parser.LAYOUTS`、`builder._layout_*` 和前端 `renderSlide` 三处同步；改动了缓存格式请递增 `mathrender._CACHE_VERSION`。版本变化见 [CHANGELOG.md](../CHANGELOG.md)。

## Roadmap

- [ ] 图表语法（从表格数据直接生成柱状/折线图）
- [ ] 单页内更细的排版指令（对齐、局部字号）
- [ ] `--watch` 模式与模板（母版）支持
- [ ] 导出 PDF / 长图

## English

**SlideForge turns Markdown, LaTeX (beamer/article), JSON or YAML into a real, editable PowerPoint deck.** It parses your document into a slide AST, then renders it twice: once to a native `.pptx` with python-pptx, once to a live browser preview. LaTeX (inline & display, matrices, cases, aligned blocks, even Chinese labels), syntax-highlighted code, tables, images and two-column layouts are all supported.

**Get started — no Python required.** Grab the standalone app from [Releases](https://github.com/jingling000/slideforge/releases) (`SlideForge-windows-x64.exe`, `SlideForge-macos-arm64`, `SlideForge-linux-x64`), double-click it, and your browser opens a local workbench: drag a `.md` in, watch the 16:9 preview, hit "生成 PPTX" to download. On Windows, SmartScreen may ask once — "More info" → "Run anyway".

Other ways in: double-click `start.bat` (`start.command` on macOS) inside the repo to bootstrap a venv and open the same workbench, or install from source:

```bash
pip install -e ".[web]"
slideforge demo -o demo.md && slideforge build demo.md   # -> demo.pptx
slideforge build examples/gnn-talk.tex --style paper      # LaTeX / beamer input
slideforge serve                                          # workbench on :8000
```

Pick a look with `--style`: **`paper`** is a quiet white research layout — booktabs tables, auto-numbered figures and tables (图 1 / 表 1), equation numbers, a small section label above every title — while **`dark`** is a deep-navy deck with a gradient cover, built for tech talks. Four more themes and JSON theme files are included.

You do not have to write for slides: `examples/blog-post.md` is a plain blog post with no page breaks and seven screenshots, and `slideforge build examples/blog-post.md` still yields a 10-slide deck (one screenshot per page, captions numbered, long sections continued on a new page).

MIT licensed. Contributions welcome.

## License

[MIT](../LICENSE)
