# SlideForge

**把 Markdown / LaTeX / Word 变成一份可编辑的 PPTX。**

写一份 `.md`——标题、要点、代码、公式、表格、截图——SlideForge 把它排成可修改的 16:9 PowerPoint。手上有 Word 报告，也可以直接把 `.docx` 拖进来。

[![CI](https://github.com/jingling000/slideforge/actions/workflows/ci.yml/badge.svg)](https://github.com/jingling000/slideforge/actions/workflows/ci.yml) [![release](docs/badges/release.svg)](https://github.com/jingling000/slideforge/releases) ![license](docs/badges/license.svg) ![python](docs/badges/python.svg) ![output](docs/badges/output.svg)

免安装版在 [Releases](https://github.com/jingling000/slideforge/releases)，解压即用。

![论文白与夜幕深色两种风格](docs/preview.png)

## 快捷安装方法

1. **下载**：打开 [Releases](https://github.com/jingling000/slideforge/releases)，选对应系统的文件
   —— Windows `SlideForge-windows-x64.exe`，macOS `SlideForge-macos-arm64`，Linux `SlideForge-linux-x64`。
2. **双击**：等几秒，浏览器自动打开工作台。
   Windows 若弹 SmartScreen（未做代码签名），点「更多信息」→「仍要运行」。
3. **出片**：把 `.md` 或 `.docx` 拖进左边（图片一起拖），右边看实时预览，右上角点「生成 PPTX」。

不用装 Python，不用联网装依赖，关掉窗口就退出。

## 或使用命令行安装

```bash
pip install -e ".[web]"                 # 需要 Python 3.9+
slideforge build 稿件.md                 # -> 稿件.pptx，论文白风格
slideforge build 报告.docx               # Word 也行，标题 1/2 自动分页
slideforge build 稿件.md --style dark    # 夜幕深色，适合技术分享
```

## 稿子怎么写

示例模板（无需严格按照该格式）：

```markdown
---
title: 组会报告
author: 小颜
---

# 第一页标题

正文，行内公式 $E = mc^2$ 这样写。

---

## 方法

# 整体框架

- 要点一
- 要点二

$$
\min_{w}\ \|Xw-y\|_2^2 + \lambda\|w\|_1
$$
```

- `---` 是分页符；整篇没写 `---` 就按标题自动分页：开头只有一个 `#` 时它是**封面标题**，不会挂在每一页上，再往下的那一级标题才是每页的题目——所以随手记的笔记（`#` 总标题 + 一堆 `###` 小节）也能直接用，博客原文同样；
- 代码用三反引号围栏（可标语言名，会自动高亮），表格用 `|`，图片用 `![说明](a.png)`（相对路径按源文件所在目录解析）。
- 拖入 `.docx` 会先转成 Markdown 放进编辑器：标题 1/2/3 变成页面与章节页，列表、加粗、图片、表格、题注都保留，导入后可以照常改。
- 文字太多不用先删：点右上角「精简长文」，勾上「生成 PPTX 时先自动精简」（默认关闭），生成时会用免费的大模型把超长段落改写成要点，结果回到编辑器里，还能接着改；也可以先点「精简长文」单独看效果。

更细的写法、主题参数、LaTeX 输入、HTTP 接口、已知限制见 [详细文档](docs/GUIDE.md)。
