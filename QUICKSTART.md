# SlideForge · 一页上手

**把 Markdown 或 LaTeX 变成可编辑的 PPTX。**

写一份 `.md`——标题、要点、代码、公式、表格、截图——SlideForge 把它排成 16:9 的 PowerPoint：每段文字都是文本框（不是截图），公式、代码高亮、三线表、图注编号都排好，打开就能讲，也能继续改。

![论文白与夜幕深色两种风格](docs/preview.png)

## 用（不需要 Python）

1. **下载**：打开 [Releases](https://github.com/jingling000/slideforge/releases)，选对应系统的文件
   —— Windows `SlideForge-windows-x64.exe`，macOS `SlideForge-macos-arm64`，Linux `SlideForge-linux-x64`。
2. **双击**：等几秒，浏览器自动打开工作台。
   Windows 若弹 SmartScreen（未做代码签名），点「更多信息」→「仍要运行」。
3. **出片**：把 `.md` 拖进左边（图片一起拖），右边看实时预览，右上角点「生成 PPTX」。

不用装 Python，不用联网装依赖，关掉窗口就退出。

## 或者用命令行

```bash
pip install -e ".[web]"                 # 需要 Python 3.9+
slideforge build 稿件.md                 # -> 稿件.pptx，论文白风格
slideforge build 稿件.md --style dark    # 夜幕深色，适合技术分享
```

## 稿子怎么写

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

- `---` 是分页符；整篇没写 `---` 就按标题自动分页，博客原文也能直接丢进来；
- 代码用三反引号围栏（可标语言名，会自动高亮），表格用 `|`，图片用 `![说明](a.png)`（相对路径按源文件所在目录解析）。

完整的写法、主题、LaTeX 输入、工作台与 HTTP 接口见 [README.md](README.md)。
