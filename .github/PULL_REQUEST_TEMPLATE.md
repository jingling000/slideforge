## 做了什么

<!-- 一句话说明这个 PR 的目标 -->

## 为什么

<!-- 解决的 issue 编号，或动机。版面相关请附改前 / 改后截图 -->

## 自检

- [ ] `pytest -q` 通过
- [ ] `ruff check slideforge tests` 没有新增问题
- [ ] 新增版式已同步 `parser.LAYOUTS`、`builder._layout_*`、前端 `renderSlide` 三处
- [ ] 排版改动已用 `tools/pptx_preview.py` 渲染检查过实际产物
- [ ] 新增语法有对应测试
- [ ] 未提交 `.pptx`、预览图、`.venv` 等产物
