# tex2word 本地环境（工作目录/venv/缓存/临时文件都在 E 盘）

## 我们用自己改过的版本（本地 fork）

源码克隆并改造于 `E:\tex2word\upstream\tex2word`，以 editable 方式安装进
`E:\tex2word\.venv`（`uv pip install -e ...`）。主要补丁如下（fork 提交从
`c41c7ad` 起，后续还有 `899c86c`、`92b47f8`、`dfa70b8`，以及 `9b8d867`、
`0bf1346`、`eb8448d`）：

| 补丁 | 解决的问题 |
| --- | --- |
| 表格列宽 | 原先 `gridCol` 无宽度、`w:tblW=auto`，Word 自动布局把 tabularx 多列表压成竖排；现在写入 twips 列宽，`p{}` 原样、X/L/C/R 分摊剩余、l/c/r 按内容自然宽，`w:tblLayout=fixed`，`w:tblW` 置于正确 schema 顺序 |
| booktabs → 三线表 | `booktabs` 标志原先解析了但输出仍全框线；现在无竖线/内部横线，顶/底线 |
| titlesec 标题 | `\titleformat` 字号 → `w:sz`；`\titlespacing` → `w:spacing before/after` |
| 页面几何 | `a4paper` + `geometry` 包 → `w:pgSz`/`w:pgMar`（原本一律 US Letter 1in）；参考文档仍优先 |
| ctex + TikZ | standalone 过滤器原只保 `fontspec/xeCJK`，`\setCJKmainfont` 会变成未定义命令；加入 `ctex` |
| 图片物理尺寸 | TikZ 渲染 **600dpi**、PDF/EPS 图 **600dpi** 后按 96dpi 自然尺寸放入，不放大、可下采样，更清晰 |
| 矢量图（仅 TikZ） | `--vector-figures` 给 TikZ 图嵌入 SVG 矢量 + 600dpi PNG 后备；`\includegraphics{*.pdf}` 不转 SVG，仍按 600dpi 栅格化成 PNG |

后续 fork 提交补充：表格字号/列宽/行距与题注加粗间隔（`899c86c`、`92b47f8`）、
手写 `thebibliography` 的编号与悬挂缩进（`dfa70b8`）；本轮修复（`9b8d867`、
`0bf1346`、`eb8448d`）包括 ctex
字体命令不泄漏、ctex 类的 TikZ 独立编译、`\par`/`\hangindent` 预处理（不碰
verbatim / `\verb`）、`zh_docx.py` 的 `w:pPr` 顺序规范化、智能标题去编号、
参考文献悬挂缩进（保留已有数字文献缩进）、单 run 题注只加粗标签、标签汉化限制在
标题/题注/整段标签并覆盖页眉页脚、表格超宽取整与超高行不加 `cantSplit`、`build_zh.cmd`
用 `.tmp` 唯一临时文件、`convert_file` 支持 GBK/GB18030/UTF-8 BOM/UTF-16 输入，
以及修复 `\renewcommand{\figurename|\tablename|\refname}` 因宏展开丢失而不生效。
后续审计补修：ctex 类（无显式字体命令 / 带 fontset 选项）的 TikZ 独立编译，
编号列表不再套正文首行缩进，`--cn` 识别 "1 Introduction" 这类纯数字前缀标题，
`tblPr`/`tcPr`/`trPr`/`rPr` 子元素顺序规范化，无框线布局表不被改成三线表，
多节文档每个 `sectPr` 都补默认页脚（含仅有首页页脚的节）。

测试：上游全量最近一次为 `1014 passed, 12 skipped` + 1 个已知 Windows fork
失败（`test_synth_probes.py::test_probes_match_baseline`，与改动无关）。
本地回归用例在 `upstream/tex2word/tests/test_ctex_paper_fixes.py`、
`upstream/tex2word/tests/test_local_fork_regressions.py` 与 `tests/test_zh_docx.py`。
根项目 `pytest tests`：`19 passed`。

此外 `E:\tex2word\tools\zh_docx.py` 做中文排版后处理（题注汉化、去掉重复标题编号、
首行缩进、页脚页码、五号字/1.25 行距、题目居中、三线表、列宽），因为这些不是上游的 LaTeX 语义。

## 环境

| 项 | 值 |
| --- | --- |
| 解释器 | CPython 3.12.14（uv 管理的独立解释器，未改动系统 Python） |
| 虚拟环境 | `E:\tex2word\.venv` |
| 包 | `tex2word[pdf,mathml,csl]` + lxml / pylatexenc / pypdfium2 / pillow / latex2mathml / citeproc-py |
| TeX | 复用本机 `D:\MiKTeX\miktex\bin\x64\`（TikZ 出图靠它） |
| 缓存 / 临时 | `E:\tex2word\.cache`、`E:\tex2word\.tmp`（两个 `.cmd` 会自动创建 `.tmp`，避免回落到 C 盘系统临时目录） |

系统里的 Python 3.9（C 盘）和 3.11（`D:\Python311`）都低于要求的 3.12，
所以用 uv 已有的 3.12.14 建了独立 venv。Python/uv/临时文件都在 E 盘；
唯一例外是 MiKTeX 自己的用户缓存/配置（如 `C:\Users\l\AppData\Local\MiKTeX`），
由 TeX 发行版管理，不在本包装脚本控制范围内。

## 日常用法

```bat
:: 原版转换
E:\tex2word\tex2word.cmd convert paper.tex -o paper.docx

:: 中文一键版（题注汉化 + 三线表 + 首行缩进 + 页码 + 题目居中）
E:\tex2word\build_zh.cmd paper.tex paper.docx

:: 单独跑后处理
E:\tex2word\.venv\Scripts\python.exe tools\zh_docx.py in.docx -o out.docx --cn
```

转换后**在 Word 里 Ctrl+A 再按 F9**，目录、公式编号、图表编号与引用才会从占位值刷新成真值。

## 目录

- `tex2word.cmd` —— CLI 封装，自动把 TMP/TEMP/UV 缓存指向 E 盘
- `build_zh.cmd` —— 转换 + 中文后处理一条龙
- `tools\zh_docx.py` —— 中文后处理脚本（见上）
- `samples\` —— 自测样例
- `upstream\tex2word` —— 我们改过的 tex2word 源码（可 `git diff 6c46747` 查看改动）
- 实测产物：`E:\Task\数字媒介中的大学生恋爱与亲密关系认知、体验和实践\output\`

## zh_docx.py 开关

| 开关 | 作用 |
| --- | --- |
| 默认 | `Figure/Table/Contents/References` → `图/表/目录/参考文献` |
| `--caption-space` | 题注 `图 1: 说明` → `图 1 说明` |
| `--strip-heading-numbers` | 去掉 Word 自动标题编号（显式开关：无条件去掉）；`--cn` 下只对标题文字本身自带“一、”“1.2”等编号的标题去重，正常带自动编号的 `\section` 不受影响 |
| `--indent-chars N` | 正文首行缩进 N 字符（`firstLineChars`，默认 2） |
| `--three-line` | booktabs 表格 → 三线表 |
| `--fit-tables` | 表格按版心宽度 + 各列文字量分配列宽 |
| `--page-numbers` | 页脚居中 PAGE 域页码 |
| `--center-title` / `--title-size` | 题目居中放大 |
| `--body-size` / `--line-spacing` | 五号 10.5pt / 行距 1.25 |
| `--cn` | 以上组合（国内论文常用版式） |
