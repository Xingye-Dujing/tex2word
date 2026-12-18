# tex2word 用户指南（本地改进版）

把 LaTeX 论文/报告转成**可编辑 Word（.docx）**，尽量对齐 xelatex 编译出的 PDF 版式。
本地改进版源码在 `upstream\tex2word`（已提交），安装在 `.venv`，**不碰系统 Python**；
Python/uv/临时文件都在 E 盘（MiKTeX 自己的用户缓存/配置可能位于
`C:\Users\<用户>\AppData\Local\MiKTeX`，由 TeX 发行版管理）。

---

## 1. 快速开始

### 中文一键版（推荐）

```bat
E:\tex2word\build_zh.cmd 你的论文.tex 你的论文.docx
```

自动完成：LaTeX → Word → 中文后处理。
**矢量图**、**三线表**、**题注汉化**、首行缩进、五号字/1.25 行距、题目居中、页脚页码都已开启。

### 原版转换

```bat
E:\tex2word\tex2word.cmd convert 你的论文.tex -o 输出.docx
```

`tex2word.cmd` 是 tex2word CLI 的封装，自动把 `TMP/TEMP`、uv 缓存指到 E 盘。

### 打开后先做这一步

打开 `.docx` 后 **Ctrl+A → F9**（Word）刷新字段：
目录、公式编号、图表编号、交叉引用、页码、参考文献链接才显示真值（生成时写的是可用占位 + 缓存值）。

---

## 2. 前提条件（本机已满足，无需重装）

| 项 | 说明 |
| --- | --- |
| 运行环境 | `E:\tex2word\.venv`（CPython 3.12.14 + `tex2word[pdf,mathml,csl]` + lxml 等），已 editable 装本地 fork |
| **我们改过的版本** | `E:\tex2word\upstream\tex2word`，不是 PyPI 原版；升级上游后需重新应用补丁（见 `README.md`） |
| TeX（仅 TikZ/矢量图需要） | 复用本机 `D:\MiKTeX\miktex\bin\x64`（`xelatex` 等）；**没有 TeX 也能转换**，只是 TikZ 图退化为占位 |
| `pdftocairo`（矢量 SVG 需要） | MiKTeX 自带（`pdftocairo.exe`）；没有则 `--vector-figures` 自动只留 PNG |
| **C 盘零写入（Python 侧）** | 所有 Python 缓存/临时在 `E:\tex2word\.cache`、`.tmp`（`.cmd` 自动创建 `.tmp`）；产物请输出到 E/D/F 盘。MiKTeX 自身用户缓存在 C 盘用户目录，不受本工具控制 |

---

## 3. 常用命令

```bat
:: 中文一键版
E:\tex2word\build_zh.cmd paper.tex paper.docx

:: 原版 + 常用开关
E:\tex2word\tex2word.cmd convert paper.tex -o paper.docx ^
    --vector-figures ^                     :: 矢量 SVG + PNG 双嵌入
    --number-by-section ^                  :: 图/表/公式按节编号 N.M
    --reference-doc 模板.docx ^            :: 套用学校/期刊 Word 模板样式与页面
    --report report.json ^                 :: 输出转换报告
    --citations zotero ^                   :: 可编辑 Zotero 引用（默认静态文本）
    --csl style.csl ^                      :: 真实 CSL 引用样式

:: 仅中文后处理
E:\tex2word\.venv\Scripts\python.exe E:\tex2word\tools\zh_docx.py in.docx -o out.docx --cn
```

---

## 4. 本地改进了什么（对比 PyPI tex2word 1.2.0）

**排版对齐 PDF（本地补丁）**
- 页面：`a4paper` + `geometry` → `w:pgSz/w:pgMar`（原一律 US Letter 1in）；
- 标题：`titlesec \titleformat` 字号 → `w:sz`；`\titlespacing` → `w:spacing`；
- 正文：五号 10.5pt、1.25 行距、首行缩进 2 字符、仿宋 `FangSong`；
- 表格：**真实列宽**（`p{}` 原样、tabularx **X/L/C/R 分摊**、l/c/r 自然宽、`fixed` 布局、版心宽）；
  **booktabs → 三线表**；表格字号/列宽/单倍行距与题注标签加粗、1em 间隔（`899c86c`、`92b47f8`）；
- 题注：`\captionsetup[figure|table]{name=..,labelsep=quad}`；`\renewcommand{\figurename|\tablename|\refname}`；中文 `图 N 说明`；
- 参考文献：**`thebibliography` 手写列表不再丢失**；`\renewcommand{\refname}{参考文献}`；
  数字编号条目 `[1]..[n]` + 悬挂缩进（`dfa70b8`）；`zh_docx` 的中文 `参考文献` 段（无既有左/悬挂缩进时）套 2 字符悬挂缩进；
- **ctex 文档的 TikZ 编译**不再失败；类提供（未显式 `\usepackage{ctex}`）字体设置也会自动补
  `ctex[fontset=none]`；`\CJKfamily`/`\zihao` 等字体命令不再作为文字漏进正文。

**图片**
- 栅格兜底 **600dpi** + 物理尺寸（不放大、可下采样）；
- **矢量嵌入 `--vector-figures`（仅 TikZ）**：TikZ 图编译出的裁剪 PDF → `pdftocairo -svg` → **SVG**，OOXML `asvg:svgBlip`，**保留 PNG 后备**；
  `\includegraphics{*.pdf}` 的 PDF 图不走 SVG，仍按 600dpi 栅格化为 PNG 嵌入；

**中文后处理 `tools\zh_docx.py`（`--cn`）**
题注汉化、去重复标题编号（只对标题自带“一、/1.2”等编号的标题去重，保留正常自动编号）、首行缩进、页脚页码、五号/1.25、题目居中、三线表、列宽；输出再做 `validate_docx` 校验。

详细清单见 `README.md`；源码改动 `git -C upstream\tex2word log`。

---

## 5. 文件夹结构

```
E:\tex2word\
├─ USER-GUIDE.md          ← 本指南
├─ README.md              ← 环境 + 补丁清单 + 开关表
├─ build_zh.cmd           ← 中文一键版
├─ tex2word.cmd           ← 原版 CLI 封装
├─ tools\zh_docx.py       ← 中文后处理
├─ upstream\tex2word\     ← 我们改过的 tex2word 源码（已 git 提交）
├─ .venv\                 ← Python 3.12 虚拟环境（不碰系统）
├─ output\                ← 成品（两份示例）
│   ├─ 文献综述与选题报告-中文.docx
│   └─ 格式模板参考-中文.docx
├─ samples\               ← 自测样例源（zhongwen.tex / caption-test.tex / refs.bib）
├─ .cache\                ← uv 缓存（E 盘）
└─ .tmp\                  ← 临时工作目录（可随时清空）
```

示例成品在 `E:\tex2word\output\`：
- `文献综述与选题报告-中文.docx`（源 `E:\Task\数字媒介...\文献综述与选题报告.tex`）
- `格式模板参考-中文.docx`（源 `E:\Task\我和547大三上作业\格式模板参考.tex`）

---

## 6. 转换后检查

- **F9 刷新**（Ctrl+A → F9）；
- `python -c "from tex2word.validate import validate_docx;print(validate_docx(open('out.docx','rb').read()))"` → `[]` 表示 OOXML schema 合法；
- `--report report.json` 看 `math_omml/math_image/math_raw` 覆盖率与 warning；
- `tex2word benchmark <dir>` 批量指标。

---

## 7. 已知限制（诚实）

- **不是像素级 1:1**。我无法看图，只做结构核对。残留：**页数略增**（细微段前/表高/图高）、`\renewcommand{\arraystretch}` 表格行距**未**传、`caption skip/labelfont` 未传、`\setcounter{secnumdepth}` 靠 `zh_docx.py` 处理、标题字号层级与 `titlesec` 不完全一致、Word vs LibreOffice 渲染/字体回退细微差异。
- **图**：矢量模式下**SVG 字形转路径**，图内文字**不可搜索/编辑**；保留 **PNG 600dpi 后备**（旧 Word 回退，不会空白）；**不回到可编辑 TikZ 源**；用户自带位图按原样嵌入、无法凭空加清晰度。**SVG 仅用于 TikZ 图**，`\includegraphics{*.pdf}` 仍只生成 600dpi PNG。本机 `pdftocairo` 无 `-emf`、Ghostscript 无 `emfwrite`，故选标准 SVG 而非 EMF。
- **引用默认静态文本**；可编辑 Zotero 需 `--citations zotero`。
- **字体**：`FangSong`/`SimSun` 需在打开机器上已安装；`F9` 前编号为占位。
- **安全**：转换**不沙箱**，LaTeX 可读本地文件/加载本地 `.sty`/`.cls`；**不要**对不可信文档直接转换。

---

## 8. 排错

| 现象 | 处理 |
| --- | --- |
| 编号/目录是占位 | Ctrl+A → **F9** |
| TikZ 图没出来 | 确认 `xelatex` 在 PATH（`D:\MiKTeX\...`）；`TEX2WORD_TIKZ_DEBUG=1` 看日志；缺 `tex2word[pdf]` 装 `pypdfium2` |
| 矢量图没效果 | 确认 `pdftocairo` 在 PATH；`--vector-figures`；Word 2016+/LibreOffice |
| `\setCJKmainfont` 未定义（TikZ） | 本地已修 `ctex`；确认用的是 `.venv` 里的 fork |
| 参考文献没出现 | 用 `thebibliography` 或 `\bibliography{x}`；本地已修手写列表 |
| 题注英文 | 用 `\captionsetup{name=图}` / `\renewcommand{\figurename}{图}`；或 `zh_docx.py` |
| 表格挤成竖排 | 本地已修列宽；老版本可 `zh_docx.py --fit-tables` |
| Python 报版本 | 用 `.venv` 里 3.12；别用系统 3.9/3.11 |

---

## 9. 我们做过的验证

- 上游测试全量最近一次 `991 passed, 12 skipped`（新增本地回归用例前）；`test_synth_probes::test_probes_match_baseline` 在 Windows `multiprocessing.fork` 失败（与改动无关）。新增用例：`upstream/tex2word/tests/test_ctex_paper_fixes.py`、`upstream/tex2word/tests/test_local_fork_regressions.py`、`tests/test_zh_docx.py`。`convert_file` 现支持 UTF-8（含 BOM）、UTF-16（带 BOM）与 GBK/GB18030 的 `.tex` 输入。
- 你两份测试文件：**0 error / 0 warning**，`validate_docx` 通过；文字相似度约 **0.96 / 0.87**（扣除图内矢量文字后）；schema-valid；**TikZ 图 SVG + PNG**；Python/临时文件零 C 盘写入。
