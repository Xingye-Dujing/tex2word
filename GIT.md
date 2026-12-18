# Git 仓库说明（`E:\tex2word`）

> 只记当前现状，供日后查阅。

## 基本信息

| 项 | 值 |
| --- | --- |
| 仓库位置 | `E:\tex2word`（`E:\tex2word\.git`） |
| 类型 | 单一扁平仓库（flat），**非 shallow**，**非 bare** |
| 分支 | `master` |
| 远程 | **无**（`git remote -v` 为空，纯本地仓库） |
| 身份 | `user.name=tex2word-local`，`user.email=local@example.com`（**仅本仓库 local**，未改全局；提交无签名 `verified=false`） |
| 大小写 | `core.ignorecase=true`，`core.filemode=false`（Windows），`core.symlinks=false`，行尾 `core.autocrlf=true`（有效值 true；**非本仓库 local 设置**；`.cmd` 为 ASCII + LF） |
| 忽略 | 见 `.gitignore` |
| 许可 | 仓库本身无 LICENSE；子目录 `upstream/tex2word/` 为 MIT（保留其 LICENSE） |

## 子模块 / subtree

- **无 git submodule**，`.gitmodules` 不存在，无嵌套 `.git`，无 `160000` gitlink。
- `upstream/tex2word` **不是**独立仓库，只是本仓库内的一个目录。
- 但保留了完整历史：`upstream/tex2word` 是用 **`git subtree`** 从 tex2word fork 吸收进来的，我们的补丁以**真实提交**存在于同一仓库历史中。

## 目录结构

```
E:\tex2word\                         (repo root, master)
├─ .git/
├─ .gitignore
├─ GIT.md                            ← 本文件
├─ USER-GUIDE.md                     用户指南
├─ README.md                         环境 + 补丁 + 开关
├─ build_zh.cmd                      中文一键版
├─ tex2word.cmd                      原版 CLI 封装
├─ tools\zh_docx.py                  中文后处理
├─ tests\test_zh_docx.py             zh_docx 回归测试
├─ samples\caption-test.tex / refs.bib / zhongwen.tex
├─ upstream\tex2word\                tex2word 源码（subtree；MIT）
│  ├─ tests\test_ctex_paper_fixes.py        本地回归测试
│  ├─ tests\test_local_fork_regressions.py  本地回归测试
│  └─ ...（完整上游 + 我们的补丁）
│
# 以下目录存在于工作区但**不被 git 跟踪**（见 .gitignore）
├─ .venv\                            Python 3.12 虚拟环境（editable 装 upstream/tex2word）
├─ .cache\                           uv 缓存（E 盘，非 C 盘）
├─ .tmp\                             临时目录
└─ output\                           生成成品
```

## 当前 `.gitignore`

```
.venv/
__pycache__/
*.pyc
.pytest_cache/
.cache/
.tmp/
output/
```

- 内层 `upstream/tex2word/.gitignore` 仍生效（其 `.pytest_cache`、`__pycache__`、`/target` 等由内层规则处理）。
- **没有忽略 `upstream/`**。

## 跟踪文件数

- `git ls-files` → **271**。

## 当前提交历史（最近，从新到旧）

| 提交 | 说明 |
| --- | --- |
| `eb8448d` | `fix(zh_docx): harden Chinese post-processing and wrapper scripts` |
| `0bf1346` | `fix(pipeline): read GBK/UTF-16 .tex inputs and add fork regression tests` |
| `9b8d867` | `fix(core): ctex TikZ setup, font macros, and paragraph preprocessing` |
| `dfa70b8` | `fix(bib): number manual \bibitem lists and use a 2-char hanging indent` |
| `92b47f8` | `fix(tables): bold caption label and add 1em caption gap` |
| `899c86c` | `fix(tables): match PDF table typography (size, widths, row height)` |
| `de8417f` | `GIT.md: clarify autocrlf is global not local` |
| `7ce3526` | `Add GIT.md documenting current repo state` |
| `51e650e` | `Add 'upstream/tex2word/' from commit '6b31ad7...'`（**subtree 合并提交**） |
| `49bf29b` | `reset flat upstream snapshot before subtree add` |
| `bcd211a` | `Convert upstream/tex2word submodule into a single flat repo` |
| `66f5faa` | `Clean leftover comments in .gitignore` |
| `8cd783a` | `Use git submodule for upstream/tex2word fork`（历史保留，当前不生效） |
| `56a1b00` | `Initial commit: local tex2word Chinese-paper tooling` |

### 随后并入的 fork 历史（经 subtree 吸收，同一仓库）

| 提交 | 说明 |
| --- | --- |
| `6b31ad7` | `vector figure embedding: TikZ/PDF figures as SVG + PNG fallback` |
| `18d87bb` | `captions + references: captionsetup name/labelsep, renewed names, manual thebibliography` |
| `c9d2b31` | `images: render TikZ and PDF figures at 600dpi, keep physical size` |
| `c41c7ad` | `PDF fidelity for CJK docs: real table widths + booktabs, titlesec sizing, paper geometry, ctex TikZ, physical image size` |
| `6c46747` | `Release 1.2.0 ...`（tex2word 上游 base） |
| `...` | 上游全历史（`d69b577`、`edc9ee8`、`a689837` 等） |

## 常用操作

```bash
git -C E:\tex2word status
git -C E:\tex2word log --oneline -n 15
git -C E:\tex2word ls-files | Measure-Object          # 271

# 拉 fork 更新进 subtree（仍是一个仓库）：
git -C E:\tex2word subtree pull --prefix=upstream/tex2word \
    E:\tex2word-forks\tex2word.git main
```

## 离线备份

`E:\tex2word-forks\tex2word.git` 是一个**已 unshallow、含补丁的 bare 仓库**，用于离线备份；**本仓库不引用它**。

## 环境

- Python 3.12.14（uv 管理）+ `tex2word[pdf,mathml,csl]` + lxml/pylatexenc/pypdfium2/pillow/latex2mathml/citeproc-py + pytest；
- `tex2word` 以 **editable** 从 `E:\tex2word\upstream\tex2word\src` 装入 `E:\tex2word\.venv`；
- TeX：`D:\MiKTeX\miktex\bin\x64`；`pdftocairo`、Ghostscript `D:\gs10.06.0`；
- Python/uv/临时文件不写 C 盘：临时/缓存在 `E:\tex2word\.tmp`、`.cache`；唯一例外是 MiKTeX 自己的用户缓存/配置（默认在 `C:\Users\<用户>\AppData\Local\MiKTeX`）。
