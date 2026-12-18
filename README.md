# md2docx-math

> 把 Markdown 数学笔记转换为 Word 文档（OMML 原生公式）的小工具。  
> A small Markdown → Word (OMML) converter for mathematical notes.

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)

---

## 中文说明

### 1. 项目简介

`md2docx-math` 是一个面向数学笔记的 Markdown → Word 转换器。它不依赖 LaTeX 发行版，而是把 Markdown 中的 LaTeX 公式转换成 **Word 原生 OMML 公式**，生成可继续编辑、可检索、可复制粘贴的 `.docx` 文档。

项目最初用于整理大学数学分析笔记，重点解决以下问题：

- 公式在 Word/WPS 中必须保持可编辑，而不是变成图片；
- 矩阵、行列式、分段函数、可伸缩括号、重音符号要正确显示；
- 批注框、表格、目录、图片、代码块等笔记常用结构要能保留；
- 支持“普通版”和“紧凑版”两种排版，便于考前速览；
- 生成过程可重复、可脚本化，方便批量更新笔记。

仓库只包含转换引擎和一个精简示例，不包含任何个人笔记正文。

### 2. 功能特性

#### 2.1 Markdown 语法

- 标题：`#`、`##`、`###`、`####`；
- 行内公式：`$...$`；
- 独立公式：`$$...$$`；
- 粗体：`**...**`；
- 行内代码：`` `...` ``；
- 代码块：三个反引号围栏；
- 表格：标准 Markdown 表格，支持对齐行；
- 图片：`![图注](相对路径)`；
- 引用块：`>`；
- 批注框：`> [!important]`、`> [!info]`、`> [!warning]`；
- 目录：在 `## 目录` 标题后自动插入目录。

#### 2.2 公式支持

转换流程为：

```text
LaTeX → MathML（latex2mathml）→ OMML（Word 原生公式）
```

支持常见的数学写法，例如：

- 上下标、分式、根式、求和、积分、极限；
- `\begin{pmatrix}...\end{pmatrix}` 矩阵；
- `\begin{vmatrix}...\end{vmatrix}` 行列式；
- `\begin{cases}...\end{cases}` 分段函数；
- `\left( ... \right)`、`\left\{ ... \right\}`、`\left| ... \right|` 等可伸缩定界符；
- `\bar x`、`\hat x`、`\tilde x`、`\vec v` 等重音符号；
- `\dfrac`、`\sum`、`\int`、`\lim`、`\nabla`、`\partial` 等常用命令；
- 矩阵、行列式、分段函数中的多行结构；
- 矩阵右下角下标，例如 `\begin{pmatrix}...\end{pmatrix}_{m\times n}`。

#### 2.3 Word 排版

- 中文正文默认使用宋体，标题使用黑体，公式使用 Cambria Math；
- 正文首行缩进两个字符；
- 表格自动按内容估算列宽，表头白字深蓝底，单元格水平/垂直居中；
- 批注框使用表格单元格实现，左侧有彩色竖线，支持框内嵌套表格；
- 支持页脚页码；
- 支持 `--compact` 紧凑模式（更小的正文字号与行距）；
- 默认每个 `##` 一级章节另起一页，可用 `--no-page-break` 关闭。

#### 2.4 目录

提供两种目录模式：

1. **两遍构建静态目录（默认）**  
   第一遍生成 `.docx` 并转成 PDF，用 `pypdfium2` 读取每个标题所在页码；第二遍把带页码的静态目录写回 Word。  
   需要本机有可用的 PDF 转换器（LibreOffice / LibreOffice Kit）。

2. **Word 原生 TOC 域（`--no-toc-pages`）**  
   只插入 Word 的 TOC 域，不测量页码。打开文档后由 Word/WPS 更新域即可。  
   适合没有 LibreOffice 的环境。

> 示例文档 `example/example.docx` 使用 `--no-toc-pages` 生成，然后由 Word 更新目录并导出 PDF。

### 3. 环境要求

- Python 3.10 及以上（开发环境为 Python 3.12）；
- 依赖见 `requirements.txt`：
  - `python-docx`
  - `lxml`
  - `latex2mathml`
  - `pypdfium2`
- 可选：LibreOffice（用于两遍构建时的 PDF 转换与页码测量）；
- 推荐在 Windows + Microsoft Word / WPS 中打开生成的 `.docx`，公式显示效果最佳。

### 4. 安装

```bash
git clone git@github.com:cai3wei1/md2docx-math.git
cd md2docx-math
python -m pip install -r requirements.txt
```

如果使用虚拟环境：

```bash
python -m venv .venv
# Windows
.venv\Scripts\activate
# macOS / Linux
source .venv/bin/activate

python -m pip install -r requirements.txt
```

### 5. 快速开始

#### 5.1 生成示例

```bash
python md2docx.py example/example.md -o example/example.docx --no-page-break --no-toc-pages
```

打开 `example/example.docx`，在 Word 中右键目录 →“更新域”，即可得到带页码的目录。

#### 5.2 默认两遍构建（静态目录）

```bash
python md2docx.py example/example.md -o example/example.docx --no-page-break
```

如果本机没有 LibreOffice，脚本会给出警告并自动回退到 Word 原生 TOC 域。

#### 5.3 紧凑模式

```bash
python md2docx.py example/example.md -o example/example_compact.docx --compact --no-page-break
```

#### 5.4 默认章节分页

不加 `--no-page-break` 时，每个 `##` 章节会另起一页：

```bash
python md2docx.py example/example.md -o example/example_paged.docx
```

### 6. 命令行参数

| 参数 | 说明 |
| :--- | :--- |
| `input` | 输入 Markdown 文件；省略时默认 `example/example.md` |
| `-o`, `--output` | 输出 `.docx` 路径；省略时默认 `example/example.docx` |
| `--compact` | 紧凑排版（更小字号、更紧行距） |
| `--no-page-break` | 关闭“每个 `##` 章节另起一页” |
| `--no-toc-pages` | 使用 Word 原生 TOC 域，不做两遍页码测量 |

### 7. 环境变量

| 变量 | 说明 |
| :--- | :--- |
| `MD2DOCX_MD` | 输入 Markdown 路径（命令行 `input` 优先） |
| `MD2DOCX_OUT` | 输出 `.docx` 路径（命令行 `-o` 优先） |
| `MD2DOCX_COMPACT=1` | 等价于 `--compact` |
| `MD2DOCX_NOPAGEBREAK=1` | 等价于 `--no-page-break` |
| `MD2DOCX_NODE` | 可选：LibreOffice Kit 使用的 `node.exe` 路径 |
| `MD2DOCX_LO_CLI` | 可选：LibreOffice Kit 的 `cli.js` 路径 |

示例（PowerShell）：

```powershell
$env:MD2DOCX_NODE = "C:\path\to\node.exe"
$env:MD2DOCX_LO_CLI = "C:\path\to\libreoffice-kit\lib\cli.js"
python md2docx.py example/example.md -o example/example.docx --no-page-break
```

示例（bash）：

```bash
export MD2DOCX_NODE=/path/to/node
export MD2DOCX_LO_CLI=/path/to/libreoffice-kit/lib/cli.js
python md2docx.py example/example.md -o example/example.docx --no-page-break
```

如果不设置这两个变量，脚本会尝试使用系统 PATH 中的 `soffice` 或 `libreoffice`。

### 8. Markdown 写法说明

#### 8.1 文档头部

```markdown
---
title: 文档标题
subtitle: 副标题
date: 2026-12-19
---
```

标题、副标题、日期会用于封面区域。

#### 8.2 目录

```markdown
## 目录
```

脚本会在该标题后插入目录。目录标题本身不会进入自动目录。

#### 8.3 批注框

```markdown
> [!important] 重要考点　两个常用极限
> $$\lim_{x\to0}\frac{\sin x}{x}=1.$$

> [!info] 批注
> 这里写补充说明。

> [!warning] 纠错与补充
> 这里写易错点。
```

- `important`：红色系，适合重要考点；
- `info`：蓝色系，适合批注/说明；
- `warning`：橙色系，适合纠错与补充；
- 批注框内可以放普通段落、独立公式、嵌套表格。

#### 8.4 表格

```markdown
| 函数 | 展开式 | 收敛域 |
| :--- | :--- | :--- |
| $e^x$ | $\sum\limits_{n=0}^{\infty}\dfrac{x^n}{n!}$ | $(-\infty,+\infty)$ |
```

表头会使用深蓝底白字；列宽按内容自动估算；单元格内容居中。

#### 8.5 图片

```markdown
![图注文字](images/demo.png)
```

图片路径相对于 Markdown 文件所在目录。

#### 8.6 代码块

````markdown
```bash
python md2docx.py example/example.md -o example/example.docx
```
````

### 9. 示例

`example/` 目录包含：

- `example.md`：精简示例源文件；
- `example.docx`：转换结果（2 页）；
- `example.pdf`：由 Word 导出的预览 PDF（2 页）。

示例内容覆盖：

- 行内公式与独立公式；
- 矩阵、行列式、分段函数；
- 可伸缩括号与重音符号；
- 三种批注框（含嵌套表格）；
- 普通表格；
- 代码块与转换命令。

### 10. 工作原理

1. 读取 Markdown，解析 YAML front matter；
2. 逐块解析：标题、段落、公式、表格、批注框、图片、代码块；
3. 行内解析：按 `$...$`、`**...**`、`` `...` `` 切分；
4. 公式转换：`latex2mathml` 生成 MathML，再递归转换为 OMML；
5. 使用 `python-docx` 写入段落、表格、样式、页脚、目录域；
6. 两遍构建时，先用 LibreOffice 转 PDF，再用 `pypdfium2` 定位标题页码；
7. 保存 `.docx`。

### 11. 已知限制

- 不是完整的 LaTeX 引擎，只支持 `latex2mathml` 能处理的常用数学写法；复杂环境（如 `\begin{aligned}`、自定义宏）可能不支持；
- 公式请在单行内写完，避免在公式内部换行或使用制表符；
- `\\[2mm]`、`\\[2pt]` 这类换行间距参数会被自动去掉，只保留换行；
- 目录页码依赖 PDF 转换器；不同 Word/WPS 版本的排版可能有细微差异，静态目录页码以实际 PDF 为准；
- 示例使用宋体、黑体、Cambria Math；在非 Windows 系统上可能需要安装相应字体或修改字体常量；
- 生成的 `.docx` 在 Word/WPS 中显示最佳；LibreOffice 对 OMML 的导入效果可能不同；
- 图片仅支持常见位图格式（PNG/JPG 等），路径相对于 Markdown 文件。

### 12. 目录结构

```text
md2docx-math/
├── README.md
├── LICENSE
├── requirements.txt
├── .gitignore
├── md2docx.py
└── example/
    ├── example.md
    ├── example.docx
    └── example.pdf
```

### 13. 许可证

本项目使用 MIT License，详见 [LICENSE](LICENSE)。

### 14. 致谢

- [latex2mathml](https://github.com/roniemartinez/latex2mathml) — LaTeX → MathML；
- [python-docx](https://github.com/python-openxml/python-docx) — 生成 Word 文档；
- [lxml](https://lxml.de/) — XML 处理；
- [pypdfium2](https://github.com/pypdfium2-team/pypdfium2) — PDF 页码读取。

---

## English

### 1. Overview

`md2docx-math` is a small Markdown → Word converter designed for mathematical notes. Instead of requiring a LaTeX distribution, it converts LaTeX formulas in Markdown into **native Word OMML equations**, producing editable `.docx` files.

The project was originally built for organizing university mathematical analysis notes. It focuses on:

- keeping equations editable in Word/WPS rather than turning them into images;
- rendering matrices, determinants, piecewise functions, stretchy delimiters, and accents correctly;
- preserving note-friendly structures such as callout boxes, tables, TOC, images, and code blocks;
- supporting both a regular layout and a compact layout for exam review;
- making document generation repeatable and scriptable.

This repository contains only the conversion engine and a concise example. It does not include any personal note content.

### 2. Features

#### 2.1 Markdown syntax

- Headings: `#`, `##`, `###`, `####`
- Inline math: `$...$`
- Display math: `$$...$$`
- Bold: `**...**`
- Inline code: `` `...` ``
- Fenced code blocks
- Markdown tables with alignment rows
- Images: `![caption](relative/path)`
- Block quotes: `>`
- Callout boxes: `> [!important]`, `> [!info]`, `> [!warning]`
- Table of contents: insert `## 目录` (or a heading starting with “目录”)

#### 2.2 Math support

Conversion pipeline:

```text
LaTeX → MathML (latex2mathml) → OMML (native Word equations)
```

Supported constructs include:

- subscripts/superscripts, fractions, roots, sums, integrals, limits;
- matrices via `\begin{pmatrix}...\end{pmatrix}`;
- determinants via `\begin{vmatrix}...\end{vmatrix}`;
- piecewise functions via `\begin{cases}...\end{cases}`;
- stretchy delimiters via `\left( ... \right)`, `\left\{ ... \right\}`, `\left| ... \right|`;
- accents such as `\bar x`, `\hat x`, `\tilde x`, `\vec v`;
- common commands such as `\dfrac`, `\sum`, `\int`, `\lim`, `\nabla`, `\partial`;
- multi-row structures inside matrices, determinants, and cases;
- subscripts on matrices, e.g. `\begin{pmatrix}...\end{pmatrix}_{m\times n}`.

#### 2.3 Word layout

- Chinese body text uses SimSun (宋体), headings use SimHei (黑体), equations use Cambria Math;
- first-line indent of two Chinese characters;
- table columns are auto-sized by estimated content width; header cells use white text on dark blue; all cells are horizontally and vertically centered;
- callout boxes are implemented as table cells with a colored left border and support nested tables;
- page numbers in the footer;
- `--compact` mode with smaller body text and tighter line spacing;
- by default, each `##` section starts on a new page; use `--no-page-break` to disable.

#### 2.4 Table of contents

Two TOC modes are available:

1. **Two-pass static TOC (default)**  
   The first pass builds a `.docx`, converts it to PDF, and uses `pypdfium2` to locate the page number of each heading. The second pass writes a static TOC with page numbers.  
   Requires a PDF converter (LibreOffice or LibreOffice Kit).

2. **Native Word TOC field (`--no-toc-pages`)**  
   Inserts a Word TOC field without measuring page numbers. Open the document in Word/WPS and update the field.  
   Useful when LibreOffice is not available.

> `example/example.docx` was built with `--no-toc-pages`, then its TOC was updated by Word and exported to PDF.

### 3. Requirements

- Python 3.10+ (developed with Python 3.12);
- Python packages in `requirements.txt`:
  - `python-docx`
  - `lxml`
  - `latex2mathml`
  - `pypdfium2`
- Optional: LibreOffice (for PDF conversion and page-number measurement in two-pass mode);
- Windows with Microsoft Word / WPS is recommended for the best OMML rendering.

### 4. Installation

```bash
git clone git@github.com:cai3wei1/md2docx-math.git
cd md2docx-math
python -m pip install -r requirements.txt
```

Using a virtual environment:

```bash
python -m venv .venv
# Windows
.venv\Scripts\activate
# macOS / Linux
source .venv/bin/activate

python -m pip install -r requirements.txt
```

### 5. Quick start

#### 5.1 Build the example

```bash
python md2docx.py example/example.md -o example/example.docx --no-page-break --no-toc-pages
```

Open `example/example.docx` in Word, right-click the TOC → “Update Field” to populate page numbers.

#### 5.2 Default two-pass build (static TOC)

```bash
python md2docx.py example/example.md -o example/example.docx --no-page-break
```

If LibreOffice is not available, the script prints a warning and falls back to a native Word TOC field.

#### 5.3 Compact mode

```bash
python md2docx.py example/example.md -o example/example_compact.docx --compact --no-page-break
```

#### 5.4 Default section page breaks

Without `--no-page-break`, every `##` section starts on a new page:

```bash
python md2docx.py example/example.md -o example/example_paged.docx
```

### 6. CLI options

| Option | Description |
| :--- | :--- |
| `input` | Input Markdown file; defaults to `example/example.md` |
| `-o`, `--output` | Output `.docx` path; defaults to `example/example.docx` |
| `--compact` | Compact layout (smaller text, tighter spacing) |
| `--no-page-break` | Do not start each `##` section on a new page |
| `--no-toc-pages` | Use a native Word TOC field instead of two-pass page measurement |

### 7. Environment variables

| Variable | Description |
| :--- | :--- |
| `MD2DOCX_MD` | Input Markdown path (CLI `input` takes precedence) |
| `MD2DOCX_OUT` | Output `.docx` path (CLI `-o` takes precedence) |
| `MD2DOCX_COMPACT=1` | Same as `--compact` |
| `MD2DOCX_NOPAGEBREAK=1` | Same as `--no-page-break` |
| `MD2DOCX_NODE` | Optional: `node.exe` path for LibreOffice Kit |
| `MD2DOCX_LO_CLI` | Optional: `cli.js` path for LibreOffice Kit |

PowerShell example:

```powershell
$env:MD2DOCX_NODE = "C:\path\to\node.exe"
$env:MD2DOCX_LO_CLI = "C:\path\to\libreoffice-kit\lib\cli.js"
python md2docx.py example/example.md -o example/example.docx --no-page-break
```

Bash example:

```bash
export MD2DOCX_NODE=/path/to/node
export MD2DOCX_LO_CLI=/path/to/libreoffice-kit/lib/cli.js
python md2docx.py example/example.md -o example/example.docx --no-page-break
```

If these variables are not set, the script tries `soffice` or `libreoffice` from `PATH`.

### 8. Markdown syntax notes

#### 8.1 Front matter

```markdown
---
title: Document title
subtitle: Subtitle
date: 2026-12-19
---
```

The title, subtitle, and date are used for the cover area.

#### 8.2 TOC

```markdown
## 目录
```

The TOC is inserted after this heading. The TOC heading itself is excluded from the generated TOC.

#### 8.3 Callouts

```markdown
> [!important] Key point
> $$\lim_{x\to0}\frac{\sin x}{x}=1.$$

> [!info] Note
> Additional explanation.

> [!warning] Correction
> Common mistakes.
```

- `important`: red style, for key exam points;
- `info`: blue style, for notes and explanations;
- `warning`: orange style, for corrections and pitfalls;
- callout bodies may contain paragraphs, display math, and nested tables.

#### 8.4 Tables

```markdown
| Function | Expansion | Domain |
| :--- | :--- | :--- |
| $e^x$ | $\sum\limits_{n=0}^{\infty}\dfrac{x^n}{n!}$ | $(-\infty,+\infty)$ |
```

Headers use white text on dark blue; column widths are estimated from content; cells are centered.

#### 8.5 Images

```markdown
![Caption](images/demo.png)
```

Image paths are relative to the Markdown file.

#### 8.6 Code blocks

````markdown
```bash
python md2docx.py example/example.md -o example/example.docx
```
````

### 9. Example

The `example/` directory contains:

- `example.md`: concise source document;
- `example.docx`: generated Word document (2 pages);
- `example.pdf`: preview exported from Word (2 pages).

The example covers:

- inline and display math;
- matrices, determinants, and piecewise functions;
- stretchy delimiters and accents;
- three callout styles (including a nested table);
- a regular table;
- a code block and the conversion command.

### 10. How it works

1. Read Markdown and parse YAML front matter.
2. Parse blocks: headings, paragraphs, math, tables, callouts, images, code blocks.
3. Parse inline content: `$...$`, `**...**`, `` `...` ``.
4. Convert formulas: `latex2mathml` → MathML → recursive OMML conversion.
5. Write paragraphs, tables, styles, footers, and TOC fields with `python-docx`.
6. In two-pass mode, convert to PDF with LibreOffice and locate heading pages with `pypdfium2`.
7. Save the `.docx`.

### 11. Known limitations

- Not a full LaTeX engine; only common constructs supported by `latex2mathml` are handled. Complex environments (e.g. `\begin{aligned}`, custom macros) may not work.
- Keep each formula on a single line; avoid line breaks or tabs inside formulas.
- Row-spacing arguments such as `\\[2mm]` and `\\[2pt]` are stripped; only the row break is kept.
- TOC page numbers depend on the PDF converter; layout may differ slightly between Word/WPS versions.
- The example uses SimSun, SimHei, and Cambria Math; on non-Windows systems you may need to install fonts or edit the font constants.
- Generated `.docx` files render best in Word/WPS; LibreOffice may import OMML differently.
- Images support common bitmap formats (PNG/JPG); paths are relative to the Markdown file.

### 12. Project structure

```text
md2docx-math/
├── README.md
├── LICENSE
├── requirements.txt
├── .gitignore
├── md2docx.py
└── example/
    ├── example.md
    ├── example.docx
    └── example.pdf
```

### 13. License

MIT License. See [LICENSE](LICENSE).

### 14. Acknowledgements

- [latex2mathml](https://github.com/roniemartinez/latex2mathml) — LaTeX → MathML
- [python-docx](https://github.com/python-openxml/python-docx) — Word document generation
- [lxml](https://lxml.de/) — XML processing
- [pypdfium2](https://github.com/pypdfium2-team/pypdfium2) — PDF page reading
