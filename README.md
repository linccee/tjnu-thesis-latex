# 天津师范大学研究生学位论文 LaTeX 模板（支持一键导出原生 `.docx`）

本仓库提供与天津师范大学研究生学位论文 Word 模板完全一致的 **LaTeX 写作模板**，并附带 **跨平台一键导出原生 `.docx` 脚本**。  
你可以全程用 LaTeX 专注写作与版本管理（Git），提交时既可编译为高保真 **PDF**，也可一键导出为 **原生可编辑 Word（`.docx`）** 文档（完整保留原模板封面、校名题字、原创性声明、授权书、页眉页脚、罗马/阿拉伯页码、自动目录、三线表及可编辑 Word 数学公式）。

## 目录结构

```text
.
├── tjnuthesis.cls               # 论文 LaTeX 格式类文件（通常无需修改）
├── main.tex                     # 主文档（填写封面元数据、控制章节顺序）
├── refs.bib                     # BibTeX 参考文献库（GB/T 7714 顺序编码）
├── latexmkrc                    # latexmk 一键编译 PDF 配置
├── requirements.txt             # 导出 .docx 所需的 Python 依赖
├── assets/
│   ├── tjnu_logo.png            # 封面“天津师范大学”校名题字
│   └── reference_template.docx  # 原生 Word 参考母版（供脚本导出使用）
├── figures/                     # 论文插图目录
├── chapters/
│   ├── abstract_zh.tex          # 中文摘要与关键字
│   ├── abstract_en.tex          # 英文摘要与 Keywords
│   ├── chap1.tex ~ chap5.tex    # 正文各章
│   ├── publications.tex         # 攻读硕士学位期间发表论文情况
│   └── acknowledgements.tex     # 致谢
└── scripts/
    ├── export_docx.py           # 一键导出原生 .docx 主脚本
    └── latex_to_omml.py         # 纯 Python LaTeX 公式 -> Word 原生 OMML 转换器
```

## 快速开始（Clone 后直接使用）

### 1. 克隆仓库并安装依赖

```bash
git clone <你的仓库地址>
cd <仓库目录>

# 如需一键导出 .docx，安装 Python 依赖（Python 3.9+）
pip install -r requirements.txt
```

> 仅需纯 Python 依赖（`python-docx` 与 `lxml`），**无需安装 Pandoc 或 LibreOffice**，Windows / macOS / Linux 均可直接运行。

### 2. 填写论文基本信息与正文

1. 打开 `main.tex`，修改封面元数据（`\title`、`\author`、`\studentid`、`\major`、`\researchdir`、`\supervisor`、`\supervisortitle`、`\submitdate`、`\signaturedate` 等），**PDF 封面、Word 封面与《学位论文授权书》会自动同步**。
2. 在 `chapters/` 目录下撰写摘要、正文各章、发表论文情况与致谢，使用标准 LaTeX 语法（`\chapter`、`\section`、`\subsection`、`figure`、`table`、`equation`、`\ref`、`\eqref`、`\cite`）。
3. 将参考文献 BibTeX 条目放入 `refs.bib`，正文中使用 `\cite{key}` 引用即可。

### 3. 编译 PDF（需 XeLaTeX）

```bash
latexmk -xelatex main.tex
```

或分步编译：

```bash
xelatex main.tex
bibtex main
xelatex main.tex
xelatex main.tex
```

### 4. 一键导出原生 Word（`.docx`）

```bash
python scripts/export_docx.py
```

默认在项目根目录生成 `main.docx`，也可以指定输出文件名：

```bash
python scripts/export_docx.py --output 毕业论文终稿.docx
```

**说明**：
- **Windows（已安装 Microsoft Word）**：脚本会在生成 `.docx` 后自动调用本机 Word 静默刷新目录与页码；如不需要自动刷新，可附加 `--no-word-update` 参数。
- **macOS（或未安装 Word）**：脚本已自动在文档中启用“打开时更新域（`updateFields`）”，首次用 Word / WPS 打开时点击“是”（或右键目录 → 更新域）即可同步最新页码。
- 如学校要求旧版 `.doc` 格式，在 Word 中打开生成的 `main.docx` 后选择“另存为 → Word 97-2003 文档（`.doc`）”即可。

## 与原 Word 模板的格式对照

| 项目 | 规格 |
| :--- | :--- |
| 纸张与页边距 | A4 单面，上下 `2.54cm`，左右 `3.18cm` |
| 页眉 | 封面无页眉；声明与授权页仅保留 `0.5pt` 横线；摘要/目录/正文/后置页居中“天津师范大学硕士学位论文”（宋体 9pt）+ `0.5pt` 横线 |
| 页脚页码 | 封面与声明页无页码；摘要与目录使用居中大写罗马数字（`I, II, ...`）；正文及后置部分从 `1` 开始使用居中阿拉伯数字 |
| 正文 | 中文宋体（SimSun）、英文 Times New Roman，12pt（小四），固定行距 `22pt`，首行缩进 2 字符 |
| 摘要标题 | 中文“摘要”黑体 18pt 加粗居中；英文“Abstract”Times New Roman 18pt 加粗居中 |
| 章节标题 | 章标题：黑体 15pt 居中；节标题：黑体 14pt，段前段后 `13pt`；条标题：黑体 13pt，左缩进 1 字符，段前段后 `12pt`，1.73 倍行距 |
| 后置标题 | 参考文献 / 发表论文情况 / 致谢：黑体 16pt 居中并自动计入目录 |
| 参考文献 | Times New Roman / 宋体 10.5pt（五号），固定行距 `22pt`，悬挂缩进 2 字符，GB/T 7714 顺序编码 |
| 图表与公式 | 按章编号（图 2.1、表 2.1、式 (2.1)）；三线表；导出 `.docx` 时公式自动转为 Word 原生可编辑 OMML 公式 |
