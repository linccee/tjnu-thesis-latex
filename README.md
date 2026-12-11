# 天津师范大学研究生学位论文 LaTeX 模板

本模板严格依据 `毕业论文模板样例.docx` 制作，将所有格式（页边距、页眉页脚、罗马/阿拉伯页码切换、封面与授权声明、中英文摘要、目录、章节标题、图表公式编号、三线表与参考文献）封装在 `tjnuthesis.cls` 中，写作时只需专注于正文内容即可。

## 目录结构

```text
tjnu-thesis-latex/
├── tjnuthesis.cls           # 论文格式类文件（通常无需修改）
├── main.tex                 # 主文件（填写封面信息、控制章节引入顺序）
├── refs.bib                 # BibTeX 参考文献库
├── latexmkrc                # latexmk 一键编译配置
├── assets/
│   └── tjnu_logo.png        # 封面校名题字图片
├── figures/                 # 论文插图目录
└── chapters/
    ├── abstract_zh.tex      # 中文摘要与关键字
    ├── abstract_en.tex      # 英文摘要与 Keywords
    ├── chap1.tex ~ chap5.tex# 正文各章
    ├── publications.tex     # 攻读硕士学位期间发表论文情况
    └── acknowledgements.tex # 致谢
```

## 快速开始

1. **填写基本信息**：打开 `main.tex`，修改 `\title`、`\author`、`\studentid`、`\major`、`\researchdir`、`\supervisor`、`\supervisortitle`、`\submitdate`、`\signaturedate` 等字段，封面页与《学位论文授权书》会自动同步。
2. **撰写论文内容**：
   - 摘要写在 `chapters/abstract_zh.tex` 与 `chapters/abstract_en.tex`；
   - 正文写在 `chapters/chap1.tex` 等文件中，直接使用标准 `\chapter{...}`、`\section{...}`、`\subsection{...}`；
   - 参考文献条目放入 `refs.bib`，正文中使用 `\cite{key}` 引用，自动按 GB/T 7714 顺序编码排版。
3. **编译生成 PDF**（需使用 **XeLaTeX**）：
   ```powershell
   latexmk -xelatex main.tex
   ```
   或分步编译：
   ```powershell
   xelatex main.tex
   bibtex main
   xelatex main.tex
   xelatex main.tex
   ```
   如使用 VS Code + LaTeX Workshop，选择 `latexmk (xelatex)` 或 `xelatex -> bibtex -> xelatex*2` 配方即可。

## 与原 Word 模板的格式对照

| 项目 | 规格 |
| :--- | :--- |
| 纸张与页边距 | A4 单面，上下 `2.54cm`，左右 `3.18cm` |
| 页眉 | 封面无页眉；声明页仅保留 `0.5pt` 横线；摘要/目录/正文/后置页居中“天津师范大学硕士学位论文”（宋体 9pt）+ `0.5pt` 横线 |
| 页脚页码 | 封面与声明页无页码；摘要与目录使用居中大写罗马数字（I, II, ...）；正文及后置部分从 1 开始使用居中阿拉伯数字 |
| 正文 | 中文宋体（SimSun）、英文 Times New Roman，12pt（小四），固定行距 22pt，首行缩进 2 字符 |
| 摘要标题 | 中文“摘要”黑体 18pt 加粗居中；英文“Abstract”Times New Roman 18pt 加粗居中 |
| 章节标题 | 章标题：黑体 15pt 居中；节标题：黑体 14pt，段前段后 13pt；条标题：黑体 13pt，左缩进 1 字符，段前段后 12pt，1.73 倍行距 |
| 后置标题 | 参考文献 / 发表论文情况 / 致谢：黑体 16pt 居中并自动计入目录 |
| 参考文献 | Times New Roman / 宋体 10.5pt（五号），固定行距 22pt，悬挂缩进 2 字符 |
