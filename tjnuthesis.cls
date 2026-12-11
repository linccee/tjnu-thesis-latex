%==============================================================================
% tjnuthesis.cls — 天津师范大学研究生学位论文 LaTeX 模板
% 根据《毕业论文模板样例.docx》严格还原页面版式、字体字号、行距、页眉页脚与章节样式
% 编译引擎：XeLaTeX（推荐使用 latexmk -xelatex main.tex）
%==============================================================================
\NeedsTeXFormat{LaTeX2e}
\ProvidesClass{tjnuthesis}[2026/12/11 v1.0 TJNU Graduate Thesis LaTeX Template]

\LoadClass[
  a4paper,
  oneside,
  openany,
  UTF8,
  scheme=chinese,
  fontset=none,
  zihao=-4
]{ctexbook}

%------------------------------------------------------------------------------
% 1. 基础宏包
%------------------------------------------------------------------------------
\RequirePackage{geometry}
\RequirePackage{fontspec}
\RequirePackage{xeCJK}
\RequirePackage{xeCJKfntef}
\RequirePackage{fancyhdr}
\RequirePackage{titletoc}
\RequirePackage{graphicx}
\RequirePackage{booktabs}
\RequirePackage{array}
\RequirePackage{multirow}
\RequirePackage{amsmath,amssymb}
\RequirePackage{caption}
\RequirePackage{subcaption}
\RequirePackage{enumitem}
\RequirePackage{xcolor}
\RequirePackage{ulem}        % 支持自动换行的下划线（用于封面长标题等）
\normalem                    % 保留 \emph 为斜体，不改为下划线
\RequirePackage{calc}
\RequirePackage{etoolbox}
\RequirePackage[numbers,sort&compress,square]{natbib}
\RequirePackage[
  bookmarksnumbered=true,
  bookmarksopen=true,
  plainpages=false,
  pdfpagelabels=true,
  colorlinks=true,
  linkcolor=black,
  citecolor=black,
  urlcolor=black
]{hyperref}

%------------------------------------------------------------------------------
% 2. 页面尺寸与页边距（严格对应 Word A4：上/下 2.54cm，左/右 3.18cm）
%    页眉距边界 1.5cm，页脚距边界 1.75cm
%------------------------------------------------------------------------------
\geometry{
  a4paper,
  top=2.54cm,
  bottom=2.54cm,
  left=3.18cm,
  right=3.18cm,
  headheight=14pt,
  headsep=0.55cm,
  footskip=0.80cm
}

%------------------------------------------------------------------------------
% 3. 字体配置（Windows 标准字体，与 Word 模板完全一致）
%------------------------------------------------------------------------------
\setmainfont{Times New Roman}
\setsansfont{Arial}
\setmonofont{Courier New}

\setCJKmainfont{SimSun}[AutoFakeBold=2.5, ItalicFont=KaiTi]
\setCJKsansfont{SimHei}[AutoFakeBold=2.5]
\setCJKmonofont{FangSong}

\newCJKfontfamily\songti{SimSun}[AutoFakeBold=2.5]
\newCJKfontfamily\heiti{SimHei}[AutoFakeBold=2.5]
\newCJKfontfamily\fangsong{FangSong}[AutoFakeBold=2.5]
\newCJKfontfamily\kaiti{KaiTi}[AutoFakeBold=2.5]
\newCJKfontfamily\youyuan{YouYuan}[AutoFakeBold=2.5]

%------------------------------------------------------------------------------
% 4. 正文字号与行距（宋体 12pt / 小四，固定行距 22pt，首行缩进 2 字符）
%------------------------------------------------------------------------------
\renewcommand\normalsize{%
  \@setfontsize\normalsize{12pt}{22pt}%
  \abovedisplayskip 8pt \@plus 2pt \@minus 2pt
  \abovedisplayshortskip 4pt \@plus 2pt
  \belowdisplayshortskip 6pt \@plus 2pt \@minus 2pt
  \belowdisplayskip \abovedisplayskip
  \let\@listi\@listI
}
\normalsize

\setlength{\parindent}{2\ccwd}
\setlength{\parskip}{0pt}

% 列表默认与正文保持 22pt 行距和紧凑间距
\setlist{
  nosep,
  leftmargin=2\ccwd,
  itemsep=0pt,
  parsep=0pt,
  topsep=0pt
}

%------------------------------------------------------------------------------
% 5. 页眉与页脚样式
%------------------------------------------------------------------------------
\newcommand{\tjnu@headertext}{天津师范大学硕士学位论文}
\newcommand{\headertext}[1]{\renewcommand{\tjnu@headertext}{#1}}

% 声明与授权页样式：仅有 0.5pt 页眉横线，无文字、无页码
\fancypagestyle{decl}{%
  \fancyhf{}%
  \renewcommand{\headrulewidth}{0.5pt}%
  \renewcommand{\footrulewidth}{0pt}%
}

% 前置部分样式（摘要、目录）：页眉 9pt 宋体居中 + 0.5pt 横线；页脚居中大写罗马数字 9pt
\fancypagestyle{front}{%
  \fancyhf{}%
  \fancyhead[C]{\songti\fontsize{9pt}{12pt}\selectfont \tjnu@headertext}%
  \fancyfoot[C]{\fontsize{9pt}{12pt}\selectfont \thepage}%
  \renewcommand{\headrulewidth}{0.5pt}%
  \renewcommand{\footrulewidth}{0pt}%
}

% 正文与后置部分样式：页眉 9pt 宋体居中 + 0.5pt 横线；页脚居中阿拉伯数字 10.5pt
\fancypagestyle{main}{%
  \fancyhf{}%
  \fancyhead[C]{\songti\fontsize{9pt}{12pt}\selectfont \tjnu@headertext}%
  \fancyfoot[C]{\fontsize{10.5pt}{14pt}\selectfont \thepage}%
  \renewcommand{\headrulewidth}{0.5pt}%
  \renewcommand{\footrulewidth}{0pt}%
}

% 重定义 frontmatter / mainmatter / backmatter 以自动切换页码与页眉页脚
\renewcommand{\frontmatter}{%
  \clearpage
  \@mainmatterfalse
  \pagenumbering{Roman}%
  \pagestyle{front}%
  \fancypagestyle{plain}{%
    \fancyhf{}%
    \fancyhead[C]{\songti\fontsize{9pt}{12pt}\selectfont \tjnu@headertext}%
    \fancyfoot[C]{\fontsize{9pt}{12pt}\selectfont \thepage}%
    \renewcommand{\headrulewidth}{0.5pt}%
    \renewcommand{\footrulewidth}{0pt}%
  }%
}

\renewcommand{\mainmatter}{%
  \clearpage
  \@mainmattertrue
  \pagenumbering{arabic}%
  \setcounter{page}{1}%
  \pagestyle{main}%
  \fancypagestyle{plain}{%
    \fancyhf{}%
    \fancyhead[C]{\songti\fontsize{9pt}{12pt}\selectfont \tjnu@headertext}%
    \fancyfoot[C]{\fontsize{10.5pt}{14pt}\selectfont \thepage}%
    \renewcommand{\headrulewidth}{0.5pt}%
    \renewcommand{\footrulewidth}{0pt}%
  }%
}

\renewcommand{\backmatter}{%
  \clearpage
  \@mainmatterfalse
  \pagestyle{main}%
}

%------------------------------------------------------------------------------
% 6. 论文元数据字段（用户在 main.tex 中填写，封面与授权书自动同步）
%------------------------------------------------------------------------------
\newcommand{\tjnu@classification}{}
\newcommand{\tjnu@unitcode}{10065}
\newcommand{\tjnu@secretlevel}{公开}
\newcommand{\tjnu@studentid}{}
\newcommand{\tjnu@title}{}
\newcommand{\tjnu@author}{}
\newcommand{\tjnu@degreelevel}{硕士}
\newcommand{\tjnu@major}{}
\newcommand{\tjnu@researchdir}{}
\newcommand{\tjnu@supervisor}{}
\newcommand{\tjnu@supervisortitle}{}
\newcommand{\tjnu@submitdate}{}
\newcommand{\tjnu@signaturedate}{}
\newcommand{\tjnu@university}{天津师范大学}
\newcommand{\tjnu@logo}{assets/tjnu_logo.png}

\newcommand{\classification}[1]{\renewcommand{\tjnu@classification}{#1}}
\newcommand{\unitcode}[1]{\renewcommand{\tjnu@unitcode}{#1}}
\newcommand{\secretlevel}[1]{\renewcommand{\tjnu@secretlevel}{#1}}
\newcommand{\studentid}[1]{\renewcommand{\tjnu@studentid}{#1}}
\renewcommand{\title}[1]{\renewcommand{\tjnu@title}{#1}}
\renewcommand{\author}[1]{\renewcommand{\tjnu@author}{#1}}
\newcommand{\degreelevel}[1]{\renewcommand{\tjnu@degreelevel}{#1}}
\newcommand{\major}[1]{\renewcommand{\tjnu@major}{#1}}
\newcommand{\researchdir}[1]{\renewcommand{\tjnu@researchdir}{#1}}
\newcommand{\supervisor}[1]{\renewcommand{\tjnu@supervisor}{#1}}
\newcommand{\supervisortitle}[1]{\renewcommand{\tjnu@supervisortitle}{#1}}
\newcommand{\submitdate}[1]{\renewcommand{\tjnu@submitdate}{#1}}
\newcommand{\signaturedate}[1]{\renewcommand{\tjnu@signaturedate}{#1}}
\newcommand{\university}[1]{\renewcommand{\tjnu@university}{#1}}
\newcommand{\schoollogo}[1]{\renewcommand{\tjnu@logo}{#1}}

% 定宽居中下划线工具宏
\newcommand{\tjnu@uline}[2]{%
  \underline{\makebox[#1][c]{#2}}%
}

%------------------------------------------------------------------------------
% 7. 封面页 \makecover（严格对应原模板第 1 页）
%------------------------------------------------------------------------------
\newcommand{\makecover}{%
  \clearpage
  \pagenumbering{Alph}%
  \thispagestyle{empty}%
  \begingroup
  \setlength{\parindent}{0pt}%
  % 顶部编号行（10.5pt 五号）
  {\songti\fontsize{10.5pt}{18pt}\selectfont
    \noindent
    \makebox[5em][l]{分类编号：}\tjnu@uline{2.2cm}{\tjnu@classification}%
    \hfill
    \makebox[5em][l]{单位代码：}\tjnu@uline{2.6cm}{\tjnu@unitcode}\par
    \vspace{4pt}
    \noindent
    \makebox[5em][l]{密\hfill 级：}\tjnu@uline{2.2cm}{\tjnu@secretlevel}%
    \hfill
    \makebox[5em][l]{学\hfill 号：}\tjnu@uline{2.6cm}{\tjnu@studentid}\par
  }
  \vspace{0.5cm}
  % 校名题字图片
  \begin{center}
    \IfFileExists{\tjnu@logo}{%
      \includegraphics[width=9.6cm]{\tjnu@logo}%
    }{%
      {\heiti\fontsize{36pt}{44pt}\selectfont \tjnu@university}%
    }
  \end{center}
  \vspace{0.5cm}
  % “研究生学位论文”（幼圆 42pt，居中）
  \begin{center}
    {\youyuan\fontsize{42pt}{50pt}\selectfont 研究生学位论文}
  \end{center}
  \vspace{2.2cm}
  % “论文题目：”（宋体 22pt / 二号，悬挂缩进，支持长题目自动换行并带下划线）
  {\songti\fontsize{22pt}{36pt}\selectfont
    \noindent
    \hangindent=5.2em
    \hangafter=1
    论文题目：\hspace{0.2em}\CJKunderline{\tjnu@title}\par
  }
  \vfill
  % 底部信息表（宋体 16pt / 三号，1.5 倍行距）
  {\songti\fontsize{16pt}{28pt}\selectfont
    \noindent
    \makebox[6.5em][l]{学\hfill 生\hfill 姓\hfill 名：}\tjnu@uline{3.6cm}{\tjnu@author}%
    \hfill
    \makebox[6.5em][l]{申请学位级别：}\tjnu@uline{3.2cm}{\tjnu@degreelevel}\par
    \vspace{6pt}
    \noindent
    \makebox[6.5em][l]{申请专业名称：}\tjnu@uline{\textwidth - 6.7em}{\tjnu@major}\par
    \vspace{6pt}
    \noindent
    \makebox[6.5em][l]{研\hfill 究\hfill 方\hfill 向：}\tjnu@uline{\textwidth - 6.7em}{\tjnu@researchdir}\par
    \vspace{6pt}
    \noindent
    \makebox[6.5em][l]{指导教师姓名：}\tjnu@uline{2.6cm}{\tjnu@supervisor}%
    \hfill
    \makebox[6.5em][l]{专业技术职称：}\tjnu@uline{3.8cm}{\tjnu@supervisortitle}\par
    \vspace{6pt}
    \noindent
    \makebox[6.5em][l]{提交论文日期：}\tjnu@uline{\textwidth - 6.7em}{\tjnu@submitdate}\par
  }
  \vspace{2.4cm}
  \endgroup
  \clearpage
}

%------------------------------------------------------------------------------
% 8. 原创性声明、使用授权说明与学位论文授权书 \makedeclarations（对应第 2–3 页）
%------------------------------------------------------------------------------
% 绘制等尺寸复选框（□ 与 ☑）
\newcommand{\tjnu@checkbox}{%
  \raisebox{-0.1ex}{\fboxsep=0pt\fbox{\rule{0pt}{0.75em}\rule{0.75em}{0pt}}}%
}
\newcommand{\tjnu@checkedbox}{%
  \raisebox{-0.1ex}{\fboxsep=0pt\fbox{\makebox[0.75em][c]{\rule{0pt}{0.75em}\raisebox{0.08ex}{\scriptsize\ensuremath{\checkmark}}}}}%
}

\newcommand{\makedeclarations}{%
  % --- 第 2 页：原创性声明 + 研究生学位论文使用授权说明 ---
  \clearpage
  \pagestyle{decl}%
  \thispagestyle{decl}%
  \begingroup
  \songti\fontsize{12pt}{19.5pt}\selectfont

  \begin{center}
    {\songti\bfseries\fontsize{16pt}{22pt}\selectfont 原创性声明}
  \end{center}
  \vspace{0.3\baselineskip}

  本人声明所呈交的论文是我个人在导师指导下进行的研究工作及取得的研究成果。尽我所知，除了文中特别加以标注和致谢的地方外，论文中不包含其他人已经发表或撰写过的研究成果，也不包含为获得\uline{\textbf{\tjnu@university}}或其它教育机构的学位或证书而使用过的材料。与我一同工作的同志对本研究所做的任何贡献均已在论文中作了明确的说明并表示了谢意。\par

  \vspace{0.8\baselineskip}
  \noindent\hspace*{13em}论文作者签名：\par
  \vspace{0.6\baselineskip}
  \noindent\hspace*{17em}日期：\hspace{0.5em}\tjnu@signaturedate\par

  \vspace{1.6\baselineskip}
  \begin{center}
    {\songti\bfseries\fontsize{16pt}{22pt}\selectfont 研究生学位论文使用授权说明}\\[3pt]
    {\songti\fontsize{12pt}{18pt}\selectfont （必须装订在提交学校图书馆的印刷本）}
  \end{center}
  \vspace{0.4\baselineskip}

  本人完全了解\tjnu@university{}关于收集、保存、使用研究生学位论文的规定，即：\par
  \begin{itemize}[leftmargin=3.5em, label=\textbullet, labelsep=0.8em, itemsep=1pt]
    \item 按照学校要求向图书馆提交学位论文的印刷本和电子版本；
    \item 图书馆有权保存学位论文的印刷本和电子版，并通过校园网向本校读者提供全文与阅览服务。
    \item 图书馆可以采用数字化或其它手段保存论文；
    \item 确需延迟公开的学位论文，按有关规定处理；
  \end{itemize}

  \vspace{0.8\baselineskip}
  \noindent\hspace*{13em}论文作者签名：\par
  \vspace{0.6\baselineskip}
  \noindent\hspace*{13em}\makebox[7em][l]{导\hfill 师\hfill 签\hfill 名：}\par
  \vspace{0.6\baselineskip}
  \noindent\hspace*{17em}日期：\hspace{0.5em}\tjnu@signaturedate\par
  \endgroup

  % --- 第 3 页：关于同意使用本人学位论文的授权书 ---
  \clearpage
  \thispagestyle{decl}%
  \begingroup
  \songti\fontsize{12pt}{18pt}\selectfont

  \begin{center}
    {\heiti\fontsize{14pt}{20pt}\selectfont 关于同意使用本人学位论文的授权书}
  \end{center}
  \vspace{0.4\baselineskip}

  中国科学技术信息研究所是国家科技部直属的综合性科技信息研究和服务机构，是国家法定的学位论文收藏单位，肩负着为国家技术创新体系提供文献保障的任务。从六十年代开始，中国科学技术信息研究所受国家教育部、国务院学位办、国家科技部的委托，对全国博/硕士学位论文、博士后研究工作报告进行全面的收藏、加工及服务，迄今收藏的国内研究生博/硕士论文已经达到 100 多万册。\par

  学位论文是高等院校和科研院所科研水平的体现，是研究人员辛勤劳动成果的结晶，也是社会和人类的共同知识财富。为更好的利用这一重要的信息资源，为国家的教育和科研工作服务，在国家科技部的大力支持和越来越多的专家学者提议下，中国科学技术信息研究所和北京万方数据股份有限公司承担并开发建设了《中国学位论文全文数据库》的加工和服务任务，通过对学位论文全文进行数字化加工处理，建成全国最大的学位论文全文数据库，并进行信息服务。\par

  本人完全了解《中国学位论文全文数据库》开发建设目的和使用的相关情况，本人学位论文为非保密论文，现授权中国科学技术信息研究所和北京万方数据股份有限公司将本人学位论文收录到《中国学位论文全文数据库》，并进行信息服务（包括但不限于汇编、复制、发行、信息网络传播等），同时本人保留在其他媒体发表论文的权利。\par

  \vspace{0.4\baselineskip}
  \noindent\hspace*{2\ccwd}论文题目：\tjnu@uline{8.5cm}{\tjnu@title}\par
  \vspace{2pt}
  \noindent\hspace*{2\ccwd}毕业院校：\tjnu@uline{8.5cm}{\tjnu@university}\par
  \vspace{2pt}
  \noindent\hspace*{2\ccwd}毕业时间：\tjnu@uline{8.5cm}{\tjnu@submitdate}\par
  \vspace{0.4\baselineskip}
  \noindent\hspace*{2\ccwd}论文类型：博士论文\hspace{0.5em}%
    \ifdefstring{\tjnu@degreelevel}{博士}{\tjnu@checkedbox}{\tjnu@checkbox}%
    \hspace{6.5em}硕士论文\hspace{0.3em}%
    \ifdefstring{\tjnu@degreelevel}{硕士}{\tjnu@checkedbox}{\tjnu@checkbox}\par
  \vspace{0.25\baselineskip}
  \noindent\hspace*{7\ccwd}博士后研究报告\hspace{1.2em}\tjnu@checkbox%
    \hspace{3.6em}同等学力论文\hspace{0.3em}\tjnu@checkbox\par

  \vspace{0.9\baselineskip}
  \noindent\hspace*{16em}授权人签字：\par
  \vspace{0.5\baselineskip}
  \noindent\hspace*{16em}日期：\hspace{0.5em}\tjnu@signaturedate\par
  \endgroup
  \clearpage
}

%------------------------------------------------------------------------------
% 9. 中英文摘要环境（对应第 4–5 页，罗马页码 I、II）
%------------------------------------------------------------------------------
\newenvironment{cnabstract}[1]{%
  \clearpage
  \def\tjnu@cnkeywords{#1}%
  \begin{center}
    \vspace*{6pt}
    {\heiti\bfseries\fontsize{18pt}{26pt}\selectfont 摘要}
    \vspace{16.5pt}
  \end{center}
  \songti\normalsize
}{%
  \par\vspace{\baselineskip}
  \noindent{\songti\bfseries\fontsize{12pt}{22pt}\selectfont 关键字：}{\songti\normalsize \tjnu@cnkeywords}\par
  \clearpage
}

\newenvironment{enabstract}[1]{%
  \clearpage
  \def\tjnu@enkeywords{#1}%
  \begin{center}
    \vspace*{6pt}
    {\rmfamily\bfseries\fontsize{18pt}{26pt}\selectfont Abstract}
    \vspace{16.5pt}
  \end{center}
  \rmfamily\normalsize
}{%
  \par\vspace{\baselineskip}
  \noindent{\rmfamily\bfseries\fontsize{12pt}{22pt}\selectfont Keywords: }{\rmfamily\normalsize \tjnu@enkeywords}\par
  \clearpage
}

%------------------------------------------------------------------------------
% 10. 目录格式（对应第 6–7 页，罗马页码 III–IV）
%------------------------------------------------------------------------------
\setcounter{tocdepth}{2}
\setcounter{secnumdepth}{3}

\renewcommand{\contentsname}{目\hspace{1em}录}

\titlecontents{chapter}[0em]
  {\songti\fontsize{12pt}{22pt}\selectfont}
  {\thecontentslabel\hspace{0.6em}}
  {}
  {\titlerule*[4pt]{.}\contentspage}

\titlecontents{section}[2em]
  {\songti\fontsize{12pt}{22pt}\selectfont}
  {\thecontentslabel\hspace{0.5em}}
  {}
  {\titlerule*[4pt]{.}\contentspage}

\titlecontents{subsection}[4em]
  {\songti\fontsize{12pt}{22pt}\selectfont}
  {\thecontentslabel\hspace{0.5em}}
  {}
  {\titlerule*[4pt]{.}\contentspage}

\newcommand{\maketoc}{%
  \clearpage
  \begingroup
    \ctexset{
      chapter = {
        format = \centering\heiti\fontsize{15pt}{22pt}\selectfont,
        beforeskip = 0pt,
        afterskip = 12pt,
        fixskip = true,
      }
    }%
    \tableofcontents
  \endgroup
  \clearpage
}

%------------------------------------------------------------------------------
% 11. 章节标题格式（严格对应模板批注）
%   章标题（一级）：黑体 15pt，居中，新起一页
%   节标题（二级）：黑体 14pt，左对齐，段前段后 13pt，1.73 倍行距
%   条标题（三级）：黑体 13pt，左缩进 1 字符，段前段后 12pt，1.73 倍行距
%------------------------------------------------------------------------------
\ctexset{
  chapter = {
    name = {第,章},
    number = \chinese{chapter},
    format = \centering\heiti\fontsize{15pt}{22pt}\selectfont,
    aftername = \hspace{1em},
    beforeskip = 0pt,
    afterskip = 12pt,
    fixskip = true,
    pagestyle = main,
  },
  section = {
    format = \raggedright\heiti\fontsize{14pt}{24.2pt}\selectfont,
    aftername = \hspace{0.5em},
    beforeskip = 13pt,
    afterskip = 13pt,
    fixskip = true,
  },
  subsection = {
    format = \raggedright\heiti\fontsize{13pt}{22.5pt}\selectfont,
    indent = 1\ccwd,
    aftername = \hspace{0.5em},
    beforeskip = 12pt,
    afterskip = 12pt,
    fixskip = true,
  },
  subsubsection = {
    format = \raggedright\heiti\fontsize{12pt}{22pt}\selectfont,
    indent = 2\ccwd,
    beforeskip = 6pt,
    afterskip = 6pt,
    fixskip = true,
  }
}

% 后置无编号章标题（参考文献、攻读硕士学位期间发表论文情况、致谢）：黑体 16pt，居中，计入目录
\newcommand{\backchapter}[1]{%
  \clearpage
  \phantomsection
  \addcontentsline{toc}{chapter}{#1}%
  \begin{center}
    {\heiti\fontsize{16pt}{24pt}\selectfont #1}
  \end{center}
  \vspace{12pt}%
}

%------------------------------------------------------------------------------
% 12. 图、表、公式编号与标题格式
%------------------------------------------------------------------------------
\numberwithin{figure}{chapter}
\numberwithin{table}{chapter}
\numberwithin{equation}{chapter}

\renewcommand{\thefigure}{\thechapter.\arabic{figure}}
\renewcommand{\thetable}{\thechapter.\arabic{table}}
\renewcommand{\theequation}{\thechapter.\arabic{equation}}

\DeclareCaptionLabelSeparator{tjnusep}{\hspace{0.8em}}
\captionsetup{
  font={normalsize},
  labelsep=tjnusep,
  justification=centering
}
\captionsetup[table]{position=top, skip=6pt}
\captionsetup[figure]{position=bottom, skip=6pt}

% 三线表行距微调（美观紧凑）
\AtBeginEnvironment{tabular}{\fontsize{12pt}{18pt}\selectfont}

%------------------------------------------------------------------------------
% 13. 参考文献格式（标题：黑体 16pt 居中；条目：Times New Roman / 宋体 10.5pt，固定行距 22pt，悬挂缩进 2 字符）
%------------------------------------------------------------------------------
\renewcommand{\bibname}{参考文献}

\renewenvironment{thebibliography}[1]{%
  \backchapter{\bibname}%
  \songti\fontsize{10.5pt}{22pt}\selectfont
  \list{\@biblabel{\@arabic\c@enumiv}}{%
    \settowidth\labelwidth{\@biblabel{#1}}%
    \leftmargin\labelwidth
    \advance\leftmargin\labelsep
    \ifdim\leftmargin<21pt
      \leftmargin=21pt
    \fi
    \itemindent=0pt
    \itemsep=0pt
    \parsep=0pt
    \topsep=0pt
    \@openbib@code
    \usecounter{enumiv}%
    \let\p@enumiv\@empty
    \renewcommand\theenumiv{\@arabic\c@enumiv}%
  }%
  \sloppy
  \clubpenalty4000
  \@clubpenalty \clubpenalty
  \widowpenalty4000%
  \sfcode`\.\@m
}{%
  \def\@noitemerr{\@latex@warning{Empty `thebibliography' environment}}%
  \endlist
}

% 攻读硕士学位期间发表论文情况 & 致谢快捷环境
\newenvironment{publications}{%
  \backchapter{攻读硕士学位期间发表论文情况}%
  \songti\normalsize
}{\clearpage}

\newenvironment{acknowledgements}{%
  \backchapter{致谢}%
  \songti\normalsize
}{\clearpage}

\endinput
