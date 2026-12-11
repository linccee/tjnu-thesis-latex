#!/usr/bin/env python3
r"""
export_docx.py — 将本仓库的 LaTeX 论文一键导出为与学校模板完全一致的原生 .docx 文件。

特性：
  - 基于 assets/reference_template.docx 母版构建，100% 保留原 Word 封面、校名题字、
    原创性声明、使用授权说明、学位论文授权书、三节页眉页脚与罗马/阿拉伯页码设置。
  - 自动同步 main.tex 中的论文题目、作者、学号、专业、研究方向、导师、日期等元数据。
  - 支持章节标题（自动编号与大纲级别）、正文（宋体 12pt，固定行距 22pt，首行缩进 2 字符）、
    中英文摘要、插图与图题、三线表与表题、原生可编辑 Word 数学公式（OMML + 右对齐编号）、
    图表/公式交叉引用（\ref/\eqref）以及 GB/T 7714 顺序编码参考文献（自动解析 refs.bib）。
  - 跨平台运行（Windows / macOS / Linux），仅依赖 python-docx 和 lxml（见 requirements.txt）。

用法：
  python scripts/export_docx.py
  python scripts/export_docx.py --output thesis.docx
"""

from __future__ import annotations

import argparse
import os
import re
import sys
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
from lxml import etree

# 允许从任意工作目录运行脚本时都能导入同目录下的 latex_to_omml
SCRIPT_DIR = Path(__file__).resolve().parent
REPO_ROOT = SCRIPT_DIR.parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from latex_to_omml import latex_to_omml  # noqa: E402

CN_DIGITS = ["零", "一", "二", "三", "四", "五", "六", "七", "八", "九"]


def int_to_chinese(n: int) -> str:
    if n <= 0:
        return str(n)
    if n < 10:
        return CN_DIGITS[n]
    if n < 20:
        return "十" + ("" if n == 10 else CN_DIGITS[n % 10])
    if n < 100:
        tens, ones = divmod(n, 10)
        return CN_DIGITS[tens] + "十" + ("" if ones == 0 else CN_DIGITS[ones])
    return str(n)


def display_width(text: str) -> int:
    """估算字符串半角视觉宽度（汉字计 2，ASCII 计 1），用于固定长度下划线居中填充。"""
    w = 0
    for ch in text:
        w += 2 if ord(ch) > 127 else 1
    return w


def pad_center(text: str, total_width: int) -> str:
    w = display_width(text)
    if w >= total_width:
        return f" {text} "
    pad = total_width - w
    left = pad // 2
    right = pad - left
    return (" " * left) + text + (" " * right)


# ------------------------------------------------------------------------------
# 1. LaTeX 源码解析（main.tex 元数据、章节、BibTeX）
# ------------------------------------------------------------------------------
def strip_latex_comments(text: str) -> str:
    lines = []
    for line in text.splitlines():
        # 保留 \%，移除未转义的 % 及其后内容
        m = re.search(r"(?<!\\)%", line)
        if m:
            line = line[: m.start()]
        lines.append(line)
    return "\n".join(lines)


def extract_cmd_arg(text: str, cmd: str, default: str = "") -> str:
    m = re.search(rf"\\{re.escape(cmd)}\s*\{{([^{{}}]*)\}}", text)
    return m.group(1).strip() if m else default


def parse_main_tex(main_tex_path: Path) -> tuple[dict[str, str], dict[str, list[Path]]]:
    raw = strip_latex_comments(main_tex_path.read_text(encoding="utf-8"))
    meta = {
        "classification": extract_cmd_arg(raw, "classification", ""),
        "unitcode": extract_cmd_arg(raw, "unitcode", "10065"),
        "secretlevel": extract_cmd_arg(raw, "secretlevel", "公开"),
        "studentid": extract_cmd_arg(raw, "studentid", ""),
        "title": extract_cmd_arg(raw, "title", ""),
        "author": extract_cmd_arg(raw, "author", ""),
        "degreelevel": extract_cmd_arg(raw, "degreelevel", "硕士"),
        "major": extract_cmd_arg(raw, "major", ""),
        "researchdir": extract_cmd_arg(raw, "researchdir", ""),
        "supervisor": extract_cmd_arg(raw, "supervisor", ""),
        "supervisortitle": extract_cmd_arg(raw, "supervisortitle", ""),
        "submitdate": extract_cmd_arg(raw, "submitdate", ""),
        "signaturedate": extract_cmd_arg(raw, "signaturedate", ""),
        "university": extract_cmd_arg(raw, "university", "天津师范大学"),
        "bibfile": extract_cmd_arg(raw, "bibliography", "refs"),
    }

    # 按 \frontmatter / \mainmatter / \backmatter 切分 \input{...}
    body_m = re.search(r"\\begin\{document\}(.*)\\end\{document\}", raw, re.S)
    body = body_m.group(1) if body_m else raw

    sections: dict[str, list[Path]] = {"front": [], "main": [], "back": []}
    cur = "front"
    for token in re.finditer(r"\\(frontmatter|mainmatter|backmatter)|\\input\{([^}]+)\}", body):
        if token.group(1):
            if token.group(1) == "frontmatter":
                cur = "front"
            elif token.group(1) == "mainmatter":
                cur = "main"
            else:
                cur = "back"
        elif token.group(2):
            rel = token.group(2).strip()
            if not rel.endswith(".tex"):
                rel += ".tex"
            p = (main_tex_path.parent / rel).resolve()
            if p.exists():
                sections[cur].append(p)
    return meta, sections


def parse_bibtex(bib_path: Path) -> dict[str, dict[str, str]]:
    if not bib_path.exists():
        return {}
    text = bib_path.read_text(encoding="utf-8")
    entries: dict[str, dict[str, str]] = {}
    i = 0
    n = len(text)
    while i < n:
        at = text.find("@", i)
        if at == -1:
            break
        m = re.match(r"@(\w+)\s*\{\s*([^,\s]+)\s*,", text[at:])
        if not m:
            i = at + 1
            continue
        etype = m.group(1).lower()
        key = m.group(2).strip()
        pos = at + m.end()
        # 寻找匹配的条目右大括号
        depth = 1
        start_body = pos
        while pos < n and depth > 0:
            if text[pos] == "{":
                depth += 1
            elif text[pos] == "}":
                depth -= 1
            pos += 1
        body = text[start_body : pos - 1]
        fields: dict[str, str] = {"_type": etype}
        # 解析 key = {val} 或 key = "val" 或 key = 123
        fpos = 0
        while fpos < len(body):
            fm = re.search(r"(\w+)\s*=\s*", body[fpos:])
            if not fm:
                break
            fname = fm.group(1).lower()
            vstart = fpos + fm.end()
            while vstart < len(body) and body[vstart].isspace():
                vstart += 1
            if vstart >= len(body):
                break
            if body[vstart] == "{":
                d = 1
                vend = vstart + 1
                while vend < len(body) and d > 0:
                    if body[vend] == "{":
                        d += 1
                    elif body[vend] == "}":
                        d -= 1
                    vend += 1
                val = body[vstart + 1 : vend - 1]
                fpos = vend
            elif body[vstart] == '"':
                vend = vstart + 1
                while vend < len(body) and not (body[vend] == '"' and body[vend - 1] != "\\"):
                    vend += 1
                val = body[vstart + 1 : vend]
                fpos = vend + 1
            else:
                cm = re.match(r"[^,\n]+", body[vstart:])
                val = cm.group(0).strip() if cm else ""
                fpos = vstart + len(val)
            val = re.sub(r"\s+", " ", val).strip()
            val = val.replace("--", "–").replace("{", "").replace("}", "")
            fields[fname] = val
        entries[key] = fields
        i = pos
    return entries


def format_gbt7714_entry(fields: dict[str, str]) -> str:
    """按 GB/T 7714-2015 顺序编码风格格式化单条参考文献。"""
    etype = fields.get("_type", "misc")
    author_raw = fields.get("author", "")
    authors = [a.strip() for a in re.split(r"\s+and\s+", author_raw) if a.strip()]
    fmt_authors = []
    for a in authors[:3]:
        if "," in a:
            last, first = [x.strip() for x in a.split(",", 1)]
            # 英文作者姓全大写 + 名缩写
            if all(ord(c) < 128 for c in a):
                initials = " ".join(p[0].upper() for p in re.split(r"[\s.]+", first) if p)
                fmt_authors.append(f"{last.upper()} {initials}".strip())
            else:
                fmt_authors.append(f"{last}{first}")
        else:
            fmt_authors.append(a)
    if len(authors) > 3:
        fmt_authors.append("et al" if all(ord(c) < 128 for c in author_raw) else "等")
    author_str = ", ".join(fmt_authors)

    title = fields.get("title", "")
    year = fields.get("year", "")
    volume = fields.get("volume", "")
    number = fields.get("number", "")
    pages = fields.get("pages", "")
    journal = fields.get("journal", fields.get("booktitle", ""))
    publisher = fields.get("publisher", "")
    school = fields.get("school", "")

    type_code = {
        "article": "J",
        "inproceedings": "C",
        "conference": "C",
        "book": "M",
        "mastersthesis": "D",
        "phdthesis": "D",
        "techreport": "R",
        "misc": "EB/OL",
    }.get(etype, "Z")

    parts = []
    if author_str:
        parts.append(f"{author_str}.")
    parts.append(f"{title}[{type_code}].")
    if etype == "article" and journal:
        tail = journal
        if year:
            tail += f", {year}"
        if volume:
            tail += f", {volume}" + (f"({number})" if number else "")
        if pages:
            tail += f": {pages}"
        parts.append(tail + ".")
    elif etype in {"inproceedings", "conference"} and journal:
        tail = f"{journal}, {year}" if year else journal
        if pages:
            tail += f": {pages}"
        parts.append(tail + ".")
    elif etype in {"mastersthesis", "phdthesis"}:
        tail = f"{school}, {year}" if school else year
        if tail:
            parts.append(tail + ".")
    elif publisher:
        tail = f"{publisher}, {year}" if year else publisher
        parts.append(tail + ".")
    elif year:
        parts.append(f"{year}.")
    return " ".join(parts)


# ------------------------------------------------------------------------------
# 2. Word XML 样式辅助函数（严格匹配原模板字号、字体、行距、缩进）
# ------------------------------------------------------------------------------
def set_run_font(run, east_asia: str = "宋体", ascii_font: str = "Times New Roman",
                 size_pt: float = 12.0, bold: bool = False, italic: bool = False):
    run.font.name = ascii_font
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor(0, 0, 0)
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), ascii_font)
    rFonts.set(qn("w:hAnsi"), ascii_font)
    rFonts.set(qn("w:eastAsia"), east_asia)
    rFonts.set(qn("w:cs"), ascii_font)


def set_paragraph_outline_lvl(p, level: int):
    pPr = p._p.get_or_add_pPr()
    existing = pPr.find(qn("w:outlineLvl"))
    if existing is not None:
        pPr.remove(existing)
    ol = OxmlElement("w:outlineLvl")
    ol.set(qn("w:val"), str(level))
    pPr.append(ol)


def set_paragraph_spacing(p, before_pt: float = 0, after_pt: float = 0,
                          exact_pt: float | None = None, mult: float | None = None):
    pf = p.paragraph_format
    pf.space_before = Pt(before_pt)
    pf.space_after = Pt(after_pt)
    if exact_pt is not None:
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(exact_pt)
    elif mult is not None:
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        pf.line_spacing = mult


def set_first_line_indent_chars(p, chars: float = 2.0, pt_fallback: float = 24.0):
    pPr = p._p.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    ind.set(qn("w:firstLineChars"), str(int(chars * 100)))
    ind.set(qn("w:firstLine"), str(int(pt_fallback * 20)))


def set_hanging_indent(p, left_pt: float = 21.0, hanging_pt: float = 21.0):
    pPr = p._p.get_or_add_pPr()
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    ind.set(qn("w:left"), str(int(left_pt * 20)))
    ind.set(qn("w:hanging"), str(int(hanging_pt * 20)))


def enable_update_fields_on_open(doc: Document):
    settings = doc.settings.element
    uf = settings.find(qn("w:updateFields"))
    if uf is None:
        uf = OxmlElement("w:updateFields")
        settings.append(uf)
    uf.set(qn("w:val"), "true")


def make_new_paragraph_before(doc: Document, anchor_el) -> Any:
    """在指定 XML 锚点元素之前插入一个新段落，并返回 python-docx Paragraph 对象。"""
    p_el = OxmlElement("w:p")
    anchor_el.addprevious(p_el)
    from docx.text.paragraph import Paragraph
    return Paragraph(p_el, doc)


def make_new_table_before(doc: Document, anchor_el, rows: int, cols: int) -> Any:
    """在指定 XML 锚点元素之前插入一个表格，并返回 python-docx Table 对象。"""
    tbl = doc.add_table(rows=rows, cols=cols)
    tbl_el = tbl._tbl
    anchor_el.addprevious(tbl_el)
    return tbl


def add_page_break_to_paragraph(p):
    pPr = p._p.get_or_add_pPr()
    pbb = OxmlElement("w:pageBreakBefore")
    pPr.append(pbb)


# ------------------------------------------------------------------------------
# 3. 封面与声明授权页元数据替换（保留原模板 100% 原始版式与校徽图片）
# ------------------------------------------------------------------------------
def rebuild_paragraph_runs(p, segments: list[tuple[str, bool, float, str, bool]]):
    """清空段落现有纯文本 run（保留含图片的 run 如校名题字），按新分段重建。"""
    p_el = p._p
    kept_drawings = []
    for child in list(p_el):
        if child.tag == qn("w:r"):
            if child.find(qn("w:drawing")) is not None or child.find(qn("w:pict")) is not None:
                kept_drawings.append(child)
            p_el.remove(child)
    for text, underline, size_pt, ea_font, bold in segments:
        r = p.add_run(text)
        set_run_font(r, east_asia=ea_font, ascii_font="Times New Roman", size_pt=size_pt, bold=bold)
        r.underline = underline
    for d in kept_drawings:
        p_el.append(d)


def update_cover_and_declarations(doc: Document, meta: dict[str, str]):
    paras = doc.paragraphs
    # 第 0 段：分类编号 & 单位代码
    rebuild_paragraph_runs(paras[0], [
        ("分类编号：", False, 10.5, "宋体", False),
        (pad_center(meta["classification"], 12), True, 10.5, "宋体", False),
        ("                                      ", False, 10.5, "宋体", False),
        ("单位代码：", False, 10.5, "宋体", False),
        (pad_center(meta["unitcode"], 14), True, 10.5, "宋体", False),
    ])
    # 第 1 段：密级 & 学号（保留嵌入的天津师范大学校名题字图片！）
    rebuild_paragraph_runs(paras[1], [
        ("密    级：", False, 10.5, "宋体", False),
        (pad_center(meta["secretlevel"], 12), True, 10.5, "宋体", False),
        ("                                      ", False, 10.5, "宋体", False),
        ("学    号：", False, 10.5, "宋体", False),
        (pad_center(meta["studentid"], 14), True, 10.5, "宋体", False),
    ])
    # 第 8 段：论文题目（22pt 二号，下划线）
    rebuild_paragraph_runs(paras[8], [
        ("论文题目：", False, 22.0, "宋体", False),
        (meta["title"], True, 22.0, "宋体", False),
    ])
    # 第 14–18 段：学生姓名、学位级别、专业、研究方向、导师、职称、提交日期（16pt 三号）
    rebuild_paragraph_runs(paras[14], [
        ("学 生 姓 名：", False, 16.0, "宋体", False),
        (pad_center(meta["author"], 16), True, 16.0, "宋体", False),
        ("  申请学位级别：", False, 16.0, "宋体", False),
        (pad_center(meta["degreelevel"], 12), True, 16.0, "宋体", False),
    ])
    rebuild_paragraph_runs(paras[15], [
        ("申请专业名称：", False, 16.0, "宋体", False),
        (pad_center(meta["major"], 42), True, 16.0, "宋体", False),
    ])
    rebuild_paragraph_runs(paras[16], [
        ("研 究 方 向：", False, 16.0, "宋体", False),
        (pad_center(meta["researchdir"], 44), True, 16.0, "宋体", False),
    ])
    rebuild_paragraph_runs(paras[17], [
        ("指导教师姓名：", False, 16.0, "宋体", False),
        (pad_center(meta["supervisor"], 12), True, 16.0, "宋体", False),
        ("  专业技术职称：", False, 16.0, "宋体", False),
        (pad_center(meta["supervisortitle"], 14), True, 16.0, "宋体", False),
    ])
    rebuild_paragraph_runs(paras[18], [
        ("提交论文日期：", False, 16.0, "宋体", False),
        (pad_center(meta["submitdate"], 42), True, 16.0, "宋体", False),
    ])

    # 第 2 页与第 3 页的签字日期
    sig_date = meta["signaturedate"] or "2026 年 5 月 26 日"
    for idx in (26, 42, 57):
        rebuild_paragraph_runs(paras[idx], [
            (f"日期： {sig_date}", False, 12.0, "宋体", False),
        ])

    # 第 3 页授权书：论文题目、毕业院校、毕业时间、论文类型复选框
    rebuild_paragraph_runs(paras[49], [
        ("论文题目：", False, 12.0, "宋体", False),
        (pad_center(meta["title"], 44), True, 12.0, "宋体", False),
    ])
    rebuild_paragraph_runs(paras[50], [
        ("毕业院校：", False, 12.0, "宋体", False),
        (pad_center(meta["university"], 44), True, 12.0, "宋体", False),
    ])
    rebuild_paragraph_runs(paras[51], [
        ("毕业时间：", False, 12.0, "宋体", False),
        (pad_center(meta["submitdate"], 44), True, 12.0, "宋体", False),
    ])
    is_phd = meta["degreelevel"] == "博士"
    is_master = not is_phd
    rebuild_paragraph_runs(paras[52], [
        (f"论文类型：博士论文  {'☑' if is_phd else '□'}                           "
         f"硕士论文{'☑' if is_master else '□'}", False, 12.0, "宋体", False),
    ])


# ------------------------------------------------------------------------------
# 4. 内联 LaTeX 文本渲染（加粗、斜体、行内公式 $...$、引用 \cite、交叉引用 \ref/\eqref）
# ------------------------------------------------------------------------------
def compress_cite_numbers(nums: list[int]) -> str:
    nums = sorted(set(nums))
    if not nums:
        return ""
    ranges = []
    start = prev = nums[0]
    for n in nums[1:]:
        if n == prev + 1:
            prev = n
        else:
            ranges.append(f"{start}" if start == prev else (f"{start}, {prev}" if prev == start + 1 else f"{start}–{prev}"))
            start = prev = n
    ranges.append(f"{start}" if start == prev else (f"{start}, {prev}" if prev == start + 1 else f"{start}–{prev}"))
    return "[" + ", ".join(ranges) + "]"


INLINE_RE = re.compile(
    r"(\$(?:[^$\\]|\\.)+\$)"
    r"|\\textbf\{([^}]*)\}"
    r"|\\(?:textit|emph)\{([^}]*)\}"
    r"|\\(?:underline|uline|CJKunderline)\{([^}]*)\}"
    r"|\\cite\{([^}]*)\}"
    r"|\\eqref\{([^}]*)\}"
    r"|\\ref\{([^}]*)\}"
)


def clean_plain_latex(s: str) -> str:
    s = s.replace("~", " ")
    s = s.replace("---", "—").replace("--", "–")
    s = s.replace(r"\%", "%").replace(r"\_", "_").replace(r"\&", "&").replace(r"\#", "#")
    s = s.replace(r"\$", "$").replace(r"\{", "{").replace(r"\}", "}")
    s = re.sub(r"\\noindent\b\s*", "", s)
    s = re.sub(r"\\hspace\*?\{[^}]*\}", " ", s)
    return s


def append_inline_latex(p, text: str, state: dict[str, Any],
                        east_asia: str = "宋体", size_pt: float = 12.0,
                        base_bold: bool = False):
    pos = 0
    for m in INLINE_RE.finditer(text):
        if m.start() > pos:
            chunk = clean_plain_latex(text[pos : m.start()])
            if chunk:
                r = p.add_run(chunk)
                set_run_font(r, east_asia=east_asia, size_pt=size_pt, bold=base_bold)
        if m.group(1):  # inline math $...$
            math_src = m.group(1)[1:-1]
            omath = latex_to_omml(math_src)
            p._p.append(omath)
        elif m.group(2) is not None:  # \textbf
            r = p.add_run(clean_plain_latex(m.group(2)))
            set_run_font(r, east_asia=east_asia, size_pt=size_pt, bold=True)
        elif m.group(3) is not None:  # \textit / \emph
            r = p.add_run(clean_plain_latex(m.group(3)))
            set_run_font(r, east_asia=east_asia, size_pt=size_pt, bold=base_bold, italic=True)
        elif m.group(4) is not None:  # underline
            r = p.add_run(clean_plain_latex(m.group(4)))
            set_run_font(r, east_asia=east_asia, size_pt=size_pt, bold=base_bold)
            r.underline = True
        elif m.group(5) is not None:  # \cite
            keys = [k.strip() for k in m.group(5).split(",") if k.strip()]
            nums = []
            for k in keys:
                if k not in state["cite_map"]:
                    state["cite_order"].append(k)
                    state["cite_map"][k] = len(state["cite_order"])
                nums.append(state["cite_map"][k])
            r = p.add_run(compress_cite_numbers(nums))
            set_run_font(r, east_asia=east_asia, size_pt=size_pt, bold=base_bold)
        elif m.group(6) is not None:  # \eqref
            lbl = m.group(6).strip()
            val = state["labels"].get(lbl, "?")
            r = p.add_run(f"({val})")
            set_run_font(r, east_asia=east_asia, size_pt=size_pt, bold=base_bold)
        elif m.group(7) is not None:  # \ref
            lbl = m.group(7).strip()
            val = state["labels"].get(lbl, "?")
            r = p.add_run(val)
            set_run_font(r, east_asia=east_asia, size_pt=size_pt, bold=base_bold)
        pos = m.end()
    if pos < len(text):
        tail = clean_plain_latex(text[pos:])
        if tail:
            r = p.add_run(tail)
            set_run_font(r, east_asia=east_asia, size_pt=size_pt, bold=base_bold)


# ------------------------------------------------------------------------------
# 5. 块级 LaTeX 解析器（章/节/条、图、三线表、公式、列表、段落）
# ------------------------------------------------------------------------------
BLOCK_RE = re.compile(
    r"\\begin\{(figure|table|equation\*?|align\*?|itemize|enumerate|cnabstract|enabstract|publications|acknowledgements)\}(?:\[[^\]]*\])?(?:\{([^}]*)\})?(.*?)\\end\{\1\}"
    r"|\\\[( .*? )\\\]"
    r"|\\(chapter|section|subsection|subsubsection)\*?\{([^}]*)\}",
    re.S | re.X,
)


def parse_blocks(tex_text: str) -> list[dict[str, Any]]:
    text = strip_latex_comments(tex_text)
    blocks: list[dict[str, Any]] = []
    pos = 0

    def emit_paragraphs(chunk: str):
        chunk = chunk.strip()
        if not chunk:
            return
        for para in re.split(r"\n\s*\n", chunk):
            p = re.sub(r"\s*\n\s*", "", para).strip()
            # 跳过纯 \label{...} 行
            p_no_lbl = re.sub(r"\\label\{[^}]*\}", "", p).strip()
            if p_no_lbl:
                blocks.append({"type": "paragraph", "text": p_no_lbl})

    for m in BLOCK_RE.finditer(text):
        emit_paragraphs(text[pos : m.start()])
        if m.group(1):
            env = m.group(1)
            arg = m.group(2) or ""
            body = m.group(3) or ""
            blocks.append({"type": "env", "env": env, "arg": arg, "body": body})
        elif m.group(4) is not None:
            blocks.append({"type": "env", "env": "equation*", "arg": "", "body": m.group(4)})
        elif m.group(5):
            blocks.append({"type": "heading", "level": m.group(5), "title": m.group(6).strip()})
        pos = m.end()
    emit_paragraphs(text[pos:])
    return blocks


def prescan_labels(chapter_files: list[Path]) -> dict[str, str]:
    r"""第一遍扫描所有章节，预计算图、表、公式编号以解析 \ref 与 \eqref。"""
    labels: dict[str, str] = {}
    chap = 0
    sec = 0
    subsec = 0
    fig = 0
    tbl = 0
    eq = 0
    for fpath in chapter_files:
        for blk in parse_blocks(fpath.read_text(encoding="utf-8")):
            if blk["type"] == "heading":
                lv = blk["level"]
                if lv == "chapter":
                    chap += 1
                    sec = subsec = fig = tbl = eq = 0
                elif lv == "section":
                    sec += 1
                    subsec = 0
                elif lv == "subsection":
                    subsec += 1
            elif blk["type"] == "env":
                env = blk["env"]
                body = blk["body"]
                lm = re.search(r"\\label\{([^}]+)\}", body)
                if env == "figure":
                    fig += 1
                    if lm:
                        labels[lm.group(1).strip()] = f"{chap}.{fig}"
                elif env == "table":
                    tbl += 1
                    if lm:
                        labels[lm.group(1).strip()] = f"{chap}.{tbl}"
                elif env in {"equation", "align"}:
                    eq += 1
                    if lm:
                        labels[lm.group(1).strip()] = f"{chap}.{eq}"
    return labels


# ------------------------------------------------------------------------------
# 6. Word 元素渲染（三线表、居中插图、右对齐编号公式、标题、摘要、参考文献）
# ------------------------------------------------------------------------------
def set_cell_borders(cell, top=None, bottom=None, left=None, right=None):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    for side, spec in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        if spec is None:
            continue
        el = tcBorders.find(qn(f"w:{side}"))
        if el is None:
            el = OxmlElement(f"w:{side}")
            tcBorders.append(el)
        val, sz = spec
        el.set(qn("w:val"), val)
        if sz:
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), "000000")


def render_three_line_table(doc: Document, anchor_el, body: str, state: dict[str, Any]):
    state["tbl"] += 1
    cap_m = re.search(r"\\caption\{([^}]*)\}", body)
    if cap_m:
        cp = make_new_paragraph_before(doc, anchor_el)
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_spacing(cp, before_pt=6, after_pt=4, exact_pt=22)
        r = cp.add_run(f"表 {state['chap']}.{state['tbl']}  ")
        set_run_font(r, east_asia="宋体", size_pt=12.0)
        append_inline_latex(cp, cap_m.group(1).strip(), state, east_asia="宋体", size_pt=12.0)

    tab_m = re.search(r"\\begin\{tabular\}\{[^}]*\}(.*?)\\end\{tabular\}", body, re.S)
    if not tab_m:
        return
    tab_body = tab_m.group(1)
    # 移除规则线命令后按 \\ 分行
    tab_body = re.sub(r"\\(?:toprule|midrule|bottomrule|hline|cline\{[^}]*\})", "", tab_body)
    raw_rows = [r.strip() for r in re.split(r"\\\\", tab_body) if r.strip()]
    parsed_rows = [[c.strip() for c in r.split("&")] for r in raw_rows]
    if not parsed_rows:
        return
    ncols = max(len(r) for r in parsed_rows)
    nrows = len(parsed_rows)

    tbl = make_new_table_before(doc, anchor_el, nrows, ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    # 设为全宽居中三线表（A4 内容宽度 14.64cm）
    tblPr = tbl._tbl.tblPr
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(int(14.64 * 567)))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)

    for r_idx, row_vals in enumerate(parsed_rows):
        for c_idx in range(ncols):
            cell = tbl.cell(r_idx, c_idx)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_paragraph_spacing(p, before_pt=3, after_pt=3, mult=1.15)
            txt = row_vals[c_idx] if c_idx < len(row_vals) else ""
            append_inline_latex(p, txt, state, east_asia="宋体", size_pt=12.0)

            top_b = ("single", 12) if r_idx == 0 else ("none", 0)
            bot_b = ("single", 6) if r_idx == 0 else (("single", 12) if r_idx == nrows - 1 else ("none", 0))
            set_cell_borders(cell, top=top_b, bottom=bot_b, left=("none", 0), right=("none", 0))


def render_figure(doc: Document, anchor_el, body: str, state: dict[str, Any], base_dir: Path):
    state["fig"] += 1
    inc_m = re.search(r"\\includegraphics(?:\[([^\]]*)\])?\{([^}]+)\}", body)
    if inc_m:
        opts = inc_m.group(1) or ""
        img_rel = inc_m.group(2).strip()
        img_path = (REPO_ROOT / img_rel) if (REPO_ROOT / img_rel).exists() else (base_dir / img_rel)
        if img_path.exists():
            # 按 \textwidth 比例折算为 Word 正文宽度 14.64cm
            wm = re.search(r"width\s*=\s*([0-9.]+)\s*\\textwidth", opts)
            width_cm = 14.64 * float(wm.group(1)) if wm else 12.5
            ip = make_new_paragraph_before(doc, anchor_el)
            ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_paragraph_spacing(ip, before_pt=6, after_pt=4, mult=1.0)
            ip.add_run().add_picture(str(img_path), width=Cm(min(width_cm, 14.5)))

    cap_m = re.search(r"\\caption\{([^}]*)\}", body)
    if cap_m:
        cp = make_new_paragraph_before(doc, anchor_el)
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_spacing(cp, before_pt=2, after_pt=8, exact_pt=22)
        r = cp.add_run(f"图 {state['chap']}.{state['fig']}  ")
        set_run_font(r, east_asia="宋体", size_pt=12.0)
        append_inline_latex(cp, cap_m.group(1).strip(), state, east_asia="宋体", size_pt=12.0)


def render_equation(doc: Document, anchor_el, body: str, numbered: bool, state: dict[str, Any]):
    eq_num_str = ""
    if numbered:
        state["eq"] += 1
        eq_num_str = f"({state['chap']}.{state['eq']})"

    # 使用无边框 3 列表格（12% 空 / 76% 居中公式 / 12% 右对齐编号），在 Word 中最稳固
    tbl = make_new_table_before(doc, anchor_el, 1, 3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    widths_cm = [1.8, 11.04, 1.8]
    for i, w_cm in enumerate(widths_cm):
        cell = tbl.cell(0, i)
        cell.width = Cm(w_cm)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_borders(cell, top=("none", 0), bottom=("none", 0), left=("none", 0), right=("none", 0))
        p = cell.paragraphs[0]
        set_paragraph_spacing(p, before_pt=4, after_pt=4, mult=1.15)
        if i == 1:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            omath = latex_to_omml(body)
            p._p.append(omath)
        elif i == 2 and eq_num_str:
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            r = p.add_run(eq_num_str)
            set_run_font(r, east_asia="宋体", size_pt=12.0)


def render_list(doc: Document, anchor_el, body: str, ordered: bool, state: dict[str, Any]):
    items = [it.strip() for it in re.split(r"\\item\b", body) if it.strip()]
    for idx, item in enumerate(items, start=1):
        p = make_new_paragraph_before(doc, anchor_el)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        set_paragraph_spacing(p, exact_pt=22)
        set_hanging_indent(p, left_pt=24.0, hanging_pt=24.0)
        prefix = f"[{idx}] " if ordered else "• "
        r = p.add_run(prefix)
        set_run_font(r, east_asia="宋体", size_pt=12.0)
        append_inline_latex(p, re.sub(r"\s*\n\s*", " ", item), state)


def render_heading(doc: Document, anchor_el, level: str, title: str, state: dict[str, Any]):
    p = make_new_paragraph_before(doc, anchor_el)
    if level == "chapter":
        state["chap"] += 1
        state["sec"] = state["subsec"] = state["fig"] = state["tbl"] = state["eq"] = 0
        if state["chap"] > 1:
            add_page_break_to_paragraph(p)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_spacing(p, before_pt=0, after_pt=12, mult=1.5)
        set_paragraph_outline_lvl(p, 0)
        r = p.add_run(f"第{int_to_chinese(state['chap'])}章  {title}")
        set_run_font(r, east_asia="黑体", ascii_font="Times New Roman", size_pt=15.0)
    elif level == "section":
        state["sec"] += 1
        state["subsec"] = 0
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        set_paragraph_spacing(p, before_pt=13, after_pt=13, mult=1.73)
        set_paragraph_outline_lvl(p, 1)
        r = p.add_run(f"{state['chap']}.{state['sec']} {title}")
        set_run_font(r, east_asia="黑体", ascii_font="Times New Roman", size_pt=14.0)
    elif level == "subsection":
        state["subsec"] += 1
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        set_paragraph_spacing(p, before_pt=12, after_pt=12, mult=1.73)
        p.paragraph_format.left_indent = Pt(12)
        set_paragraph_outline_lvl(p, 2)
        r = p.add_run(f"{state['chap']}.{state['sec']}.{state['subsec']} {title}")
        set_run_font(r, east_asia="黑体", ascii_font="Times New Roman", size_pt=13.0)
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        set_paragraph_spacing(p, before_pt=6, after_pt=6, exact_pt=22)
        p.paragraph_format.left_indent = Pt(24)
        r = p.add_run(title)
        set_run_font(r, east_asia="黑体", ascii_font="Times New Roman", size_pt=12.0)


def render_back_heading(doc: Document, anchor_el, title: str):
    p = make_new_paragraph_before(doc, anchor_el)
    add_page_break_to_paragraph(p)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_spacing(p, before_pt=0, after_pt=16.5, mult=1.5)
    set_paragraph_outline_lvl(p, 0)
    r = p.add_run(title)
    set_run_font(r, east_asia="黑体", ascii_font="Times New Roman", size_pt=16.0)


def render_abstract_section(doc: Document, toc_sdt_el, front_files: list[Path], state: dict[str, Any]):
    for fpath in front_files:
        for blk in parse_blocks(fpath.read_text(encoding="utf-8")):
            if blk["type"] != "env":
                continue
            env = blk["env"]
            if env == "cnabstract":
                tp = make_new_paragraph_before(doc, toc_sdt_el)
                tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                set_paragraph_spacing(tp, before_pt=17, after_pt=16.5, mult=1.5)
                r = tp.add_run("摘要")
                set_run_font(r, east_asia="黑体", ascii_font="Times New Roman", size_pt=18.0, bold=True)
                for para in re.split(r"\n\s*\n", blk["body"].strip()):
                    line = re.sub(r"\s*\n\s*", "", para).strip()
                    if not line:
                        continue
                    bp = make_new_paragraph_before(doc, toc_sdt_el)
                    bp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                    set_paragraph_spacing(bp, exact_pt=22)
                    set_first_line_indent_chars(bp, 2.0, 24.0)
                    append_inline_latex(bp, line, state, east_asia="宋体", size_pt=12.0)
                kp = make_new_paragraph_before(doc, toc_sdt_el)
                set_paragraph_spacing(kp, before_pt=12, after_pt=0, exact_pt=22)
                rk = kp.add_run("关键字：")
                set_run_font(rk, east_asia="宋体", size_pt=12.0, bold=True)
                rv = kp.add_run(blk["arg"].strip())
                set_run_font(rv, east_asia="宋体", size_pt=12.0)

            elif env == "enabstract":
                tp = make_new_paragraph_before(doc, toc_sdt_el)
                add_page_break_to_paragraph(tp)
                tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                set_paragraph_spacing(tp, before_pt=17, after_pt=16.5, mult=1.5)
                r = tp.add_run("Abstract")
                set_run_font(r, east_asia="宋体", ascii_font="Times New Roman", size_pt=18.0, bold=True)
                for para in re.split(r"\n\s*\n", blk["body"].strip()):
                    line = re.sub(r"\s*\n\s*", " ", para).strip()
                    if not line:
                        continue
                    bp = make_new_paragraph_before(doc, toc_sdt_el)
                    bp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                    set_paragraph_spacing(bp, exact_pt=22)
                    set_first_line_indent_chars(bp, 2.0, 24.0)
                    append_inline_latex(bp, line, state, east_asia="宋体", size_pt=12.0)
                kp = make_new_paragraph_before(doc, toc_sdt_el)
                set_paragraph_spacing(kp, before_pt=12, after_pt=0, exact_pt=22)
                rk = kp.add_run("Keywords: ")
                set_run_font(rk, east_asia="宋体", ascii_font="Times New Roman", size_pt=12.0, bold=True)
                rv = kp.add_run(blk["arg"].strip())
                set_run_font(rv, east_asia="宋体", ascii_font="Times New Roman", size_pt=12.0)

    # 目录前分页
    pb = make_new_paragraph_before(doc, toc_sdt_el)
    pb.add_run().add_break(WD_BREAK.PAGE)


def render_chapter_file(doc: Document, anchor_el, fpath: Path, state: dict[str, Any]):
    for blk in parse_blocks(fpath.read_text(encoding="utf-8")):
        btype = blk["type"]
        if btype == "heading":
            render_heading(doc, anchor_el, blk["level"], blk["title"], state)
        elif btype == "paragraph":
            p = make_new_paragraph_before(doc, anchor_el)
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            set_paragraph_spacing(p, exact_pt=22)
            set_first_line_indent_chars(p, 2.0, 24.0)
            append_inline_latex(p, blk["text"], state, east_asia="宋体", size_pt=12.0)
        elif btype == "env":
            env = blk["env"]
            if env == "figure":
                render_figure(doc, anchor_el, blk["body"], state, fpath.parent)
            elif env == "table":
                render_three_line_table(doc, anchor_el, blk["body"], state)
            elif env in {"equation", "align"}:
                render_equation(doc, anchor_el, blk["body"], True, state)
            elif env in {"equation*", "align*"}:
                render_equation(doc, anchor_el, blk["body"], False, state)
            elif env == "itemize":
                render_list(doc, anchor_el, blk["body"], False, state)
            elif env == "enumerate":
                render_list(doc, anchor_el, blk["body"], True, state)
            elif env == "publications":
                render_back_heading(doc, anchor_el, "攻读硕士学位期间发表论文情况")
                for sub in parse_blocks(blk["body"]):
                    if sub["type"] == "paragraph":
                        p = make_new_paragraph_before(doc, anchor_el)
                        set_paragraph_spacing(p, exact_pt=22)
                        append_inline_latex(p, sub["text"], state)
                    elif sub["type"] == "env" and sub["env"] in {"enumerate", "itemize"}:
                        render_list(doc, anchor_el, sub["body"], sub["env"] == "enumerate", state)
            elif env == "acknowledgements":
                render_back_heading(doc, anchor_el, "致谢")
                for sub in parse_blocks(blk["body"]):
                    if sub["type"] == "paragraph":
                        p = make_new_paragraph_before(doc, anchor_el)
                        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                        set_paragraph_spacing(p, exact_pt=22)
                        set_first_line_indent_chars(p, 2.0, 24.0)
                        append_inline_latex(p, sub["text"], state)


def render_bibliography(doc: Document, anchor_el, bib_entries: dict[str, dict[str, str]], state: dict[str, Any]):
    render_back_heading(doc, anchor_el, "参考文献")
    keys_to_render = state["cite_order"] if state["cite_order"] else list(bib_entries.keys())
    for idx, key in enumerate(keys_to_render, start=1):
        fields = bib_entries.get(key)
        text = format_gbt7714_entry(fields) if fields else f"[未在 refs.bib 中找到条目: {key}]"
        p = make_new_paragraph_before(doc, anchor_el)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        set_paragraph_spacing(p, exact_pt=22)
        set_hanging_indent(p, left_pt=21.0, hanging_pt=21.0)
        r = p.add_run(f"[{idx}] {text}")
        set_run_font(r, east_asia="宋体", ascii_font="Times New Roman", size_pt=10.5)


# ------------------------------------------------------------------------------
# 7. 可选：Windows 下调用本机 Word 自动刷新目录页码（跨平台安全忽略）
# ------------------------------------------------------------------------------
def try_update_toc_with_word(docx_path: Path) -> bool:
    if sys.platform != "win32":
        return False
    try:
        import subprocess
        ps_cmd = (
            f"$p = '{str(docx_path.resolve())}'; "
            "$w = New-Object -ComObject Word.Application; "
            "$w.Visible = $false; "
            "$d = $w.Documents.Open($p); "
            "foreach ($t in $d.TablesOfContents) { $t.Update() }; "
            "$d.Fields.Update() | Out-Null; "
            "$d.Save(); $d.Close(); $w.Quit()"
        )
        res = subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps_cmd],
            capture_output=True,
            text=True,
            timeout=30,
        )
        return res.returncode == 0
    except Exception:
        return False


# ------------------------------------------------------------------------------
# 8. 主流程
# ------------------------------------------------------------------------------
def export_docx(main_tex: Path, template_docx: Path, output_docx: Path, update_toc: bool = True):
    if not template_docx.exists():
        raise FileNotFoundError(f"找不到 Word 参考母版：{template_docx}")
    if not main_tex.exists():
        raise FileNotFoundError(f"找不到主 LaTeX 文件：{main_tex}")

    meta, sections = parse_main_tex(main_tex)
    bib_name = meta["bibfile"]
    if not bib_name.endswith(".bib"):
        bib_name += ".bib"
    bib_entries = parse_bibtex(main_tex.parent / bib_name)

    doc = Document(str(template_docx))
    enable_update_fields_on_open(doc)

    # 1) 更新封面与声明授权页（第 1–3 页）
    update_cover_and_declarations(doc, meta)

    # 2) 定位母版中的 3 个节边界与 TOC SDT
    body = doc.element.body
    children = list(body)
    sect_p_indices = [
        i for i, el in enumerate(children)
        if el.tag == qn("w:p") and el.find(f"{qn('w:pPr')}/{qn('w:sectPr')}") is not None
    ]
    if len(sect_p_indices) < 2:
        raise RuntimeError("参考母版分节结构异常，无法定位前置部分与正文部分边界。")

    sect1_end_idx = sect_p_indices[0]
    sect2_end_idx = sect_p_indices[1]
    final_sect_el = children[-1]  # <w:sectPr>

    # 寻找第 2 节中的 TOC <w:sdt>
    toc_sdt_el = None
    for el in children[sect1_end_idx + 1 : sect2_end_idx]:
        if el.tag == qn("w:sdt"):
            toc_sdt_el = el
            break
    if toc_sdt_el is None:
        raise RuntimeError("参考母版中未找到目录域（w:sdt）。")

    # 清除第 2 节中位于 TOC 之前的旧摘要示例段落，以及 TOC 之后到分节符之间的多余空行
    seen_toc = False
    for el in list(children[sect1_end_idx + 1 : sect2_end_idx]):
        if el is toc_sdt_el:
            seen_toc = True
            continue
        if not seen_toc:
            body.remove(el)
        else:
            body.remove(el)

    # 清除第 3 节中所有的旧正文示例段落与表格（保留末尾 <w:sectPr>）
    for el in list(children[sect2_end_idx + 1 : -1]):
        body.remove(el)

    # 3) 预扫描标签编号并写入中英文摘要、正文各章、参考文献与后置章节
    labels = prescan_labels(sections["main"])
    state: dict[str, Any] = {
        "chap": 0, "sec": 0, "subsec": 0, "fig": 0, "tbl": 0, "eq": 0,
        "labels": labels, "cite_map": {}, "cite_order": [],
    }

    render_abstract_section(doc, toc_sdt_el, sections["front"], state)

    for chap_file in sections["main"]:
        render_chapter_file(doc, final_sect_el, chap_file, state)

    render_bibliography(doc, final_sect_el, bib_entries, state)

    for back_file in sections["back"]:
        render_chapter_file(doc, final_sect_el, back_file, state)

    output_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_docx))
    print(f"[OK] 已生成原生 Word 文档：{output_docx}")

    if update_toc and try_update_toc_with_word(output_docx):
        print("[OK] 已调用本机 Microsoft Word 自动刷新目录与页码。")
    else:
        print("[TIP] 首次在 Word / WPS 中打开时，如提示“更新域”请点击“是”（或右键目录 -> 更新域）以同步最新页码。")


def main():
    parser = argparse.ArgumentParser(description="将 LaTeX 学位论文一键导出为原生 .docx 文档")
    parser.add_argument("--main", type=Path, default=REPO_ROOT / "main.tex", help="主 .tex 文件路径（默认：main.tex）")
    parser.add_argument(
        "--template",
        type=Path,
        default=REPO_ROOT / "assets" / "reference_template.docx",
        help="Word 参考母版路径（默认：assets/reference_template.docx）",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=REPO_ROOT / "main.docx",
        help="输出 .docx 文件路径（默认：main.docx）",
    )
    parser.add_argument(
        "--no-word-update",
        action="store_true",
        help="跳过 Windows 下自动调用 Word 刷新目录的步骤",
    )
    args = parser.parse_args()
    export_docx(args.main, args.template, args.output, update_toc=not args.no_word_update)


if __name__ == "__main__":
    main()
