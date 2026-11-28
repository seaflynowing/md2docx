#!/usr/bin/env python3
"""md2docx —— Markdown 转中文公文版式 Word 文档。

样式基准来自 ../assets/reference.docx（由 WPS zh_CN Normal.dotm 转换而来）：
A4 21.0x29.7cm，上 3.80 / 下 3.60 / 左 2.70 / 右 2.50 cm，
正文 仿宋_GB2312 三号（16pt）固定行距 28 磅，
标题一 方正小标宋简体 二号，标题二 黑体 三号，页脚居中 "— 页码 —"。

注意：该模板只有 Normal / Heading 1 / Heading 2 三个段落样式，没有
List Bullet / List Number / Table Grid / Heading 3 / Title，
所以本脚本对列表、表格、三级标题一律手工设格式，不依赖模板补齐。

用法:
    python md2docx.py 输入.md [-o 输出.docx] [--template 模板.docx]
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

# ---------------------------------------------------------------- 版式常量
# 需要另一种版式时只改这里：字体、字号、缩进、行距。
CFG = {
    "body_font": "仿宋_GB2312",
    "body_size": 16,          # 三号
    "h1_font": "方正小标宋简体",
    "h1_size": 22,            # 二号
    "h2_font": "黑体",
    "h2_size": 16,
    "h3_font": "楷体_GB2312",
    "h3_size": 16,
    "table_font": "仿宋_GB2312",
    "table_size": 10.5,       # 五号
    "code_font": "Consolas",
    "code_size": 10.5,        # 五号
    "quote_font": "楷体_GB2312",
    "first_line_chars": 2,    # 正文首行缩进 2 字符
    "line_exact_pt": 28,
    "table_total_cm": 15.8,   # 版心宽 = 21.0 - 2.70 - 2.50
}

DEFAULT_TEMPLATE = Path(__file__).resolve().parent.parent / "assets" / "reference.docx"

INLINE = re.compile(r"(\*\*.+?\*\*|__.+?__|\*[^*\n]+?\*|`[^`\n]+?`)")
HEADING = re.compile(r"^(#{1,6})\s+(.*)$")
ORDERED = re.compile(r"^\s*(\d+)[.)]\s+(.*)$")
BULLET = re.compile(r"^\s*[-*+]\s+(.*)$")
TABLE_ROW = re.compile(r"^\s*\|(.+?)\|\s*$")
TABLE_SEP = re.compile(r"^\s*\|[\s:|-]+\|\s*$")
FENCE = re.compile(r"^\s*```")


# ---------------------------------------------------------------- 底层工具
def set_run_font(run, font=None, size=None, bold=None, italic=None, color=None):
    """设置 run 的中西文字体；中文必须写 w:eastAsia，否则只改西文。"""
    if font:
        run.font.name = font
        rpr = run._element.get_or_add_rPr()
        rfonts = rpr.find(qn("w:rFonts"))
        if rfonts is None:
            rfonts = OxmlElement("w:rFonts")
            rpr.insert(0, rfonts)
        rfonts.set(qn("w:eastAsia"), font)
        rfonts.set(qn("w:ascii"), font)
        rfonts.set(qn("w:hAnsi"), font)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    if color is not None:
        run.font.color.rgb = RGBColor(*color)
    return run


def add_inline(paragraph, text, base_font=None, base_size=None, bold_default=None):
    """按 **粗体** / *斜体* / `代码` 切成多个 run。"""
    for piece in INLINE.split(text):
        if not piece:
            continue
        if piece.startswith("**") and piece.endswith("**"):
            set_run_font(paragraph.add_run(piece[2:-2]), base_font, base_size, True)
        elif piece.startswith("__") and piece.endswith("__"):
            set_run_font(paragraph.add_run(piece[2:-2]), base_font, base_size, True)
        elif piece.startswith("`") and piece.endswith("`"):
            set_run_font(paragraph.add_run(piece[1:-1]), CFG["code_font"], CFG["code_size"])
        elif piece.startswith("*") and piece.endswith("*"):
            set_run_font(paragraph.add_run(piece[1:-1]), base_font, base_size, bold_default, italic=True)
        else:
            set_run_font(paragraph.add_run(piece), base_font, base_size, bold_default)
    return paragraph


def indent(p, first_line_chars=0, left_chars=0, hanging_chars=0, size_pt=16):
    """按字符单位设缩进。字符单位只有 w:*Chars 属性支持，按磅换算会漂移。"""
    ind = p._p.get_or_add_pPr().get_or_add_ind()
    for attr in ("firstLine", "hanging", "firstLineChars", "hangingChars"):
        if ind.get(qn(f"w:{attr}")) is not None:
            del ind.attrib[qn(f"w:{attr}")]
    if first_line_chars:
        ind.set(qn("w:firstLineChars"), str(int(first_line_chars * 100)))
        ind.set(qn("w:firstLine"), str(int(first_line_chars * size_pt * 20)))
    if left_chars:
        ind.set(qn("w:leftChars"), str(int(left_chars * 100)))
        ind.set(qn("w:left"), str(int(left_chars * size_pt * 20)))
    if hanging_chars:
        ind.set(qn("w:hangingChars"), str(int(hanging_chars * 100)))
        ind.set(qn("w:hanging"), str(int(hanging_chars * size_pt * 20)))
    return p


def para(doc, style=None):
    """样式缺失时退回 Normal，保证模板精简也不会中断生成。"""
    if style:
        try:
            doc.styles[style]
            return doc.add_paragraph(style=style)
        except KeyError:
            pass
    return doc.add_paragraph()


def table_borders(table, sz=4):
    """模板没有 Table Grid 样式，直接写 tblBorders。"""
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    look = tbl_pr.find(qn("w:tblLook"))
    if look is not None:
        look.addprevious(borders)
    else:
        tbl_pr.append(borders)


def shade(cell, fill="F2F2F2"):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def clear_body(doc):
    """保留 sectPr（页面设置 + 页脚页码），清掉模板自带的空段落。"""
    body = doc.element.body
    for child in list(body.iterchildren()):
        if child.tag != qn("w:sectPr"):
            body.remove(child)


# ---------------------------------------------------------------- 块级渲染
def emit_heading(doc, text, level):
    if level == 1:
        p = para(doc, "Heading 1")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(18)
        indent(p, 0, 0, 0, CFG["h1_size"])
        for run in p.runs:
            set_run_font(run, CFG["h1_font"], CFG["h1_size"])
        add_inline(p, text, CFG["h1_font"], CFG["h1_size"])
    elif level == 2:
        p = para(doc, "Heading 2")
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(6)
        indent(p, CFG["first_line_chars"], 0, 0, CFG["h2_size"])
        add_inline(p, text, CFG["h2_font"], CFG["h2_size"])
    else:
        # 模板没有 Heading 3 及更深，手工给楷体加粗
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(6)
        indent(p, CFG["first_line_chars"], 0, 0, CFG["h3_size"])
        add_inline(p, text, CFG["h3_font"], CFG["h3_size"], bold_default=True)
    return p


def emit_paragraph(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    indent(p, CFG["first_line_chars"], 0, 0, CFG["body_size"])
    return add_inline(p, text, CFG["body_font"], CFG["body_size"])


def emit_list_item(doc, text, marker):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    indent(p, 0, CFG["first_line_chars"], 1.5, CFG["body_size"])
    set_run_font(p.add_run(marker), CFG["body_font"], CFG["body_size"])
    return add_inline(p, text, CFG["body_font"], CFG["body_size"])


def emit_quote(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    indent(p, 0, CFG["first_line_chars"], 0, CFG["body_size"])
    return add_inline(p, text, CFG["quote_font"], CFG["body_size"])


def display_width(text):
    """全角按 2、半角按 1 估算显示宽度，用于分配列宽。"""
    return sum(2 if ord(ch) > 0x2E7F else 1 for ch in text) or 1


def column_widths(rows, cols, total_cm):
    """以均分为基准，长列最多放宽到 1.6 倍，短列兜底 0.75 倍。

    纯按内容比例分配会把"完成率/103.0%"这类短数字列压到折行。
    """
    ideal = []
    # 1 个 display_width 单位 = 半个全角字，宽度随表内字号缩放，不要写死
    unit_cm = CFG["table_size"] * 0.03528 / 2
    for j in range(cols):
        widest = max(display_width(r[j] if j < len(r) else "") for r in rows)
        ideal.append(widest * unit_cm + 0.5)
    avg = total_cm / cols
    capped = [min(max(w, avg * 0.75), avg * 1.6) for w in ideal]
    total = sum(capped)
    return [w * total_cm / total for w in capped]


def emit_table(doc, rows):
    cols = max(len(r) for r in rows)
    table = doc.add_table(rows=len(rows), cols=cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table_borders(table)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tbl_pr = table._tbl.tblPr
    look = tbl_pr.find(qn("w:tblLook"))
    if look is not None:
        look.addprevious(layout)
    else:
        tbl_pr.append(layout)

    widths = column_widths(rows, cols, CFG["table_total_cm"])
    grid_cols = table._tbl.tblGrid.gridCol_lst
    for j, width in enumerate(widths):
        length = Cm(width)
        for cell in table.columns[j].cells:
            cell.width = length
        # _Column.width 只改单元格，tblGrid 必须同步，否则 Word 里列宽不生效
        grid_cols[j].set(qn("w:w"), str(int(length.twips)))

    for i, row in enumerate(rows):
        for j in range(cols):
            cell = table.cell(i, j)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            # 单元格不继承正文的 28 磅固定行距，否则小字号会显得松散
            p.paragraph_format.line_spacing = Pt(CFG["table_size"] * 1.5)
            indent(p, 0, 0, 0, CFG["table_size"])
            text = row[j] if j < len(row) else ""
            run = p.add_run(text)
            set_run_font(run, CFG["table_font"], CFG["table_size"], bold=(i == 0))
        if i == 0:
            for j in range(cols):
                shade(table.cell(i, j))
    # 表格后留一个空段，避免与下文粘连
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(0)
    spacer.paragraph_format.line_spacing = Pt(12)
    set_run_font(spacer.add_run(""), CFG["body_font"], 6)
    return table


def emit_code(doc, lines):
    for line in lines:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        indent(p, 0, CFG["first_line_chars"], 0, CFG["code_size"])
        set_run_font(p.add_run(line if line else " "), CFG["code_font"], CFG["code_size"])


# ---------------------------------------------------------------- 主流程
def convert(src, dst, template=None):
    template = Path(template) if template else DEFAULT_TEMPLATE
    doc = Document(template)
    clear_body(doc)

    lines = Path(src).read_text(encoding="utf-8").splitlines()
    i, n = 0, len(lines)
    buffer: list[str] = []
    stats = {"heading": 0, "para": 0, "list": 0, "table": 0, "code": 0, "quote": 0}

    def flush():
        nonlocal buffer
        if not buffer:
            return
        text = "".join(s.strip() for s in buffer).strip()
        buffer = []
        if text:
            emit_paragraph(doc, text)
            stats["para"] += 1

    while i < n:
        line = lines[i]
        stripped = line.strip()

        if not stripped:
            flush()
            i += 1
            continue

        # 代码块
        if FENCE.match(line):
            flush()
            i += 1
            block = []
            while i < n and not FENCE.match(lines[i]):
                block.append(lines[i])
                i += 1
            i += 1
            emit_code(doc, block)
            stats["code"] += 1
            continue

        # 表格：当前行是 |...| 且下一行是分隔行
        if TABLE_ROW.match(stripped) and i + 1 < n and TABLE_SEP.match(lines[i + 1]):
            flush()
            rows = []
            while i < n:
                current = lines[i].strip()
                if TABLE_SEP.match(lines[i]):
                    i += 1
                    continue
                if not TABLE_ROW.match(current):
                    break
                rows.append([c.strip() for c in TABLE_ROW.match(current).group(1).split("|")])
                i += 1
            emit_table(doc, rows)
            stats["table"] += 1
            continue

        # 标题
        m = HEADING.match(stripped)
        if m:
            flush()
            emit_heading(doc, m.group(2).strip(), len(m.group(1)))
            stats["heading"] += 1
            i += 1
            continue

        # 有序列表：保留原序号
        m = ORDERED.match(stripped)
        if m:
            flush()
            emit_list_item(doc, m.group(2), f"{m.group(1)}. ")
            stats["list"] += 1
            i += 1
            continue

        # 无序列表
        m = BULLET.match(stripped)
        if m:
            flush()
            emit_list_item(doc, m.group(1), "• ")
            stats["list"] += 1
            i += 1
            continue

        # 引用
        if stripped.startswith(">"):
            flush()
            emit_quote(doc, stripped.lstrip(">").strip())
            stats["quote"] += 1
            i += 1
            continue

        # 分隔线（--- / ***）单独成行：忽略，交给空行处理
        if re.fullmatch(r"[-*_]{3,}", stripped):
            flush()
            i += 1
            continue

        buffer.append(stripped)
        i += 1

    flush()
    doc.save(dst)
    return stats


def main(argv=None):
    ap = argparse.ArgumentParser(description="Markdown -> 中文公文版式 docx")
    ap.add_argument("input", help="输入 .md 文件")
    ap.add_argument("-o", "--output", help="输出 .docx；默认同名同目录")
    ap.add_argument("--template", help="样式模板 .docx；默认 assets/reference.docx")
    args = ap.parse_args(argv)

    src = Path(args.input)
    if not src.exists():
        print(f"输入不存在: {src}", file=sys.stderr)
        return 2
    dst = Path(args.output) if args.output else src.with_suffix(".docx")
    dst.parent.mkdir(parents=True, exist_ok=True)

    stats = convert(src, dst, args.template)
    print(f"OK -> {dst}  ({dst.stat().st_size} bytes)")
    print("  段落 {para} / 标题 {heading} / 列表 {list} / 表格 {table} / 代码 {code} / 引用 {quote}".format(**stats))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
