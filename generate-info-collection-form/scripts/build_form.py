#!/usr/bin/env python3
"""Build 软著信息采集表，版式对齐用户提供的两列表格截图。"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

try:
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
except ImportError:
    sys.stderr.write("缺少 python-docx，请先执行: pip3 install python-docx\n")
    sys.exit(1)

CN_FONT = "宋体"
ASCII_FONT = "Times New Roman"
SIZE = 11
BLUE = RGBColor(0x4F, 0x81, 0xBD)
BLUE_HINT = RGBColor(0x5B, 0x9B, 0xD5)
RED = RGBColor(0xFF, 0x00, 0x00)
BLACK = RGBColor(0x00, 0x00, 0x00)
GRAY = RGBColor(0x80, 0x80, 0x80)

# 左列约 38%，右列 62%
LEFT_DXA = 3400
RIGHT_DXA = 5600


def set_run_font(run, size=SIZE, bold=False, color=None, italic=False):
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = color
    run.font.name = ASCII_FONT
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), ASCII_FONT)
    rFonts.set(qn("w:hAnsi"), ASCII_FONT)
    rFonts.set(qn("w:eastAsia"), CN_FONT)


def shade(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), hex_color)
    shd.set(qn("w:val"), "clear")
    tcPr.append(shd)


def v_align(cell, val="top"):
    tcPr = cell._tc.get_or_add_tcPr()
    el = OxmlElement("w:vAlign")
    el.set(qn("w:val"), val)
    tcPr.append(el)


def set_cell_width(cell, dxa):
    tcPr = cell._tc.get_or_add_tcPr()
    tcW = OxmlElement("w:tcW")
    tcW.set(qn("w:w"), str(dxa))
    tcW.set(qn("w:type"), "dxa")
    tcPr.append(tcW)


def set_table_width(table, dxa=9000):
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else OxmlElement("w:tblPr")
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(dxa))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)


def set_row_height(row, twips):
    tr = row._tr
    trPr = tr.get_or_add_trPr()
    trHeight = OxmlElement("w:trHeight")
    trHeight.set(qn("w:val"), str(twips))
    trHeight.set(qn("w:hRule"), "atLeast")
    trPr.append(trHeight)


def prevent_row_split(row):
    tr = row._tr
    trPr = tr.get_or_add_trPr()
    cant = OxmlElement("w:cantSplit")
    trPr.append(cant)


def style_p(p, align="left"):
    p.alignment = {
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
    }[align]
    pf = p.paragraph_format
    pf.space_before = Pt(4)
    pf.space_after = Pt(4)
    pf.line_spacing = 1.15
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE


def write_parts(cell, parts, *, align="left", valign="top", size=SIZE):
    v_align(cell, valign)
    p = cell.paragraphs[0]
    p.text = ""
    style_p(p, align)
    for item in parts:
        text, bold, color = item[0], item[1], item[2]
        italic = item[3] if len(item) > 3 else False
        sz = item[4] if len(item) > 4 else size
        if text is None:
            continue
        run = p.add_run(str(text))
        set_run_font(run, size=sz, bold=bold, color=color, italic=italic)


def write_multiline(cell, text, *, color, italic=False, bold=False, align="left"):
    v_align(cell, "center")
    lines = str(text).split("\n") or [""]
    p = cell.paragraphs[0]
    p.text = ""
    style_p(p, align)
    run = p.add_run(lines[0])
    set_run_font(run, bold=bold, color=color, italic=italic)
    for line in lines[1:]:
        np = cell.add_paragraph()
        style_p(np, align)
        r = np.add_run(line)
        set_run_font(r, bold=bold, color=color, italic=italic)


def is_empty(value) -> bool:
    if value is None:
        return True
    if isinstance(value, list):
        return not [x for x in value if str(x).strip()]
    return not str(value).strip()


# key, label_parts, placeholder, value_style: blue|red|black, min_height_twips
ROWS = [
    ("software_full_name", [("软件全称:", True, BLACK)], "（请填写软件全称）", "blue", 400),
    (
        "software_short_name",
        [("软件简称", True, BLACK), ("（选填）", True, RED), ("：", True, BLACK)],
        "（选填）",
        "blue",
        400,
    ),
    (
        "version",
        [("版本号", True, BLACK), ("（默认 V1.0）", True, RED), ("：", True, BLACK)],
        "V1.0",
        "blue",
        400,
    ),
    (
        "category",
        [("软件分类", True, BLACK), ("（四选一）", True, RED), ("：", True, BLACK)],
        "（应用软件 / 嵌入式软件 / 操作系统 / 支持软件）",
        "blue",
        400,
    ),
    (
        "complete_date",
        [("软件开发完成日期:", True, BLACK)],
        "（公司注册日期4个月之后的任意一天）",
        "hint",
        900,
    ),
    (
        "published",
        [("是否发表", True, BLACK), ("（未发表/已发表）", True, RED), ("：", True, BLACK)],
        "（未发表/已发表）",
        "red_bold",
        400,
    ),
    (
        "publish_date",
        [("发表日期", True, BLACK), ("（未发表不填）", True, RED), ("：", True, BLACK)],
        "（软件开发完成日期后一天起）",
        "hint",
        400,
    ),
    (
        "dev_hardware",
        [("开发的硬件环境\n", True, BLACK), ("（50字内）", True, RED)],
        "（50字内）",
        "red",
        700,
    ),
    (
        "run_hardware",
        [("运行的硬件环境\n", True, BLACK), ("（50字内）", True, RED)],
        "（50字内）",
        "red",
        700,
    ),
    (
        "dev_os",
        [("开发该软件的操作系统", True, BLACK), ("（50字内）", True, RED)],
        "（50字内）",
        "red",
        700,
    ),
    (
        "dev_tools",
        [("软件开发环境 / 开发工具\n", True, BLACK), ("（50字内）", True, RED)],
        "（50字内）",
        "red",
        700,
    ),
    (
        "run_platform",
        [("该软件的运行平台 / 操作系统", True, BLACK), ("（50字内）", True, RED)],
        "（50字内）",
        "red",
        700,
    ),
    (
        "run_support",
        [("软件运行支持软件：", True, BLACK), ("（50字内）", True, RED)],
        "（50字内）",
        "red",
        700,
    ),
    ("languages", [("编程语言:", True, BLACK)], "（请填写编程语言）", "black", 400),
    ("loc", [("源程序量:", True, BLACK)], "（请填写源程序量，如 39734行）", "hint", 400),
    (
        "purpose",
        [("开发目的", True, BLACK), ("（最多50字）", True, RED)],
        "（最多50字）",
        "black",
        700,
    ),
    (
        "industry",
        [("面向领域/行业", True, BLACK), ("（最多50字）", True, RED)],
        "（最多50字）",
        "black",
        700,
    ),
    (
        "main_functions",
        [("软件的主要功能", True, BLACK), ("（最多200字）", True, RED)],
        "（最多200字，建议编号分条）",
        "red",
        1200,
    ),
    (
        "tech_tags",
        [("上面技术特点标签必选", True, BLACK), ("（最多选三项）", True, RED)],
        "（最多选三项，如 app）",
        "blue",
        500,
    ),
    (
        "tech_features",
        [("软件的技术特点：", True, BLACK), ("（最多100字）", True, RED)],
        "（最多100字）",
        "red",
        1200,
    ),
]


def display(key, data) -> str:
    if key == "tech_tags":
        tags = data.get("tech_tags") or []
        if isinstance(tags, str):
            return tags.strip()
        return " ".join(str(t).strip() for t in tags if str(t).strip())
    return str(data.get(key) or "").strip()


def apply_value(cell, text, style):
    if style == "hint":
        write_multiline(cell, text, color=BLUE_HINT, italic=True)
    elif style == "blue":
        write_multiline(cell, text, color=BLUE)
    elif style == "red":
        write_multiline(cell, text, color=RED)
    elif style == "red_bold":
        write_multiline(cell, text, color=RED, bold=True)
    else:
        write_multiline(cell, text, color=BLACK)


class FormBuilder:
    def __init__(self, data: dict):
        self.data = data
        self.doc = Document()
        self._setup()

    def _setup(self):
        section = self.doc.sections[0]
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.left_margin = Cm(1.8)
        section.right_margin = Cm(1.8)
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.header_distance = Cm(0.8)

        hp = section.header.paragraphs[0]
        hp.text = ""
        hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = hp.add_run("sichuanruidun")
        set_run_font(run, size=9, color=GRAY)

        section.footer.paragraphs[0].text = ""

    def _add_row(self, table, label_parts, value_text, *, empty, style, height):
        row = table.add_row()
        prevent_row_split(row)
        set_row_height(row, height)
        left, right = row.cells
        set_cell_width(left, LEFT_DXA)
        set_cell_width(right, RIGHT_DXA)

        # 左列支持换行标签
        v_align(left, "center")
        p = left.paragraphs[0]
        p.text = ""
        style_p(p, "left")
        for item in label_parts:
            text = item[0]
            bold, color = item[1], item[2]
            if "\n" in str(text):
                chunks = str(text).split("\n")
                run = p.add_run(chunks[0])
                set_run_font(run, bold=bold, color=color)
                for chunk in chunks[1:]:
                    np = left.add_paragraph()
                    style_p(np, "left")
                    p = np
                    run = p.add_run(chunk)
                    set_run_font(run, bold=bold, color=color)
            else:
                run = p.add_run(str(text))
                set_run_font(run, bold=bold, color=color)

        if empty:
            apply_value(right, value_text, "hint")
        else:
            apply_value(right, value_text, style)
        return row

    def build(self):
        table = self.doc.add_table(rows=1, cols=2)
        table.style = "Table Grid"
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        set_table_width(table)

        # 合并标题行
        title_row = table.rows[0]
        set_row_height(title_row, 500)
        title_row.cells[0].merge(title_row.cells[1])
        write_parts(
            title_row.cells[0],
            [("软著信息采集表", True, BLACK, False, 16)],
            align="center",
            valign="center",
            size=16,
        )

        for key, label_parts, placeholder, style, height in ROWS:
            raw = display(key, self.data)
            if key == "version" and not raw:
                raw = "V1.0"
            empty = is_empty(raw)
            self._add_row(
                table,
                label_parts,
                placeholder if empty else raw,
                empty=empty,
                style=style,
                height=height,
            )

        applicants = list(self.data.get("applicants") or [])
        while len(applicants) < 4:
            applicants.append({"name": "", "id_code": "", "region": ""})

        section_row = table.add_row()
        section_row.cells[0].merge(section_row.cells[1])
        write_parts(
            section_row.cells[0],
            [("以下填写申请人信息：", True, BLACK)],
            align="left",
            valign="center",
        )

        person_fields = [
            ("name", [("公司名称/个人姓名:", True, BLACK)], "（请填写公司名称或个人姓名）"),
            ("id_code", [("统一社会信用代码:", True, BLACK)], "（请填写统一社会信用代码或身份证号）"),
            (
                "region",
                [
                    ("省份的提供省份和城市名称", True, BLACK),
                    ("（如：四川/成都）", True, RED),
                    ("：", True, BLACK),
                ],
                "（如：四川/成都）",
            ),
        ]
        for person in applicants[:4]:
            for key, label, hint in person_fields:
                val = (person.get(key) or "").strip()
                self._add_row(
                    table,
                    label,
                    hint if not val else val,
                    empty=not val,
                    style="black",
                    height=400,
                )

        note = table.add_row()
        note.cells[0].merge(note.cells[1])
        write_parts(
            note.cells[0],
            [("重要提示：最后需要公司或个人确认实名通过", True, RED)],
            align="center",
            valign="center",
        )
        return self.doc


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", "-i", required=True)
    parser.add_argument("--output", "-o", required=True)
    args = parser.parse_args()
    data = json.loads(Path(args.input).read_text(encoding="utf-8"))
    out = Path(args.output)
    out.parent.mkdir(parents=True, exist_ok=True)
    FormBuilder(data).build().save(str(out))
    print(f"已生成: {out.resolve()}")


if __name__ == "__main__":
    main()
