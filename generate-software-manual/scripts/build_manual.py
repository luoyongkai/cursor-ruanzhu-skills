#!/usr/bin/env python3
"""Build a Chinese software manual .docx from content.json."""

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
CN_HEI = "黑体"
PLACEHOLDER_FILL = "D9D9D9"


def set_run_font(run, name=CN_FONT, size=12, bold=False, color=None):
    run.bold = bold
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = color
    run.font.name = name
    r = run._element
    rPr = r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), "Times New Roman" if name == CN_FONT else name)
    rFonts.set(qn("w:hAnsi"), "Times New Roman" if name == CN_FONT else name)
    rFonts.set(qn("w:eastAsia"), name)


def set_paragraph_spacing(p, before=0, after=6, line=22, first_line=None):
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = Pt(line)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    if first_line is not None:
        pf.first_line_indent = Cm(first_line)


def shade_cell(cell, hex_color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), hex_color)
    shd.set(qn("w:val"), "clear")
    tcPr.append(shd)


def set_cell_borders(cell, color="808080"):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "12")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        tcBorders.append(el)
    tcPr.append(tcBorders)


def add_page_break(doc):
    p = doc.add_paragraph()
    run = p.add_run()
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "page")
    run._element.append(br)


def add_paragraph_bottom_border(paragraph, color="999999", sz="6"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), sz)
    bottom.set(qn("w:space"), "4")
    bottom.set(qn("w:color"), color)
    pBdr.append(bottom)
    pPr.append(pBdr)


def add_field_run(paragraph, instruction, font_size=9):
    """Insert a Word field such as PAGE or NUMPAGES."""
    r1 = paragraph.add_run()
    set_run_font(r1, size=font_size)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    r1._element.append(begin)

    r2 = paragraph.add_run()
    set_run_font(r2, size=font_size)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = instruction
    r2._element.append(instr)

    r3 = paragraph.add_run()
    set_run_font(r3, size=font_size)
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    r3._element.append(end)


class ManualBuilder:
    def __init__(self, data: dict):
        self.data = data
        self.doc = Document()
        self.fig_no = 0
        self._setup_styles()
        self._setup_header_footer()

    def _header_text(self):
        custom = (self.data.get("header") or "").strip()
        if custom:
            return custom
        title = (self.data.get("title") or "软件说明书").strip()
        version = (self.data.get("version") or "").strip()
        return f"{title} {version}".strip()

    def _setup_header_footer(self):
        """页眉：软件名称 + 版本（左对齐、灰色、底部分隔线）；页脚：第 n 页。"""
        section = self.doc.sections[0]
        section.header_distance = Cm(1.5)
        section.footer_distance = Cm(1.5)
        section.different_first_page_header_footer = False

        header = section.header
        header.is_linked_to_previous = False
        hp = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
        hp.text = ""
        hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
        set_paragraph_spacing(hp, before=0, after=2, line=16, first_line=0)
        run = hp.add_run(self._header_text())
        set_run_font(run, CN_FONT, size=9, color=RGBColor(0x55, 0x55, 0x55))
        add_paragraph_bottom_border(hp)

        footer = section.footer
        footer.is_linked_to_previous = False
        fp = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        fp.text = ""
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_spacing(fp, before=2, after=0, line=16, first_line=0)
        r_left = fp.add_run("第 ")
        set_run_font(r_left, CN_FONT, size=9)
        add_field_run(fp, " PAGE ", font_size=9)
        r_right = fp.add_run(" 页")
        set_run_font(r_right, CN_FONT, size=9)

    def _setup_styles(self):
        section = self.doc.sections[0]
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)
        section.top_margin = Cm(2.8)
        section.bottom_margin = Cm(2.5)

        normal = self.doc.styles["Normal"]
        normal.font.name = CN_FONT
        normal.font.size = Pt(12)
        rPr = normal.element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.append(rFonts)
        rFonts.set(qn("w:ascii"), "Times New Roman")
        rFonts.set(qn("w:hAnsi"), "Times New Roman")
        rFonts.set(qn("w:eastAsia"), CN_FONT)

        for style_name, size, before, after in (
            ("Title", 22, 0, 12),
            ("Heading 1", 16, 18, 10),
            ("Heading 2", 14, 14, 8),
            ("Heading 3", 12, 12, 6),
        ):
            st = self.doc.styles[style_name]
            st.font.color.rgb = RGBColor(0, 0, 0)
            st.font.bold = True
            st.font.size = Pt(size)
            st.font.name = CN_HEI
            rPr = st.element.get_or_add_rPr()
            rFonts = rPr.find(qn("w:rFonts"))
            if rFonts is None:
                rFonts = OxmlElement("w:rFonts")
                rPr.append(rFonts)
            rFonts.set(qn("w:ascii"), CN_HEI)
            rFonts.set(qn("w:hAnsi"), CN_HEI)
            rFonts.set(qn("w:eastAsia"), CN_HEI)
            st.paragraph_format.space_before = Pt(before)
            st.paragraph_format.space_after = Pt(after)

    def add_heading_cn(self, text, level):
        h = self.doc.add_heading(text, level=level)
        for run in h.runs:
            set_run_font(run, CN_HEI, size={1: 16, 2: 14, 3: 12}[level], bold=True)
        return h

    def add_body(self, text, first_line=0.74):
        if not text:
            return
        for block in str(text).split("\n\n"):
            block = block.strip()
            if not block:
                continue
            p = self.doc.add_paragraph()
            set_paragraph_spacing(p, after=8, first_line=first_line)
            run = p.add_run(block.replace("\n", ""))
            set_run_font(run, size=12)

    def add_bullets(self, items, prefix="· "):
        for item in items or []:
            p = self.doc.add_paragraph()
            set_paragraph_spacing(p, after=4, first_line=0)
            p.paragraph_format.left_indent = Cm(0.74)
            run = p.add_run(f"{prefix}{item}")
            set_run_font(run, size=12)

    def add_numbered(self, items):
        for i, item in enumerate(items or [], 1):
            text = str(item).strip()
            if text[:2].rstrip(".").isdigit() or (len(text) > 1 and text[0].isdigit() and text[1] in ".、"):
                line = text
            else:
                line = f"{i}. {text}"
            p = self.doc.add_paragraph()
            set_paragraph_spacing(p, after=4, first_line=0)
            p.paragraph_format.left_indent = Cm(0.74)
            run = p.add_run(line)
            set_run_font(run, size=12)

    def add_label_para(self, label, body=""):
        p = self.doc.add_paragraph()
        set_paragraph_spacing(p, before=8, after=4, first_line=0)
        run = p.add_run(label)
        set_run_font(run, CN_HEI, size=12, bold=True)
        if body:
            run2 = p.add_run(body)
            set_run_font(run2, size=12)

    def add_tagged(self, tag, body):
        if not body:
            return
        p = self.doc.add_paragraph()
        set_paragraph_spacing(p, before=6, after=6, first_line=0)
        run = p.add_run(f"{tag}")
        set_run_font(run, CN_HEI, size=12, bold=True)
        run2 = p.add_run(str(body))
        set_run_font(run2, size=12)

    def add_figure(self, caption: str, hint: str):
        self.fig_no += 1
        table = self.doc.add_table(rows=1, cols=1)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = True
        cell = table.cell(0, 0)
        shade_cell(cell, PLACEHOLDER_FILL)
        set_cell_borders(cell)
        cell.width = Cm(15.5)

        inner = cell.paragraphs[0]
        inner.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_spacing(inner, before=28, after=4, line=20, first_line=0)
        r = inner.add_run("【请在此处插入截图】")
        set_run_font(r, CN_HEI, size=14, bold=True, color=RGBColor(0x55, 0x55, 0x55))

        p2 = cell.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_spacing(p2, before=4, after=8, line=18, first_line=0)
        r2 = p2.add_run("人工配图占位 · 删除本框文字后粘贴图片")
        set_run_font(r2, size=10, color=RGBColor(0x66, 0x66, 0x66))

        cap = self.doc.add_paragraph()
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_spacing(cap, before=6, after=2, first_line=0)
        rc = cap.add_run(f"图 {self.fig_no}  {caption}（预留配图位置）")
        set_run_font(rc, size=10, bold=True)

        if hint:
            hp = self.doc.add_paragraph()
            hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
            set_paragraph_spacing(hp, before=0, after=12, first_line=0)
            rh = hp.add_run(f"拍摄说明：{hint}")
            set_run_font(rh, size=10, color=RGBColor(0x33, 0x33, 0x33))

    def add_figure_list(self, figures):
        for fig in figures or []:
            if isinstance(fig, str):
                self.add_figure(fig, "")
            else:
                self.add_figure(fig.get("caption") or "界面截图", fig.get("hint") or "")

    def render_feature_block(self, item: dict, heading_level=None, heading_text=None):
        if heading_text:
            self.add_heading_cn(heading_text, heading_level)

        intro = item.get("intro") or item.get("purpose") or ""
        entry = item.get("entry") or ""
        ui = item.get("ui") or []
        steps = item.get("steps") or []
        result = item.get("result") or ""
        exceptions = item.get("exceptions") or ""
        notes = item.get("notes") or ""

        has_detail = intro or entry or ui or steps
        if has_detail:
            self.add_label_para("（1）功能介绍")
            self.add_body(intro or "（请根据源码补充本功能用途与适用场景。）")
            self.add_label_para("（2）功能入口")
            self.add_body(entry or "（请根据导航与跳转补充入口。）", first_line=0.74)
            self.add_label_para("（3）界面说明")
            if ui:
                self.add_bullets(ui)
            else:
                self.add_body("（请列出顶栏、字段、按钮与空态。）")
            self.add_label_para("（4）操作流程")
            if steps:
                self.add_numbered(steps)
            else:
                self.add_body("（请按进入到完成的顺序列出步骤。）")
            self.add_tagged("【结果判据】", result or "界面进入对应页面且无错误提示。")
            self.add_tagged("【异常与限制】", exceptions or "权限不足、网络失败时按界面提示处理。")
            if notes:
                self.add_tagged("【补充说明】", notes)

        self.add_figure_list(item.get("figures"))

    def build_cover(self):
        for _ in range(4):
            self.doc.add_paragraph()
        t = self.doc.add_paragraph()
        t.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = t.add_run(self.data.get("title") or "软件说明书")
        set_run_font(r, CN_HEI, size=26, bold=True)

        s = self.doc.add_paragraph()
        s.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = s.add_run(self.data.get("subtitle") or "软件说明书（操作手册）")
        set_run_font(r, CN_HEI, size=18, bold=True)

        v = self.doc.add_paragraph()
        v.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_spacing(v, before=12)
        r = v.add_run(self.data.get("version") or "V1.0")
        set_run_font(r, size=14)
        add_page_break(self.doc)

    def build_toc(self):
        h = self.doc.add_paragraph()
        h.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = h.add_run("目　录")
        set_run_font(r, CN_HEI, size=16, bold=True)

        entries = [
            "1  软件概述",
            "    1.1  软件定位、目标与适用范围",
            "    1.2  运行环境与启动方式",
            "    1.3  界面结构与主导航",
            "2  功能简述",
        ]
        for brief in self.data.get("feature_briefs") or []:
            bid = brief.get("id") or ""
            name = brief.get("name") or ""
            entries.append(f"    {bid}  {name}".rstrip())

        entries.append("3  软件使用说明")
        for mod in self.data.get("modules") or []:
            mid = mod.get("id") or ""
            title = mod.get("title") or ""
            entries.append(f"    {mid}  {title}".rstrip())
            for sec in mod.get("sections") or []:
                sid = sec.get("id") or ""
                st = sec.get("title") or ""
                entries.append(f"        {sid}  {st}".rstrip())

        journeys = self.data.get("journeys") or []
        if journeys:
            entries.append("4  主要操作流程总览")
            for j in journeys:
                entries.append(f"    {j.get('id', '')}  {j.get('title', '')}".rstrip())

        for line in entries:
            p = self.doc.add_paragraph()
            set_paragraph_spacing(p, after=2, line=20, first_line=0)
            run = p.add_run(line)
            set_run_font(run, size=12)
        add_page_break(self.doc)

    def build_overview(self):
        ov = self.data.get("overview") or {}
        self.add_heading_cn("1  软件概述", 1)
        self.add_heading_cn("1.1  软件定位、目标与适用范围", 2)
        self.add_body(ov.get("positioning") or "")

        self.add_heading_cn("1.2  运行环境与启动方式", 2)
        p = self.doc.add_paragraph()
        set_paragraph_spacing(p, after=4, first_line=0)
        set_run_font(p.add_run("运行环境"), CN_HEI, size=12, bold=True)
        self.add_bullets(ov.get("environment") or [])

        p = self.doc.add_paragraph()
        set_paragraph_spacing(p, before=8, after=4, first_line=0)
        set_run_font(p.add_run("启动方式"), CN_HEI, size=12, bold=True)
        self.add_numbered(ov.get("startup") or [])

        self.add_heading_cn("1.3  界面结构与主导航", 2)
        nav = ov.get("navigation") or []
        if nav:
            self.add_body("本软件主界面导航及各入口职责如下。")
            for item in nav:
                name = item.get("name") or ""
                desc = item.get("desc") or ""
                self.add_bullets([f"{name}：{desc}"] if name else [desc])
        else:
            self.add_body(ov.get("navigation_text") or "")

        self.add_figure_list(ov.get("figures"))

    def build_briefs(self):
        self.add_heading_cn("2  功能简述", 1)
        self.add_body(
            "本章从业务视角概述本软件主要能力。各项能力均对应真实界面与业务闭环，详细操作见第 3 章。下表按模块列出功能要点，便于快速把握软件全貌。"
        )
        for brief in self.data.get("feature_briefs") or []:
            bid = brief.get("id") or ""
            name = brief.get("name") or ""
            summary = brief.get("summary") or ""
            p = self.doc.add_paragraph()
            set_paragraph_spacing(p, after=6, first_line=0.74)
            run = p.add_run(f"{bid} {name}：{summary}")
            set_run_font(run, size=12)

    def build_usage(self):
        self.add_heading_cn("3  软件使用说明", 1)
        self.add_body(
            "本章按功能模块详细说明用途、入口、界面构成、操作步骤、结果判据与异常处理。配图位置已预留，请按拍摄说明插入对应界面截图。"
        )
        for mod in self.data.get("modules") or []:
            mid = mod.get("id") or ""
            title = mod.get("title") or ""
            self.add_heading_cn(f"{mid}  {title}".strip(), 2)
            if mod.get("lead"):
                self.add_body(mod["lead"])

            sections = mod.get("sections") or []
            if not sections:
                self.render_feature_block(mod)
            else:
                if mod.get("figures"):
                    self.add_figure_list(mod.get("figures"))
                for sec in sections:
                    sid = sec.get("id") or ""
                    st = sec.get("title") or ""
                    self.render_feature_block(
                        sec,
                        heading_level=3,
                        heading_text=f"{sid}  {st}".strip(),
                    )

    def build_journeys(self):
        journeys = self.data.get("journeys") or []
        if not journeys:
            return
        self.add_heading_cn("4  主要操作流程总览", 1)
        self.add_body("下列流程便于快速理解跨模块协作，细节仍以第 3 章为准。")
        for j in journeys:
            jid = j.get("id") or ""
            title = j.get("title") or ""
            self.add_heading_cn(f"{jid}  {title}".strip(), 2)
            self.add_numbered(j.get("steps") or [])
            self.add_figure_list(j.get("figures"))

    def build(self):
        self.build_cover()
        self.build_toc()
        self.build_overview()
        self.build_briefs()
        self.build_usage()
        self.build_journeys()
        return self.doc


def main():
    parser = argparse.ArgumentParser(description="从 content.json 生成软件说明书 Word")
    parser.add_argument("--input", "-i", required=True, help="content.json 路径")
    parser.add_argument("--output", "-o", required=True, help="输出 .docx 路径")
    args = parser.parse_args()

    src = Path(args.input)
    if not src.exists():
        sys.stderr.write(f"找不到输入文件: {src}\n")
        sys.exit(1)

    data = json.loads(src.read_text(encoding="utf-8"))
    out = Path(args.output)
    out.parent.mkdir(parents=True, exist_ok=True)

    doc = ManualBuilder(data).build()
    doc.save(str(out))
    print(f"已生成: {out.resolve()}")
    print("请用 Word/WPS 打开，按图注拍摄说明将截图粘贴进灰色占位框。")


if __name__ == "__main__":
    main()
