#!/usr/bin/env python3
"""从源码目录生成《源代码鉴别材料》Word：每页 50 行，前 30 页 + 后 30 页。"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
except ImportError:
    sys.stderr.write("缺少 python-docx，请先执行: pip3 install python-docx\n")
    sys.exit(1)

CODE_EXT = {
    ".swift", ".kt", ".kts", ".java", ".m", ".mm", ".h", ".hpp", ".c", ".cc", ".cpp",
    ".cs", ".go", ".rs", ".py", ".rb", ".php", ".ts", ".tsx", ".js", ".jsx", ".vue",
    ".dart", ".lua", ".scala", ".xml",
}
SKIP_DIRS = {
    ".git", "node_modules", "vendor", "dist", "build", "Pods", "DerivedData",
    ".next", ".nuxt", "coverage", "__pycache__", ".venv", "venv", "Carthage",
    "xcuserdata", ".idea", ".gradle", "target", "out", "miniprogram_npm",
    "result", "docs",
}
LINES_PER_PAGE = 50
FRONT_PAGES = 30
BACK_PAGES = 30
CHUNK = LINES_PER_PAGE * FRONT_PAGES  # 1500
NEED = CHUNK + LINES_PER_PAGE * BACK_PAGES  # 3000

CN_FONT = "宋体"
CODE_FONT = "Consolas"
SIZE_PT = 10.5
LINE_PT = 12
GRAY = RGBColor(0x55, 0x55, 0x55)


def set_run_font(run, name=CODE_FONT, size=SIZE_PT, bold=False, color=None, east=CN_FONT):
    run.bold = bold
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = color
    run.font.name = name
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), name)
    rFonts.set(qn("w:hAnsi"), name)
    rFonts.set(qn("w:eastAsia"), east)


def add_field_run(paragraph, instruction, font_size=9):
    r1 = paragraph.add_run()
    set_run_font(r1, name=CN_FONT, size=font_size)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    r1._element.append(begin)
    r2 = paragraph.add_run()
    set_run_font(r2, name=CN_FONT, size=font_size)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = instruction
    r2._element.append(instr)
    r3 = paragraph.add_run()
    set_run_font(r3, name=CN_FONT, size=font_size)
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    r3._element.append(end)


def iter_source_files(root: Path, sort: str, priority: list[str]) -> list[Path]:
    files: list[Path] = []
    for path in root.rglob("*"):
        if not path.is_file():
            continue
        if any(part in SKIP_DIRS for part in path.parts):
            continue
        if path.suffix.lower() not in CODE_EXT:
            continue
        if path.stat().st_size > 1_500_000:
            continue
        files.append(path)

    def pri_rank(p: Path) -> int:
        rel = str(p.relative_to(root)).replace("\\", "/")
        for i, prefix in enumerate(priority):
            prefix = prefix.strip().strip("/")
            if prefix and (rel.startswith(prefix) or prefix in rel):
                return i
        return len(priority)

    if sort == "mtime":
        files.sort(key=lambda p: (pri_rank(p), p.stat().st_mtime, str(p)))
    else:
        files.sort(key=lambda p: (pri_rank(p), str(p.relative_to(root)).lower()))
    return files


def read_lines(path: Path) -> list[str]:
    try:
        text = path.read_text(encoding="utf-8", errors="ignore")
    except OSError:
        return []
    raw = text.splitlines()
    out = []
    for line in raw:
        s = line.replace("\t", "    ").rstrip()
        out.append(s if s else " ")
    return out


def collect_lines(files: list[Path]) -> list[str]:
    all_lines: list[str] = []
    for path in files:
        chunk = read_lines(path)
        if not chunk:
            continue
        if all_lines:
            all_lines.append(" ")
        all_lines.extend(chunk)
    return all_lines


def select_pages(lines: list[str]) -> list[str]:
    if len(lines) <= NEED:
        selected = list(lines)
    else:
        selected = lines[:CHUNK] + lines[-CHUNK:]
    rem = len(selected) % LINES_PER_PAGE
    if rem:
        selected.extend([" "] * (LINES_PER_PAGE - rem))
    if len(selected) < LINES_PER_PAGE:
        selected.extend([" "] * (LINES_PER_PAGE - len(selected)))
    return selected


def build_doc(lines: list[str], title: str) -> Document:
    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(3.17)
    section.right_margin = Cm(3.17)
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.header_distance = Cm(1.27)
    section.footer_distance = Cm(1.27)

    hp = section.header.paragraphs[0]
    hp.text = ""
    hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = hp.add_run(title)
    set_run_font(run, name=CN_FONT, size=9, color=GRAY)
    pPr = hp._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "4")
    bottom.set(qn("w:color"), "999999")
    pBdr.append(bottom)
    pPr.append(pBdr)

    fp = section.footer.paragraphs[0]
    fp.text = ""
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = fp.add_run("第 ")
    set_run_font(r, name=CN_FONT, size=9)
    add_field_run(fp, " PAGE ", 9)
    r2 = fp.add_run(" 页")
    set_run_font(r2, name=CN_FONT, size=9)

    normal = doc.styles["Normal"]
    normal.font.name = CODE_FONT
    normal.font.size = Pt(SIZE_PT)

    for i, line in enumerate(lines):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.line_spacing = Pt(LINE_PT)
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.widow_control = False
        run = p.add_run(line if line else " ")
        set_run_font(run, name=CODE_FONT, size=SIZE_PT)
        if (i + 1) % LINES_PER_PAGE == 0 and i + 1 < len(lines):
            run.add_break(WD_BREAK.PAGE)
    return doc


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--root", required=True, help="源码根目录")
    parser.add_argument("--title", required=True, help="页眉产品名称")
    parser.add_argument("--output", required=True, help="输出 docx")
    parser.add_argument("--sort", choices=["path", "mtime"], default="path")
    parser.add_argument(
        "--priority",
        default="",
        help="优先收录的路径关键字，逗号分隔，用于按功能主次排序",
    )
    args = parser.parse_args()
    root = Path(args.root).expanduser().resolve()
    if not root.exists():
        sys.exit(f"路径不存在: {root}")

    priority = [x.strip() for x in args.priority.split(",") if x.strip()]
    files = iter_source_files(root, args.sort, priority)
    if not files:
        sys.exit("未找到源码文件")

    lines = collect_lines(files)
    selected = select_pages(lines)
    pages = len(selected) // LINES_PER_PAGE
    mode = "全部源程序" if len(lines) <= NEED else f"前{FRONT_PAGES}页+后{BACK_PAGES}页"

    out = Path(args.output)
    out.parent.mkdir(parents=True, exist_ok=True)
    build_doc(selected, args.title).save(str(out))

    print(f"已生成: {out.resolve()}")
    print(f"源文件数: {len(files)}")
    print(f"源程序总行数: {len(lines)}")
    print(f"入卷行数: {len(selected)}（{pages} 页 × {LINES_PER_PAGE} 行）")
    print(f"截取方式: {mode}")
    print(f"排序: {args.sort}" + (f"；优先: {priority}" if priority else ""))


if __name__ == "__main__":
    main()
