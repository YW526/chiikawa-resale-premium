"""기말보고서_양식.md를 제출용 docx로 만든다.

실행:
    /opt/miniconda3/bin/python build_report_docx.py
"""

import re
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent
SRC = ROOT / "기말보고서_양식.md"
OUT = ROOT / "치이카와_굿즈_프리미엄_보고서.docx"
FONT = "Apple SD Gothic Neo"
NAVY = RGBColor(0x1B, 0x3A, 0x6B)
INK = RGBColor(0x22, 0x22, 0x22)


def set_run_font(run, size, bold=False, color=INK):
    run.font.name = FONT
    run._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    run.font.size = Pt(size)
    run.bold = bold
    run.font.color.rgb = color


def shade_cell(cell, hex_color):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), hex_color)
    shd.set(qn("w:val"), "clear")
    tc_pr.append(shd)


def add_text(paragraph, text, size=11, bold=False, color=INK):
    parts = re.split(r"(\*\*.*?\*\*)", text)
    for part in parts:
        if not part:
            continue
        is_bold = part.startswith("**") and part.endswith("**")
        content = part[2:-2] if is_bold else part
        run = paragraph.add_run(content)
        set_run_font(run, size, bold or is_bold, color)


def add_table(document, rows):
    cols = max(len(row) for row in rows)
    table = document.add_table(rows=len(rows), cols=cols)
    table.style = "Table Grid"
    table.autofit = True
    for r_idx, row in enumerate(rows):
        for c_idx in range(cols):
            value = row[c_idx] if c_idx < len(row) else ""
            cell = table.rows[r_idx].cells[c_idx]
            cell.text = ""
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.space_before = Pt(0)
            add_text(p, value, size=9, bold=(r_idx == 0), color=RGBColor(0xFF, 0xFF, 0xFF) if r_idx == 0 else INK)
            if r_idx == 0:
                shade_cell(cell, "1B3A6B")
            elif r_idx % 2 == 0:
                shade_cell(cell, "F4F7FB")
    document.add_paragraph()


def parse_table(lines, start):
    rows = []
    i = start
    while i < len(lines) and lines[i].strip().startswith("|"):
        raw = lines[i].strip().strip("|")
        cells = [cell.strip() for cell in raw.split("|")]
        if not all(re.fullmatch(r":?-{3,}:?", cell.replace(" ", "")) or cell == "" for cell in cells):
            rows.append(cells)
        i += 1
    return rows, i


def build():
    document = Document()
    section = document.sections[0]
    section.top_margin = Cm(2.2)
    section.bottom_margin = Cm(2.2)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)
    style = document.styles["Normal"]
    style.font.name = FONT
    style.font.size = Pt(11)
    style._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)

    lines = SRC.read_text(encoding="utf-8").splitlines()
    i = 0
    in_code = False
    code_buf = []
    while i < len(lines):
        line = lines[i]
        if line.strip().startswith("```"):
            if in_code:
                p = document.add_paragraph()
                run = p.add_run("\n".join(code_buf))
                set_run_font(run, 10, color=NAVY)
                code_buf = []
                in_code = False
            else:
                in_code = True
            i += 1
            continue
        if in_code:
            code_buf.append(line)
            i += 1
            continue
        if line.strip().startswith("|"):
            rows, i = parse_table(lines, i)
            if rows:
                add_table(document, rows)
            continue
        if line.startswith("# "):
            p = document.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(8)
            add_text(p, line[2:].strip(), 18, True, NAVY)
        elif line.startswith("## "):
            p = document.add_paragraph()
            p.paragraph_format.space_before = Pt(14)
            p.paragraph_format.space_after = Pt(6)
            add_text(p, line[3:].strip(), 15, True, NAVY)
        elif line.startswith("### "):
            p = document.add_paragraph()
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(4)
            add_text(p, line[4:].strip(), 13, True, NAVY)
        elif line.startswith("#### "):
            p = document.add_paragraph()
            p.paragraph_format.space_before = Pt(8)
            add_text(p, line[5:].strip(), 12, True, NAVY)
        elif line.startswith("!["):
            match = re.search(r"\(([^)]+)\)", line)
            if match:
                image = ROOT / match.group(1)
                if image.exists():
                    document.add_picture(str(image), width=Cm(15.5))
                    document.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif line.strip() == "[[PAGEBREAK]]":
            document.add_page_break()
        elif line.strip() in ("---", ""):
            if line.strip() == "":
                pass
        elif line.startswith("- "):
            p = document.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.6)
            p.paragraph_format.space_after = Pt(2)
            add_text(p, "• " + line[2:].strip(), 11)
        elif re.match(r"\d+\. ", line.strip()):
            p = document.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.6)
            p.paragraph_format.space_after = Pt(2)
            add_text(p, line.strip(), 11)
        else:
            p = document.add_paragraph()
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.line_spacing = 1.15
            add_text(p, line.strip(), 11)
        i += 1

    document.core_properties.title = "치이카와 굿즈 중고 프리미엄율 예측"
    document.core_properties.subject = "데이터분석 기말보고서"
    document.save(OUT)
    print(OUT)


if __name__ == "__main__":
    build()
