"""Convert PROJECT_DOCUMENTATION.md to a formatted Word document."""
import io
import re
import sys

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

SRC = sys.argv[1]
DST = sys.argv[2]

ACCENT = RGBColor(0x1F, 0x3B, 0x63)
MUTED = RGBColor(0x5A, 0x5A, 0x5A)


def shade(cell, hex_fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tc_pr.append(shd)


def _emit(paragraph, text, bold=False, italic=False):
    """Emit text, honouring `code` spans nested inside bold/italic runs."""
    for piece in re.split(r"(`[^`]+`)", text):
        if not piece:
            continue
        run = paragraph.add_run(piece[1:-1] if piece.startswith("`") else piece)
        run.bold = bold
        run.italic = italic
        if piece.startswith("`"):
            run.font.name = "Consolas"
            run.font.size = Pt(9.5)


def add_runs(paragraph, text):
    """Render inline **bold**, *italic*, `code` and strip link syntax."""
    text = re.sub(r"\[([^\]]+)\]\(([^)]+)\)", r"\1 (\2)", text)
    text = text.replace("~~", "")
    text = re.sub(r"<(https?://[^>]+)>", r"\1", text)
    token = re.compile(r"(\*\*.+?\*\*|\*[^*]+?\*)")
    for part in token.split(text):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            _emit(paragraph, part[2:-2], bold=True)
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            _emit(paragraph, part[1:-1], italic=True)
        else:
            _emit(paragraph, part)


def split_row(line):
    return [c.strip() for c in line.strip().strip("|").split("|")]


doc = Document()

style = doc.styles["Normal"]
style.font.name = "Calibri"
style.font.size = Pt(10.5)
style.paragraph_format.space_after = Pt(7)
style.paragraph_format.line_spacing = 1.12

for section in doc.sections:
    section.left_margin = Inches(0.85)
    section.right_margin = Inches(0.85)
    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.8)

for name, size, color, before in (
    ("Heading 1", 17, ACCENT, 20),
    ("Heading 2", 13, ACCENT, 15),
    ("Heading 3", 11.5, ACCENT, 12),
):
    st = doc.styles[name]
    st.font.name = "Calibri"
    st.font.size = Pt(size)
    st.font.bold = True
    st.font.color.rgb = color
    st.paragraph_format.space_before = Pt(before)
    st.paragraph_format.space_after = Pt(5)
    st.paragraph_format.keep_with_next = True

lines = io.open(SRC, encoding="utf-8").read().split("\n")

i = 0
in_code = False
code_buf = []
first_heading_done = False

while i < len(lines):
    line = lines[i]
    stripped = line.strip()

    if stripped.startswith("```"):
        if in_code:
            para = doc.add_paragraph()
            para.paragraph_format.left_indent = Inches(0.2)
            para.paragraph_format.space_before = Pt(6)
            run = para.add_run("\n".join(code_buf))
            run.font.name = "Consolas"
            run.font.size = Pt(8.5)
            shade_para = para._p.get_or_add_pPr()
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"), "clear")
            shd.set(qn("w:fill"), "F4F5F7")
            shade_para.append(shd)
            code_buf = []
        in_code = not in_code
        i += 1
        continue

    if in_code:
        code_buf.append(line)
        i += 1
        continue

    # Tables
    if stripped.startswith("|") and i + 1 < len(lines) and re.match(
        r"^\|[\s:\-|]+\|$", lines[i + 1].strip()
    ):
        header = split_row(stripped)
        i += 2
        body = []
        while i < len(lines) and lines[i].strip().startswith("|"):
            body.append(split_row(lines[i].strip()))
            i += 1
        table = doc.add_table(rows=1, cols=len(header))
        table.style = "Table Grid"
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = True
        for idx, text in enumerate(header):
            cell = table.rows[0].cells[idx]
            cell.text = ""
            para = cell.paragraphs[0]
            para.paragraph_format.space_after = Pt(2)
            add_runs(para, text)
            for run in para.runs:
                run.bold = True
                run.font.size = Pt(9.5)
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            shade(cell, "1F3B63")
        for r_idx, row in enumerate(body):
            cells = table.add_row().cells
            for c_idx, text in enumerate(row[: len(header)]):
                cell = cells[c_idx]
                cell.text = ""
                para = cell.paragraphs[0]
                para.paragraph_format.space_after = Pt(2)
                add_runs(para, text)
                for run in para.runs:
                    run.font.size = Pt(9.5)
                if r_idx % 2 == 1:
                    shade(cell, "F2F4F8")
        doc.add_paragraph().paragraph_format.space_after = Pt(4)
        continue

    if stripped == "---":
        i += 1
        continue

    if stripped.startswith("#"):
        level = len(stripped) - len(stripped.lstrip("#"))
        text = stripped.lstrip("#").strip()
        if level == 1 and not first_heading_done:
            para = doc.add_paragraph()
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = para.add_run(text)
            run.bold = True
            run.font.size = Pt(22)
            run.font.color.rgb = ACCENT
            first_heading_done = True
        else:
            heading = doc.add_heading(level=min(level, 3))
            add_runs(heading, text)
            for run in heading.runs:
                run.font.color.rgb = ACCENT
        i += 1
        continue

    if stripped.startswith(">"):
        block = []
        while i < len(lines) and lines[i].strip().startswith(">"):
            block.append(lines[i].strip().lstrip(">").strip())
            i += 1
        text = " ".join(x for x in block if x)
        for chunk in text.split("  "):
            if not chunk.strip():
                continue
            para = doc.add_paragraph()
            para.paragraph_format.left_indent = Inches(0.28)
            para.paragraph_format.space_before = Pt(5)
            add_runs(para, chunk.strip())
            for run in para.runs:
                run.font.size = Pt(10)
            pPr = para._p.get_or_add_pPr()
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"), "clear")
            shd.set(qn("w:fill"), "FFF6E0")
            pPr.append(shd)
        continue

    m = re.match(r"^(\s*)([-*]|\d+\.)\s+(.*)$", line)
    if m:
        indent, marker, text = m.groups()
        ordered = marker[0].isdigit()
        style_name = "List Number" if ordered else "List Bullet"
        para = doc.add_paragraph(style=style_name)
        para.paragraph_format.left_indent = Inches(0.28 + 0.25 * (len(indent) // 2))
        para.paragraph_format.space_after = Pt(3)
        i += 1
        while i < len(lines) and lines[i].startswith(" ") and lines[i].strip() and not re.match(
            r"^\s*([-*]|\d+\.)\s+", lines[i]
        ):
            text += " " + lines[i].strip()
            i += 1
        add_runs(para, text)
        continue

    if not stripped:
        i += 1
        continue

    block = []
    while i < len(lines) and lines[i].strip() and not lines[i].strip().startswith(
        ("#", "|", ">", "```", "---")
    ) and not re.match(r"^\s*([-*]|\d+\.)\s+", lines[i]):
        block.append(lines[i].strip())
        i += 1
    para = doc.add_paragraph()
    add_runs(para, " ".join(block))

doc.save(DST)
print("saved:", DST)
