"""Convert Sequoia-X Markdown screening reports into readable Word documents."""
from __future__ import annotations

import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt, RGBColor


def clean_cell(value: str) -> str:
    value = re.sub(r"\[([^\]]+)\]\([^)]*\)", r"\1", value.strip())
    return value.replace("**", "").replace("*", "")


def convert(source: Path) -> Path:
    raw = source.read_text(encoding="utf-8")
    # Older report writer escaped newlines; normalize them before parsing.
    content = raw.replace("\\r\\n", "\n").replace("\\n", "\n")
    lines = content.splitlines()

    doc = Document()
    section = doc.sections[0]
    section.top_margin = Cm(1.7)
    section.bottom_margin = Cm(1.7)
    section.left_margin = Cm(1.8)
    section.right_margin = Cm(1.8)

    normal = doc.styles["Normal"]
    normal.font.name = "Microsoft YaHei"
    normal.font.size = Pt(9)
    normal.font.color.rgb = RGBColor(55, 65, 81)
    for style_name, size, color in [
        ("Title", 22, RGBColor(31, 78, 121)),
        ("Heading 1", 15, RGBColor(31, 78, 121)),
        ("Heading 2", 12, RGBColor(46, 116, 181)),
    ]:
        style = doc.styles[style_name]
        style.font.name = "Microsoft YaHei"
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = color

    title_done = False
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if not line:
            i += 1
            continue
        if line.startswith("# "):
            p = doc.add_paragraph(style="Title")
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run(line[2:].replace("**", ""))
            title_done = True
            i += 1
            continue
        if line.startswith("## "):
            doc.add_heading(line[3:].replace("**", ""), level=1)
            i += 1
            continue
        if line.startswith("### "):
            doc.add_heading(line[4:].replace("**", ""), level=2)
            i += 1
            continue
        if line.startswith("|"):
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                cells = [clean_cell(x) for x in lines[i].strip().strip("|").split("|")]
                if not all(re.fullmatch(r":?-{2,}:?", c.replace(" ", "")) for c in cells):
                    rows.append(cells)
                i += 1
            if rows:
                width = max(len(row) for row in rows)
                table = doc.add_table(rows=0, cols=width)
                table.style = "Light Shading Accent 1"
                table.alignment = WD_TABLE_ALIGNMENT.CENTER
                for row_index, values in enumerate(rows):
                    cells = table.add_row().cells
                    for col_index in range(width):
                        value = values[col_index] if col_index < len(values) else ""
                        cells[col_index].text = value
                        for paragraph in cells[col_index].paragraphs:
                            for run in paragraph.runs:
                                run.font.name = "Microsoft YaHei"
                                run.font.size = Pt(8)
                                if row_index == 0:
                                    run.bold = True
                doc.add_paragraph()
            continue
        if line.startswith("- ") or line.startswith("* "):
            p = doc.add_paragraph(style="List Bullet")
            p.add_run(clean_cell(line[2:]))
            i += 1
            continue
        p = doc.add_paragraph()
        p.add_run(clean_cell(line))
        i += 1

    if not title_done:
        p = doc.add_paragraph("Sequoia-X 每日选股报告", style="Title")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.add_run("Sequoia-X 自动选股报告｜仅供研究参考，不构成投资建议").font.size = Pt(8)

    output = source.with_suffix(".docx")
    doc.save(output)
    print(f"Word report created: {output}")
    return output


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit("Usage: markdown_to_docx.py <report.md>")
    convert(Path(sys.argv[1]))
