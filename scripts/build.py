#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Сборка курсовой работы в DOCX из исходников в content/.

Использование:
    python scripts/build.py [-o output/kursovaya.docx]
"""
import argparse
import json
import re
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
CONTENT_DIR = ROOT / "content"
DEFAULT_OUT = ROOT / "output" / "kursovaya.docx"

FONT = "Times New Roman"
BODY_PT = 14
TABLE_PT = 12


# ---------------------------------------------------------------- helpers

def set_run(run, size=BODY_PT, bold=False, italic=False):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = RGBColor(0, 0, 0)
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), FONT)


def add_rich(paragraph, text, size=BODY_PT, bold_all=False):
    """Добавляет текст с поддержкой простой разметки **жирный** и *курсив*."""
    parts = re.split(r"(\*\*.+?\*\*|\*[^*]+?\*)", text)
    for part in parts:
        if not part:
            continue
        bold, italic = bold_all, False
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            part, bold = part[2:-2], True
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            part, italic = part[1:-1], True
        run = paragraph.add_run(part)
        set_run(run, size=size, bold=bold, italic=italic)


def make_par(doc, text="", align=WD_ALIGN_PARAGRAPH.JUSTIFY, bold=False,
             first_indent=Cm(1.25), size=BODY_PT):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.first_line_indent = first_indent
    pf.line_spacing = 1.5
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    if text:
        add_rich(p, text, size=size, bold_all=bold)
    return p


def body_par(doc, text):
    return make_par(doc, text)


def list_par(doc, item):
    p = make_par(doc, f"\u2022 {item}", first_indent=Cm(-0.75))
    p.paragraph_format.left_indent = Cm(1.25)
    return p


def entry_par(doc, text, number=None):
    prefix = f"{number}. " if number is not None else ""
    p = make_par(doc, prefix + text, align=WD_ALIGN_PARAGRAPH.LEFT,
                 first_indent=Cm(0))
    return p


# ---------------------------------------------------------------- docx plumbing

def set_style_font(style, size, bold, italic=False):
    f = style.font
    f.name = FONT
    f.size = Pt(size)
    f.bold = bold
    f.italic = italic
    f.color.rgb = RGBColor(0, 0, 0)
    rpr = style._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), FONT)


def setup_styles(doc):
    normal = doc.styles["Normal"]
    set_style_font(normal, BODY_PT, False)
    nf = normal.paragraph_format
    nf.line_spacing = 1.5
    nf.space_before = Pt(0)
    nf.space_after = Pt(0)
    nf.first_line_indent = Cm(1.25)
    nf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    h1 = doc.styles["Heading 1"]
    set_style_font(h1, BODY_PT, True)
    hf = h1.paragraph_format
    hf.line_spacing = 1.5
    hf.space_before = Pt(18)
    hf.space_after = Pt(12)
    hf.first_line_indent = Cm(0)
    hf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    hf.keep_with_next = True

    h2 = doc.styles["Heading 2"]
    set_style_font(h2, BODY_PT, True)
    hf2 = h2.paragraph_format
    hf2.line_spacing = 1.5
    hf2.space_before = Pt(12)
    hf2.space_after = Pt(6)
    hf2.first_line_indent = Cm(1.25)
    hf2.alignment = WD_ALIGN_PARAGRAPH.LEFT
    hf2.keep_with_next = True


def setup_section(doc):
    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Mm(20)
    section.bottom_margin = Mm(20)
    section.left_margin = Mm(30)
    section.right_margin = Mm(15)
    section.different_first_page_header_footer = True

    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.line_spacing = 1.0
    run = p.add_run()
    set_run(run)
    fld = OxmlElement("w:fldChar")
    fld.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = "PAGE"
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    t = OxmlElement("w:t")
    t.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for el in (fld, instr, sep, t, end):
        run._r.append(el)


def enable_update_fields(doc):
    settings = doc.settings.element
    el = OxmlElement("w:updateFields")
    el.set(qn("w:val"), "true")
    settings.append(el)


def add_toc(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.line_spacing = 1.5
    run = p.add_run()
    set_run(run)
    fld = OxmlElement("w:fldChar")
    fld.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = 'TOC \\o "1-2" \\h \\z \\u'
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    t = OxmlElement("w:t")
    t.text = "Содержание обновится автоматически при открытии в Word (или Ctrl+A, затем F9)."
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for el in (fld, instr, sep, t, end):
        run._r.append(el)


def add_table(doc, rows):
    if not rows:
        return
    cols = max(len(r) for r in rows)
    table = doc.add_table(rows=len(rows), cols=cols)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, row in enumerate(rows):
        for j in range(cols):
            cell = table.cell(i, j)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf = p.paragraph_format
            pf.first_line_indent = Cm(0)
            pf.line_spacing = 1.0
            pf.space_before = Pt(2)
            pf.space_after = Pt(2)
            add_rich(p, row[j] if j < len(row) else "", size=TABLE_PT,
                     bold_all=(i == 0))
    make_par(doc, "", first_indent=Cm(0), size=6)


# ---------------------------------------------------------------- content parsing

def iter_blocks(text):
    lines = text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        if not line.strip():
            i += 1
            continue
        if line.lstrip().startswith("|"):
            rows = []
            while i < len(lines) and lines[i].lstrip().startswith("|"):
                raw = lines[i].strip()
                if not re.fullmatch(r"\|[\s:|-]+\|", raw):
                    rows.append([c.strip() for c in raw.strip("|").split("|")])
                i += 1
            yield ("table", rows)
            continue
        if line.lstrip().startswith("#"):
            level = len(line.lstrip()) - len(line.lstrip().lstrip("#"))
            yield ("h1" if level == 1 else "h2", line.lstrip("# ").strip())
            i += 1
            continue
        if re.match(r"\s*[-*]\s+", line):
            items = []
            while i < len(lines) and re.match(r"\s*[-*]\s+", lines[i]):
                items.append(re.sub(r"^\s*[-*]\s+", "", lines[i].strip()))
                i += 1
            yield ("list", items)
            continue
        para = []
        while (i < len(lines) and lines[i].strip()
               and not lines[i].lstrip().startswith(("|", "#"))
               and not re.match(r"\s*[-*]\s+", lines[i])):
            para.append(lines[i].strip())
            i += 1
        yield ("para", " ".join(para))


def render_file(doc, path):
    numbered = path.name.startswith("06")
    n = 0
    for kind, data in iter_blocks(path.read_text(encoding="utf-8")):
        if kind == "h1":
            p = doc.add_paragraph(data, style="Heading 1")
            p.paragraph_format.page_break_before = True
        elif kind == "h2":
            doc.add_paragraph(data, style="Heading 2")
        elif kind == "para":
            body_par(doc, data)
        elif kind == "list":
            for item in data:
                if numbered:
                    n += 1
                    entry_par(doc, item, number=n)
                else:
                    list_par(doc, item)
        elif kind == "table":
            add_table(doc, data)


def add_title_page(doc, m):
    make_par(doc, "", first_indent=Cm(0))
    make_par(doc, m["ministry"], align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=Cm(0))
    make_par(doc, m["university"], align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=Cm(0))
    make_par(doc, m["department"], align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=Cm(0))
    make_par(doc, "", first_indent=Cm(0))
    make_par(doc, "", first_indent=Cm(0))
    make_par(doc, m["work_type"], align=WD_ALIGN_PARAGRAPH.CENTER,
             bold=True, first_indent=Cm(0))
    make_par(doc, f"по дисциплине \u00ab{m['discipline']}\u00bb",
             align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=Cm(0))
    make_par(doc, f"на тему: \u00ab{m['topic']}\u00bb",
             align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=Cm(0))
    make_par(doc, "", first_indent=Cm(0))
    make_par(doc, "", first_indent=Cm(0))
    make_par(doc, m["student_line"], align=WD_ALIGN_PARAGRAPH.RIGHT,
             first_indent=Cm(0))
    make_par(doc, m["student_name"], align=WD_ALIGN_PARAGRAPH.RIGHT,
             first_indent=Cm(0))
    make_par(doc, "", first_indent=Cm(0))
    make_par(doc, m["supervisor_line"], align=WD_ALIGN_PARAGRAPH.RIGHT,
             first_indent=Cm(0))
    make_par(doc, m["supervisor_name"], align=WD_ALIGN_PARAGRAPH.RIGHT,
             first_indent=Cm(0))
    for _ in range(3):
        make_par(doc, "", first_indent=Cm(0))
    make_par(doc, f"{m['city']} \u2013 {m['year']}",
             align=WD_ALIGN_PARAGRAPH.CENTER, first_indent=Cm(0))


# ---------------------------------------------------------------- main

def main():
    ap = argparse.ArgumentParser(description="Сборка курсовой работы в DOCX")
    ap.add_argument("-o", "--output", default=str(DEFAULT_OUT),
                    help="путь к итоговому файлу")
    args = ap.parse_args()

    meta = json.loads((CONTENT_DIR / "meta.json").read_text(encoding="utf-8"))

    doc = Document()
    setup_styles(doc)
    setup_section(doc)
    enable_update_fields(doc)

    doc.core_properties.title = meta["topic"]
    doc.core_properties.author = meta.get("student_name", "").strip("_ ")

    add_title_page(doc, meta)

    toc_h = make_par(doc, "СОДЕРЖАНИЕ", align=WD_ALIGN_PARAGRAPH.CENTER,
                     bold=True, first_indent=Cm(0))
    toc_h.paragraph_format.page_break_before = True
    add_toc(doc)

    for path in sorted(CONTENT_DIR.glob("*.md")):
        render_file(doc, path)

    out = Path(args.output)
    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out)
    print(f"Готово: {out}")


if __name__ == "__main__":
    main()
