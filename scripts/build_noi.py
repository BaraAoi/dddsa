#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Сборка курсовой работы (НОИ СПб) из каталога works/<name>/.

Использование:
    python scripts/build_noi.py works/45-rangulov -o output/Курсовая_...docx
"""
import argparse
import json
import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt, RGBColor

sys.path.insert(0, str(Path(__file__).resolve().parent))
import paginate  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
FONT = "Times New Roman"
BODY_PT = 14
TABLE_PT = 12
RIGHT_TAB = Cm(16)


# ------------------------------------------------------------------ helpers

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
    for part in re.split(r"(\*\*.+?\*\*|\*[^*]+?\*)", text):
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
             indent=Cm(1), size=BODY_PT):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.first_line_indent = indent
    pf.line_spacing = 1.5
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    if text:
        add_rich(p, text, size=size, bold_all=bold)
    else:
        r = p.add_run("")
        set_run(r, size=size)
    return p


def set_style_font(style, size, bold):
    f = style.font
    f.name = FONT
    f.size = Pt(size)
    f.bold = bold
    f.color.rgb = RGBColor(0, 0, 0)
    rpr = style._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), FONT)


def setup(doc):
    st = doc.styles["Normal"]
    set_style_font(st, BODY_PT, False)
    st.paragraph_format.line_spacing = 1.5
    st.paragraph_format.space_before = Pt(0)
    st.paragraph_format.space_after = Pt(0)

    for name in ("Heading 1", "Heading 2"):
        s = doc.styles[name]
        set_style_font(s, BODY_PT, True)
        pf = s.paragraph_format
        pf.line_spacing = 1.5
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.alignment = WD_ALIGN_PARAGRAPH.CENTER

    sec = doc.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.top_margin = sec.bottom_margin = Mm(20)
    sec.left_margin = Mm(30)
    sec.right_margin = Mm(20)
    sec.different_first_page_header_footer = True

    p = sec.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.line_spacing = 1.0
    run = p.add_run()
    set_run(run)
    for el in _field_parts("PAGE", "1"):
        run._r.append(el)


def _field_parts(instr, cached):
    fld = OxmlElement("w:fldChar")
    fld.set(qn("w:fldCharType"), "begin")
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = instr
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    t = OxmlElement("w:t")
    t.text = cached
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    return [fld, it, sep, t, end]


# ------------------------------------------------------------------ title page

def title_page(doc, m):
    zero = Cm(0)
    for text in ("Автономная некоммерческая организация высшего образования",
                 "Национальный открытый институт г. Санкт-Петербург"):
        make_par(doc, text, align=WD_ALIGN_PARAGRAPH.CENTER, indent=zero)
    make_par(doc, "", indent=zero)
    make_par(doc, "", indent=zero)
    make_par(doc, "КУРСОВАЯ РАБОТА", align=WD_ALIGN_PARAGRAPH.CENTER,
             bold=True, indent=zero)
    make_par(doc, f"По дисциплине «{m['discipline']}»",
             align=WD_ALIGN_PARAGRAPH.CENTER, bold=True, indent=zero)
    make_par(doc, "на тему", align=WD_ALIGN_PARAGRAPH.CENTER,
             bold=True, indent=zero)
    make_par(doc, f"«{m['topic']}»", align=WD_ALIGN_PARAGRAPH.CENTER,
             bold=True, indent=zero)
    for _ in range(3):
        make_par(doc, "", indent=zero)
    make_par(doc, "Автор работы:", align=WD_ALIGN_PARAGRAPH.RIGHT, indent=zero)
    make_par(doc, m["student_line"], align=WD_ALIGN_PARAGRAPH.RIGHT, indent=zero)
    make_par(doc, m["student_name"], align=WD_ALIGN_PARAGRAPH.RIGHT,
             bold=True, indent=zero)
    for _ in range(3):
        make_par(doc, "", indent=zero)
    make_par(doc, f"{m['city']} 20{m['year_tail']}",
             align=WD_ALIGN_PARAGRAPH.CENTER, indent=zero)


# ------------------------------------------------------------------ TOC

def toc_paragraphs(doc, entries, pages):
    """entries: [(level, text)], pages: {text: n} — статичное содержание."""
    zero = Cm(0)
    h = make_par(doc, "Содержание", align=WD_ALIGN_PARAGRAPH.CENTER,
                 bold=True, indent=zero)
    h.paragraph_format.page_break_before = True
    result = []
    for level, text in entries:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf = p.paragraph_format
        pf.first_line_indent = zero
        pf.line_spacing = 1.5
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.tab_stops.add_tab_stop(RIGHT_TAB, WD_TAB_ALIGNMENT.RIGHT,
                                  WD_TAB_LEADER.DOTS)
        bold = text.startswith("Глава")
        add_rich(p, text, bold_all=bold)
        r = p.add_run(f"\t{pages.get(text, '')}")
        set_run(r, bold=bold)
        result.append(p)
    return result


# ------------------------------------------------------------------ content

def add_table(doc, rows):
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
            pf.space_before = Pt(1)
            pf.space_after = Pt(1)
            add_rich(p, row[j] if j < len(row) else "", size=TABLE_PT,
                     bold_all=(i == 0))
    make_par(doc, "", indent=Cm(0), size=6)


def render_content(doc, work_dir, md_text):
    lines = md_text.splitlines()
    n_tab = n_fig = n_form = 0
    headings = []   # (level, text)
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        if not line.strip():
            make_par(doc, "", indent=Cm(0))
            i += 1
            continue
        if line.startswith("# "):
            text = line[2:].strip()
            p = doc.add_paragraph(style="Heading 1")
            p.paragraph_format.page_break_before = True
            p.paragraph_format.first_line_indent = Cm(0)
            if text.startswith("Приложение"):
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            add_rich(p, text, bold_all=True)
            headings.append((1, text))
            i += 1
            continue
        if line.startswith("## "):
            text = line[3:].strip()
            p = doc.add_paragraph(style="Heading 2")
            p.paragraph_format.first_line_indent = Cm(0)
            add_rich(p, text, bold_all=True)
            headings.append((2, text))
            i += 1
            continue
        if line.startswith("@table "):
            n_tab += 1
            title = line[len("@table "):].strip()
            zero = Cm(0)
            make_par(doc, f"Таблица {n_tab}", align=WD_ALIGN_PARAGRAPH.CENTER,
                     indent=zero)
            make_par(doc, title, align=WD_ALIGN_PARAGRAPH.CENTER, bold=True,
                     indent=zero)
            i += 1
            while i < len(lines) and not lines[i].strip():
                i += 1
            rows = []
            while i < len(lines) and lines[i].lstrip().startswith("|"):
                raw = lines[i].strip()
                if not re.fullmatch(r"\|[\s:|-]+\|", raw):
                    rows.append([c.strip() for c in raw.strip("|").split("|")])
                i += 1
            add_table(doc, rows)
            continue
        if line.startswith("@fig "):
            n_fig += 1
            cap = line[len("@fig "):].strip()
            i += 1
            while i < len(lines) and not lines[i].strip():
                i += 1
            img = None
            if i < len(lines) and lines[i].startswith("@img "):
                img = lines[i][len("@img "):].strip()
                i += 1
            if img:
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.first_line_indent = Cm(0)
                p.paragraph_format.space_before = Pt(6)
                p.paragraph_format.space_after = Pt(3)
                run = p.add_run()
                run.add_picture(str(work_dir / img), width=Cm(14))
            make_par(doc, f"Рисунок {n_fig} – {cap}",
                     align=WD_ALIGN_PARAGRAPH.CENTER, bold=True,
                     indent=Cm(0), size=12)
            continue
        if line.startswith("@formula "):
            n_form += 1
            text = line[len("@formula "):].strip()
            p = make_par(doc, "", indent=Cm(0))
            p.paragraph_format.tab_stops.add_tab_stop(RIGHT_TAB,
                                                     WD_TAB_ALIGNMENT.RIGHT)
            add_rich(p, text)
            r = p.add_run(f"\t({n_form})")
            set_run(r)
            i += 1
            continue
        if line.startswith("@source "):
            make_par(doc, line[len("@source "):].strip(), indent=Cm(0), size=12)
            i += 1
            continue
        if line.startswith("@plain "):
            make_par(doc, line[len("@plain "):].strip(), indent=Cm(0))
            i += 1
            continue
        if line.startswith("- "):
            make_par(doc, "– " + line[2:].strip())
            i += 1
            continue
        para = []
        while (i < len(lines) and lines[i].strip()
               and not lines[i].startswith(("#", "@", "- "))
               and not lines[i].lstrip().startswith("|")):
            para.append(lines[i].strip())
            i += 1
        make_par(doc, " ".join(para))
    return headings


# ------------------------------------------------------------------ main

def build(work_dir, out_path, pages=None):
    m = json.loads((work_dir / "meta.json").read_text(encoding="utf-8"))
    doc = Document()
    setup(doc)
    settings = doc.settings.element
    upd = OxmlElement("w:updateFields")
    upd.set(qn("w:val"), "true")
    settings.append(upd)

    doc.core_properties.title = m["topic"]
    doc.core_properties.author = m["student_name"]

    title_page(doc, m)

    body_parts = []
    for path in sorted(work_dir.glob("*.md")):
        body_parts.append(path.read_text(encoding="utf-8"))
    body = "\n".join(body_parts)

    # черновой проход: узнаём состав содержания
    tmp = Document()
    setup(tmp)
    headings = render_content(tmp, work_dir, body)
    entries = headings
    if pages is None:
        pages = {}

    zero = Cm(0)
    toc_paras = toc_paragraphs(doc, entries, pages)
    render_content(doc, work_dir, body)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_path)
    return entries, out_path


def heading_pages(docx_path, entries):
    doc = Document(docx_path)
    anchors, blocks = paginate.compute_pages(doc, 67)
    out = {}
    for i, (kind, b) in enumerate(blocks):
        if kind != "p":
            continue
        if not b.style.name.startswith("Heading"):
            continue
        t = b.text.strip()
        for lvl, text in entries:
            if t == text and text not in out:
                out[text] = anchors[i]
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("work")
    ap.add_argument("-o", "--output", required=True)
    args = ap.parse_args()
    work_dir = Path(args.work)
    out = Path(args.output)

    entries, tmp_out = build(work_dir, out.with_suffix(".pass1.docx"))
    pages = heading_pages(tmp_out, entries)
    entries, final = build(work_dir, out, pages=pages)
    tmp_out.unlink()
    total = max(pages.values()) if pages else 0
    print(f"Готово: {final} (страниц ~{total + 2})")


if __name__ == "__main__":
    main()
