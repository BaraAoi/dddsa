#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Постраничная модель документа DOCX для расчёта номеров страниц содержания.

Модель калибруется на примере с известными номерами страниц (см. --calibrate).
"""
import argparse
import math
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

EMU_PER_PT = 12700
PT_PER_MM = 2.83465
PAGE_H_PT = (297 - 20 - 20) * PT_PER_MM  # поле сверху/снизу 20 мм

# Параметры модели (подбираются калибровкой)
CPL = 79.0          # символов в строке основного текста 14 пт
LINE_BODY = 21.0    # строка 14 пт с интервалом 1,5
TABLE_LINE = 14.5   # строка таблицы 12 пт
SLACK = 1.00        # поправка на переносы слов


def para_blocks(doc):
    """Блоки тела документа в порядке следования: ('p', Paragraph) / ('t', Table)."""
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    for child in doc.element.body.iterchildren():
        if child.tag == qn('w:p'):
            yield 'p', Paragraph(child, doc)
        elif child.tag == qn('w:tbl'):
            yield 't', Table(child, doc)


def has_page_break(p):
    for br in p._element.findall('.//' + qn('w:br')):
        if br.get(qn('w:type')) == 'page':
            return True
    return False


def para_height(p, shapes_iter, sizes):
    text = p.text
    pf = p.paragraph_format
    size = 14.0
    for r in p.runs:
        if r.font.size:
            size = r.font.size.pt
            break
    line_h = size * 1.5 if size >= 14 else size * 1.25
    if not text.strip():
        # пустой абзац; если содержит рисунок — его высота
        try:
            drawing = p._element.findall('.//' + qn('w:drawing'))
            if drawing:
                h = next(sizes)
                return h + 6
        except StopIteration:
            pass
        return line_h
    cpl = CPL * 14.0 / size
    lines = max(1, math.ceil(len(text) / (cpl * SLACK)))
    h = lines * line_h
    if pf.space_before:
        h += pf.space_before.pt
    if pf.space_after:
        h += pf.space_after.pt
    return h


def table_height(tbl):
    h = 0.0
    cols = len(tbl.columns)
    col_w = []
    for c in tbl.columns:
        col_w.append(c.width.mm if c.width else 40.0)
    total_w = sum(col_w) or 1.0
    for row in tbl.rows:
        row_h = TABLE_LINE
        for j, cell in enumerate(row.cells):
            w = col_w[min(j, cols - 1)]
            # ширина ячейки в мм -> символов 12 пт (CPL — символов на 160 мм при 14 пт)
            cpl = max(4.0, (w / 160.0) * CPL * (14.0 / 12.0))
            lines = max(1, math.ceil(len(cell.text) / (cpl * SLACK)))
            row_h = max(row_h, lines * TABLE_LINE + 3.0)
        h += row_h
    return h + 4.0


def compute_pages(doc, cpl=CPL):
    global CPL
    old = CPL
    CPL = cpl
    sizes = (s.height / EMU_PER_PT for s in doc.inline_shapes)
    page = 1
    y = 0.0
    anchors = {}   # индекс блока -> страница
    blocks = list(para_blocks(doc))
    page_broken = False
    for i, (kind, b) in enumerate(blocks):
        if kind == 'p':
            pf = b.paragraph_format
            pb = bool(pf.page_break_before) or has_page_break(b)
            h = para_height(b, None, sizes)
        else:
            pb = False
            h = table_height(b)
        if pb and y > 0:
            page += 1
            y = 0.0
        if y + h > PAGE_H_PT and y > 0:
            page += 1
            y = 0.0
        anchors[i] = page
        y += h
    CPL = old
    return anchors, blocks


def calibrate(path, expected, cpl=CPL):
    """expected: {фрагмент текста начала заголовка: номер страницы из содержания}."""
    doc = Document(path)
    anchors, blocks = compute_pages(doc, cpl)
    idx = {}
    for i, (kind, b) in enumerate(blocks):
        if kind != 'p':
            continue
        t = b.text.strip()
        if '\t' in (b.text or ''):   # строки содержания пропускаем
            continue
        for key in expected:
            if t.startswith(key) and key not in idx:
                idx[key] = i
    rows = []
    for key, page in expected.items():
        if key in idx:
            rows.append((key, page, anchors[idx[key]]))
        else:
            rows.append((key, page, None))
    return rows


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx')
    ap.add_argument('--calibrate', action='store_true')
    ap.add_argument('--cpl', type=float, default=CPL)
    args = ap.parse_args()
    expected = {
        'Обозначения и сокращения': 3,
        'Введение': 4,
        'Глава 1. Теоретические основы': 6,
        'Сущность, принципы бережливого': 6,
        'Логистическая система и её элементы': 8,
        'Инструменты бережливого производства': 10,
        'Показатели оценки эффективности логистики': 13,
        'Глава 2. Анализ': 16,
        'Краткая характеристика ПАО «Магнит»': 16,
        'Анализ показателей работы распределительного': 18,
        'Выбор приоритетного элемента': 22,
        'Глава 3. Применение': 23,
        'Мероприятия по сокращению потерь': 23,
        'Расчёт ожидаемой эффективности': 24,
        'Контроль результатов и ограничения': 27,
        'Заключение': 28,
        'Библиографический список': 29,
    }
    rows = calibrate(args.docx, expected, args.cpl)
    err = 0
    for key, exp, got in rows:
        mark = '' if got == exp else ('  <<<' if got is not None else '  ???')
        if got is not None and abs(got - exp) > 0:
            err += abs(got - exp)
        print(f'{exp:3d} -> {str(got):>4} | {key}{mark}')
    print('суммарная ошибка:', err)


if __name__ == '__main__':
    main()
