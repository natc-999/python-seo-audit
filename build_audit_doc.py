#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
DOCX для техаудита:
- Титул: 'Технический аудит сайта', домен (--site), текущая дата
- Для каждого листа Excel: таблица с рамкой (#C2BDC1):
  | № N | Заголовок |
  |     (Проблема, опционально) → ЧТО НЕОБХОДИМО → список → Файл/вкладка  |
pip install pandas openpyxl python-docx pyyaml pillow
"""

import re
import unicodedata
from difflib import get_close_matches
import argparse
from pathlib import Path
from datetime import datetime
import pandas as pd
from PIL import Image, ImageDraw
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import yaml

# Цвета/параметры
COLOR_NUM = "E6F0F7"     # фон ячейки с номером
COLOR_TITLE = "F6FAFC"   # фон ячейки с заголовком
BORDER_COLOR = "C2BDC1"  # цвет рамки блока
NUM_COL_WIDTH_CM = 2.2   # ширина колонки с №
ACCENT_BOTTOM = "FFC24A"  # янтарный клин снизу

# --- Утилиты ---

def _norm(s: str) -> str:
    """Нормализация имён листов/ключей YAML (пробелы, тире, '>')."""
    if not s:
        return ""
    s = unicodedata.normalize("NFKC", s)
    s = s.replace("\u00A0", " ")
    s = re.sub(r"[–—:]+", "-", s)     # длинные тире, двоеточия -> дефис
    s = re.sub(r"\s*-\s*", "-", s)    # пробелы вокруг дефиса
    s = re.sub(r"\s*>\s*", ">", s)    # пробелы вокруг '>'
    s = re.sub(r"\s+", " ", s.strip())
    return s.lower()

def _sheet_effectively_empty(df: pd.DataFrame, min_rows: int = 1) -> bool:
    """True, если лист «пустой» после очистки пробелов/NaN и удаления пустых строк."""
    if df is None or df.shape[0] == 0:
        return True
    df = df.applymap(lambda x: str(x).strip() if pd.notna(x) else x)
    df = df.replace(r'^\s*$', pd.NA, regex=True)
    df = df.dropna(how='all')
    return df.shape[0] < min_rows

def set_doc_styles(doc: Document):
    style = doc.styles['Normal']
    style.font.name = 'Calibri'
    style._element.rPr.rFonts.set(qn('w:eastAsia'), 'Calibri')
    style.font.size = Pt(11)
    style.font.color.rgb = RGBColor(0x2F, 0x3A, 0x4F)

def shade_cell(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), hex_color)
    tcPr.append(shd)

def set_cell_padding(cell, top=120, bottom=120):
    """Отступы внутри ячейки (dxa, 20 dxa ≈ 1 pt)."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for tag, val in (("top", top), ("bottom", bottom), ("left", 90), ("right", 90)):
        node = OxmlElement(f"w:{tag}")
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)

def set_table_borders(table, color=BORDER_COLOR, size=8):
    """Рамка таблицы (size ~ 8 ≈ 0.5 pt) — кросс-версия python-docx."""
    tbl = table._tbl
    tblPr = tbl.tblPr
    if tblPr is None:
        tblPr = OxmlElement('w:tblPr')
        tbl._element.insert(0, tblPr)
    for child in list(tblPr):
        if child.tag == qn('w:tblBorders'):
            tblPr.remove(child)
    borders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        el = OxmlElement(f'w:{edge}')
        el.set(qn('w:val'), 'single')
        el.set(qn('w:sz'), str(size))
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), color)
        borders.append(el)
    tblPr.append(borders)

def _hex_to_rgba(hex_str: str, a=255):
    hex_str = hex_str.strip().lstrip("#")
    return (int(hex_str[0:2], 16), int(hex_str[2:4], 16), int(hex_str[4:6], 16), a)

def _make_triangle_png(path: Path, size=(3000, 220), points=None, color_hex="FFC24A"):
    """Рисует треугольник в PNG (прозрачный фон)."""
    w, h = size
    img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    if points is None:
        points = [(0, h), (int(w*0.62), 0), (0, 0)]  # диагональ сверху слева
    draw.polygon(points, fill=_hex_to_rgba(color_hex))
    img.save(path)

def add_title_decor(doc: Document, top_hex: str, bottom_hex: str):
    """Декор только на первой странице: треугольник сверху и клин снизу."""
    section = doc.sections[0]
    try:
        section.different_first_page_header_footer = True
    except Exception:
        pass
    workdir = Path.cwd()
    top_png = workdir / "_title_top.png"
    bot_png = workdir / "_title_bot.png"
    _make_triangle_png(top_png, size=(3000, 220),
                       points=[(0, 220), (int(3000*0.62), 0), (0, 0)],
                       color_hex=top_hex)
    _make_triangle_png(bot_png, size=(3000, 170),
                       points=[(3000, 120), (3000, 170), (0, 170)],
                       color_hex=bottom_hex)
    header = getattr(section, "first_page_header", section.header)
    hpar = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    hpar.paragraph_format.space_after = Pt(0)
    hpar.add_run().add_picture(str(top_png), width=section.page_width)
    footer = getattr(section, "first_page_footer", section.footer)
    fpar = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    fpar.paragraph_format.space_before = Pt(0)
    fpar.add_run().add_picture(str(bot_png), width=section.page_width)

def add_section(doc: Document, num: int, title: str, sheet_name: str, tpl: dict,
                xlsx_name: str, show_ref: bool = True):
    """
    Одна таблица:
    r1: [№ N] [Заголовок] (12 pt, фон #E6F0F7 / #F6FAFC)
    r2: [Проблема (11 pt, курсив, опц.) → 'ЧТО НЕОБХОДИМО…' (12 pt) → список → 'Файл/вкладка' (12 pt, опц.)]
    """
    tbl = doc.add_table(rows=2, cols=2)
    tbl.autofit = False
    set_table_borders(tbl)

    section = doc.sections[0]
    available = section.page_width - section.left_margin - section.right_margin
    num_w = Cm(NUM_COL_WIDTH_CM)
    title_w = available - num_w
    for row in tbl.rows:
        row.cells[0].width = num_w
        row.cells[1].width = title_w

    c_num = tbl.rows[0].cells[0]
    c_ttl = tbl.rows[0].cells[1]
    shade_cell(c_num, COLOR_NUM)
    shade_cell(c_ttl, COLOR_TITLE)
    set_cell_padding(c_num, top=100, bottom=100)
    set_cell_padding(c_ttl, top=100, bottom=100)

    rn = c_num.paragraphs[0].add_run(f"№ {num}")
    rn.bold = True; rn.font.size = Pt(12)

    rt = c_ttl.paragraphs[0].add_run(title)
    rt.bold = True; rt.font.size = Pt(12)

    body = tbl.rows[1].cells[0].merge(tbl.rows[1].cells[1])
    set_cell_padding(body, top=140, bottom=140)

    p0 = body.paragraphs[0]
    if tpl.get('problem'):
        r_prob = p0.add_run(tpl['problem'])
        r_prob.italic = True
        r_prob.font.size = Pt(11)
        p0.paragraph_format.space_after = Pt(0)
        p_cap = body.add_paragraph()
        p_cap.paragraph_format.space_before = Pt(0)
    else:
        p_cap = p0

    cap = p_cap.add_run("ЧТО НЕОБХОДИМО СДЕЛАТЬ НА САЙТЕ")
    cap.bold = True; cap.font.size = Pt(12)
    p_cap.paragraph_format.keep_with_next = True

    for item in tpl.get('what_to_do', []):
        p = body.add_paragraph(style='List Bullet')
        p.add_run(item)

    if show_ref:
        ref = body.add_paragraph()
        r0 = ref.add_run("Файл ");                 r0.font.size = Pt(12)
        r1 = ref.add_run(f"«{xlsx_name}»");       r1.bold = True; r1.font.size = Pt(12)
        r2 = ref.add_run(", вкладка ");           r2.font.size = Pt(12)
        r3 = ref.add_run(f"«{sheet_name}»");      r3.bold = True; r3.font.size = Pt(12)

    doc.add_paragraph("")  # отступ после таблицы

def build_title_page(doc: Document, site: str):
    add_title_decor(doc, top_hex=COLOR_TITLE, bottom_hex=ACCENT_BOTTOM)
    doc.add_paragraph(""); doc.add_paragraph(""); doc.add_paragraph("")
    t = doc.add_paragraph("Технический аудит сайта"); t.runs[0].bold = True; t.runs[0].font.size = Pt(20)
    s = doc.add_paragraph(site); s.runs[0].bold = True; s.runs[0].font.size = Pt(16)
    doc.add_paragraph(datetime.now().strftime("%d.%m.%Y"))
    doc.add_page_break()

# --- Основной ход ---

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--xlsx', required=True, help='Сводный XLSX с листами-проблемами')
    ap.add_argument('--out', required=True, help='Путь к итоговому DOCX')
    ap.add_argument('--templates', required=False, help='YAML с текстами под листы')
    ap.add_argument('--site', required=True, help='Домен сайта для титула (например, site.ru)')
    args = ap.parse_args()

    xlsx = Path(args.xlsx)
    xls = pd.ExcelFile(xlsx)

    # Тексты
    template_map = {}
    if args.templates and Path(args.templates).exists():
        with open(args.templates, 'r', encoding='utf-8') as f:
            template_map = yaml.safe_load(f) or {}

    norm_templates = { _norm(k): v for k, v in template_map.items() }

    doc = Document()
    set_doc_styles(doc)
    build_title_page(doc, args.site)

    num = 1
    for sheet in xls.sheet_names:
        # 1) выключенные листы (префикс "_") — пропускаем
        if sheet.strip().startswith("_"):
            print(f"[i] Лист '{sheet}' помечен как выключенный — пропускаю.")
            continue

        # 2) читаем лист и проверяем, не пустой ли он
        try:
            df = xls.parse(sheet, dtype=str)
        except Exception as e:
            print(f"[!] Не удалось прочитать лист '{sheet}': {e}. Пропускаю.")
            continue

        if _sheet_effectively_empty(df, min_rows=1):
            print(f"[i] Лист '{sheet}' пустой — пропускаю.")
            continue

        # 3) ищем шаблон
        key = _norm(sheet)
        tpl = norm_templates.get(key)

        if not tpl:
            near = get_close_matches(key, list(norm_templates.keys()), n=1, cutoff=0.80)
            if near:
                tpl = norm_templates[near[0]]
                print(f"[≈] Сопоставил лист '{sheet}' с шаблоном '{near[0]}'")

        if not tpl:
            print(f"[!] Нет шаблона для листа: '{sheet}'. Использую DEFAULT.")
            tpl = (template_map.get('DEFAULT')
                   or {"problem": f"Автораздел (лист «{sheet}»).",
                       "what_to_do": ["Проверить данные и исправить."]})

        # 4) для Sitemap-блоков не показываем «Файл/вкладка»
        show_ref = not bool(re.match(r'(?i)^sitemap\b', sheet.strip()))

        add_section(doc, num, sheet, sheet, tpl, xlsx.name, show_ref=show_ref)
        num += 1

    doc.save(Path(args.out))
    print(f"OK: {args.out}")

if __name__ == '__main__':
    main()
