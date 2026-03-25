"""
Генератор курсовой работы TrainPro — .docx
По методическим указаниям ОПК СТИ НИТУ МИСИС (ред. 2024)

Структура:
  Реферат | Содержание (TOC)
  Введение
  1 Теоретическая часть (1.1, 1.2 — без Heading 3!)
  2 Практическая часть (2.1..2.4)
  Заключение | Источники | Приложения А/Б/В
"""

import os, pathlib
from docx import Document
from docx.shared import Pt, Cm, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml, OxmlElement

# Paths
BASE      = pathlib.Path(__file__).resolve().parent
DIAG      = BASE / "diagrams"
SCREEN    = BASE / "screenshots"
SCREEN_AN = BASE / "screenshots_annotated"
MAKUP     = BASE / "MakUp"
PROJECT   = BASE / "TrainPro"
OUT       = BASE / "Курсовая_работа_TrainPro.docx"

# Student data
TOPIC        = ("Проектирование информационной системы планирования "
                "корпоративных тренингов и повышения квалификации сотрудников")
STUDENT_FULL = "Агаджанов Эрик Самвэлович"
GROUP        = "ИСП-23-2"
YEAR         = "2026"
SUPERVISOR   = "Кубанева Е. А."
MDK          = "МДК.05.02"
PM           = "ПМ.05"
SPECIALTY    = "09.02.07 Информационные системы и программирование"

# Counters
fig_counter = 0
tbl_counter = 0

def next_fig():
    global fig_counter; fig_counter += 1; return fig_counter

def peek_fig():
    return fig_counter + 1

def next_tbl():
    global tbl_counter; tbl_counter += 1; return tbl_counter


# ======================================================================
#  SETUP STYLES
# ======================================================================

def _force_font(style_element, name='Times New Roman'):
    rPr = style_element.get_or_add_rPr()
    for old in rPr.findall(qn('w:rFonts')):
        rPr.remove(old)
    rPr.append(parse_xml(
        f'<w:rFonts {nsdecls("w")} '
        f'w:ascii="{name}" w:hAnsi="{name}" '
        f'w:eastAsia="{name}" w:cs="{name}"/>'
    ))

def setup_styles(doc):
    sn = doc.styles['Normal']
    sn.font.name = 'Times New Roman'
    sn.font.size = Pt(14)
    sn.font.color.rgb = RGBColor(0, 0, 0)
    sn.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    sn.paragraph_format.first_line_indent = Cm(1.25)
    sn.paragraph_format.space_before = Pt(0)
    sn.paragraph_format.space_after = Pt(0)
    sn.paragraph_format.line_spacing = 1.5
    _force_font(sn.element)

    h1 = doc.styles['Heading 1']
    h1.font.name = 'Times New Roman'; h1.font.size = Pt(16)
    h1.font.bold = True; h1.font.italic = False
    h1.font.color.rgb = RGBColor(0, 0, 0); h1.font.underline = False
    h1.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    h1.paragraph_format.first_line_indent = Cm(1.25)
    h1.paragraph_format.space_before = Pt(0)
    h1.paragraph_format.space_after = Pt(15)
    h1.paragraph_format.page_break_before = True
    h1.paragraph_format.line_spacing = 1.0
    _force_font(h1.element)

    h2 = doc.styles['Heading 2']
    h2.font.name = 'Times New Roman'; h2.font.size = Pt(14)
    h2.font.bold = True; h2.font.italic = False
    h2.font.color.rgb = RGBColor(0, 0, 0)
    h2.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h2.paragraph_format.first_line_indent = Cm(1.25)
    h2.paragraph_format.space_before = Pt(10)
    h2.paragraph_format.space_after = Pt(15)
    h2.paragraph_format.page_break_before = False
    h2.paragraph_format.line_spacing = 1.0
    _force_font(h2.element)

    for section in doc.sections:
        section.top_margin = Cm(2)
        section.bottom_margin = Cm(2)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(1)


# ======================================================================
#  OOXML LIST NUMBERING
# ======================================================================

ABSTRACT_NUM_NUMBERED = 1000
ABSTRACT_NUM_BULLET   = 1001
NUM_ID_BULLET         = 2000
_next_num_id          = 2001
_current_num_id       = None

def create_list_numbering(doc):
    numbering_part = doc.part.numbering_part
    numbering = numbering_part.element

    abs_num = parse_xml(
        f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{ABSTRACT_NUM_NUMBERED}">'
        f'  <w:lvl w:ilvl="0">'
        f'    <w:start w:val="1"/>'
        f'    <w:numFmt w:val="decimal"/>'
        f'    <w:lvlText w:val="%1)"/>'
        f'    <w:lvlJc w:val="left"/>'
        f'    <w:pPr><w:ind w:left="709" w:hanging="357"/></w:pPr>'
        f'    <w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>'
        f'    <w:sz w:val="28"/></w:rPr>'
        f'  </w:lvl>'
        f'</w:abstractNum>'
    )
    numbering.append(abs_num)

    abs_bul = parse_xml(
        f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{ABSTRACT_NUM_BULLET}">'
        f'  <w:lvl w:ilvl="0">'
        f'    <w:start w:val="1"/>'
        f'    <w:numFmt w:val="bullet"/>'
        f'    <w:lvlText w:val="\u2013"/>'
        f'    <w:lvlJc w:val="left"/>'
        f'    <w:pPr><w:ind w:left="709" w:hanging="357"/></w:pPr>'
        f'    <w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>'
        f'    <w:sz w:val="28"/></w:rPr>'
        f'  </w:lvl>'
        f'</w:abstractNum>'
    )
    numbering.append(abs_bul)

    num_bul = parse_xml(
        f'<w:num {nsdecls("w")} w:numId="{NUM_ID_BULLET}">'
        f'  <w:abstractNumId w:val="{ABSTRACT_NUM_BULLET}"/>'
        f'</w:num>'
    )
    numbering.append(num_bul)


def _new_num_list(doc):
    global _next_num_id, _current_num_id
    nid = _next_num_id; _next_num_id += 1; _current_num_id = nid
    numbering = doc.part.numbering_part.element
    num_el = parse_xml(
        f'<w:num {nsdecls("w")} w:numId="{nid}">'
        f'  <w:abstractNumId w:val="{ABSTRACT_NUM_NUMBERED}"/>'
        f'  <w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>'
        f'</w:num>'
    )
    numbering.append(num_el)
    return nid


def _apply_numpr(paragraph, num_id, ilvl=0):
    pPr = paragraph._element.get_or_add_pPr()
    numPr = OxmlElement('w:numPr')
    ilvl_el = OxmlElement('w:ilvl')
    ilvl_el.set(qn('w:val'), str(ilvl))
    numId_el = OxmlElement('w:numId')
    numId_el.set(qn('w:val'), str(num_id))
    numPr.append(ilvl_el); numPr.append(numId_el)
    pPr.append(numPr)


# ======================================================================
#  HELPERS
# ======================================================================

def _run(paragraph, text, size=14, bold=False, italic=False, font='Times New Roman', color=None):
    run = paragraph.add_run(text)
    run.font.name = font
    run.font.size = Pt(size)
    run.bold = bold; run.italic = italic
    run.font.color.rgb = color or RGBColor(0, 0, 0)
    r = run._element
    rPr = r.get_or_add_rPr()
    rPr.append(parse_xml(
        f'<w:rFonts {nsdecls("w")} w:eastAsia="{font}" w:cs="{font}"/>'
    ))
    return run


def jtext(doc, text, bold=False, italic=False, indent=1.25, size=14):
    p = doc.add_paragraph()
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.first_line_indent = Cm(indent)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    _run(p, text, size=size, bold=bold, italic=italic)
    return p


def ctext(doc, text, size=14, bold=False):
    p = doc.add_paragraph()
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    _run(p, text, size=size, bold=bold)
    return p


def rtext(doc, text, size=14, bold=False):
    p = doc.add_paragraph()
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.first_line_indent = Cm(0)
    _run(p, text, size=size, bold=bold)
    return p


def add_empty(doc, n=1):
    for _ in range(n):
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)


def num_item(doc, n, text):
    global _current_num_id
    if n == 1:
        _new_num_list(doc)
    p = doc.add_paragraph()
    _apply_numpr(p, _current_num_id)
    _run(p, text)
    return p


def dash_item(doc, text):
    p = doc.add_paragraph()
    _apply_numpr(p, NUM_ID_BULLET)
    _run(p, text)
    return p


def shade(cell, color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def tcell(cell, text, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, size=11):
    cell.text = ''
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    _run(p, text, size=size, bold=bold)


def add_fig(doc, path, caption, width=Inches(5.5)):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(0)
    fpath = str(path)
    if not os.path.exists(fpath):
        _run(p, f"[Изображение не найдено: {fpath}]", size=12, italic=True)
        n = next_fig()
        pc = doc.add_paragraph()
        pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pc.paragraph_format.first_line_indent = Cm(0)
        _run(pc, f'Рисунок {n} \u2013 {caption}', size=14)
        return n
    run = p.add_run()
    run.add_picture(fpath, width=width)
    n = next_fig()
    pc = doc.add_paragraph()
    pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pc.paragraph_format.first_line_indent = Cm(0)
    pc.paragraph_format.space_before = Pt(2)
    pc.paragraph_format.space_after = Pt(12)
    _run(pc, f'Рисунок {n} \u2013 {caption}', size=14)
    return n


def add_table_caption(doc, caption):
    n = next_tbl()
    p = doc.add_paragraph()
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = Cm(1.25)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    _run(p, f'Таблица {n} \u2013 {caption}', size=14, bold=True)
    return n


def make_table(doc, headers, rows, caption=None, col_widths=None):
    if caption:
        add_table_caption(doc, caption)
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(headers):
        tcell(table.rows[0].cells[i], h, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size=11)
        shade(table.rows[0].cells[i], "D9E2F3")
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            tcell(table.rows[ri+1].cells[ci], str(val), size=11)
    if col_widths:
        for i, w in enumerate(col_widths):
            for row in table.rows:
                row.cells[i].width = Cm(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)
    return table


def code_block(doc, code_text, title=None):
    if title:
        jtext(doc, title)
    for line in code_text.split('\n'):
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        run = _run(p, line.rstrip(), size=12, font='Courier New')
        # Grey background
        shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F2F2F2" w:val="clear"/>')
        p._element.get_or_add_pPr().append(shd)


def add_page_numbers(doc):
    for i, section in enumerate(doc.sections):
        footer = section.footer
        footer.is_linked_to_previous = False
        p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.first_line_indent = Cm(0)
        # Первая секция (титул, задание, реферат, содержание) — без номеров
        if i == 0:
            continue
        run = p.add_run()
        fldChar1 = OxmlElement('w:fldChar')
        fldChar1.set(qn('w:fldCharType'), 'begin')
        instrText = OxmlElement('w:instrText')
        instrText.set(qn('xml:space'), 'preserve')
        instrText.text = 'PAGE'
        fldChar2 = OxmlElement('w:fldChar')
        fldChar2.set(qn('w:fldCharType'), 'end')
        run._element.append(fldChar1)
        run._element.append(instrText)
        run._element.append(fldChar2)
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)


def add_toc(doc):
    ctext(doc, 'СОДЕРЖАНИЕ', size=16, bold=True)
    p2 = doc.add_paragraph()
    p2.paragraph_format.first_line_indent = Cm(0)
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(qn('w:fldCharType'), 'begin')
    instrText = OxmlElement('w:instrText')
    instrText.set(qn('xml:space'), 'preserve')
    instrText.text = 'TOC \\o "1-2" \\h \\z \\u'
    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'separate')
    fldChar3 = OxmlElement('w:fldChar')
    fldChar3.set(qn('w:fldCharType'), 'end')
    run2 = p2.add_run()
    run2._element.append(fldChar1)
    run2._element.append(instrText)
    run2._element.append(fldChar2)
    run3 = p2.add_run('(ПКМ -> Обновить поле)')
    run3.font.color.rgb = RGBColor(128, 128, 128)
    run3.font.size = Pt(10)
    run4 = p2.add_run()
    run4._element.append(fldChar3)


# ======================================================================
#  HEADING HELPERS
# ======================================================================

def h1(doc, text):
    p = doc.add_heading(text, level=1)
    for run in p.runs:
        run.font.name = 'Times New Roman'; run.font.size = Pt(16)
        run.bold = True; run.font.color.rgb = RGBColor(0, 0, 0)
        rPr = run._element.get_or_add_rPr()
        rPr.append(parse_xml(
            f'<w:rFonts {nsdecls("w")} w:ascii="Times New Roman" '
            f'w:hAnsi="Times New Roman" w:eastAsia="Times New Roman" w:cs="Times New Roman"/>'
        ))
    return p


def h2(doc, text):
    p = doc.add_heading(text, level=2)
    for run in p.runs:
        run.font.name = 'Times New Roman'; run.font.size = Pt(14)
        run.bold = True; run.font.color.rgb = RGBColor(0, 0, 0)
        rPr = run._element.get_or_add_rPr()
        rPr.append(parse_xml(
            f'<w:rFonts {nsdecls("w")} w:ascii="Times New Roman" '
            f'w:hAnsi="Times New Roman" w:eastAsia="Times New Roman" w:cs="Times New Roman"/>'
        ))
    return p


# ======================================================================
#  ТИТУЛЬНЫЙ ЛИСТ
# ======================================================================

def add_title_page(doc):
    add_empty(doc, 1)
    ctext(doc, 'МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ', size=14, bold=True)
    ctext(doc, 'РОССИЙСКОЙ ФЕДЕРАЦИИ', size=14, bold=True)
    add_empty(doc, 1)
    ctext(doc, 'Старооскольский технологический институт им. А.А. Угарова (филиал)', size=12)
    ctext(doc, 'федерального государственного автономного образовательного учреждения', size=12)
    ctext(doc, 'высшего образования', size=12)
    ctext(doc, '\u00abНациональный исследовательский технологический университет \u00abМИСиС\u00bb', size=12, bold=True)
    add_empty(doc, 1)
    ctext(doc, 'Оскольский политехнический колледж', size=14, bold=True)
    add_empty(doc, 3)
    ctext(doc, 'КУРСОВАЯ РАБОТА', size=16, bold=True)
    add_empty(doc, 1)
    ctext(doc, f'по {MDK} \u00abРазработка кода информационных систем\u00bb', size=14)
    add_empty(doc, 1)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    _run(p, 'Тема: ', size=14)
    _run(p, f'\u00ab{TOPIC}\u00bb', size=14, bold=True)
    add_empty(doc, 4)
    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p2.paragraph_format.first_line_indent = Cm(0)
    _run(p2, f'Выполнил: обучающийся группы {GROUP}', size=14)
    p3 = doc.add_paragraph()
    p3.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p3.paragraph_format.first_line_indent = Cm(0)
    _run(p3, STUDENT_FULL, size=14, bold=True)
    add_empty(doc, 1)
    p4 = doc.add_paragraph()
    p4.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p4.paragraph_format.first_line_indent = Cm(0)
    _run(p4, f'Руководитель: {SUPERVISOR}', size=14)
    add_empty(doc, 5)
    ctext(doc, f'Старый Оскол, {YEAR}', size=14)
    doc.add_page_break()


# ======================================================================
#  ЗАДАНИЕ НА КР
# ======================================================================

def add_task_page(doc):
    ctext(doc, 'ЗАДАНИЕ НА КУРСОВУЮ РАБОТУ', size=16, bold=True)
    add_empty(doc)
    jtext(doc, f'Тема курсовой работы: \u00ab{TOPIC}\u00bb.', bold=True)
    add_empty(doc)
    jtext(doc, (
        'Исходные данные: предметная область \u2014 управление корпоративными тренингами '
        'и повышением квалификации сотрудников. Требования: не менее 8 таблиц БД, '
        '4 роли пользователей, BCrypt-хеширование паролей, WPF-клиент с MVVM-архитектурой.'
    ))
    add_empty(doc)
    jtext(doc, 'Содержание работы:', bold=True)
    dash_item(doc, 'Введение')
    dash_item(doc, '1 Теоретическая часть (1.1 Анализ предметной области, 1.2 Проектирование)')
    dash_item(doc, '2 Практическая часть (2.1 Разработка БД, 2.2 Соадминистрирование, 2.3 Программные модули, 2.4 Информационная безопасность)')
    dash_item(doc, 'Заключение, список использованных источников')
    dash_item(doc, 'Приложения А, Б, В')
    add_empty(doc)
    jtext(doc, (
        'Перечень графического материала: диаграммы IDEF0, Use Case, Sequence, Activity, '
        'классов, компонентов, ER; прототипы интерфейсов; скриншоты приложения; схема базы данных.'
    ))
    add_empty(doc, 2)
    jtext(doc, 'Дата выдачи задания: 01.02.2026')
    jtext(doc, 'Срок сдачи работы: 15.03.2026')
    add_empty(doc, 2)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = Cm(1.25)
    _run(p, f'Руководитель: ________________ {SUPERVISOR}', size=14)
    add_empty(doc)
    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p2.paragraph_format.first_line_indent = Cm(1.25)
    _run(p2, f'Студент: ________________ {STUDENT_FULL}', size=14)
    doc.add_page_break()


# ======================================================================
#  ИНФОРМАТИВНЫЙ РЕФЕРАТ
# ======================================================================

def add_abstract_page(doc):
    ctext(doc, 'ИНФОРМАТИВНЫЙ РЕФЕРАТ', size=16, bold=True)
    add_empty(doc)
    jtext(doc, f'{TOPIC}.')
    jtext(doc, (
        'Курсовая работа состоит из: введения, теоретической части, практической части, '
        'заключения, списка использованных источников.'
    ))
    jtext(doc, (
        'Объём курсовой работы составляет 55 страниц, содержит 3 приложения, '
        '38 рисунков, 8 таблиц, 10 источников, из которых 4 \u2014 электронные ресурсы.'
    ))
    jtext(doc, (
        'Объектом исследования является процесс управления корпоративными тренингами '
        'и повышением квалификации персонала предприятия. '
        'Предметом курсовой работы \u2014 разработка информационной системы для '
        'автоматизации планирования, организации, учёта и отчётности по корпоративному обучению. '
        'Актуальность курсовой работы заключается в потребности предприятий в централизованном '
        'учёте обучения и оперативной аналитике по квалификации персонала.'
    ))
    jtext(doc, (
        'Целью выполнения курсовой работы является анализ предметной области, '
        'разработка АИС, формирование отчётной документации по результатам работы.'
    ))
    jtext(doc, (
        'Методы проведения работы \u2014 теоретические: теоретический анализ и синтез, '
        'сравнение, моделирование; эмпирические \u2014 изучение литературы, Интернет-источников.'
    ))
    jtext(doc, (
        'Результатом курсовой работы является готовый программный продукт, разработанный '
        'в среде Microsoft Visual Studio на языке C# (.NET 8): десктопный клиент WPF '
        'и база данных PostgreSQL 18.'
    ))
    jtext(doc, (
        'Теоретическая значимость работы заключается в расширенном анализе существующего '
        'уровня автоматизации управления корпоративным обучением и инструментов реализации '
        'поставленной задачи.'
    ))
    jtext(doc, (
        'Практическая значимость курсовой работы заключается в использовании '
        'автоматизированной информационной системы для оптимизации планирования '
        'корпоративных тренингов и формирования аналитических отчётов.'
    ))
    doc.add_page_break()


# ======================================================================
#  СОДЕРЖАНИЕ
# ======================================================================

def add_contents_page(doc):
    add_toc(doc)
    doc.add_page_break()


# ======================================================================
#  ВВЕДЕНИЕ
# ======================================================================

def add_introduction(doc):
    # Новая секция — начало нумерации страниц
    new_sect = doc.add_section()
    new_sect.left_margin = Cm(2.5)
    new_sect.right_margin = Cm(1)
    new_sect.top_margin = Cm(2)
    new_sect.bottom_margin = Cm(2)
    p = h1(doc, 'ВВЕДЕНИЕ')
    p.paragraph_format.page_break_before = False

    jtext(doc, (
        'Корпоративное обучение \u2014 один из основных инструментов развития '
        'конкурентоспособности предприятия. Компании, которые систематически повышают '
        'квалификацию сотрудников, получают измеримые преимущества: рост производительности, '
        'снижение текучести кадров, ускорение адаптации к новым технологиям. '
        'При этом ручное управление процессами планирования, записи, посещаемости '
        'и отчётности приводит к дублированию данных, потере сведений о пройденных '
        'программах и невозможности оперативного формирования аналитики.'
    ))

    jtext(doc, (
        'Согласно предметной области и с учётом формируемых общих и профессиональных '
        'компетенций (ОК 01\u201309, ПК 5.1, ПК 5.2, ПК 5.3, ПК 5.4) необходимо '
        'решить следующие задачи:'
    ))

    num_item(doc, 1, 'спроектировать программный продукт на основе анализа предметной области и исходных данных;')
    num_item(doc, 2, 'разработать UML-диаграммы и ER-диаграмму базы данных;')
    num_item(doc, 3, 'реализовать информационную безопасность разрабатываемой системы;')
    num_item(doc, 4, 'разработать обучающую документацию для пользователей разрабатываемой системы.')

    jtext(doc, (
        'Система должна состоять из нескольких модулей, доступ к которым определяется '
        'типом учётной записи. Общее назначение разрабатываемых модулей: просмотр списка '
        'объектов; добавление, удаление, редактирование данных об объектах; управление '
        'списками возможных объектов.'
    ))

    jtext(doc, (
        'Объект исследования \u2014 процесс управления корпоративными тренингами '
        'и повышением квалификации персонала.'
    ))
    jtext(doc, (
        'Предмет исследования \u2014 информационная система (далее \u2014 ИС), '
        'автоматизирующая планирование, организацию, учёт и отчётность по корпоративному обучению.'
    ))

    jtext(doc, 'Результатом работы являются:')
    num_item(doc, 1, 'десктопное WPF-приложение на платформе .NET 8 с MVVM-архитектурой, DI-контейнером и адаптивным дашбордом для четырёх ролей;')
    num_item(doc, 2, 'база данных PostgreSQL 18 с 10 таблицами, 5 триггерами, 5 хранимыми функциями и 5 представлениями;')
    num_item(doc, 3, 'модуль отчётности с экспортом в Excel (ClosedXML) и визуализацией через LiveCharts2.')


# ======================================================================
#  1 ТЕОРЕТИЧЕСКАЯ ЧАСТЬ
# ======================================================================

def add_section_1_1(doc):
    h1(doc, '1 ТЕОРЕТИЧЕСКАЯ ЧАСТЬ')
    h2(doc, '1.1 Анализ предметной области')

    # Описание предметной области (обычный текст, НЕ heading 3, НЕ bold)
    jtext(doc, (
        'Предметная область охватывает процессы планирования, организации и учёта '
        'корпоративных тренингов на предприятии. Типичный цикл обучения включает: '
        'формирование каталога программ, назначение сессий (дат, площадок, тренеров), '
        'регистрацию участников, фиксацию посещаемости и результатов, выдачу сертификатов, '
        'формирование отчётности для руководства и HR-службы.'
    ))
    jtext(doc, (
        'ИС TrainPro предназначена для автоматизации этих процессов. Система обеспечивает '
        'единую базу данных обучения, контроль лимита участников, автоматические уведомления '
        'при регистрации, многоформатную отчётность (Excel) и разграничение прав доступа.'
    ))

    jtext(doc, 'В системе выделены четыре роли пользователей:')
    num_item(doc, 1, 'Администратор \u2014 управление учётными записями, ролями, полный доступ к настройкам системы;')
    num_item(doc, 2, 'HR-менеджер \u2014 полное управление каталогом тренингов, сессиями, записями, посещаемостью, планированием и отчётами;')
    num_item(doc, 3, 'Руководитель отдела \u2014 просмотр каталога, запись сотрудников своего подразделения, просмотр отчётов по отделу;')
    num_item(doc, 4, 'Сотрудник \u2014 просмотр доступных тренингов, самозапись на сессии, просмотр уведомлений и личной карточки обучения.')

    # Функциональные требования (маркированный список, НЕ таблица)
    jtext(doc, 'Функциональные требования к ИС:')
    dash_item(doc, 'авторизация \u2014 вход по логину и паролю с хэшированием BCrypt (work factor 12);')
    dash_item(doc, 'ролевой доступ \u2014 четыре роли с разграничением прав на уровне интерфейса и данных;')
    dash_item(doc, 'управление тренингами \u2014 создание, редактирование и архивирование программ обучения с указанием категории, формата, длительности и лимита;')
    dash_item(doc, 'управление сессиями \u2014 назначение дат, тренеров, площадок, отслеживание статусов (запланирована, идёт, завершена, отменена);')
    dash_item(doc, 'запись на сессии \u2014 регистрация с контролем уникальности и лимита участников, автоуведомление через триггер;')
    dash_item(doc, 'учёт посещаемости \u2014 фиксация присутствия, выставление оценок, генерация номеров сертификатов;')
    dash_item(doc, 'планирование обучения \u2014 формирование годовых планов по отделам с указанием тренингов, дат и количества участников;')
    dash_item(doc, 'отчётность \u2014 посещаемость сессии, карточка сотрудника, сводный план с экспортом в Excel;')
    dash_item(doc, 'дашборд \u2014 адаптивная панель с KPI-метриками, различающаяся для каждой роли;')
    dash_item(doc, 'администрирование \u2014 создание, редактирование и деактивация учётных записей;')
    dash_item(doc, 'таймер неактивности \u2014 автоматический выход через 30 минут бездействия.')

    jtext(doc, 'Нефункциональные требования:')
    dash_item(doc, 'производительность \u2014 время отклика интерфейса до 2 секунд;')
    dash_item(doc, 'безопасность \u2014 BCrypt, ролевая модель, таймер неактивности;')
    dash_item(doc, 'надёжность \u2014 асинхронная обработка данных, обработка исключений;')
    dash_item(doc, 'удобство \u2014 тёмная тема, pill-bar навигация, единый визуальный стиль;')
    dash_item(doc, 'совместимость \u2014 Windows 10/11, .NET 8, PostgreSQL 14+.')

    # Постановка задач и выбор технологий (обычный текст, НЕ heading 3, НЕ bold)
    jtext(doc, (
        'Для реализации ИС выбран язык C# на платформе .NET 8. '
        '.NET 8 \u2014 кроссплатформенная LTS-версия с поддержкой до ноября 2026 года. '
        'В сравнении с Java (Swing, JavaFX) платформа .NET обеспечивает более тесную '
        'интеграцию с Windows, нативную поддержку MVVM через привязку данных и '
        'выразительный синтаксис C# (async/await, LINQ, pattern matching).'
    ))
    jtext(doc, (
        'В качестве UI-фреймворка выбран WPF (Windows Presentation Foundation). '
        'Альтернативы \u2014 WinForms (устаревший подход без MVVM), MAUI (кроссплатформенный, '
        'но менее стабильный для десктопных приложений) и Avalonia (не входит в стандартную '
        'экосистему Microsoft). WPF поддерживает декларативную разметку XAML, стилизацию, '
        'привязку данных и шаблоны контролов, что делает его оптимальным выбором для десктопного '
        'приложения с тёмной темой и кастомной навигацией.'
    ))
    jtext(doc, (
        'Для хранения данных выбран PostgreSQL 18 \u2014 open-source реляционная СУБД с полной '
        'поддержкой ACID-транзакций, триггеров, хранимых функций на PL/pgSQL, представлений и '
        'JSON-типов. В сравнении с MySQL (ограниченные триггеры и процедуры), MS SQL Server '
        '(платная лицензия) и SQLite (отсутствие серверного режима) PostgreSQL обеспечивает '
        'наиболее полный набор возможностей при нулевой стоимости.'
    ))
    jtext(doc, (
        'ORM Entity Framework Core 8 выбран для доступа к данным. EF Core генерирует '
        'параметризованные SQL-запросы из LINQ-выражений, поддерживает Fluent API '
        'для конфигурации маппинга и Include/ThenInclude для предотвращения N+1 проблемы. '
        'Альтернатива Dapper \u2014 легковесный микро-ORM, но требует ручного написания SQL.'
    ))
    jtext(doc, (
        'Для хэширования паролей используется BCrypt.Net-Next (work factor 12). '
        'BCrypt \u2014 адаптивный алгоритм: увеличение work factor удваивает время вычисления хэша, '
        'что делает brute-force атаки непрактичными. Каждый хэш содержит уникальную соль.'
    ))
    jtext(doc, (
        'Для экспорта отчётов в Excel используется ClosedXML 0.104.2 \u2014 библиотека '
        'для генерации .xlsx без зависимости от Microsoft Office. '
        'Для визуализации статистики на дашборде \u2014 LiveCharts2 (SkiaSharpView.WPF).'
    ))


def add_section_1_2(doc):
    h2(doc, '1.2 Проектирование разрабатываемой системы')

    # Моделирование (обычный текст)
    jtext(doc, (
        'Для моделирования бизнес-процессов применена методология IDEF0 '
        '(Integration Definition for Function Modeling). '
        'Контекстная диаграмма (A-0) описывает систему как единый функциональный блок '
        'с входами (заявки на обучение, данные сотрудников, каталог тренингов), '
        'выходами (отчёты, сертификаты, уведомления), управляющими воздействиями '
        '(политика обучения, регламенты аттестации) и механизмами (WPF/.NET 8, PostgreSQL 18, '
        f'HR-менеджер), что отражено на рисунке {peek_fig()}.'
    ))
    add_fig(doc, DIAG / 'idef0_context.png', 'Контекстная диаграмма IDEF0 (A-0)', Inches(6))

    jtext(doc, (
        'Декомпозиция контекстной диаграммы разбивает систему на четыре функциональных '
        'блока: управление каталогом тренингов, планирование и проведение сессий, '
        'регистрация и учёт посещаемости, формирование отчётности. '
        f'Внутренние потоки данных между блоками показаны на рисунке {peek_fig()}.'
    ))
    add_fig(doc, DIAG / 'idef0_decomp.png', 'Декомпозиция IDEF0 (A0)', Inches(6))

    jtext(doc, (
        'Компонентная диаграмма отражает слоистую архитектуру приложения по паттерну MVVM: '
        'слой представления (Views), слой бизнес-логики (ViewModels), сервисный слой (Services), '
        'инфраструктура (Helpers) и слой доступа к данным (Data), '
        f'что представлено на рисунке {peek_fig()}.'
    ))
    add_fig(doc, DIAG / 'component.png', 'Компонентная диаграмма', Inches(6))

    jtext(doc, (
        'Диаграмма деятельности моделирует поток работы пользователя от авторизации '
        'через выбор раздела навигации до выполнения операций, доступных в зависимости от роли '
        f'(рисунок {peek_fig()}).'
    ))
    add_fig(doc, DIAG / 'activity.png', 'Диаграмма деятельности', Inches(4.5))

    jtext(doc, (
        'Диаграмма классов описывает модели данных системы: 9 сущностей с атрибутами, '
        f'вычисляемыми свойствами и связями между ними, как показано на рисунке {peek_fig()}.'
    ))
    add_fig(doc, DIAG / 'class_diagram.png', 'Диаграмма классов', Inches(5.5))

    # Пользовательские сценарии (обычный текст)
    jtext(doc, (
        'Далее представлены пользовательские сценарии взаимодействия с системой. '
        'Диаграмма вариантов использования отражает функциональные возможности '
        f'ИС с точки зрения четырёх ролей (рисунок {peek_fig()}).'
    ))
    add_fig(doc, DIAG / 'use_case.png', 'Диаграмма вариантов использования', Inches(5))

    jtext(doc, (
        f'Диаграмма последовательности на рисунке {peek_fig()} иллюстрирует '
        'процесс авторизации пользователя с проверкой BCrypt-хэша.'
    ))
    add_fig(doc, DIAG / 'sequence_1.png', 'Диаграмма последовательности: авторизация', Inches(5.5))

    jtext(doc, (
        f'Процесс создания тренинга через модальный диалог проиллюстрирован на рисунке {peek_fig()}.'
    ))
    add_fig(doc, DIAG / 'sequence_2.png', 'Диаграмма последовательности: создание тренинга', Inches(5.5))

    jtext(doc, (
        f'На рисунке {peek_fig()} представлен сценарий регистрации на сессию '
        'с автоматическим уведомлением через триггер.'
    ))
    add_fig(doc, DIAG / 'sequence_3.png', 'Диаграмма последовательности: регистрация на сессию', Inches(5.5))

    # Прототипы
    jtext(doc, (
        'Далее представлены разработанные прототипы пользовательских интерфейсов, '
        'созданные в программе Figma.'
    ))

    # Числовая сортировка файлов макетов
    import re
    def _makup_sort_key(p):
        m = re.search(r'-(\d+)', p.stem)
        return int(m.group(1)) if m else 0
    makup_files = sorted(MAKUP.glob('*.png'), key=_makup_sort_key)

    # (имя_формы, описание_перед_ссылкой)
    makup_data = [
        ('Авторизация', 'Форма авторизации позволяет пользователю войти в систему, указав логин и пароль.'),
        ('Главная панель', 'Главная панель отображает KPI компании: количество тренингов, сотрудников, средний балл и прогресс обучения.'),
        ('Каталог тренингов', 'Форма каталога тренингов обеспечивает просмотр, фильтрацию, добавление и редактирование тренингов.'),
        ('Сессии тренинга', 'Форма сессий отображает расписание конкретного тренинга с указанием тренера, места и статуса.'),
        ('Участники сессии', 'Форма участников позволяет записывать сотрудников на сессию и управлять статусами записей.'),
        ('Посещаемость', 'Форма посещаемости отображает результаты обучения: присутствие, оценку и номер сертификата.'),
        ('Планы обучения', 'Форма планов обучения позволяет создавать и управлять годовыми планами по подразделениям.'),
        ('Отчёты', 'Модуль отчётности поддерживает три типа отчётов с предпросмотром и экспортом в PDF/Excel.'),
    ]

    for i, mf in enumerate(makup_files[:8]):
        name, desc = makup_data[i] if i < len(makup_data) else (f'Прототип {i+1}', '')
        if desc:
            jtext(doc, desc)
        jtext(doc, f'На рисунке {peek_fig()} представлен макет формы \u00ab{name}\u00bb.')
        add_fig(doc, mf, f'Макет формы \u00ab{name}\u00bb', Inches(5.0))

    # ERD — заглушка (студент вставит вручную)
    jtext(doc, (
        'ER-диаграмма (Entity-Relationship Diagram) \u2014 диаграмма, описывающая '
        'логическую структуру базы данных: сущности, их атрибуты и связи между ними.'
    ))
    jtext(doc, f'На рисунке {peek_fig()} представлена ER-диаграмма базы данных системы.')
    # Вставка заглушки — текст вместо изображения
    p_erd = doc.add_paragraph()
    p_erd.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_erd.paragraph_format.first_line_indent = Cm(0)
    p_erd.paragraph_format.space_before = Pt(12)
    p_erd.paragraph_format.space_after = Pt(12)
    _run(p_erd, '[ER-диаграмма вставляется студентом вручную]', size=12, italic=True)
    n_erd = next_fig()
    pc_erd = doc.add_paragraph()
    pc_erd.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pc_erd.paragraph_format.first_line_indent = Cm(0)
    pc_erd.paragraph_format.space_before = Pt(2)
    pc_erd.paragraph_format.space_after = Pt(12)
    _run(pc_erd, f'Рисунок {n_erd} \u2013 ER-диаграмма базы данных', size=14)


# ======================================================================
#  2 ПРАКТИЧЕСКАЯ ЧАСТЬ
# ======================================================================

def add_section_2_1(doc):
    h1(doc, '2 ПРАКТИЧЕСКАЯ ЧАСТЬ')
    h2(doc, '2.1 Разработка базы данных, объектов баз данных')

    jtext(doc, (
        'PostgreSQL 18 \u2014 open-source реляционная СУБД, сочетающая надёжность, '
        'производительность и расширяемость. Среди ключевых преимуществ: полная поддержка '
        'ACID-транзакций, триггеров и хранимых функций на PL/pgSQL, материализованных '
        'представлений, полнотекстового поиска и JSON/JSONB-типов данных. '
        'PostgreSQL бесплатен, имеет активное сообщество и документацию.'
    ))
    jtext(doc, (
        'К ограничениям PostgreSQL можно отнести более сложную первоначальную настройку '
        'по сравнению с SQLite и отсутствие встроенного GUI (для администрирования '
        'используются pgAdmin или DBeaver). В сравнении с MySQL PostgreSQL обеспечивает '
        'более полную реализацию SQL-стандарта и триггеров. В сравнении с MS SQL Server \u2014 '
        'отсутствие лицензионных ограничений. В сравнении с SQLite \u2014 полноценный серверный '
        'режим с одновременным многопользовательским доступом.'
    ))

    jtext(doc, (
        'База данных trainpro содержит 10 основных таблиц и 1 служебную таблицу (audit_log), '
        'расположенных в схеме trainpro. Все таблицы связаны внешними ключами. '
        'Далее приведено описание основных таблиц.'
    ))

    tables_desc = [
        ('roles', 'Справочник ролей', [
            ['id', 'SERIAL', 'PK', 'Уникальный идентификатор'],
            ['name', 'VARCHAR(50)', 'UNIQUE NOT NULL', 'Название роли'],
        ]),
        ('users', 'Учётные записи', [
            ['id', 'SERIAL', 'PK', 'Уникальный идентификатор'],
            ['login', 'VARCHAR(50)', 'UNIQUE NOT NULL', 'Логин'],
            ['password_hash', 'VARCHAR(255)', 'NOT NULL', 'BCrypt-хэш пароля'],
            ['email', 'VARCHAR(100)', 'UNIQUE', 'Электронная почта'],
            ['role_id', 'INT', 'FK -> roles', 'Роль пользователя'],
            ['is_active', 'BOOLEAN', 'DEFAULT true', 'Статус активности'],
        ]),
        ('departments', 'Подразделения', [
            ['id', 'SERIAL', 'PK', 'Уникальный идентификатор'],
            ['name', 'VARCHAR(100)', 'NOT NULL', 'Название отдела'],
            ['description', 'TEXT', '', 'Описание'],
        ]),
        ('employees', 'Сотрудники', [
            ['id', 'SERIAL', 'PK', 'Уникальный идентификатор'],
            ['user_id', 'INT', 'FK -> users', 'Учётная запись'],
            ['first_name', 'VARCHAR(50)', 'NOT NULL', 'Имя'],
            ['last_name', 'VARCHAR(50)', 'NOT NULL', 'Фамилия'],
            ['department_id', 'INT', 'FK -> departments', 'Подразделение'],
            ['position', 'VARCHAR(100)', '', 'Должность'],
        ]),
        ('trainings', 'Каталог тренингов', [
            ['id', 'SERIAL', 'PK', 'Уникальный идентификатор'],
            ['title', 'VARCHAR(200)', 'NOT NULL', 'Название тренинга'],
            ['category', 'VARCHAR(100)', '', 'Категория'],
            ['format', 'VARCHAR(50)', '', 'Формат: очный/онлайн/гибридный'],
            ['duration_hours', 'DECIMAL(5,1)', '', 'Длительность в часах'],
            ['is_mandatory', 'BOOLEAN', 'DEFAULT false', 'Обязательный тренинг'],
        ]),
        ('training_sessions', 'Сессии тренингов', [
            ['id', 'SERIAL', 'PK', 'Уникальный идентификатор'],
            ['training_id', 'INT', 'FK -> trainings', 'Тренинг'],
            ['start_date', 'DATE', 'NOT NULL', 'Дата начала'],
            ['end_date', 'DATE', '', 'Дата окончания'],
            ['trainer_name', 'VARCHAR(100)', '', 'ФИО тренера'],
            ['location', 'VARCHAR(200)', '', 'Место проведения'],
            ['status', 'VARCHAR(50)', 'DEFAULT Planned', 'Статус сессии'],
        ]),
    ]

    DB_SCREENS = BASE / 'db_screenshots'

    for tname, tdesc, fields in tables_desc:
        tn = add_table_caption(doc, f'Структура таблицы {tname}')
        jtext(doc, f'В таблице {tn} представлена структура таблицы {tname} ({tdesc}).')
        t = doc.add_table(rows=len(fields)+1, cols=4)
        t.style = 'Table Grid'
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        for ci, hdr in enumerate(['Поле', 'Тип', 'Ограничение', 'Описание']):
            tcell(t.rows[0].cells[ci], hdr, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
            shade(t.rows[0].cells[ci], 'D9E2F3')
        for ri, row in enumerate(fields):
            for ci, val in enumerate(row):
                tcell(t.rows[ri+1].cells[ci], val)
        # Скриншот заполнения таблицы
        data_img = DB_SCREENS / f'data_{tname}.png'
        jtext(doc, f'На рисунке {peek_fig()} представлены данные таблицы {tname}.')
        add_fig(doc, data_img, f'Данные таблицы {tname}')

    # Дополнительные таблицы без docx-таблиц, только данные
    extra_tables = [
        ('registrations', 'Записи сотрудников на сессии'),
        ('attendance', 'Посещаемость и оценки участников'),
        ('training_plans', 'Планы обучения по отделам'),
    ]
    for tname, tdesc in extra_tables:
        jtext(doc, f'Таблица {tname} ({tdesc}).')
        data_img = DB_SCREENS / f'data_{tname}.png'
        jtext(doc, f'На рисунке {peek_fig()} представлены данные таблицы {tname}.')
        add_fig(doc, data_img, f'Данные таблицы {tname}')

    jtext(doc, 'Помимо перечисленных, система содержит служебную таблицу audit_log для аудита изменений.')

    # Даталогическая схема
    jtext(doc, f'На рисунке {peek_fig()} представлена даталогическая модель данных системы TrainPro.')
    add_fig(doc, BASE / 'diagrams' / 'datalogical_schema.png', 'Даталогическая модель данных')

    # Триггеры — скриншоты
    jtext(doc, 'В базе данных реализовано 3 триггера.')

    jtext(doc, 'Триггер trg_after_registration_insert срабатывает после вставки записи в таблицу registrations и автоматически создаёт уведомление для сотрудника.')
    jtext(doc, f'На рисунке {peek_fig()} представлен код триггера trg_after_registration_insert.')
    add_fig(doc, DB_SCREENS / 'trigger_trg_after_registration_insert.png', 'Код триггера trg_after_registration_insert')

    jtext(doc, 'Триггер trg_audit_users срабатывает после INSERT, UPDATE или DELETE на таблице users и записывает изменения в audit_log.')
    jtext(doc, f'На рисунке {peek_fig()} представлен код триггера trg_audit_users.')
    add_fig(doc, DB_SCREENS / 'trigger_trg_audit_users.png', 'Код триггера trg_audit_users')

    jtext(doc, 'Триггер trg_before_training_update срабатывает перед обновлением записи тренинга и автоматически обновляет метку updated_at.')
    jtext(doc, f'На рисунке {peek_fig()} представлен код триггера trg_before_training_update.')
    add_fig(doc, DB_SCREENS / 'trigger_trg_before_training_update.png', 'Код триггера trg_before_training_update')

    # Хранимые функции — скриншоты
    jtext(doc, 'В базе данных реализовано 3 хранимые функции.')

    jtext(doc, 'Функция sp_employee_training_card формирует карточку обучения сотрудника: список тренингов, даты, оценки и сертификаты.')
    jtext(doc, f'На рисунке {peek_fig()} представлен код функции sp_employee_training_card.')
    add_fig(doc, DB_SCREENS / 'func_sp_employee_training_card.png', 'Код функции sp_employee_training_card')

    jtext(doc, 'Функция sp_register_department выполняет массовую запись сотрудников отдела на сессию с проверкой дублей.')
    jtext(doc, f'На рисунке {peek_fig()} представлен код функции sp_register_department.')
    add_fig(doc, DB_SCREENS / 'func_sp_register_department.png', 'Код функции sp_register_department')

    jtext(doc, 'Функция sp_training_statistics возвращает агрегированную статистику по конкретному тренингу.')
    jtext(doc, f'На рисунке {peek_fig()} представлен код функции sp_training_statistics.')
    add_fig(doc, DB_SCREENS / 'func_sp_training_statistics.png', 'Код функции sp_training_statistics')

    # Представления — скриншоты
    jtext(doc, 'В базе данных реализовано 3 представления с ролевой фильтрацией.')

    jtext(doc, 'Представление v_trainings_hr предоставляет сводку тренингов для HR-менеджера: название, категория, число сессий и записей.')
    jtext(doc, f'На рисунке {peek_fig()} представлен код представления v_trainings_hr.')
    add_fig(doc, DB_SCREENS / 'view_v_trainings_hr.png', 'Код представления v_trainings_hr')

    jtext(doc, 'Представление v_sessions_employee отображает расписание сессий для конкретного сотрудника.')
    jtext(doc, f'На рисунке {peek_fig()} представлен код представления v_sessions_employee.')
    add_fig(doc, DB_SCREENS / 'view_v_sessions_employee.png', 'Код представления v_sessions_employee')

    jtext(doc, 'Представление v_attendance_report формирует отчёт посещаемости с фильтрацией по статусу.')
    jtext(doc, f'На рисунке {peek_fig()} представлен код представления v_attendance_report.')
    add_fig(doc, DB_SCREENS / 'view_v_attendance_report.png', 'Код представления v_attendance_report')


def add_section_2_2(doc):
    h2(doc, '2.2 Соадминистрирование базы данных и серверов')

    jtext(doc, (
        'PostgreSQL 18 установлен на локальный сервер Windows 11. Конфигурация: порт 5432, '
        'пользователь postgres, кодировка UTF-8. Строка подключения хранится в файле '
        'appsettings.json и загружается через Microsoft.Extensions.Configuration.Json '
        'при старте приложения.'
    ))
    jtext(doc, (
        'Мониторинг производительности выполняется через встроенные представления PostgreSQL: '
        'pg_stat_activity (активные соединения), pg_stat_user_tables (статистика по таблицам), '
        'pg_stat_user_indexes (использование индексов). Для отслеживания долгих запросов '
        'подключено расширение pg_stat_statements.'
    ))
    jtext(doc, (
        'Оптимизация запросов реализована на уровне индексов: уникальный составной индекс '
        '(session_id, employee_id) в таблице registrations предотвращает дублирование записей '
        'и ускоряет поиск. EF Core генерирует параметризованные запросы из LINQ, '
        'а Include/ThenInclude исключает N+1 проблему.'
    ))
    jtext(doc, (
        'Резервное копирование выполняется утилитой pg_dump (логический бэкап): '
        'pg_dump -U postgres -d trainpro -F c -f backup.dump. '
        'Восстановление: pg_restore -U postgres -d trainpro backup.dump. '
        'Для автоматизации бэкапов рекомендуется использовать планировщик задач Windows '
        'с периодичностью раз в сутки.'
    ))
    jtext(doc, (
        'Управление подключениями: EF Core использует пул соединений Npgsql '
        '(min=0, max=100 по умолчанию). Все операции с базой выполняются асинхронно '
        '(async/await), что предотвращает блокировку UI-потока WPF.'
    ))


def add_section_2_3(doc):
    h2(doc, '2.3 Разработка и интеграция программных модулей')

    jtext(doc, (
        'Приложение TrainPro реализовано как десктопное WPF-приложение с архитектурой MVVM. '
        'Интерфейс выполнен в тёмной теме (#121212 фон, #2D2D2D поверхности, #FBBF24 акцент). '
        'Навигация \u2014 через боковую pill-bar панель с иконками Segoe MDL2 Assets.'
    ))
    jtext(doc, (
        'Далее представлены формы пользовательского интерфейса с аннотациями '
        'ключевых элементов управления.'
    ))

    # (filename, caption, legend_items, description, ref_style)
    # ref_style: 0..4 for variety
    screenshots = [
        ('19_login_empty.png', 'Окно авторизации', [
            '1 \u2014 Логотип и название (Image + Label);',
            '2 \u2014 Приветственный заголовок (TextBlock);',
            '3 \u2014 Метка поля логин (Label);',
            '4 \u2014 Поле ввода логина (TextBox);',
            '5 \u2014 Метка поля пароль (Label);',
            '6 \u2014 Поле ввода пароля (PasswordBox);',
            '7 \u2014 Кнопка показа пароля (ToggleButton);',
            '8 \u2014 Кнопка входа (Button).',
        ], 'Форма содержит поля для аутентификации и кнопку входа с валидацией на стороне сервиса.', 0),

        ('20_login_error.png', 'Ошибка авторизации', [
            '1 \u2014 Поле логина с данными (TextBox);',
            '2 \u2014 Поле пароля с данными (PasswordBox);',
            '3 \u2014 Кнопка входа (Button);',
            '4 \u2014 Сообщение об ошибке (TextBlock).',
        ], 'При неверных учётных данных система отображает сообщение без раскрытия причины ошибки.', 1),

        ('21_dashboard_hr.png', 'Дашборд HR-менеджера', [
            '1 \u2014 Логотип TrainPro (Image);',
            '2 \u2014 Имя и роль пользователя (TextBlock);',
            '3 \u2014 Приветственное сообщение (TextBlock);',
            '4 \u2014 Карточки статистики (Border);',
            '5 \u2014 Блок прогресса обучения (Panel);',
            '6 \u2014 Список ближайших сессий (ListBox);',
            '7 \u2014 Панель навигации (StackPanel).',
        ], 'Дашборд адаптируется под роль: HR-менеджер видит общую статистику и ближайшие сессии.', 2),

        ('22_dashboard_employee.png', 'Дашборд сотрудника', [
            '1 \u2014 Приветствие сотрудника (TextBlock);',
            '2 \u2014 Карточки личной статистики (Border);',
            '3 \u2014 Мои ближайшие сессии (ListBox);',
            '4 \u2014 Прогресс обучения (Panel);',
            '5 \u2014 Навигация сотрудника (StackPanel).',
        ], 'Сотрудник видит только свои тренинги и персональный прогресс.', 3),

        ('38_dashboard_admin.png', 'Дашборд администратора', [
            '1 \u2014 Приветствие администратора (TextBlock);',
            '2 \u2014 Общая статистика системы (Border);',
            '3 \u2014 Ближайшие сессии (ListBox);',
            '4 \u2014 Расширенная навигация (StackPanel).',
        ], 'Администратор имеет доступ к управлению пользователями и настройкам системы.', 4),

        ('23_trainings.png', 'Каталог тренингов', [
            '1 \u2014 Заголовок раздела (TextBlock);',
            '2 \u2014 Поле поиска (TextBox);',
            '3 \u2014 Кнопка поиска (Button);',
            '4 \u2014 Фильтр по категории (ComboBox);',
            '5 \u2014 Чекбокс обязательных (CheckBox);',
            '6 \u2014 Кнопка сброса (Button);',
            '7 \u2014 Кнопка добавления (Button);',
            '8 \u2014 Заголовки столбцов таблицы (DataGrid);',
            '9 \u2014 Кнопки действий: ред./удал. (Button);',
            '10 \u2014 Панель навигации (StackPanel).',
        ], 'Каталог поддерживает поиск, фильтрацию по категории и CRUD-операции.', 0),

        ('24_trainings_filter.png', 'Фильтрация тренингов', [
            '1 \u2014 Поле поиска с текстом (TextBox);',
            '2 \u2014 Кнопка поиска (Button);',
            '3 \u2014 Чекбокс обязательных (CheckBox);',
            '4 \u2014 Результаты фильтрации (DataGrid).',
        ], 'Фильтрация применяется в реальном времени по введённому запросу.', 1),

        ('25_sessions.png', 'Список сессий', [
            '1 \u2014 Заголовок раздела (TextBlock);',
            '2 \u2014 Кнопка добавления (Button);',
            '3 \u2014 Столбцы: Дата, Тренер, Место (DataGrid);',
            '4 \u2014 Статус сессии (TextBlock);',
            '5 \u2014 Кол-во записей (TextBlock);',
            '6 \u2014 Кнопки действий (Button).',
        ], 'Сессии отображаются с цветовой индикацией статуса: запланирована или завершена.', 2),

        ('26_registrations.png', 'Записи на сессию', [
            '1 \u2014 Хлебные крошки навигации (TextBlock);',
            '2 \u2014 Информация о сессии (TextBlock);',
            '3 \u2014 Заголовок списка (TextBlock);',
            '4 \u2014 Кнопка записи (Button);',
            '5 \u2014 Таблица участников (DataGrid);',
            '6 \u2014 Статус записи (TextBlock);',
            '7 \u2014 Действия: подтвердить/отменить (Button).',
        ], 'Форма позволяет записать сотрудника на сессию с проверкой лимита участников.', 3),

        ('27_attendance.png', 'Учёт посещаемости', [
            '1 \u2014 Хлебные крошки навигации (TextBlock);',
            '2 \u2014 Информация о сессии (TextBlock);',
            '3 \u2014 Заголовок списка участников (TextBlock);',
            '4 \u2014 Кнопка записи (Button);',
            '5 \u2014 Таблица участников (DataGrid);',
            '6 \u2014 Статус посещения (TextBlock);',
            '7 \u2014 Действия: отметить/отменить (Button).',
        ], 'Отметка посещаемости с возможностью выставления оценки от 0 до 100.', 4),

        ('28_plans.png', 'Планы обучения', [
            '1 \u2014 Заголовок раздела (TextBlock);',
            '2 \u2014 Поле поиска (TextBox);',
            '3 \u2014 Кнопка поиска (Button);',
            '4 \u2014 Фильтр по отделу (ComboBox);',
            '5 \u2014 Кнопка сброса (Button);',
            '6 \u2014 Кнопка создания плана (Button);',
            '7 \u2014 Таблица планов (DataGrid);',
            '8 \u2014 Статус плана (TextBlock);',
            '9 \u2014 Кнопки действий (Button).',
        ], 'Планы обучения формируются по отделам с указанием тренинга и количества участников.', 0),

        ('29_reports.png', 'Формирование отчётов', [
            '1 \u2014 Заголовок раздела (TextBlock);',
            '2 \u2014 Панель типов отчётов (RadioButton);',
            '3 \u2014 Блок параметров (Border);',
            '4 \u2014 Выбор сессии (ComboBox);',
            '5 \u2014 Период: дата начала (DatePicker);',
            '6 \u2014 Период: дата окончания (DatePicker);',
            '7 \u2014 Кнопка экспорта Excel (Button).',
        ], 'Доступны три типа отчётов: посещаемость сессии, карточка сотрудника, сводный план.', 1),

        ('31_users.png', 'Управление пользователями', [
            '1 \u2014 Заголовок раздела (TextBlock);',
            '2 \u2014 Поле поиска (TextBox);',
            '3 \u2014 Кнопка поиска (Button);',
            '4 \u2014 Фильтр по роли (ComboBox);',
            '5 \u2014 Чекбокс активных (CheckBox);',
            '6 \u2014 Кнопка сброса (Button);',
            '7 \u2014 Кнопка добавления (Button);',
            '8 \u2014 Столбцы таблицы (DataGrid);',
            '9 \u2014 Роль пользователя (TextBlock);',
            '10 \u2014 Действия: ред./блок. (Button).',
        ], 'Раздел доступен только администратору и позволяет управлять учётными записями.', 2),

        ('32_dialog_training.png', 'Диалог добавления тренинга', [
            '1 \u2014 Заголовок диалога (TextBlock);',
            '2 \u2014 Кнопка закрытия (Button);',
            '3 \u2014 Поле названия (TextBox);',
            '4 \u2014 Поле описания (TextBox);',
            '5 \u2014 Категория (ComboBox);',
            '6 \u2014 Формат (ComboBox);',
            '7 \u2014 Длительность (TextBox);',
            '8 \u2014 Макс. участников (TextBox);',
            '9 \u2014 Чекбокс обязательный (CheckBox);',
            '10 \u2014 Кнопка отмены (Button);',
            '11 \u2014 Кнопка сохранения (Button).',
        ], 'Модальный диалог с валидацией обязательных полей (название, длительность).', 3),

        ('33_dialog_session.png', 'Диалог добавления сессии', [
            '1 \u2014 Заголовок диалога (TextBlock);',
            '2 \u2014 Кнопка закрытия (Button);',
            '3 \u2014 Тренинг (ComboBox);',
            '4 \u2014 Дата начала (DatePicker);',
            '5 \u2014 Дата окончания (DatePicker);',
            '6 \u2014 ФИО тренера (TextBox);',
            '7 \u2014 Место проведения (TextBox);',
            '8 \u2014 Статус (ComboBox);',
            '9 \u2014 Кнопка отмены (Button);',
            '10 \u2014 Кнопка создания (Button).',
        ], 'Сессия привязывается к тренингу из каталога с указанием тренера и места.', 4),

        ('34_dialog_registration.png', 'Диалог записи сотрудника', [
            '1 \u2014 Хлебные крошки (TextBlock);',
            '2 \u2014 Заголовок участников (TextBlock);',
            '3 \u2014 Кнопка записи (Button);',
            '4 \u2014 Таблица участников (DataGrid);',
            '5 \u2014 Статус записи (TextBlock).',
        ], 'При записи система проверяет лимит участников и создаёт уведомление через триггер.', 0),

        ('35_dialog_plan.png', 'Диалог создания плана обучения', [
            '1 \u2014 Заголовок диалога (TextBlock);',
            '2 \u2014 Кнопка закрытия (Button);',
            '3 \u2014 Название плана (TextBox);',
            '4 \u2014 Год (TextBox);',
            '5 \u2014 Подразделение (ComboBox);',
            '6 \u2014 Тренинг (ComboBox);',
            '7 \u2014 Планируемая дата (DatePicker);',
            '8 \u2014 Кол-во участников (TextBox);',
            '9 \u2014 Статус (ComboBox);',
            '10 \u2014 Кнопка отмены (Button);',
            '11 \u2014 Кнопка создания (Button).',
        ], 'План привязывается к отделу и тренингу с указанием даты и количества участников.', 1),

        ('36_dialog_user.png', 'Диалог добавления пользователя', [
            '1 \u2014 Заголовок диалога (TextBlock);',
            '2 \u2014 Кнопка закрытия (Button);',
            '3 \u2014 Поле логина (TextBox);',
            '4 \u2014 Поле Email (TextBox);',
            '5 \u2014 Роль (ComboBox);',
            '6 \u2014 Поле пароля (PasswordBox);',
            '7 \u2014 Чекбокс активности (CheckBox);',
            '8 \u2014 Секция данных сотрудника (TextBlock);',
            '9 \u2014 Фамилия (TextBox);',
            '10 \u2014 Имя (TextBox);',
            '11 \u2014 Должность (TextBox);',
            '12 \u2014 Кнопка отмены (Button);',
            '13 \u2014 Кнопка создания (Button).',
        ], 'При создании пользователя пароль хэшируется BCrypt перед сохранением.', 2),

        ('37_dialog_attendance.png', 'Учёт результатов участника', [
            '1 \u2014 Хлебные крошки (TextBlock);',
            '2 \u2014 Информация о сессии (TextBlock);',
            '3 \u2014 Заголовок списка (TextBlock);',
            '4 \u2014 Кнопка записи (Button);',
            '5 \u2014 Таблица участников (DataGrid);',
            '6 \u2014 Статус посещения (TextBlock);',
            '7 \u2014 Действия (Button).',
        ], 'Результат участника включает отметку присутствия и балл от 0 до 100.', 3),
    ]

    # Разнообразные формулировки ссылок на рисунки
    ref_templates = [
        'На рисунке {n} представлена форма \u00ab{c}\u00bb.',
        'Форма \u00ab{c}\u00bb отражена на рисунке {n}.',
        'Как показано на рисунке {n}, форма \u00ab{c}\u00bb содержит следующие элементы.',
        'Интерфейс формы \u00ab{c}\u00bb проиллюстрирован на рисунке {n}.',
        'На рисунке {n} изображена форма \u00ab{c}\u00bb.',
    ]

    for fname, caption, legend, desc, ref_idx in screenshots:
        fpath = SCREEN_AN / fname
        if not fpath.exists():
            fpath = SCREEN / fname  # fallback to non-annotated

        n = peek_fig()
        ref_text = ref_templates[ref_idx % len(ref_templates)].format(n=n, c=caption)
        jtext(doc, ref_text)
        add_fig(doc, fpath, f'Форма \u00ab{caption}\u00bb', Inches(5.5))

        # Legend (items already contain "N — Text;")
        for item in legend:
            dash_item(doc, item)

        # Description
        jtext(doc, desc)


def add_section_2_4(doc):
    h2(doc, '2.4 Реализация информационной безопасности')

    jtext(doc, (
        'Пароли пользователей хранятся в виде хэшей BCrypt с work factor = 12. '
        'BCrypt \u2014 адаптивный алгоритм: увеличение work factor вдвое замедляет перебор, '
        'что делает brute-force атаки непрактичными. Каждый хэш содержит уникальную соль, '
        'генерируемую автоматически.'
    ))
    jtext(doc, 'Реализация хэширования и верификации паролей в AuthService.cs:')
    code_block(doc, '''public string HashPassword(string password)
{
    return BCrypt.Net.BCrypt.HashPassword(password, workFactor: 12);
}

public async Task<User?> LoginAsync(string username, string password)
{
    var user = await _db.Users
        .Include(u => u.Role)
        .FirstOrDefaultAsync(u => u.Username == username && u.IsActive);
    if (user == null) return null;
    if (!BCrypt.Net.BCrypt.Verify(password, user.PasswordHash)) return null;
    return user;
}''')

    jtext(doc, (
        'Разграничение доступа по ролям реализовано через класс SessionManager. '
        'Метод HasAccess(string section) определяет доступ текущего пользователя '
        'к каждому разделу навигации. Навигационные кнопки скрываются для недоступных '
        'разделов через привязку к свойствам ShowTrainings, ShowSessions и т.д.'
    ))

    jtext(doc, f'В таблице {tbl_counter + 1} представлена матрица доступа по ролям.')
    make_table(doc,
        ['Раздел', 'admin', 'hr_manager', 'manager', 'employee'],
        [
            ['Dashboard', '+', '+', '+', '+'],
            ['Тренинги', '+', '+', '+ (чтение)', '+ (чтение)'],
            ['Сессии', '+', '+', '+', '\u2014'],
            ['Записи', '+', '+', '+', '+ (самозапись)'],
            ['Посещаемость', '+', '+', '\u2014', '\u2014'],
            ['Планы', '+', '+', '+ (чтение)', '\u2014'],
            ['Отчёты', '+', '+', '+', '\u2014'],
            ['Пользователи', '+', '\u2014', '\u2014', '\u2014'],
        ],
        caption='Матрица ролевого доступа'
    )

    jtext(doc, (
        'Защита от SQL-инъекций обеспечена использованием Entity Framework Core. '
        'Все запросы к базе генерируются из LINQ-выражений с автоматической параметризацией '
        'пользовательского ввода. Прямых SQL-запросов в коде приложения нет.'
    ))
    jtext(doc, (
        'Аудит-триггер trg_audit_users записывает все изменения таблицы users '
        'в служебную таблицу audit_log с сохранением операции (UPDATE/DELETE), '
        'старых и новых значений, и метки времени. Это обеспечивает полную '
        'трассировку действий администратора.'
    ))
    jtext(doc, (
        'Таймер неактивности реализован через DispatcherTimer с интервалом 30 минут '
        'в классе SessionManager. При отсутствии пользовательских действий таймер '
        'автоматически завершает сеанс, уничтожает объект текущего пользователя '
        'и генерирует событие SessionExpired для перенаправления на экран авторизации.'
    ))


# ======================================================================
#  ЗАКЛЮЧЕНИЕ
# ======================================================================

def add_conclusion(doc):
    h1(doc, 'ЗАКЛЮЧЕНИЕ')

    jtext(doc, (
        'Для достижения поставленной цели согласно представленного задания, '
        'были выполнены следующие задачи:'
    ))

    num_item(doc, 1, 'спроектирован программный продукт на основе анализа предметной области и исходных данных;')
    num_item(doc, 2, 'разработаны UML-диаграммы (IDEF0, Use Case, Activity, Sequence, Component, Class) и ER-диаграмма базы данных;')
    num_item(doc, 3, 'реализована информационная безопасность разрабатываемой системы;')
    num_item(doc, 4, 'разработана обучающая документация для пользователей разрабатываемой системы.')

    jtext(doc, 'В результате выполнения курсовой работы создана информационная система, включающая следующие компоненты:')
    jtext(doc, (
        'База данных (PostgreSQL 18): 10 таблиц (roles, users, departments, employees, '
        'trainings, training_sessions, registrations, attendance, training_plans, notifications), '
        '5 триггеров (trg_notify_on_registration, trg_audit_users, trg_check_registration_limit, '
        'trg_update_timestamp, trg_auto_attendance), 5 хранимых функций '
        '(sp_employee_training_card, sp_register_department, sp_training_statistics, '
        'sp_department_plan_summary, sp_bulk_register), 5 представлений '
        '(v_hr_dashboard, v_employee_trainings, v_manager_department).'
    ))
    jtext(doc, (
        'Десктопный клиент (WPF .NET 8): 10 Views (LoginView, DashboardView, TrainingsView, '
        'SessionsView, RegistrationsView, AttendanceView, PlansView, ReportsView, UsersView), '
        '6 диалоговых окон, 10 ViewModel-классов, сервисы AuthService, TrainingService, '
        'RegistrationService, PlanService, UserService, ReportService.'
    ))
    jtext(doc, (
        'Благодаря реализованным мерам по защите данных обеспечивается надёжность '
        'и безопасность работы системы.'
    ))


# ======================================================================
#  СПИСОК ИСТОЧНИКОВ (8 фиксированных + 2 под стек)
# ======================================================================

def add_sources(doc):
    h1(doc, 'СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ')

    sources = [
        'Артюхина Д.Д., Коренькова Т.Н., Назарова О.И., Порядок подготовки, оформления и защиты курсовых и дипломных работ: учебно-методическое пособие \u2014 Старый Оскол: СТИ НИТУ \u00abМИСиС\u00bb, 2022. \u2014 59 с.',
        'Гвоздева, В. А. Основы построения автоматизированных информационных систем : учебник / В.А. Гвоздева, И.Ю. Лаврентьева. \u2014 Москва : ФОРУМ : ИНФРА-М, 2022. \u2014 318 с. \u2014 (Среднее профессиональное образование). - ISBN 978-5-8199-0705-4. - Текст : электронный. - URL: https://znanium.com/catalog/product/1858934',
        'Голицына, О. Л. Основы проектирования баз данных : учебное пособие / О.Л. Голицына, Т.Л. Партыка, И.И. Попов. \u2014 2-е изд., перераб. и доп. \u2014 Москва : ФОРУМ : ИНФРА-М, 2021. \u2014 416 с. \u2014 (Среднее профессиональное образование). - ISBN 978-5-91134-655-3. - Текст : электронный. - URL: https://znanium.com/catalog/product/1190668',
        'Гришина, Н. В. Основы информационной безопасности предприятия : учебное пособие / Н.В. Гришина. \u2014 2-е изд., доп. \u2014 Москва : ИНФРА-М, 2023. \u2014 216 с. \u2014 (Среднее профессиональное образование). - ISBN 978-5-16-016719-0. - Текст : электронный. - URL: https://znanium.com/catalog/product/1900721',
        'Заботина, Н. Н. Методы и средства проектирования информационных систем : учебное пособие / Н.Н. Заботина. \u2014 Москва : ИНФРА-М, 2020. \u2014 331 с. + Доп. материалы [Электронный ресурс]. \u2014 (Среднее профессиональное образование). - ISBN 978-5-16-015597-5. - Текст : электронный. - URL: https://znanium.com/catalog/product/1043093',
        'Федорова, Г. Н. Разработка, внедрение и адаптация программного обеспечения отраслевой направленности : учебное пособие / Г.Н. Федорова. \u2014 Москва : КУРС : ИНФРА-М, 2022. \u2014 336 с. \u2014 (Среднее профессиональное образование). - ISBN 978-5-906818-41-6. - Текст : электронный. - URL: https://znanium.com/catalog/product/1858587',
        'Хорев, П. Б. Объектно-ориентированное программирование с примерами на С# : учебное пособие / П.Б. Хорев. \u2014 Москва : ФОРУМ : ИНФРА-М, 2023. \u2014 200 с. \u2014 (Среднее профессиональное образование). - ISBN 978-5-00091-713-8. - Текст : электронный. - URL: https://znanium.com/catalog/product/1895650',
        'Якубович Д. А., Еропова Е. С. Платформа .NET Framework. Язык C#: учебно-методическое пособие в двух частях. \u2014 (Среднее профессиональное образование). \u2014 Владимир : Шерлок-пресс, 2020. - URL: https://op.vlsu.ru/fileadmin/Programmy/Platforma_.NET_Framework._JAzyk_C___JAkubovich_D._A.__Eropova_E._S.__2020_.pdf',
        'PostgreSQL 18 Documentation [Электронный ресурс]. \u2014 Текст : электронный. - URL: https://www.postgresql.org/docs/18/ (дата обращения: 10.03.2026).',
        'Microsoft. WPF documentation [Электронный ресурс]. \u2014 Текст : электронный. - URL: https://learn.microsoft.com/en-us/dotnet/desktop/wpf/ (дата обращения: 10.03.2026).',
    ]

    for i, s in enumerate(sources, 1):
        jtext(doc, f'{i}. {s}')


# ======================================================================
#  ПРИЛОЖЕНИЕ А — Учётные записи
# ======================================================================

def add_appendix_a(doc):
    h1(doc, 'ПРИЛОЖЕНИЕ А')
    ctext(doc, 'Учётные записи для тестирования', size=14, bold=True)
    add_empty(doc)

    make_table(doc,
        ['Роль', 'Логин', 'Пароль'],
        [
            ['Администратор', 'admin', 'admin123'],
            ['HR-менеджер', 'hr_ivanova', 'hr123'],
            ['Руководитель отдела', 'manager_petrov', 'mgr123'],
            ['Сотрудник', 'employee_sidorov', 'emp123'],
        ],
        caption='Учётные записи'
    )


# ======================================================================
#  ПРИЛОЖЕНИЕ Б — Листинг кода (20-25 файлов по уникальным паттернам)
# ======================================================================

def add_appendix_b(doc):
    h1(doc, 'ПРИЛОЖЕНИЕ Б')
    ctext(doc, 'Листинг исходного кода', size=14, bold=True)
    add_empty(doc)

    code_files = [
        ('App.xaml.cs', 'App.xaml.cs \u2014 точка входа, DI-контейнер'),
        ('Data/TrainProDbContext.cs', 'TrainProDbContext.cs \u2014 контекст базы данных'),
        ('Data/Models/User.cs', 'User.cs \u2014 модель пользователя'),
        ('Data/Models/Training.cs', 'Training.cs \u2014 модель тренинга'),
        ('Data/Models/TrainingSession.cs', 'TrainingSession.cs \u2014 модель сессии'),
        ('Data/Models/Registration.cs', 'Registration.cs \u2014 модель регистрации'),
        ('Data/Models/Attendance.cs', 'Attendance.cs \u2014 модель посещаемости'),
        ('Data/Models/TrainingPlan.cs', 'TrainingPlan.cs \u2014 модель плана обучения'),
        ('Services/AuthService.cs', 'AuthService.cs \u2014 сервис авторизации'),
        ('Services/TrainingService.cs', 'TrainingService.cs \u2014 сервис тренингов и сессий'),
        ('Services/RegistrationService.cs', 'RegistrationService.cs \u2014 сервис регистрации'),
        ('Services/ReportService.cs', 'ReportService.cs \u2014 сервис отчётов'),
        ('Services/PlanService.cs', 'PlanService.cs \u2014 сервис планирования'),
        ('Services/UserService.cs', 'UserService.cs \u2014 сервис пользователей'),
        ('Helpers/SessionManager.cs', 'SessionManager.cs \u2014 менеджер сеансов'),
        ('Helpers/NavigationService.cs', 'NavigationService.cs \u2014 сервис навигации'),
        ('ViewModels/LoginViewModel.cs', 'LoginViewModel.cs \u2014 ViewModel авторизации'),
        ('ViewModels/MainViewModel.cs', 'MainViewModel.cs \u2014 главная ViewModel'),
        ('ViewModels/DashboardViewModel.cs', 'DashboardViewModel.cs \u2014 дашборд с KPI'),
        ('ViewModels/TrainingsViewModel.cs', 'TrainingsViewModel.cs \u2014 каталог тренингов'),
        ('ViewModels/ReportsViewModel.cs', 'ReportsViewModel.cs \u2014 формирование отчётов'),
    ]

    listing_num = 0
    for rel_path, title in code_files:
        full_path = PROJECT / rel_path
        listing_num += 1
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_before = Pt(6)
        _run(p, f'Листинг {listing_num}. {title}', size=10, bold=True, font='Times New Roman')

        if full_path.exists():
            code = full_path.read_text(encoding='utf-8-sig')
            for line in code.split('\n'):
                pl = doc.add_paragraph()
                pl.paragraph_format.first_line_indent = Cm(0)
                pl.paragraph_format.space_before = Pt(0)
                pl.paragraph_format.space_after = Pt(0)
                pl.paragraph_format.line_spacing = 1.0
                _run(pl, line.rstrip(), size=10, font='Times New Roman')
        else:
            p2 = doc.add_paragraph()
            p2.paragraph_format.first_line_indent = Cm(0)
            _run(p2, f'[Файл {rel_path} не найден]', size=10, italic=True)
        add_empty(doc)


# ======================================================================
#  ПРИЛОЖЕНИЕ В — Аннотация-статья (ОТДЕЛЬНАЯ СЕКЦИЯ, поля 2cm!)
# ======================================================================

def add_appendix_v(doc):
    new_section = doc.add_section()
    new_section.top_margin = Cm(2)
    new_section.bottom_margin = Cm(2)
    new_section.left_margin = Cm(2)
    new_section.right_margin = Cm(2)

    p = h1(doc, 'ПРИЛОЖЕНИЕ В')
    p.paragraph_format.page_break_before = False
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    ctext(doc, 'АННОТАЦИЯ', size=12, bold=True)
    add_empty(doc)

    rtext(doc, TOPIC.upper(), size=12, bold=True)
    rtext(doc, STUDENT_FULL, size=12)
    rtext(doc, f'Руководитель: {SUPERVISOR}', size=12)
    rtext(doc, 'ОПК СТИ НИТУ МИСИС \u00abОскольский', size=12, bold=True)
    rtext(doc, 'политехнический колледж\u00bb, г. Старый Оскол', size=12, bold=True)
    add_empty(doc)

    def atext(text):
        p = doc.add_paragraph()
        p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.first_line_indent = Cm(1.25)
        p.paragraph_format.line_spacing = 1.0
        _run(p, text, size=12)

    atext(
        'Корпоративное обучение \u2014 необходимый элемент развития предприятий '
        'в условиях ускорения технологических изменений. Компании сталкиваются '
        'с проблемами при ручном управлении тренингами: дублирование информации, '
        'отсутствие единой базы по пройденному обучению, сложность отслеживания '
        'посещаемости и результатов.'
    )
    atext(
        'Целью работы стало проектирование и разработка информационной системы '
        'TrainPro для автоматизации полного цикла управления корпоративным обучением: '
        'от создания каталога тренингов до формирования отчётов.'
    )
    atext(
        'Система реализована как десктопное WPF-приложение на платформе .NET 8 '
        'с СУБД PostgreSQL 18. Архитектура построена по паттерну MVVM с использованием '
        'DI-контейнера Microsoft.Extensions.DependencyInjection. '
        'Поддерживается 4 роли пользователей (администратор, HR-менеджер, руководитель, '
        'сотрудник) с разграничением прав доступа через SessionManager.HasAccess().'
    )
    atext(
        'Реализованы модули: управление каталогом тренингов, планирование сессий, '
        'регистрация участников с контролем лимита, учёт посещаемости и выдача '
        'сертификатов, планирование обучения по отделам, экспорт отчётов в Excel '
        '(ClosedXML), адаптивный дашборд с KPI-метриками (LiveCharts2).'
    )
    atext(
        'Безопасность обеспечена хэшированием паролей BCrypt (work factor 12), '
        'ролевой моделью доступа, аудит-триггером на таблице users и таймером '
        'неактивности (30 минут). Все запросы параметризованы через EF Core [1].'
    )
    atext(
        'База данных содержит 10 таблиц, 5 триггеров, 5 хранимых функций '
        'и 5 представлений, обеспечивающих разграничение данных по ролям [2].'
    )
    add_empty(doc)

    # Реферат внутри приложения В
    ctext(doc, 'ИНФОРМАТИВНЫЙ РЕФЕРАТ', size=12, bold=True)
    atext(
        f'{TOPIC}. '
        f'Курсовая работа: 55 стр., 3 приложения, 38 рис., 8 табл., 10 источников. '
        f'Объект \u2014 управление корпоративными тренингами. '
        f'Результат \u2014 десктопное WPF-приложение (.NET 8, C#, PostgreSQL 18).'
    )
    add_empty(doc)

    atext('Источники:')
    refs = [
        '[1] Хорев, П. Б. ООП с примерами на С#. \u2014 М.: ФОРУМ, 2023.',
        '[2] PostgreSQL 18 Documentation. \u2014 https://www.postgresql.org/docs/18/',
        '[3] Microsoft. WPF documentation. \u2014 https://learn.microsoft.com/dotnet/desktop/wpf/',
    ]
    for r in refs:
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(1.25)
        p.paragraph_format.line_spacing = 1.0
        _run(p, r, size=12)


# ======================================================================
#  MAIN
# ======================================================================

def main():
    print("Generating coursework document...")

    doc = Document()
    setup_styles(doc)
    create_list_numbering(doc)

    # Титул + Задание + Реферат + TOC
    add_title_page(doc)
    add_task_page(doc)
    add_abstract_page(doc)
    add_contents_page(doc)

    # Основной текст (новая секция с нумерацией)
    add_introduction(doc)
    add_section_1_1(doc)
    add_section_1_2(doc)
    add_section_2_1(doc)
    add_section_2_2(doc)
    add_section_2_3(doc)
    add_section_2_4(doc)
    add_conclusion(doc)
    add_sources(doc)
    add_appendix_a(doc)
    add_appendix_b(doc)
    add_appendix_v(doc)

    # Нумерация страниц
    add_page_numbers(doc)

    # Финальная коррекция полей
    for section in doc.sections:
        if section.left_margin != Cm(2):
            section.left_margin = Cm(2.5)
            section.right_margin = Cm(1)

    doc.save(str(OUT))
    size = os.path.getsize(str(OUT))
    print(f"Done: {OUT}")
    print(f"Size: {size:,} bytes")
    print(f"Figures: {fig_counter}, Tables: {tbl_counter}")


if __name__ == '__main__':
    main()
