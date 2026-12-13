"""Create separate theory handouts with title pages from supplied outlines."""
from pathlib import Path
import re
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / 'Готовые УСР' / 'Теоретический материал'
SOURCES = {
    'Бухгалтерский учёт': ('уср (2).docx', 10),
    'Анализ': ('УСР по теме «Анализ» (3).docx', 8),
    'Аудит': ('УСР по теме «Аудит» (2).docx', 4),
}
HEADING = re.compile(r'^\d+\.\s')


def build(subject, filename, count):
    paragraphs = [p.text.strip() for p in Document(ROOT / filename).paragraphs if p.text.strip()]
    paragraphs = paragraphs[1:]
    if subject == 'Бухгалтерский учёт':
        paragraphs += (ROOT / 'materials/accounting_additions.txt').read_text(encoding='utf-8').splitlines()
    headings = [p for p in paragraphs if HEADING.match(p)]
    assert len(headings) == count, (subject, headings)
    assert [int(p.split('.')[0]) for p in headings] == list(range(1, count + 1))
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.top_margin = sec.bottom_margin = Cm(2)
    sec.left_margin, sec.right_margin = Cm(3), Cm(1.5)
    sec.different_first_page_header_footer = True
    normal = doc.styles['Normal']
    normal.font.name = 'Times New Roman'
    normal.font.size = Pt(14)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.first_line_indent = Cm(1.25)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    normal.paragraph_format.space_after = Pt(0)
    for name, size in [('Title', 18), ('Heading 1', 14)]:
        style = doc.styles[name]
        style.font.name = 'Times New Roman'
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor(0, 0, 0)
        style.paragraph_format.first_line_indent = Cm(0)
    def title_line(text, bold=False, space=0, alignment=WD_ALIGN_PARAGRAPH.CENTER):
        p = doc.add_paragraph()
        p.alignment = alignment
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_after = Pt(space)
        p.add_run(text).bold = bold
    title_line('________________________________________')
    title_line('(наименование учреждения образования)')
    title_line('________________________________________')
    title_line('(факультет, кафедра)', space=65)
    title_line('УПРАВЛЯЕМАЯ САМОСТОЯТЕЛЬНАЯ РАБОТА', True, 12)
    title_line(f'по дисциплине «{subject}»', True, 12)
    title_line('Теоретический материал', space=55)
    title_line('Выполнил(а): __________________________', alignment=WD_ALIGN_PARAGRAPH.RIGHT)
    title_line('Группа: ______________________________', alignment=WD_ALIGN_PARAGRAPH.RIGHT)
    title_line('Проверил(а): __________________________', space=60, alignment=WD_ALIGN_PARAGRAPH.RIGHT)
    title_line('____________________, 20____ г.')
    doc.add_page_break()
    doc.add_paragraph('Содержание', 'Heading 1')
    for heading in headings:
        p = doc.add_paragraph(heading)
        p.paragraph_format.first_line_indent = Cm(0)
    doc.add_paragraph('Учебный материал подготовлен по приложенным конспектам. Счета и нормативные условия применяются с учётом законодательства страны, рабочего плана счетов и учётной политики организации.')
    if subject == 'Бухгалтерский учёт':
        doc.add_paragraph('Для выделения десяти тем учёт фондов организации и учёт финансовых вложений рассматриваются как самостоятельные пункты.')
    for text in paragraphs:
        if not text.strip():
            continue
        if HEADING.match(text):
            doc.add_page_break()
            doc.add_paragraph(text, 'Heading 1')
        else:
            doc.add_paragraph(text)
    footer = sec.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.paragraph_format.first_line_indent = Cm(0)
    field = OxmlElement('w:fldSimple')
    field.set(qn('w:instr'), 'PAGE')
    footer._p.append(field)
    doc.core_properties.title = f'УСР «{subject}» — теоретический материал'
    doc.core_properties.language = 'ru-RU'
    path = OUT / f'УСР — {subject} — теория.docx'
    doc.save(path)
    check = Document(path)
    assert len([p for p in check.paragraphs if p.style.name == 'Heading 1']) == count + 1
    assert 'Выполнил(а)' in '\n'.join(p.text for p in check.paragraphs)
    print(f'OK: {path.relative_to(ROOT)}; тем: {count}')


if __name__ == '__main__':
    OUT.mkdir(parents=True, exist_ok=True)
    for name, (filename, count) in SOURCES.items():
        build(name, filename, count)
