"""Build complete USR: title page, all theory, grouped tests, answer keys."""
import random
from build_tests import load
from pathlib import Path
import re
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / 'Готовые УСР' / 'Полные УСР'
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
    for name, size in [('Title', 18), ('Heading 1', 16), ('Heading 2', 14)]:
        style = doc.styles[name]
        style.font.name = 'Times New Roman'
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor(0, 0, 0)
        style.paragraph_format.first_line_indent = Cm(0)
        style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        style.paragraph_format.space_before = Pt(12)
        style.paragraph_format.space_after = Pt(8)
        style.paragraph_format.keep_with_next = True
    normal.paragraph_format.widow_control = True
    def title_line(text, bold=False, space=0, alignment=WD_ALIGN_PARAGRAPH.CENTER):
        p = doc.add_paragraph()
        p.alignment = alignment
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_after = Pt(space)
        p.paragraph_format.line_spacing = 1.15
        p.add_run(text).bold = bold
    title_line('________________________________________')
    title_line('(наименование учреждения образования)')
    title_line('________________________________________')
    title_line('(факультет, кафедра)', space=80)
    title_line('УПРАВЛЯЕМАЯ САМОСТОЯТЕЛЬНАЯ РАБОТА', True, 12)
    title_line(f'по дисциплине «{subject}»', True, 12)
    title_line('Теория и тестовые задания', space=65)
    title_line('Выполнил(а): __________________________', alignment=WD_ALIGN_PARAGRAPH.RIGHT)
    title_line('Группа: ______________________________', alignment=WD_ALIGN_PARAGRAPH.RIGHT)
    title_line('Проверил(а): __________________________', space=60, alignment=WD_ALIGN_PARAGRAPH.RIGHT)
    title_line('____________________, 20____ г.')
    doc.add_page_break()
    doc.add_paragraph('Содержание', 'Heading 1')
    for label in ('I. Теоретическая часть',):
        p = doc.add_paragraph(label)
        p.paragraph_format.first_line_indent = Cm(0)
        p.add_run().bold = True
        for run in p.runs:
            run.bold = True
    for heading in headings:
        p = doc.add_paragraph(heading)
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.left_indent = Cm(0.6)
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_after = Pt(4)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for label in ('II. Тестовые задания', 'III. Ключи ответов'):
        p = doc.add_paragraph(label)
        p.paragraph_format.first_line_indent = Cm(0)
        p.runs[0].bold = True
    note = doc.add_paragraph('Примечание. Материал составлен по приложенным учебным конспектам. Счета и нормативные условия следует соотносить с применимым законодательством и учётной политикой организации.')
    note.paragraph_format.space_before = Pt(12)
    note.paragraph_format.first_line_indent = Cm(0)
    note.paragraph_format.line_spacing = 1
    for run in note.runs:
        run.font.size = Pt(11)
        run.italic = True
    topics = []
    for text in paragraphs:
        if HEADING.match(text):
            topics.append((text, []))
        elif text.strip():
            topics[-1][1].append(text)
    tests = load()[subject]
    assert len(topics) == len(tests) == count
    rng = random.Random('complete-' + subject)
    keys = []
    doc.add_page_break()
    doc.add_paragraph('I. Теоретическая часть', 'Heading 1')
    for index, (heading, theory) in enumerate(topics, 1):
        if index > 1:
            doc.add_page_break()
        doc.add_paragraph(heading, 'Heading 2')
        for text in theory:
            p = doc.add_paragraph(text)
            if text.startswith(('- ', '– ', '• ')) or re.match(r'^\d+\)', text):
                p.paragraph_format.first_line_indent = Cm(0)
                p.paragraph_format.left_indent = Cm(1.25)
                p.paragraph_format.space_after = Pt(3)
            elif text.endswith(':') and len(text) < 180:
                p.paragraph_format.keep_with_next = True
                p.runs[0].bold = True
    doc.add_page_break()
    doc.add_paragraph('II. Тестовые задания', 'Heading 1')
    doc.add_paragraph(f'Всего заданий: {count * 10}. По каждой теме — 10 заданий. Выберите один правильный ответ из трёх предложенных. Нумерация начинается заново в каждой теме.')
    for index, ((heading, _), (_, questions)) in enumerate(zip(topics, tests), 1):
        assert len(questions) == 10
        if index > 1:
            doc.add_page_break()
        doc.add_paragraph(heading, 'Heading 2')
        positions = [0, 1, 2] * 3 + [(index - 1) % 3]
        rng.shuffle(positions)
        answers = []
        for number, (question, correct, *wrong) in enumerate(questions, 1):
            rng.shuffle(wrong)
            position = positions[number - 1]
            wrong.insert(position, correct)
            p = doc.add_paragraph()
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.keep_with_next = True
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(3)
            p.add_run(f'{number}. {question}').bold = True
            for option_index, option in enumerate(wrong):
                p = doc.add_paragraph(f'{"абв"[option_index]}) {option}')
                p.paragraph_format.first_line_indent = Cm(0)
                p.paragraph_format.left_indent = Cm(0.5)
                p.paragraph_format.line_spacing = 1.15
                p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.keep_with_next = option_index < 2
                if option_index == 2:
                    p.paragraph_format.space_after = Pt(6)
            answers.append(f'{number} — {"абв"[position]}')
        keys.append((heading, answers))
    doc.add_page_break()
    doc.add_paragraph('III. Ключи ответов', 'Heading 1')
    for heading, answers in keys:
        p = doc.add_paragraph()
        p.add_run(heading).bold = True
        p.paragraph_format.keep_with_next = True
        doc.add_paragraph('; '.join(answers) + '.')
    footer = sec.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.paragraph_format.first_line_indent = Cm(0)
    field = OxmlElement('w:fldSimple')
    field.set(qn('w:instr'), 'PAGE')
    footer._p.append(field)
    doc.core_properties.title = f'УСР «{subject}» — теория и тесты'
    doc.core_properties.language = 'ru-RU'
    path = OUT / f'УСР — {subject} — теория и тесты.docx'
    doc.save(path)
    check = Document(path)
    assert len([p for p in check.paragraphs if p.style.name == 'Heading 1']) == 4
    assert 'Выполнил(а)' in '\n'.join(p.text for p in check.paragraphs)
    texts = [p.text for p in check.paragraphs]
    theory_start = texts.index('I. Теоретическая часть', texts.index('Содержание') + 2)
    test_start = next(i for i, p in enumerate(check.paragraphs) if p.style.name == 'Heading 1' and p.text == 'II. Тестовые задания')
    key_start = next(i for i, p in enumerate(check.paragraphs) if p.style.name == 'Heading 1' and p.text == 'III. Ключи ответов')
    assert theory_start < test_start < key_start
    assert sum(p.style.name == 'Heading 2' for p in check.paragraphs[theory_start:test_start]) == count
    assert sum(p.style.name == 'Heading 2' for p in check.paragraphs[test_start:key_start]) == count
    assert not any(t.startswith(('а) ', 'б) ', 'в) ')) for t in texts[theory_start:test_start])
    for i, p in enumerate(check.paragraphs):
        if p.style.name == 'Heading 2' and test_start < i < key_start:
            end = next((j for j in range(i+1, key_start) if check.paragraphs[j].style.name == 'Heading 2'), key_start)
            assert sum(t.startswith('а) ') for t in texts[i:end]) == 10
    assert sum(p.text.startswith(('а) ', 'б) ', 'в) ')) for p in check.paragraphs) == count * 30
    print(f'OK: {path.relative_to(ROOT)}; тем: {count}')


if __name__ == '__main__':
    OUT.mkdir(parents=True, exist_ok=True)
    for name, (filename, count) in SOURCES.items():
        build(name, filename, count)
