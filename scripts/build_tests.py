"""Build three separate UСР handouts from materials/tests.txt.

Run: python -m pip install python-docx && python scripts/build_tests.py
The first option in the source is correct; displayed options are shuffled.
"""
from pathlib import Path
import random
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / 'Готовые УСР'
LETTERS = 'абв'
EXPECTED = {'Бухгалтерский учёт': 10, 'Анализ': 8, 'Аудит': 4}


def load():
    subjects = {}
    for line in (ROOT / 'materials/tests.txt').read_text(encoding='utf-8').splitlines():
        if line.startswith('# '):
            subject = line[2:]
            subjects[subject] = []
        elif line.startswith('## '):
            subjects[subject].append((line[3:], []))
        elif line.strip():
            parts = line.split('|')
            assert len(parts) == 4, line
            assert len(set(parts[1:])) == 3, line
            subjects[subject][-1][1].append(parts)
    assert set(subjects) == set(EXPECTED)
    for subject, sections in subjects.items():
        assert len(sections) == EXPECTED[subject]
        assert all(len(questions) == 10 for _, questions in sections)
        questions = [q[0] for _, qs in sections for q in qs]
        assert len(questions) == len(set(questions))
    return subjects


def build(subject, sections):
    doc = Document()
    page = doc.sections[0]
    page.page_height, page.page_width = Cm(29.7), Cm(21)
    page.top_margin = page.bottom_margin = Cm(1.8)
    page.left_margin, page.right_margin = Cm(2.3), Cm(1.7)
    normal = doc.styles['Normal']
    normal.font.name = 'Times New Roman'
    normal.font.size = Pt(12)
    normal.paragraph_format.line_spacing = 1
    normal.paragraph_format.space_after = Pt(0)
    for name in ('Title', 'Heading 1', 'Heading 2'):
        style = doc.styles[name]
        style.font.name = 'Times New Roman'
        style.font.color.rgb = __import__('docx').shared.RGBColor(0, 0, 0)
        style.font.size = Pt(14 if name != 'Heading 2' else 12)
    header = page.header.paragraphs[0]
    header.text = f'УСР • {subject}'
    header.runs[0].font.size = Pt(9)
    footer = page.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    field = OxmlElement('w:fldSimple')
    field.set(qn('w:instr'), 'PAGE')
    footer._p.append(field)
    title = doc.add_paragraph(f'Вопросы по УСР «{subject}»', 'Title')
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    intro = doc.add_paragraph(
        'Выберите один правильный ответ. В каждом подпункте — 10 вопросов. '
        f'Всего — {len(sections) * 10} вопросов. Ключи приведены в конце.')
    intro.paragraph_format.space_after = Pt(8)
    rng = random.Random('USR-' + subject)
    keys = []
    for section_no, (heading, questions) in enumerate(sections, 1):
        if section_no > 1:
            doc.add_page_break()
        doc.add_paragraph(f'{section_no}. {heading}', 'Heading 1')
        section_keys = []
        # Balance answer positions within every subsection (4 / 3 / 3).
        positions = [0, 1, 2] * 3 + [(section_no - 1) % 3]
        rng.shuffle(positions)
        for number, (question, correct, *wrong) in enumerate(questions, 1):
            rng.shuffle(wrong)
            position = positions[number - 1]
            options = wrong[:]
            options.insert(position, correct)
            p = doc.add_paragraph()
            p.add_run(f'{number}. {question}').bold = True
            p.paragraph_format.keep_with_next = True
            for i, option in enumerate(options):
                p = doc.add_paragraph(f'{LETTERS[i]}) {option}')
                p.paragraph_format.keep_with_next = i < 2
                if i == 2:
                    p.paragraph_format.space_after = Pt(5)
            section_keys.append(f'{number} — {LETTERS[position]}')
        keys.append((heading, section_keys))
    doc.add_page_break()
    doc.add_paragraph('Ключи ответов', 'Heading 1')
    for i, (heading, answers) in enumerate(keys, 1):
        doc.add_paragraph(f'{i}. {heading}', 'Heading 2')
        doc.add_paragraph('; '.join(answers) + '.')
    doc.core_properties.title = f'Вопросы по УСР «{subject}»'
    doc.core_properties.subject = 'Краткие тестовые вопросы по приложенным учебным материалам'
    doc.core_properties.language = 'ru-RU'
    path = OUT / f'УСР — {subject}.docx'
    doc.save(path)
    check = Document(path)
    question_paragraphs = [p for p in check.paragraphs if p.runs and p.runs[0].bold]
    assert len(question_paragraphs) == len(sections) * 10
    option_paragraphs = [p for p in check.paragraphs if p.text.startswith(('а) ', 'б) ', 'в) '))]
    assert len(option_paragraphs) == len(sections) * 30
    print(f'{path.relative_to(ROOT)}: {len(sections)} подпунктов, {len(question_paragraphs)} вопросов — OK')


if __name__ == '__main__':
    OUT.mkdir(exist_ok=True)
    for name, content in load().items():
        build(name, content)
