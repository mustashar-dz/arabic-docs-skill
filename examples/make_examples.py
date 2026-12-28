"""Builds the same page twice: as python-docx and python-pptx write it by default, then with the helpers."""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, '..', 'skills', 'arabic-docs', 'scripts'))

from docx import Document  # noqa: E402
from docx.shared import Pt  # noqa: E402
from pptx import Presentation  # noqa: E402
from pptx.util import Inches, Pt as SlidePt  # noqa: E402

from arabic_docx import fix_document  # noqa: E402
from arabic_pptx import fix_presentation  # noqa: E402

FONT = 'Cairo'
TITLE = 'تقرير المبيعات (Q4)'
LINES = [
    'نمت المبيعات بنسبة 46% خلال الفترة 2024-2026، وفق ISO 9001:2015 (الإصدار الخامس).',
    'للتواصل: info@example.org أو عبر المنصة.',
]
ROWS = [('البند', 'القيمة'), ('الإيرادات', '1,250,000'), ('النمو', '46%')]


def word():
    doc = Document()
    doc.add_heading(TITLE, 1)
    for line in LINES:
        run = doc.add_paragraph().add_run(line)
        run.font.name, run.font.size, run.font.bold = FONT, Pt(14), False
    table = doc.add_table(len(ROWS), 2, style='Table Grid')
    for r, row in enumerate(ROWS):
        for c, text in enumerate(row):
            table.cell(r, c).text = text
    doc.save(os.path.join(HERE, 'before.docx'))
    fix_document(doc, FONT, title=TITLE, author='Mustashar')
    doc.save(os.path.join(HERE, 'after.docx'))


def powerpoint():
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[5])
    slide.shapes.title.text = TITLE
    frame = slide.shapes.add_textbox(Inches(0.7), Inches(2), Inches(8.6), Inches(3)).text_frame
    frame.word_wrap = True
    for i, line in enumerate(LINES):
        p = frame.paragraphs[0] if i == 0 else frame.add_paragraph()
        run = p.add_run()
        run.text, run.font.name, run.font.size = line, FONT, SlidePt(24)
    deck.save(os.path.join(HERE, 'before.pptx'))
    fix_presentation(deck, FONT)
    deck.core_properties.title, deck.core_properties.author = TITLE, 'Mustashar'
    deck.core_properties.last_modified_by = 'Mustashar'
    deck.save(os.path.join(HERE, 'after.pptx'))


if __name__ == '__main__':
    word()
    powerpoint()
