import os
import sys
import tempfile
import unittest
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, 'skills', 'arabic-docs', 'scripts'))

from docx import Document  # noqa: E402
from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.shared import Pt as DocPt  # noqa: E402
from pptx import Presentation  # noqa: E402
from pptx.util import Inches  # noqa: E402

import arabic_docx  # noqa: E402
import arabic_pptx  # noqa: E402
from arabic_html import isolate  # noqa: E402
from bidi_runs import is_rtl_paragraph, split_runs  # noqa: E402
from check_arabic import check, main  # noqa: E402

MIXED = 'نمت المبيعات بنسبة 46% وفق ISO 9001:2015 (الإصدار الخامس).'


def codes(path, **kw):
    return {i['code'] for i in check(path, **kw)}


class Runs(unittest.TestCase):
    def test_nothing_is_lost(self):
        for text in (MIXED, 'السعر 1,250.50 $ فقط', 'من 2024-2026', 'راسلنا: info@example.org.', 'plain English', '', '   ', 'سطر'):
            self.assertEqual(''.join(p for p, _ in split_runs(text)), text)

    def test_latin_stays_together(self):
        latin = [p for p, rtl in split_runs(MIXED) if not rtl]
        self.assertEqual(latin, ['46%', 'ISO 9001:2015'])

    def test_controls_are_removed(self):
        self.assertEqual(split_runs('بنسبة \u206646%\u2069'), [('بنسبة ', True), ('46%', False)])

    def test_direction_from_first_strong_letter(self):
        self.assertTrue(is_rtl_paragraph('2026: السنة'))
        self.assertFalse(is_rtl_paragraph('Cairo (القاهرة)'))
        self.assertFalse(is_rtl_paragraph('123'))


class Word(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.TemporaryDirectory()
        self.path = os.path.join(self.dir.name, 'a.docx')
        self.addCleanup(self.dir.cleanup)

    def broken(self):
        doc = Document()
        doc.add_heading('التقرير السنوي', 1)
        p = doc.add_paragraph()
        r = p.add_run(MIXED)
        r.font.name, r.font.size, r.font.bold = 'Cairo', DocPt(13), True
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        doc.add_paragraph('An English paragraph.')
        t = doc.add_table(2, 2)
        t.cell(0, 0).text, t.cell(0, 1).text = 'البند', 'القيمة'
        t.cell(1, 0).text, t.cell(1, 1).text = 'المبيعات', '120'
        doc.sections[0].header.paragraphs[0].text = 'رأس الصفحة'
        return doc

    def test_checker_finds_then_fix_clears(self):
        doc = self.broken()
        doc.save(self.path)
        found = codes(self.path)
        self.assertLessEqual({'paragraph-ltr', 'run-ltr', 'no-cs-font', 'cs-size', 'cs-bold', 'table-ltr', 'tool-author'}, found)
        self.assertEqual(main([self.path, '--json']), 1)
        before = [p.text for p in doc.paragraphs]
        n = arabic_docx.fix_document(doc, font='Cairo', title='التقرير', author='جهة')
        self.assertEqual(n, 7)
        self.assertEqual([p.text for p in doc.paragraphs], before)
        doc.save(self.path)
        self.assertEqual(codes(self.path), set())
        self.assertEqual(main([self.path]), 0)

    def test_fixing_twice_changes_nothing_more(self):
        doc = self.broken()
        arabic_docx.fix_document(doc, font='Cairo')
        once = doc.element.xml
        arabic_docx.fix_document(doc, font='Cairo')
        self.assertEqual(doc.element.xml, once)

    def test_english_is_untouched(self):
        doc = self.broken()
        arabic_docx.fix_document(doc)
        p = next(p for p in doc.paragraphs if p.text.startswith('An English'))
        self.assertIsNone(p._p.find('.//' + qn('w:bidi')))

    def test_children_follow_the_schema_order(self):
        doc = self.broken()
        arabic_docx.fix_document(doc, font='Cairo')
        for parent, rank in arabic_docx._RANK.items():
            for el in doc.element.iter(qn(f'w:{parent}')):
                order = [rank[c.tag] for c in el]
                self.assertEqual(order, sorted(order), parent)

    def test_not_bold_stays_not_bold(self):
        doc = Document()
        p = arabic_docx.add_paragraph(doc, 'نص عادي', bold=False)
        self.assertEqual(p._p.find('.//' + qn('w:bCs')).get(qn('w:val')), '0')

    def test_pictures_and_breaks_survive(self):
        doc = Document()
        p = doc.add_paragraph()
        p.add_run('قبل 46%').add_break()
        arabic_docx.fix_document(doc)
        self.assertEqual(len(p._p.findall('.//' + qn('w:br'))), 1)

    def test_checker_reports_text_problems(self):
        doc = Document()
        doc.add_paragraph('بنسبة \u206646%\u2069 و٤٦')
        doc.add_paragraph('\ufeb3\ufefc\ufee1')
        doc.save(self.path)
        self.assertLessEqual({'bidi-control', 'reshaped', 'mixed-digits'}, codes(self.path))

    def test_unreadable_file(self):
        with open(self.path, 'w') as f:
            f.write('no')
        self.assertEqual(main([self.path]), 2)
        with zipfile.ZipFile(self.path, 'w') as z:
            z.writestr('x', 'y')
        self.assertEqual(main([self.path]), 2)


class PowerPoint(unittest.TestCase):
    def test_fix_clears_the_checker(self):
        deck = Presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[5])
        slide.shapes.title.text = 'خطة 2027'
        frame = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(2)).text_frame
        frame.text = MIXED
        frame.paragraphs[0].runs[0].font.name = 'Cairo'
        table = slide.shapes.add_table(1, 2, Inches(1), Inches(4), Inches(6), Inches(1)).table
        table.cell(0, 0).text, table.cell(0, 1).text = 'البند', '12'
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, 'a.pptx')
            deck.save(path)
            self.assertLessEqual({'paragraph-ltr', 'no-cs-font', 'table-ltr'}, codes(path))
            self.assertEqual(arabic_pptx.fix_presentation(deck, 'Cairo'), 4)
            self.assertEqual(frame.text, MIXED)
            title = slide.shapes.title.text_frame.paragraphs[0]._p.pPr
            self.assertEqual((title.get('rtl'), title.get('algn')), ('1', None), 'a centred title stays centred')
            self.assertEqual(frame.paragraphs[0]._p.pPr.get('algn'), 'r')
            xml = frame._txBody.xml
            arabic_pptx.fix_presentation(deck, 'Cairo')
            self.assertEqual(frame._txBody.xml, xml)
            deck.save(path)
            self.assertEqual(codes(path), set())


class Html(unittest.TestCase):
    def wrap(self, s):
        return f'<bdi dir="ltr">{s}</bdi>'

    def test_fragments(self):
        for frag in ('46%', '12.5%', '2024-2026', '1–2', '02 / 12', '0550 12 34 56', '+213550123456', '28/12/2026', '٤٦%'):
            self.assertEqual(isolate(f'<p>نص {frag} نص</p>'), f'<p>نص {self.wrap(frag)} نص</p>')
        self.assertEqual(isolate('<p>و96%.</p>'), f'<p>و{self.wrap("96%")}.</p>')

    def test_left_alone(self):
        for html in ('<p>سنة 2026</p>', '<p data-x="46%">نص</p>', '<style>a{width:46%}</style>', '<script>x=46%5</script>',
                     '<code>46%</code>', '<!-- 46% -->', '<p>1,250 دج</p>', '<p>v1.2-3b</p>'):
            self.assertEqual(isolate(html), html)

    def test_twice(self):
        once = isolate('<ul><li>46%</li><li>1–2</li></ul>')
        self.assertEqual(isolate(once), once)


if __name__ == '__main__':
    unittest.main()
