"""Right-to-left helpers for python-pptx.

    from pptx import Presentation
    from arabic_pptx import fix_presentation

    deck = Presentation('deck.pptx')
    fix_presentation(deck, font='Cairo')
    deck.save('deck-rtl.pptx')

From a shell:  python arabic_pptx.py in.pptx out.pptx --font Cairo
"""
import argparse
import copy

from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Pt

from bidi_runs import is_neutral, is_rtl_paragraph, split_runs

# What may follow a:cs inside a:rPr.
_AFTER_CS = [qn(f'a:{n}') for n in ('sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst')]


def style_run(r, rtl, font=None):
    """Language and fonts of one a:r element."""
    rpr = r.find(qn('a:rPr'))
    if rpr is None:
        rpr = etree.Element(qn('a:rPr'))
        r.insert(0, rpr)
    rpr.set('lang', 'ar-SA' if rtl else 'en-US')
    latin = rpr.find(qn('a:latin'))
    name = font or (latin.get('typeface') if latin is not None else None)
    if not name:
        return
    for tag in ('a:latin', 'a:cs'):
        el = rpr.find(qn(tag))
        if el is None:
            el = etree.Element(qn(tag))
            following = _AFTER_CS + ([qn('a:ea'), qn('a:cs')] if tag == 'a:latin' else [])
            before = next((c for c in rpr if c.tag in following), None)
            if before is None:
                rpr.append(el)
            else:
                before.addprevious(el)
        el.set('typeface', name)


def inherited_align(shape):
    """Alignment a placeholder takes from its layout or master, or None."""
    if not getattr(shape, 'is_placeholder', False):
        return None
    kind = shape.placeholder_format.type
    layout = shape.part.slide.slide_layout if hasattr(shape.part, 'slide') and hasattr(shape.part.slide, 'slide_layout') else None
    if layout is None:
        return None
    for source in (layout.placeholders, layout.slide_master.placeholders):
        for ph in source:
            same = ph.placeholder_format.idx == shape.placeholder_format.idx if source is layout.placeholders else ph.placeholder_format.type == kind
            level = ph._element.find('.//' + qn('a:lstStyle') + '/' + qn('a:lvl1pPr')) if same else None
            if level is not None and level.get('algn'):
                return level.get('algn')
    # PP_PLACEHOLDER: 1 is a title, 3 a centred title.
    style = 'p:titleStyle' if kind in (1, 3) else 'p:bodyStyle'
    level = layout.slide_master._element.find('.//' + qn(style) + '/' + qn('a:lvl1pPr'))
    return level.get('algn') if level is not None else None


def fix_paragraph(paragraph, font=None, inherited=None, in_rtl_table=False):
    """Makes an Arabic paragraph right-to-left. Returns False, and changes nothing, for other paragraphs.

    `inherited` is the alignment the paragraph takes from its layout; centred titles stay centred.
    With `in_rtl_table`, cells that hold only numbers follow the table.
    """
    whole = ''.join(r.text for r in paragraph.runs)
    if not is_rtl_paragraph(whole) and not (in_rtl_table and is_neutral(whole)):
        return False
    ppr = paragraph._p.get_or_add_pPr()
    ppr.set('rtl', '1')
    if ppr.get('algn', inherited) in (None, 'l'):
        ppr.set('algn', 'r')
    for run in list(paragraph.runs):
        pieces = split_runs(run.text)
        if not pieces:
            continue
        last = run._r
        for i, (text, rtl) in enumerate(pieces):
            if i == 0:
                run.text = text
                node = run._r
            else:
                node = copy.deepcopy(run._r)
                node.find(qn('a:t')).text = text
                last.addnext(node)
                last = node
            style_run(node, rtl or not any(c.isalnum() for c in text), font)
    return True


def add_paragraph(frame, text, font=None, size=None, bold=None, first=False):
    """Adds a paragraph to a text frame with its direction and a fixed line height set."""
    p = frame.paragraphs[0] if first else frame.add_paragraph()
    run = p.add_run()
    run.text = text
    if size:
        run.font.size = Pt(size)
        p.line_spacing = Pt(round(size * 1.3, 1))
    if bold is not None:
        run.font.bold = bold
    if not fix_paragraph(p, font) and font:
        style_run(run._r, False, font)
    return p


def _frames(shapes):
    for shape in shapes:
        if shape.shape_type == 6:  # group
            yield from _frames(shape.shapes)
        elif getattr(shape, 'has_table', False) and shape.has_table:
            cells = [c for row in shape.table.rows for c in row.cells]
            rtl = is_rtl_paragraph(' '.join(c.text_frame.text for c in cells))
            if rtl:
                shape.table._tbl.tblPr.set('rtl', '1')
            for cell in cells:
                yield cell.text_frame, None, rtl
        elif shape.has_text_frame:
            yield shape.text_frame, inherited_align(shape), False


def fix_presentation(deck, font=None):
    """Applies direction to every slide and its notes. Returns the number of paragraphs set right-to-left."""
    changed = 0
    for slide in deck.slides:
        groups = [slide.shapes] + ([slide.notes_slide.shapes] if slide.has_notes_slide else [])
        for shapes in groups:
            for frame, align, in_rtl_table in _frames(shapes):
                changed += sum(fix_paragraph(p, font, align, in_rtl_table) for p in frame.paragraphs)
    props = deck.core_properties
    if 'python-pptx' in (props.comments or ''):
        # The sample file inside python-pptx carries its own title, author and description.
        props.comments = ''
        if props.author == 'Steve Canny':
            props.author = ''
        if props.last_modified_by == 'Steve Canny':
            props.last_modified_by = ''
        if props.title == 'PowerPoint Presentation':
            props.title = ''
    return changed


if __name__ == '__main__':
    cli = argparse.ArgumentParser(description='Set right-to-left direction in a PowerPoint file.')
    cli.add_argument('source')
    cli.add_argument('target')
    cli.add_argument('--font', help='font for Arabic and Latin text')
    a = cli.parse_args()
    presentation = Presentation(a.source)
    count = fix_presentation(presentation, a.font)
    presentation.save(a.target)
    print(f'{count} paragraphs set right-to-left in {a.target}')
