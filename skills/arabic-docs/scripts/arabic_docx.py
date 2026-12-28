"""Right-to-left helpers for python-docx.

    from docx import Document
    from arabic_docx import add_paragraph, fix_document

    doc = Document()
    add_paragraph(doc, 'نمت المبيعات بنسبة 46% وفق ISO 9001:2015', font='Cairo', size=12)
    fix_document(doc, font='Cairo', title='التقرير السنوي', author='اسم الجهة')
    doc.save('report.docx')

From a shell:  python arabic_docx.py in.docx out.docx --font Cairo
"""
import argparse
import copy

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.run import Run

from bidi_runs import has_arabic, is_neutral, is_rtl_paragraph, split_runs

# Children of each element in schema order. Word can refuse a file where they are out of order.
_ORDER = {
    'pPr': 'pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs '
           'suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid '
           'spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl '
           'divId cnfStyle rPr sectPr pPrChange',
    'rPr': 'rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden '
           'color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish '
           'oMath rPrChange',
    'tblPr': 'tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing tblInd tblBorders shd '
             'tblLayout tblCellMar tblLook tblCaption tblDescription tblPrChange',
    'sectPr': 'headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType pgNumType cols '
              'formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid printerSettings sectPrChange',
}
_RANK = {parent: {qn(f'w:{n}'): i for i, n in enumerate(names.split())} for parent, names in _ORDER.items()}


def _put(parent, name, **attrs):
    """Finds or creates a child at its place in the schema, then sets its attributes."""
    tag = qn(f'w:{name}')
    el = parent.find(tag)
    if el is None:
        el = OxmlElement(f'w:{name}')
        rank = _RANK[parent.tag.split('}')[1]]
        before = next((c for c in parent if rank.get(c.tag, 999) > rank[tag]), None)
        if before is None:
            parent.append(el)
        else:
            before.addprevious(el)
    for key, value in attrs.items():
        el.set(qn(f'w:{key}'), value)
    return el


def _switch(parent, name, on):
    el = parent.find(qn(f'w:{name}'))
    if on:
        el = _put(parent, name)
        el.attrib.pop(qn('w:val'), None)
    elif el is not None:
        parent.remove(el)


def _is_on(el):
    return el is not None and el.get(qn('w:val')) not in ('0', 'false', 'off')


def style_run(run, rtl, font=None):
    """Direction, language and complex script settings of one run."""
    rpr = run._r.get_or_add_rPr()
    _switch(rpr, 'rtl', rtl)
    if font:
        fonts = _put(rpr, 'rFonts', ascii=font, hAnsi=font, cs=font)
        for theme in ('asciiTheme', 'hAnsiTheme', 'cstheme'):
            fonts.attrib.pop(qn(f'w:{theme}'), None)
    size = rpr.find(qn('w:sz'))
    if size is not None:
        _put(rpr, 'szCs', val=size.get(qn('w:val')))
    for latin, complex_ in (('b', 'bCs'), ('i', 'iCs')):
        el = rpr.find(qn(f'w:{latin}'))
        if el is not None:
            _switch(rpr, complex_, True)
            if not _is_on(el):
                _put(rpr, complex_, val='0')
    if rtl:
        _put(rpr, 'lang', bidi='ar-SA')
    else:
        _put(rpr, 'lang', val='en-US', bidi='ar-SA')


def _split_run(run, font):
    """Replaces a run of mixed text by one run per direction, with the same formatting."""
    pieces = split_runs(run.text)
    simple = all(c.tag in (qn('w:rPr'), qn('w:t')) for c in run._r)
    if len(pieces) < 2 or not simple:
        if simple and pieces and pieces[0][0] != run.text:
            run.text = pieces[0][0]
        if run.text:
            style_run(run, has_arabic(run.text) or not any(c.isalnum() for c in run.text), font)
        return
    last = run._r
    for i, (text, rtl) in enumerate(pieces):
        if i == 0:
            run.text = text
            style_run(run, rtl, font)
            continue
        new = OxmlElement('w:r')
        if run._r.rPr is not None:
            new.append(copy.deepcopy(run._r.rPr))
        last.addnext(new)
        last = new
        piece = Run(new, run._parent)
        piece.text = text
        style_run(piece, rtl, font)


def fix_paragraph(paragraph, font=None, in_rtl_table=False):
    """Makes an Arabic paragraph right-to-left. Returns False, and changes nothing, for other paragraphs.

    With `in_rtl_table`, cells that hold only numbers follow the table.
    """
    if not is_rtl_paragraph(paragraph.text) and not (in_rtl_table and is_neutral(paragraph.text)):
        return False
    was_rtl = _is_on(paragraph._p.pPr.find(qn('w:bidi'))) if paragraph._p.pPr is not None else False
    ppr = paragraph._p.get_or_add_pPr()
    _switch(ppr, 'bidi', True)
    # "right" is the end of the line once the paragraph is RTL, so it would show on the left.
    if not was_rtl and paragraph.alignment == WD_ALIGN_PARAGRAPH.RIGHT:
        paragraph.alignment = None
    for r in list(paragraph._p.iter(qn('w:r'))):
        if r.getparent().tag in (qn('w:p'), qn('w:hyperlink')):
            _split_run(Run(r, paragraph), font)
    return True


def add_paragraph(container, text, font=None, size=None, bold=None, style=None, align=None):
    """Adds a paragraph with its direction set. `container` is a document or a cell; `align` is None, 'center' or 'justify'."""
    p = container.add_paragraph(style=style)
    run = p.add_run(text)
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if align:
        p.alignment = {'center': WD_ALIGN_PARAGRAPH.CENTER, 'justify': WD_ALIGN_PARAGRAPH.JUSTIFY}[align]
    if not fix_paragraph(p, font) and font:
        style_run(run, False, font)
    return p


def _tables(container):
    for table in container.tables:
        yield table
        for row in table.rows:
            for cell in row.cells:
                yield from _tables(cell)


def _is_rtl_table(table):
    return is_rtl_paragraph(' '.join(c.text for row in table.rows for c in row.cells))


def _paragraphs(container):
    """(paragraph, is it in an RTL table)"""
    for p in container.paragraphs:
        yield p, False
    for table in _tables(container):
        rtl = _is_rtl_table(table)
        seen = set()
        for row in table.rows:
            for cell in row.cells:
                if cell._tc not in seen:
                    seen.add(cell._tc)
                    for p in cell.paragraphs:
                        yield p, rtl


def fix_document(doc, font=None, title=None, author=None):
    """Applies direction to sections, tables and paragraphs, headers and footers included. Returns the number of paragraphs set right-to-left."""
    parts = [doc]
    for section in doc.sections:
        for part in (section.header, section.footer, section.first_page_header, section.first_page_footer):
            if not part.is_linked_to_previous:
                parts.append(part)
    changed = 0
    for part in parts:
        for p, in_rtl_table in _paragraphs(part):
            changed += fix_paragraph(p, font, in_rtl_table)
        for table in _tables(part):
            if _is_rtl_table(table):
                _switch(table._tbl.tblPr, 'bidiVisual', True)
    if changed:
        for section in doc.sections:
            _switch(section._sectPr, 'bidi', True)
    props = doc.core_properties
    if title is not None:
        props.title = title
    if author is not None:
        props.author = props.last_modified_by = author
    if props.author == 'python-docx':
        props.author = ''
    if 'python-docx' in (props.comments or ''):
        props.comments = ''
    return changed


if __name__ == '__main__':
    cli = argparse.ArgumentParser(description='Set right-to-left direction in a Word file.')
    cli.add_argument('source')
    cli.add_argument('target')
    cli.add_argument('--font', help='font for Arabic and Latin text')
    cli.add_argument('--title')
    cli.add_argument('--author')
    a = cli.parse_args()
    document = Document(a.source)
    count = fix_document(document, a.font, a.title, a.author)
    document.save(a.target)
    print(f'{count} paragraphs set right-to-left in {a.target}')
