"""Find Arabic direction and font problems in a .docx or .pptx file. Changes nothing.

    python check_arabic.py report.docx
    python check_arabic.py deck.pptx --font Cairo-Regular.ttf --json

Exit code: 0 when there is no error, 1 when there is one, 2 when the file cannot be read.
"""
import argparse
import json
import re
import sys
import zipfile
from collections import OrderedDict
from xml.etree import ElementTree as ET

from bidi_runs import BIDI_CONTROLS, has_arabic, is_rtl_paragraph

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
PRESENTATION_FORMS = re.compile('[\ufb50-\ufdf1\ufdf3-\ufdfc\ufe70-\ufefc]')
_OFF = ('0', 'false', 'off')

MESSAGES = {
    'paragraph-ltr': ('error', 'Arabic paragraph without right-to-left direction'),
    'run-ltr': ('error', 'Arabic text in a run that is not marked right-to-left'),
    'align-end': ('warning', 'Alignment "right" in an RTL Word paragraph shows on the left'),
    'align-left': ('warning', 'Arabic paragraph aligned to the left'),
    'no-cs-font': ('error', 'A font is set for Latin only; Arabic falls back to another font'),
    'cs-size': ('warning', 'Size set for Latin only; Arabic keeps the default size'),
    'cs-bold': ('warning', 'Bold set for Latin only; Arabic stays regular'),
    'bidi-control': ('error', 'Invisible direction mark in the text; it may show as a box'),
    'reshaped': ('error', 'Reshaped Arabic (presentation forms); it cannot be searched or edited'),
    'mixed-digits': ('warning', 'Latin and Arabic-Indic digits in the same document'),
    'missing-glyph': ('error', 'Characters missing from the font'),
    'table-ltr': ('warning', 'Arabic table with its first column on the left'),
    'tool-author': ('warning', 'File properties still name the tool that made the file'),
    'update-fields': ('warning', 'Word will ask the reader to update fields at each opening'),
}


class Report:
    def __init__(self):
        self.items = OrderedDict()

    def add(self, code, sample=''):
        level, message = MESSAGES[code]
        item = self.items.setdefault(code, {'code': code, 'level': level, 'message': message, 'count': 0, 'samples': []})
        item['count'] += 1
        sample = BIDI_CONTROLS.sub('', sample).strip()[:60]
        if sample and sample not in item['samples'] and len(item['samples']) < 3:
            item['samples'].append(sample)


def _on(el):
    return el is not None and el.get(f'{W}val') not in _OFF


def _word_styles(z):
    """Which styles turn on RTL, for paragraphs that inherit it."""
    para, run, defaults = {}, {}, [False, False]
    if 'word/styles.xml' in z.namelist():
        root = ET.fromstring(z.read('word/styles.xml'))
        based = {}
        for s in root.iter(f'{W}style'):
            sid = s.get(f'{W}styleId')
            b = s.find(f'{W}basedOn')
            based[sid] = b.get(f'{W}val') if b is not None else None
            for store, path in ((para, f'{W}pPr/{W}bidi'), (run, f'{W}rPr/{W}rtl')):
                el = s.find(path)
                if el is not None:
                    store[sid] = _on(el)
            if s.get(f'{W}type') == 'paragraph' and s.get(f'{W}default') == '1':
                based[None] = sid
        defaults = [_on(root.find(f'{W}docDefaults/{W}pPrDefault/{W}pPr/{W}bidi')), _on(root.find(f'{W}docDefaults/{W}rPrDefault/{W}rPr/{W}rtl'))]

        def look(store, sid, default):
            seen = set()
            sid = sid if sid in based and sid is not None else based.get(None)
            while sid is not None and sid not in seen:
                if sid in store:
                    return store[sid]
                seen.add(sid)
                sid = based.get(sid)
            return default
        return lambda sid: look(para, sid, defaults[0]), lambda sid: look(run, sid, defaults[1])
    return lambda sid: False, lambda sid: False


def check_word(z, rep):
    para_rtl, run_rtl = _word_styles(z)
    texts = []
    parts = [n for n in z.namelist() if re.fullmatch(r'word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml', n)]
    for name in parts:
        root = ET.fromstring(z.read(name))
        for p in root.iter(f'{W}p'):
            runs = [(r, ''.join(t.text or '' for t in r.findall(f'{W}t'))) for r in p.iter(f'{W}r')]
            text = ''.join(t for _, t in runs)
            texts.append(text)
            if not has_arabic(text):
                continue
            ppr = p.find(f'{W}pPr')
            get = (lambda n: ppr.find(f'{W}{n}')) if ppr is not None else (lambda n: None)
            style = get('pStyle').get(f'{W}val') if get('pStyle') is not None else None
            rtl = _on(get('bidi')) if get('bidi') is not None else para_rtl(style)
            if is_rtl_paragraph(text) and not rtl:
                rep.add('paragraph-ltr', text)
            jc = get('jc')
            if rtl and jc is not None and jc.get(f'{W}val') in ('right', 'end'):
                rep.add('align-end', text)
            for r, t in runs:
                if not has_arabic(t):
                    continue
                rpr = r.find(f'{W}rPr')
                sub = (lambda n: rpr.find(f'{W}{n}')) if rpr is not None else (lambda n: None)
                if not (_on(sub('rtl')) if sub('rtl') is not None else run_rtl(style)):
                    rep.add('run-ltr', t)
                f = sub('rFonts')
                if f is not None and f.get(f'{W}ascii') and not (f.get(f'{W}cs') or f.get(f'{W}cstheme')):
                    rep.add('no-cs-font', t)
                if sub('sz') is not None and sub('szCs') is None:
                    rep.add('cs-size', t)
                if _on(sub('b')) and sub('bCs') is None:
                    rep.add('cs-bold', t)
        for tbl in root.iter(f'{W}tbl'):
            text = ''.join(t.text or '' for t in tbl.iter(f'{W}t'))
            if is_rtl_paragraph(text) and not _on(tbl.find(f'{W}tblPr/{W}bidiVisual')):
                rep.add('table-ltr', text)
    if 'word/settings.xml' in z.namelist() and _on(ET.fromstring(z.read('word/settings.xml')).find(f'{W}updateFields')):
        rep.add('update-fields')
    return texts


def check_powerpoint(z, rep):
    texts = []
    for name in z.namelist():
        if not re.fullmatch(r'ppt/slides/slide\d+\.xml', name):
            continue
        root = ET.fromstring(z.read(name))
        for p in root.iter(f'{A}p'):
            runs = [(r, r.findtext(f'{A}t') or '') for r in p.findall(f'{A}r')]
            text = ''.join(t for _, t in runs)
            texts.append(text)
            if not has_arabic(text):
                continue
            ppr = p.find(f'{A}pPr')
            attrs = ppr.attrib if ppr is not None else {}
            if is_rtl_paragraph(text):
                if attrs.get('rtl') not in ('1', 'true'):
                    rep.add('paragraph-ltr', text)
                elif attrs.get('algn') == 'l':
                    rep.add('align-left', text)
            for r, t in runs:
                rpr = r.find(f'{A}rPr')
                if has_arabic(t) and rpr is not None and rpr.find(f'{A}latin') is not None and rpr.find(f'{A}cs') is None:
                    rep.add('no-cs-font', t)
        for tbl in root.iter(f'{A}tbl'):
            text = ''.join(t.text or '' for t in tbl.iter(f'{A}t'))
            pr = tbl.find(f'{A}tblPr')
            if is_rtl_paragraph(text) and (pr is None or pr.get('rtl') not in ('1', 'true')):
                rep.add('table-ltr', text)
    return texts


def check(path, font=None):
    """List of problems, errors first."""
    rep = Report()
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        if 'word/document.xml' in names:
            texts = check_word(z, rep)
        elif 'ppt/presentation.xml' in names:
            texts = check_powerpoint(z, rep)
        else:
            raise ValueError('not a .docx or .pptx file')
        core = z.read('docProps/core.xml').decode('utf-8', 'replace') if 'docProps/core.xml' in names else ''
        if re.search(r'python-docx|python-pptx', core):
            rep.add('tool-author')
    for t in texts:
        if BIDI_CONTROLS.search(t):
            rep.add('bidi-control', t)
        if PRESENTATION_FORMS.search(t):
            rep.add('reshaped', t)
    everything = ''.join(texts)
    if re.search('[0-9]', everything) and re.search('[\u0660-\u0669]', everything):
        rep.add('mixed-digits')
    if font:
        from fontTools.ttLib import TTFont
        cmap = TTFont(font, fontNumber=0).getBestCmap()
        for ch in sorted({c for c in everything if ord(c) not in cmap and not c.isspace()}):
            rep.add('missing-glyph', f'U+{ord(ch):04X} ' + ('' if BIDI_CONTROLS.match(ch) else ch))
    return sorted(rep.items.values(), key=lambda i: i['level'] != 'error')


def main(argv=None):
    cli = argparse.ArgumentParser(description='Find Arabic direction and font problems in a .docx or .pptx file.')
    cli.add_argument('file')
    cli.add_argument('--font', help='the font file the document uses, to find missing characters')
    cli.add_argument('--json', action='store_true')
    a = cli.parse_args(argv)
    try:
        items = check(a.file, a.font)
    except (OSError, ValueError, zipfile.BadZipFile, ET.ParseError) as e:
        print(f'cannot read {a.file}: {e}', file=sys.stderr)
        return 2
    if a.json:
        print(json.dumps(items, ensure_ascii=False, indent=2))
    elif not items:
        print('No problem found.')
    else:
        for i in items:
            print(f"{i['level'].upper():8}{i['count']:>4}  {i['message']}  [{i['code']}]")
            for s in i['samples']:
                print(f'              {s}')
    return int(any(i['level'] == 'error' for i in items))


if __name__ == '__main__':
    sys.exit(main())
