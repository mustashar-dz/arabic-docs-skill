"""Split mixed Arabic and Latin text into runs. Standard library only."""
import re
import unicodedata

BIDI_CONTROLS = re.compile('[\u200e\u200f\u061c\u202a-\u202e\u2066-\u2069]')
# A Latin word, with the digits and joining signs that belong to it: "ISO 9001:2015", "Q4", "info@site.org".
_LATIN = re.compile(
    r"[A-Za-z\u00c0-\u024f0-9@#$€£](?:[A-Za-z\u00c0-\u024f0-9._:/@&+'’#%$€£\-–]|[ \u00a0]%|(?: (?=[A-Za-z\u00c0-\u024f0-9])))*"
)


def is_rtl_char(ch):
    return unicodedata.bidirectional(ch) in ('R', 'AL')


def has_arabic(text):
    return any(is_rtl_char(c) for c in text)


def is_rtl_paragraph(text):
    """Direction of a paragraph, from its first strong letter."""
    for ch in text:
        kind = unicodedata.bidirectional(ch)
        if kind in ('R', 'AL'):
            return True
        if kind == 'L':
            return False
    return False


def is_neutral(text):
    """True for text with content but no letters, such as "1,250" or "46%"."""
    return bool(text.strip()) and not any(unicodedata.bidirectional(c) in ('L', 'R', 'AL') for c in text)


def split_runs(text):
    """[(piece, is_rtl)]. Direction controls are dropped; joining the pieces gives the visible text back."""
    text = BIDI_CONTROLS.sub('', text)
    if not has_arabic(text):
        return [(text, False)] if text else []
    out = []

    def add(piece, rtl):
        if not piece:
            return
        if out and out[-1][1] == rtl:
            out[-1] = (out[-1][0] + piece, rtl)
        else:
            out.append((piece, rtl))

    pos = 0
    for m in _LATIN.finditer(text):
        piece = m.group()
        # Sentence punctuation after the last word belongs to the Arabic around it.
        kept = piece.rstrip(".:/'’-–&+")
        add(text[pos:m.start()], True)
        add(kept, False)
        add(piece[len(kept):], True)
        pos = m.end()
    add(text[pos:], True)
    return out
