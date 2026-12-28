"""Isolate numbers, percentages, ranges and phone numbers inside Arabic HTML. Standard library only.

    python arabic_html.py page.html page-rtl.html
"""
import re
import sys

_D = r'[0-9\u0660-\u0669]'
FRAGMENT = re.compile(
    rf'(?<![A-Za-z0-9_\u0660-\u0669.,/:+\-–%])(?:'
    rf'\+?{_D}+(?:[ \u00a0]{_D}+){{2,}}'                                    # phone numbers in groups
    rf'|{_D}+(?:[.,]{_D}+)*[ \u00a0]?%?(?:[ \u00a0]?[-–/:][ \u00a0]?{_D}+(?:[.,]{_D}+)*%?)+'  # ranges, dates, 02 / 12
    rf'|[+\-−]?{_D}+(?:[.,]{_D}+)*[ \u00a0]?%'                              # percentages
    rf'|\+{_D}{{6,}}'                                                       # +213550123456
    rf')(?![A-Za-z0-9_\u0660-\u0669%])'
)
_TOKEN = re.compile(r'(<!--.*?-->|<[^>]+>)', re.S)
_SKIP = {'script', 'style', 'code', 'pre', 'textarea', 'title', 'bdi', 'option', 'svg'}


def isolate(html):
    """Wraps each fragment in <bdi dir="ltr">. Running it twice changes nothing more."""
    out, skip = [], []
    for part in _TOKEN.split(html):
        if part.startswith('<') and _TOKEN.fullmatch(part):
            m = re.match(r'<(/?)([a-zA-Z][\w-]*)', part)
            if m:
                name = m.group(2).lower()
                if skip and m.group(1) and name == skip[-1]:
                    skip.pop()
                elif not m.group(1) and name in _SKIP and not part.endswith('/>') and (not skip or name == skip[-1]):
                    skip.append(name)
            out.append(part)
        else:
            out.append(part if skip else FRAGMENT.sub(lambda m: f'<bdi dir="ltr">{m.group()}</bdi>', part))
    return ''.join(out)


if __name__ == '__main__':
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    with open(sys.argv[1], encoding='utf-8') as f:
        result = isolate(f.read())
    with open(sys.argv[2], 'w', encoding='utf-8') as f:
        f.write(result)
    print(f'{result.count("<bdi dir=")} isolated fragments in {sys.argv[2]}')
