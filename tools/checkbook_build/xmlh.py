import re, html, os
from openpyxl.utils import get_column_letter as gl, column_index_from_string as ci
esc = lambda s: html.escape(s, quote=False)
LOG = []
def balanced(f):
    dep = 0
    for part in re.split(r'("(?:[^"]|"")*")', f)[::2]:
        for ch in part:
            dep += (ch == '(') - (ch == ')')
            if dep < 0: return False
    return dep == 0
CELL = lambda ref: re.compile(r'<c r="%s"(?=[ />])([^>]*?)(?:/>|>[\s\S]*?</c>)' % ref)
def add_cell(x, ref, new):
    col, row = re.match(r'([A-Z]+)(\d+)', ref).groups(); row = int(row)
    m = re.search(r'<row r="%d"([^>]*?)(/>|>([\s\S]*?)</row>)' % row, x)
    if not m:
        nxt = [int(n) for n in re.findall(r'<row r="(\d+)"', x) if int(n) > row]
        pos = x.index(f'<row r="{min(nxt)}"') if nxt else x.index('</sheetData>')
        return x[:pos] + f'<row r="{row}">{new}</row>' + x[pos:]
    body = m.group(3) or ''
    cells = re.findall(r'<c r="[A-Z]+\d+"[^>]*?(?:/>|>[\s\S]*?</c>)', body) + [new]
    cells.sort(key=lambda c: ci(re.match(r'<c r="([A-Z]+)', c).group(1)))
    head = re.sub(r'\s+spans="[^"]*"', '', m.group(1).rstrip('/'))
    return x[:m.start()] + f'<row r="{row}"{head}>' + ''.join(cells) + '</row>' + x[m.end():]
def set_f(x, ref, f, style=None):
    assert balanced(f), (ref, f[:200])
    m = CELL(ref).search(x)
    attrs = re.sub(r'\s+t="[^"]*"', '', m.group(1)) if m else ''
    if style is not None: attrs = re.sub(r'\s+s="\d+"', '', attrs) + f' s="{style}"'
    new = f'<c r="{ref}"{attrs}><f>{esc(f)}</f></c>'
    if m: return x[:m.start()] + new + x[m.end():]
    return add_cell(x, ref, new)
def set_s(x, ref, text, style=None):
    m = CELL(ref).search(x)
    attrs = re.sub(r'\s+t="[^"]*"', '', m.group(1)) if m else ''
    if style is not None: attrs = re.sub(r'\s+s="\d+"', '', attrs) + f' s="{style}"'
    new = f'<c r="{ref}"{attrs} t="inlineStr"><is><t xml:space="preserve">{esc(text)}</t></is></c>'
    if m: return x[:m.start()] + new + x[m.end():]
    return add_cell(x, ref, new)
def style_at(x, ref):
    m = CELL(ref).search(x); s = re.search(r'\ss="(\d+)"', m.group(1)) if m else None
    return s.group(1) if s else None
def fget(ws, ref):
    v = ws[ref].value
    assert isinstance(v, str) and v.startswith('='), (ws.title, ref, v)
    return v[1:]
def fix_orphans(x, ws):
    """Shared-formula dependents whose master was replaced -> explicit formulas."""
    masters = set(re.findall(r'<f t="shared" ref="[^"]+" si="(\d+)"', x)) | set(re.findall(r'<f t="shared" si="(\d+)" ref="', x))
    n = 0
    def rep(m):
        nonlocal n
        if m.group(3) in masters: return m.group(0)
        n += 1
        attrs = re.sub(r'\s+t="[^"]*"', '', m.group(2))
        return '<c r="%s"%s><f>%s</f></c>' % (m.group(1), attrs, esc(fget(ws, m.group(1))))
    x = re.sub(r'<c r="([A-Z]+\d+)"([^>]*)><f t="shared" si="(\d+)"/>(?:<v>[^<]*</v>)?</c>', rep, x)
    if n: LOG.append(f'{ws.title}: {n} shared-formula cells made explicit')
    return x
def rep1(s, old, new, n=None, where=''):
    k = s.count(old)
    assert k and (n is None or k == n), (where, old, k, s[:300])
    return s.replace(old, new)

