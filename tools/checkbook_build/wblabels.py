"""wblabels.py IN OUT : add the missing labels P4 and P5 on the Water Balance tab."""
import sys, re, os, zipfile, tempfile, html
SRC, OUT = sys.argv[1:3]
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d); P = lambda p: os.path.join(d, p)
rd = lambda p: open(P(p), encoding='utf8').read()
wb, rels = rd('xl/workbook.xml'), rd('xl/_rels/workbook.xml.rels')
rid = re.search(r'<sheet [^>]*name="Water Balance"[^>]*r:id="([^"]+)"', wb).group(1)
sp = 'xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', '')
x = rd(sp)
CELL = lambda ref: re.compile(r'<c r="%s"(?=[ />])([^>]*?)(?:/>|>[\s\S]*?</c>)' % ref)
for ref, src, text in (('P4', 'L4', 'Gross applied (in)'), ('P5', 'L5', 'Effective rainfall (in)')):
    st = re.search(r'\ss="(\d+)"', CELL(src).search(x).group(1)).group(1)
    m = CELL(ref).search(x); assert m, ref
    assert '<f>' not in m.group(0) and '<v>' not in m.group(0) and '<is>' not in m.group(0), (ref, m.group(0))
    x = x[:m.start()] + f'<c r="{ref}" s="{st}" t="inlineStr"><is><t>{html.escape(text)}</t></is></c>' + x[m.end():]
open(P(sp), 'w', encoding='utf8').write(x)
if os.path.exists(OUT): os.remove(OUT)
with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as z:
    for nm in sorted((os.path.relpath(os.path.join(a, f), d) for a, _, fs in os.walk(d) for f in fs), key=lambda x: (x != '[Content_Types].xml', x)):
        z.write(P(nm), nm)
