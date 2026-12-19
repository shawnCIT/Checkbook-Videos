# Make orphaned shared-formula cells explicit (formula text taken from a reference copy that still has the master)
import sys, os, re, zipfile, tempfile, html, warnings; warnings.filterwarnings('ignore')
import openpyxl
F, REF = sys.argv[1:3]
R = openpyxl.load_workbook(REF)
d = tempfile.mkdtemp(); zipfile.ZipFile(F).extractall(d); P = lambda p: os.path.join(d, p)
wb = open(P('xl/workbook.xml'), encoding='utf8').read(); rels = open(P('xl/_rels/workbook.xml.rels'), encoding='utf8').read()
SH = {html.unescape(m.group(1)): P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % m.group(2), rels).group(1).replace('/xl/', '')) for m in re.finditer(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb)}
tot = 0
for nm, p in SH.items():
    x = open(p, encoding='utf8').read()
    masters = set(re.findall(r'<f t="shared"[^>]*?si="(\d+)"[^>]*?ref="', x)) | set(re.findall(r'<f t="shared"[^>]*?ref="[^"]+"[^>]*?si="(\d+)"', x))
    n = 0
    def rep(m):
        global n
        if m.group(3) in masters: return m.group(0)
        v = R[nm][m.group(1)].value
        assert isinstance(v, str) and v.startswith('='), (nm, m.group(1), v)
        n += 1
        return f'<c r="{m.group(1)}"{m.group(2)}><f>{html.escape(v[1:], quote=False)}</f></c>'
    x2 = re.sub(r'<c r="([A-Z]+\d+)"([^>]*)><f t="shared" si="(\d+)"\s*/>(?:<v>[^<]*</v>|<v/>)?</c>', rep, x)
    if n: open(p, 'w', encoding='utf8').write(x2); print(f'  {nm}: {n} cells made explicit'); tot += n
with zipfile.ZipFile(F + '.tmp', 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, fs in os.walk(d):
        for fn in fs: o.write(os.path.join(root, fn), os.path.relpath(os.path.join(root, fn), d))
os.replace(F + '.tmp', F); print(F[-50:], 'total', tot)
