import sys, re, os, zipfile, tempfile, datetime as dt, warnings; warnings.filterwarnings('ignore')
import openpyxl
sys.path.insert(0, '/home/claude/m5'); from xmlh import set_s, style_at, fix_orphans, add_cell, CELL
SRC, OUT, AUTOSRC = sys.argv[1:4]
d = tempfile.mkdtemp(); z = zipfile.ZipFile(SRC); z.extractall(d); P = lambda p: os.path.join(d, p)
wbx = open(P('xl/workbook.xml'), encoding='utf8').read(); rels = open(P('xl/_rels/workbook.xml.rels'), encoding='utf8').read()
rid = re.search(r'<sheet [^>]*name="Irrigation Log"[^>]*r:id="([^"]+)"', wbx).group(1)
p = P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', ''))
x = open(p, encoding='utf8').read()
def set_n(x, ref, v):
    m = CELL(ref).search(x); attrs = re.sub(r'\s+t="[^"]*"', '', m.group(1)) if m else ''
    new = f'<c r="{ref}"{attrs}><v>{v}</v></c>'
    return x[:m.start()] + new + x[m.end():] if m else add_cell(x, ref, new)
def clear(x, ref):
    m = CELL(ref).search(x)
    if not m: return x
    return x[:m.start()] + f'<c r="{ref}"{re.sub(r"\s+t=\"[^\"]*\"", "", m.group(1))}/>' + x[m.end():]
serial = lambda v: (v - dt.datetime(1899, 12, 30)).days if isinstance(v, dt.datetime) else v
av = openpyxl.load_workbook(AUTOSRC, data_only=True)['Irrigation Log']
ev = [(av.cell(r, 1).value, av.cell(r, 2).value, av.cell(r, 3).value) for r in range(5, 305) if av.cell(r, 1).value]
old = openpyxl.load_workbook(SRC, data_only=True)['Irrigation Log']
nold = sum(1 for r in range(5, 305) if old.cell(r, 1).value)
for r in range(5, 305):
    for col in 'ABCDEI': x = clear(x, f'{col}{r}')
r = 5
for dte, lab, g in sorted(ev, key=lambda e: (e[0], e[1])):
    x = set_n(x, f'A{r}', serial(dte)); x = set_s(x, f'B{r}', lab); x = set_n(x, f'C{r}', g); r += 1
x = fix_orphans(x, openpyxl.load_workbook(SRC)['Irrigation Log']) if 'fix_orphans' in dir() else x
open(p, 'w', encoding='utf8').write(x)
tmp = OUT + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
    for it in z.infolist(): o.write(P(it.filename), it.filename)
os.replace(tmp, OUT); print(os.path.basename(SRC)[10:45], 'old log', nold, '-> new', len(ev))
