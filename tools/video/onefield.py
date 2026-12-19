# Make a one-field demo copy: keep one Questions column as field F01, drop the others and their log rows
import sys, os, re, zipfile, tempfile, html, datetime as dt, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5'); from xmlh import set_s, CELL
import openpyxl
SRC, OUT, KEEP, NAME = sys.argv[1:5]
V = openpyxl.load_workbook(SRC, data_only=True); F = openpyxl.load_workbook(SRC)
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d); P = lambda p: os.path.join(d, p)
wb = open(P('xl/workbook.xml')).read(); rels = open(P('xl/_rels/workbook.xml.rels')).read()
SH = {html.unescape(m.group(1)): P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % m.group(2), rels).group(1).replace('/xl/', '')) for m in re.finditer(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb)}
def blank(x, ref):
    m = CELL(ref).search(x)
    if not m: return x
    st = re.search(r'\ss="\d+"', m.group(1)); return x[:m.start()] + f'<c r="{ref}"{st.group(0) if st else ""}/>' + x[m.end():]
def put(x, ref, v):
    if v is None or v == '': return blank(x, ref)
    if isinstance(v, str): return set_s(x, ref, v)
    if isinstance(v, dt.datetime): v = (v - dt.datetime(1899, 12, 30)).days
    m = CELL(ref).search(x); st = re.search(r'\ss="\d+"', m.group(1)) if m else None
    new = f'<c r="{ref}"{st.group(0) if st else ""}><v>{v}</v></c>'
    return x[:m.start()] + new + x[m.end():] if m else x
QV, QF = V['Questions'], F['Questions']; q = open(SH['Questions'], encoding='utf8').read()
kc = openpyxl.utils.column_index_from_string(KEEP)
for r in range(12, 53):
    if isinstance(QF.cell(r, 3).value, str) and QF.cell(r, 3).value.startswith('='): continue
    q = put(q, f'C{r}', QV.cell(r, kc).value)
    for c in 'DEFG':
        if not (isinstance(QF[f'{c}{r}'].value, str) and QF[f'{c}{r}'].value.startswith('=')): q = blank(q, f'{c}{r}')
q = set_s(q, 'C12', NAME); open(SH['Questions'], 'w', encoding='utf8').write(q)
oldid = QV.cell(11, kc).value; newlab = f'F01 – {NAME}'
il = V['Irrigation Log']; y = open(SH['Irrigation Log'], encoding='utf8').read()
keep = [[il.cell(r, c).value for c in range(1, 6)] for r in range(5, 305) if il.cell(r, 1).value and str(il.cell(r, 2).value).startswith(oldid + ' ')]
for i, r in enumerate(range(5, 305)):
    row = keep[i] if i < len(keep) else [None] * 5
    if row[0] is not None: row[1] = newlab
    for c, v in zip('ABCDE', row): y = put(y, f'{c}{r}', v)
open(SH['Irrigation Log'], 'w', encoding='utf8').write(y)
for s in ('Water Balance', 'Charts'):
    z = open(SH[s], encoding='utf8').read(); z = set_s(z, 'C3', newlab); open(SH[s], 'w', encoding='utf8').write(z)
wb = re.sub(r'<calcPr([^>]*)/>', lambda m: '<calcPr' + re.sub(r'\sfullCalcOnLoad="\d"', '', m.group(1)) + ' fullCalcOnLoad="1"/>', wb); open(P('xl/workbook.xml'), 'w').write(wb)
with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, fs in os.walk(d):
        for fn in fs: o.write(os.path.join(root, fn), os.path.relpath(os.path.join(root, fn), d))
print(OUT, 'kept log rows', len(keep), 'from', oldid)
