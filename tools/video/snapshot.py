# Make a demo snapshot: weather through LAST, irrigation log entries before CUT (and optional extra entry)
import sys, os, re, zipfile, tempfile, html, datetime as dt, json, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5'); from xmlh import set_s, CELL
import openpyxl
SRC, OUT, LAST, CUT = sys.argv[1:5]; EXTRA = json.loads(sys.argv[5]) if len(sys.argv) > 5 and sys.argv[5] else None
FARM = json.loads(sys.argv[6]) if len(sys.argv) > 6 else None   # {'acres':40,'flow':1100,'unit':'gpm','cols':'CD'}
LAST = dt.date.fromisoformat(LAST); CUT = dt.date.fromisoformat(CUT)
V = openpyxl.load_workbook(SRC, data_only=True)
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d); P = lambda p: os.path.join(d, p)
wb = open(P('xl/workbook.xml')).read(); rels = open(P('xl/_rels/workbook.xml.rels')).read()
SH = {html.unescape(m.group(1)): P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % m.group(2), rels).group(1).replace('/xl/', '')) for m in re.finditer(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb)}
def blank(x, ref):
    m = CELL(ref).search(x)
    if not m: return x
    st = re.search(r'\ss="\d+"', m.group(1)); return x[:m.start()] + f'<c r="{ref}"{st.group(0) if st else ""}/>' + x[m.end():]
wl = V['Weather Log']; x = open(SH['Weather Log'], encoding='utf8').read(); n = 0
for r in range(5, 372):
    dv = wl.cell(r, 1).value
    if isinstance(dv, dt.datetime) and dv.date() > LAST:
        for c in 'BCD': x = blank(x, f'{c}{r}')
        n += 1
open(SH['Weather Log'], 'w', encoding='utf8').write(x)
il = V['Irrigation Log']; y = open(SH['Irrigation Log'], encoding='utf8').read(); k = 0; first_free = None
for r in range(5, 305):
    dv = il.cell(r, 1).value
    if isinstance(dv, dt.datetime) and dv.date() >= CUT:
        for c in 'ABCDE': y = blank(y, f'{c}{r}')
        k += 1; first_free = first_free or r
    elif dv is None and first_free is None: first_free = r
if EXTRA:
    r = first_free
    y = re.sub(r'<c r="A%d"([^>]*)/>' % r, lambda m: f'<c r="A{r}"{m.group(1)}><v>{(dt.date.fromisoformat(EXTRA["date"]) - dt.date(1899,12,30)).days}</v></c>', y, 1)
    y = set_s(y, f'B{r}', EXTRA['field'])
    y = re.sub(r'<c r="C%d"([^>]*)/>' % r, lambda m: f'<c r="C{r}"{m.group(1)}><v>{EXTRA["amount"]}</v></c>', y, 1)
open(SH['Irrigation Log'], 'w', encoding='utf8').write(y)
if FARM:
    Q = V['Questions']; lab = {str(Q.cell(r, 1).value or '').strip(): r for r in range(1, Q.max_row + 1)}
    ra = lab['How many acres are irrigated?']; rf = lab.get('Flow rate while this field runs') or lab.get('Flow rate while this block runs'); ru = lab['Flow rate unit (if a flow rate is given above)']
    q = open(SH['Questions'], encoding='utf8').read()
    def num(x, ref, v):
        m = CELL(ref).search(x); st = re.search(r'\ss="\d+"', m.group(1)) if m else None
        new = f'<c r="{ref}"{st.group(0) if st else ""}><v>{v}</v></c>'; return x[:m.start()] + new + x[m.end():]
    for c in FARM['cols']:
        q = num(q, f'{c}{ra}', FARM['acres']); q = num(q, f'{c}{rf}', FARM['flow']); q = set_s(q, f'{c}{ru}', FARM['unit'])
    open(SH['Questions'], 'w', encoding='utf8').write(q)
if 'Cuttings' in SH:
    cu = V['Cuttings']; z = open(SH['Cuttings'], encoding='utf8').read()
    for r in range(16, 60):
        for c in range(1, 40):
            v = cu.cell(r, c).value
            if isinstance(v, dt.datetime) and v.date() > LAST and cu.cell(15, c).value == 'Cut on': z = blank(z, cu.cell(r, c).coordinate)
    open(SH['Cuttings'], 'w', encoding='utf8').write(z)
wb = re.sub(r'<calcPr([^>]*)/>', lambda m: '<calcPr' + re.sub(r'\sfullCalcOnLoad="\d"', '', m.group(1)) + ' fullCalcOnLoad="1"/>', wb); open(P('xl/workbook.xml'), 'w').write(wb)
with zipfile.ZipFile(OUT + '.tmp', 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, fs in os.walk(d):
        for fn in fs: o.write(os.path.join(root, fn), os.path.relpath(os.path.join(root, fn), d))
os.replace(OUT + '.tmp', OUT); print(os.path.basename(OUT), 'weather rows cleared', n, '| log rows cleared', k)
