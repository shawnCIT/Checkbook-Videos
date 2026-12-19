import sys, os, re, zipfile, tempfile, html, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5'); from rowdel import delete_row; from xmlh import set_s, set_f, CELL, style_at
import openpyxl
SRC, OUT, MODE, CROPSRC = sys.argv[1:5]
d = tempfile.mkdtemp(); z = zipfile.ZipFile(SRC); z.extractall(d); P = lambda p: os.path.join(d, p)
rd = lambda p: open(p, encoding='utf8').read()
def wr(p, s): open(p, 'w', encoding='utf8').write(s)
def sheets():
    wb = rd(P('xl/workbook.xml')); rels = rd(P('xl/_rels/workbook.xml.rels'))
    return {html.unescape(m.group(1)): P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % m.group(2), rels).group(1).replace('/xl/', ''))
            for m in re.finditer(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb)}
LOG = []
src = openpyxl.load_workbook(SRC)
L = src['Lookups']
obs = [L[f'J{r}'].value for r in range(4, 11)]; grp = [L[f'L{r}'].value for r in range(4, 8)]
hJ, hL = L['J3'].value, L['L3'].value
# 1. copy lists into QLists
SH = sheets(); q = rd(SH['QLists'])
q = set_s(q, 'B2020', hJ)
for i, v in enumerate(obs): q = set_s(q, f'C{2021+i}', v)
q = set_s(q, 'B2030', hL)
for i, v in enumerate(grp):
    if v: q = set_s(q, f'C{2031+i}', v)
wr(SH['QLists'], q)
# 2. repoint references
for nm, p in SH.items():
    x = rd(p); x2 = x.replace('Lookups!$J$4:$J$10', 'QLists!$C$2021:$C$2027').replace('Lookups!$L$4:$L$7', 'QLists!$C$2031:$C$2034')
    if x2 != x: wr(p, x2); LOG.append(f'repointed {nm}')
# 3. clear Lookups J3:J10, L3:L7 (keep styles blank), delete note rows 18-21
x = rd(SH['Lookups'])
for r in range(3, 11):
    for c in 'JKL':
        m = CELL(f'{c}{r}').search(x)
        if m: x = x[:m.start()] + f'<c r="{c}{r}"/>' + x[m.end():]
x = re.sub(r'<mergeCell ref="J\d+:L\d+"/>', '', x)
wr(SH['Lookups'], x)
lk = openpyxl.load_workbook(SRC)['Lookups']
for r in (21, 20, 19, 18):
    if lk.max_row >= r: delete_row(d, 'Lookups', r)
LOG.append('Lookups rows 18-21 deleted')
SH = sheets()
# 4. texts: Lookups A1 / G3 (typo fixed) and Crops notes wording
TX = [("Reference tables (blue values may be adjusted for your soil type and irrigation systesm)", "Reference tables (blue values may be adjusted for your soil type and irrigation system)"),
      ("Reference tables (blue values may be adjusted)", "Reference tables (blue values may be adjusted for your soil type and irrigation system)"),
      ("Irrigation system (blank rows at the bottom: add your own)", "Irrigation system"),
      ("Check with your UC farm advisor before using them.", "Check these values with your UC farm advisor before using them.")]
H = [0] * len(TX)
def fix(t):
    for i, (o, n) in enumerate(TX):
        if t == o: H[i] += 1; return n
    return t
for p in [P('xl/sharedStrings.xml')] + list(SH.values()):
    if os.path.exists(p):
        s = rd(p); s2 = re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)', lambda m: m.group(1) + html.escape(fix(html.unescape(m.group(2))), quote=False) + m.group(3), s)
        if s2 != s: wr(p, s2)
LOG.append(f'texts {H}')
# 5. analysis: copy the revised Crops values (K-N) from the grower file
if MODE == 'analysis':
    g = openpyxl.load_workbook(CROPSRC)['Crops']; a = openpyxl.load_workbook(SRC)['Crops']; x = rd(SH['Crops']); n = 0
    for r in range(5, 29):
        for c in 'BCDEFGHIJKLMN':
            gv, av = g[f'{c}{r}'].value, a[f'{c}{r}'].value
            if gv != av and isinstance(gv, (int, float)) and not isinstance(gv, bool):
                m = CELL(f'{c}{r}').search(x); st = re.search(r'\ss="\d+"', m.group(1))
                x = x[:m.start()] + f'<c r="{c}{r}"{st.group(0) if st else ""}><v>{gv}</v></c>' + x[m.end():]; n += 1
            elif gv != av: LOG.append(f'non-numeric diff {c}{r}: {av!r} vs {gv!r}')
    wr(SH['Crops'], x); LOG.append(f'Crops values copied: {n}')
# 6. grower: hide and protect Crops, Lookups, QLists; lock structure
if MODE == 'grower':
    wb = rd(P('xl/workbook.xml'))
    for nm in ('Crops', 'Lookups', 'QLists'):
        tag = re.search(r'<sheet [^>]*name="%s"[^>]*/>' % nm, wb).group(0)
        if 'state=' not in tag: wb = wb.replace(tag, tag.replace('<sheet ', '<sheet state="hidden" ', 1))
        x = rd(SH[nm])
        if '<sheetProtection' not in x: x = x.replace('</sheetData>', '</sheetData><sheetProtection sheet="1" objects="1" scenarios="1"/>', 1); wr(SH[nm], x)
    if '<workbookProtection' not in wb: wb = wb.replace('<bookViews>', '<workbookProtection lockStructure="1"/><bookViews>', 1)
    tags = re.findall(r'<sheet [^>]*/>', wb); names = [re.search(r'name="([^"]+)"', t).group(1) for t in tags]
    wb = re.sub(r'activeTab="\d+"', f'activeTab="{names.index("Questions")}"', wb)
    wr(P('xl/workbook.xml'), wb)
    for nm, p in SH.items():
        x = rd(p); x2 = x.replace(' tabSelected="1"', '')
        if nm == 'Questions': x2 = x2.replace('<sheetView ', '<sheetView tabSelected="1" ', 1)
        if x2 != x: wr(p, x2)
    LOG.append('Crops, Lookups, QLists hidden and protected; structure locked; opens on Questions')
wb = rd(P('xl/workbook.xml')); wb = re.sub(r'<calcPr([^>]*)/>', lambda m: '<calcPr' + re.sub(r'\sfullCalcOnLoad="\d"', '', m.group(1)) + ' fullCalcOnLoad="1"/>', wb); wr(P('xl/workbook.xml'), wb)
tmp = OUT + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, files in os.walk(d):
        for fn in files:
            full = os.path.join(root, fn); o.write(full, os.path.relpath(full, d))
os.replace(tmp, OUT); print(MODE, LOG)
