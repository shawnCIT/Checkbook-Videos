# Alfalfa: text/layout fixes from the Tree/Vine and Vegetable/Field releases
import sys, os, re, zipfile, tempfile, html, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5'); from rowdel import delete_row; from xmlh import set_s, set_f, CELL, add_cell, style_at
import openpyxl
SRC, OUT, MODE = sys.argv[1:4]
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d); P = lambda p: os.path.join(d, p)
rd = lambda p: open(p, encoding='utf8').read()
def wr(p, s): open(p, 'w', encoding='utf8').write(s)
def sheets():
    wb = rd(P('xl/workbook.xml')); rels = rd(P('xl/_rels/workbook.xml.rels'))
    return {html.unescape(m.group(1)): P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % m.group(2), rels).group(1).replace('/xl/', '')) for m in re.finditer(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb)}
def blank(x, ref):
    m = CELL(ref).search(x)
    if not m: return x
    st = re.search(r'\ss="\d+"', m.group(1)); return x[:m.start()] + f'<c r="{ref}"{st.group(0) if st else ""}/>' + x[m.end():]
SH = sheets(); WB = openpyxl.load_workbook(SRC); LOG = []
def sub(sheet, ref, old, new):
    t = WB[sheet][ref].value; assert isinstance(t, str) and old in t, (sheet, ref, old); p = SH[sheet]; wr(p, set_s(rd(p), ref, t.replace(old, new)))
# --- Summary: ETa / ETc, notes
s = rd(SH['Summary'])
s = set_s(s, 'F17', 'ETa / ETc, latest day (in)'); s = set_s(s, 'G17', 'ETa / ETc, last 7 days (in)')
n = 0
for r in range(18, 23):
    for a, b in (('G', 'H'), ('I', 'J')):
        for amp in ('&amp;', '&'):
            o = f'TEXT(${a}${r+37},"0.00"){amp}"/"{amp}TEXT(${b}${r+37},"0.00")'; nn = f'TEXT(${b}${r+37},"0.00"){amp}"/"{amp}TEXT(${a}${r+37},"0.00")'
            if o in s: s = s.replace(o, nn); n += 1
wr(SH['Summary'], s); LOG.append(f'ETa/ETc swapped {n}')
sub('Summary', 'A49', "Stress begins (FAO RAW = TAW × p) is where Ks starts to fall below 1 and the crop uses less than full ETc. Ks and RAW do not decide when to irrigate – Target MAD does.",
    "Stress begins when the root-zone depletion passes the readily available water (FAO RAW = TAW × p, where p is the crop-specific depletion threshold). Under water stress the water stress coefficient (Ks) falls below 1 and the crop uses less than full ETc. RAW does not decide when to irrigate – Target MAD does.")
WB = openpyxl.load_workbook(OUT) if False else WB
t = WB['Summary']['A49'].value
t = t.replace("Stress begins (FAO RAW = TAW × p) is where Ks starts to fall below 1 and the crop uses less than full ETc. Ks and RAW do not decide when to irrigate – Target MAD does.",
    "Stress begins when the root-zone depletion passes the readily available water (FAO RAW = TAW × p, where p is the crop-specific depletion threshold). Under water stress the water stress coefficient (Ks) falls below 1 and the crop uses less than full ETc. RAW does not decide when to irrigate – Target MAD does.").replace(
    "ETc (crop ET under standard conditions – an unstressed, well-watered crop) = Kc × ETo; ETc act (actual crop ET, ETa) = Ks × Kc × ETo, the water use after any water stress (ASCE-EWRI terms).",
    "ETc (crop ET under standard conditions: an unstressed, well-watered crop) = Kc × ETo; ETa (actual crop ET, shown as ETc act in the tables) = Ks × Kc × ETo, the water use after any water stress.")
wr(SH['Summary'], set_s(rd(SH['Summary']), 'A49', t))
sub('Summary', 'A51', '(the date used on Field Data) to the latest weather date, and stop at', '(the green-up or planting date used for the field) to the latest weather date; they stop at')
# --- Water Balance / Charts
for nm in ('Water Balance', 'Charts'):
    x = rd(SH[nm]); x = blank(blank(x, 'A5'), 'C5')
    if nm == 'Charts':
        stl = rd(P('xl/styles.xml'))
        if 'formatCode=";;;"' in stl: nid = int(re.search(r'numFmtId="(\d+)" formatCode=";;;"', stl).group(1))
        else:
            nid = 300; nf = re.search(r'<numFmts count="(\d+)">', stl)
            stl = stl.replace(nf.group(0), f'<numFmts count="{int(nf.group(1))+1}"><numFmt numFmtId="{nid}" formatCode=";;;"/>') if nf else stl.replace('<fonts', f'<numFmts count="1"><numFmt numFmtId="{nid}" formatCode=";;;"/></numFmts><fonts', 1)
        xm = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', stl, re.S); xfs = re.findall(r'<xf [^>]*?(?:/>|>.*?</xf>)', xm.group(2), re.S)
        base = xfs[int(style_at(x, 'H3') or 0)]
        nx = re.sub(r'numFmtId="\d+"', f'numFmtId="{nid}"', base) if 'numFmtId' in base else base.replace('<xf ', f'<xf numFmtId="{nid}" ', 1)
        nx = re.sub(r'fillId="\d+"', 'fillId="0"', nx)
        if 'applyNumberFormat' not in nx: nx = nx.replace('<xf ', '<xf applyNumberFormat="1" ', 1)
        xfs.append(nx); sid = len(xfs) - 1
        stl = stl.replace(xm.group(0), f'<cellXfs count="{len(xfs)}">' + ''.join(xfs) + '</cellXfs>'); wr(P('xl/styles.xml'), stl)
        for r in range(3, 7):
            for c in 'HI':
                m = CELL(f'{c}{r}').search(x); head = f'<c r="{c}{r}"'; attrs = re.sub(r'\ss="\d+"', '', m.group(1)) + f' s="{sid}"'
                x = x[:m.start()] + head + attrs + m.group(0)[len(head) + len(m.group(1)):] + x[m.end():]
    wr(SH[nm], x)
sub('Water Balance', 'A10', 'water used since field capacity', 'water used relative to field capacity')
t = WB['Charts']['A11'].value.replace('Root-zone depletion as in FAO-56 (2025) Figure 8.8: rain and irrigation', 'Rain and irrigation').replace('above the FAO RAW stress threshold (orange line)', 'above the crop depletion threshold (orange line)')
wr(SH['Charts'], set_s(rd(SH['Charts']), 'A11', t))
sub('Charts', 'A57', ' Weeks start on the "From" date.', '')
# --- Observations
sub('Observations', 'J5', ' (Field Data tab, rows "… USED")', '')
o = rd(SH['Observations']); o = set_s(o, 'E4', 'Notes (optional)'); o = set_s(o, 'J13', WB['Observations']['J14'].value); o = blank(o, 'J14'); wr(SH['Observations'], o)
# --- Crops
c2 = WB['Crops']['A2'].value.replace("Choosing a crop on the Field Data tab copies these values into that field's section 2 (Filled in, grey). To change a value for one field only, type it in section 3 (Your own values) on the Field Data tab.",
     "Choosing a crop on the Questions tab copies these values into that field (filled in, grey). To change a value for one field only, type it in section 6 of the Questions tab.")
c3 = WB['Crops']['A3'].value.replace('typical for the Fresno area', 'typical for the MAGSA region').replace('enter them in section 3 of the Field Data tab', 'enter them in section 6 of the Questions tab').replace('Verify with UC Cooperative Extension before use.', 'Verify with UC farm advisors before use.')
x = rd(SH['Crops']); x = set_s(x, 'A2', c2); x = set_s(x, 'A3', c3)
for r in range(5, 9):
    v = WB['Crops'][f'T{r}'].value
    if MODE == 'grower': x = set_s(x, f'T{r}', 'Check these values with your UC farm advisor before using them.')
    elif v and 'Field Data' in v: x = set_s(x, f'T{r}', v.replace('on Field Data', 'in section 6 of the Questions tab').replace('the Field Data tab', 'the Questions tab'))
wr(SH['Crops'], x)
# --- Kc limit 1.30
q = rd(SH['Questions']); q, n0 = re.subn(r'(<formula1>0\.05</formula1>\s*<formula2>)2(</formula2>)', r'\g<1>1.3\2', q); wr(SH['Questions'], q)
f = rd(SH['Field Data']); f, n1 = re.subn(r'(MAX\([A-G]\d+:[A-G]\d+\)(?:&gt;|>))2(\),(?:&quot;|")Kc values must be between 0\.05 and )2\.00', r'\g<1>1.3\g<2>1.30', f); wr(SH['Field Data'], f)
for nm, p in SH.items():
    y = rd(p); y2 = y.replace('0.05 to 2.00.', '0.05 to 1.30.').replace('Enter 0.05 to 2.00', 'Enter 0.05 to 1.30').replace('between 0.05 and 2.00', 'between 0.05 and 1.30')
    if y2 != y: wr(p, y2)
LOG.append(f'Kc DV {n0}, FD check {n1}')
# --- Lookups lists -> QLists, notes removed
L = WB['Lookups']; obs = [L[f'J{r}'].value for r in range(4, 11)]; grp = [L[f'L{r}'].value for r in range(4, 8)]
ql = rd(SH['QLists']); ql = set_s(ql, 'B2020', L['J3'].value)
for i, v in enumerate(obs):
    if v: ql = set_s(ql, f'C{2021+i}', v)
ql = set_s(ql, 'B2030', L['L3'].value)
for i, v in enumerate(grp):
    if v: ql = set_s(ql, f'C{2031+i}', v)
wr(SH['QLists'], ql)
for nm, p in SH.items():
    y = rd(p); y2 = y.replace('Lookups!$J$4:$J$10', 'QLists!$C$2021:$C$2027').replace('Lookups!$L$4:$L$7', 'QLists!$C$2031:$C$2034').replace('Lookups!$L$4:$L$5', 'QLists!$C$2031:$C$2032')
    if y2 != y: wr(p, y2); LOG.append(f'repointed {nm}')
x = rd(SH['Lookups'])
for r in range(3, 11):
    for c in 'JKL': x = re.sub(r'<c r="%s%d"(?:[^>]*/>|[^>]*>.*?</c>)' % (c, r), f'<c r="{c}{r}"/>', x, 1, re.S)
x = re.sub(r'<mergeCell ref="J\d+:L\d+"/>', '', x)
x = set_s(x, 'A1', 'Reference tables (blue values may be adjusted for your soil type and irrigation system)'); x = set_s(x, 'G3', 'Irrigation system')
wr(SH['Lookups'], x)
for r in (21, 20, 19, 18): delete_row(d, 'Lookups', r)
SH = sheets()
# --- grower: Crops and Lookups hidden but not protected
if MODE == 'grower':
    for nm in ('Crops', 'Lookups'): wr(SH[nm], re.sub(r'<sheetProtection[^>]*/>', '', rd(SH[nm])))
for nm, p in SH.items():
    y = rd(p); y2 = re.sub(r'<mergeCells count="0"\s*/>|<mergeCells count="\d+">\s*</mergeCells>', '', y)
    if y2 != y: wr(p, y2)
with zipfile.ZipFile(OUT + '.tmp', 'w', zipfile.ZIP_DEFLATED) as o2:
    for root, _, fs in os.walk(d):
        for fn in fs: o2.write(os.path.join(root, fn), os.path.relpath(os.path.join(root, fn), d))
os.replace(OUT + '.tmp', OUT); print(MODE, LOG)
