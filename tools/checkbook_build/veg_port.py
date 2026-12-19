# Port the Tree/Vine English release changes to Vegetable/Field (grower | analysis)
import sys, os, re, zipfile, tempfile, html, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5'); from rowdel import delete_row; from xmlh import set_s, CELL, add_cell, style_at
import openpyxl
SRC, OUT, MODE = sys.argv[1:4]
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d); P = lambda p: os.path.join(d, p)
rd = lambda p: open(p, encoding='utf8').read()
def wr(p, s): open(p, 'w', encoding='utf8').write(s)
def sheets():
    wb = rd(P('xl/workbook.xml')); rels = rd(P('xl/_rels/workbook.xml.rels'))
    return {html.unescape(m.group(1)): P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % m.group(2), rels).group(1).replace('/xl/', ''))
            for m in re.finditer(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb)}
def blank(x, ref):
    m = CELL(ref).search(x)
    if not m: return x
    st = re.search(r'\ss="\d+"', m.group(1)); return x[:m.start()] + f'<c r="{ref}"{st.group(0) if st else ""}/>' + x[m.end():]
LOG = []; SH = sheets(); WB = openpyxl.load_workbook(SRC)
# ---------- 1. Questions texts, by label
Q = WB['Questions']; byA = {str(Q.cell(r, 1).value or '').strip(): r for r in range(1, Q.max_row + 1)}
def qrow(label): return byA[label]
QA = {  # old label -> (new label or None, new help or None)
 'Where do you get your daily weather (ETo and rain)?': (None, "Optional – a note for your records, for example, MAGSA weather station Zone 1."),
 'Ignore rain smaller than (inches)': (None, "Blank = 0.10 inch. Very light rain only wets the leaves and the soil surface and doesn't soak in. Enter zero if you want to account for all the rain."),
 'Share of the rain that soaks in (%)': ("Effective rainfall: share of the rain that soaks in (%)", None),
 'What do you call this field?': (None, "Any name. Each field needs its own name."),
 'How many acres are irrigated?': (None, "Optional. Needed only to log irrigation in gallons, acre-feet or hours, and to convert inches to acre-feet."),
 'What crop is in this field?': (None, "Pick from the dropdown list."),
 'Planting date (month/day/year)': (None, "Blank = the usual date in the grey row below. The growth stages move with your dates."),
 'Expected harvest date (month/day/year)': (None, "Blank = the usual date in the grey row below (it moves with your first date)."),
 'What is your soil like?': (None, "Check the MAGSA soil map for the soil types in your field. Squeeze a handful of moist soil, then press it between your thumb and finger to form a ribbon; choose the description that fits best."),
 'If not full: your number': ("      If not full, enter your number", None),
 'Drip or microsprinkler: share of the field wetted (%)': ("      Drip or microsprinkler: area wetted by irrigation (%)", "Only for drip and microsprinklers: enter the wetted portion of the field. Blank = whole field (100%)."),
 'Flow rate while this field runs': (None, "Optional. Needed to log irrigation in runtime, and for the hours per irrigation in the results."),
 'Flow rate unit': ("Flow rate unit (if a flow rate is given above)", "Pick gpm or cfs. Blank = gpm."),
 'Root depth to manage (inches)': ("Root depth to manage irrigation (inches)", None),
 'Irrigate when this share of the soil water is used (%)': ("Management Allowed Depletion (MAD), %", None),
 'Irrigation efficiency (%)': ("Irrigation application efficiency (%)", "The amount of water applied that is stored in the crop root zone (%)."),
 'Irrigate when about this much water has been used (inches)': (None, "This is the target depletion, TAW × MAD, once the roots are at full depth."),
 'Hours per irrigation': (None, "Needs the acres and the flow rate (to convert inches to hours)."),
 '5. For advisors (optional) – blank = crop library value': ("5. For growers & advisors (optional) – blank = crop library value", None),
 'Kc initial': (None, "0.05 to 1.30."), 'Kc full cover (peak)': (None, "0.05 to 1.30."), 'Kc end': (None, "0.05 to 1.30."),
 'Initial root depth (inches)': (None, "The root depth at planting. Roots stay at this depth until the end of the initial stage, then grow to the root depth to manage by full cover. Not deeper than the root depth to manage."),
}
q = rd(SH['Questions'])
for lab, (na, nb) in QA.items():
    r = qrow(lab)
    if na: q = set_s(q, f'A{r}', na)
    if nb: q = set_s(q, f'B{r}', nb)
if MODE == 'grower':
    q = set_s(q, 'A1', "Questions – set up your fields")
    q = set_s(q, 'A2', "Answer in the yellow cells. Leave a cell blank to use the usual value shown in grey.")
q, n0 = re.subn(r'(<formula1>0\.05</formula1>\s*<formula2>)2(</formula2>)', r'\g<1>1.3\2', q)
q = q.replace('between 0.05 and 2.00', 'between 0.05 and 1.30').replace('between 0.05 and 2.', 'between 0.05 and 1.30.')
wr(SH['Questions'], q); LOG.append(f'Questions texts; Kc validation max 1.3 ({n0})')
# ---------- 2. Field Data Kc check
f = rd(SH['Field Data'])
f, n1 = re.subn(r'(MAX\([A-G]\d+:[A-G]\d+\)(?:&gt;|>))2(\),(?:&quot;|")Kc values must be between 0\.05 and )2\.00', r'\g<1>1.3\g<2>1.30', f)
wr(SH['Field Data'], f); LOG.append(f'Field Data Kc check ({n1})')
# QLists help copy
x = rd(SH['QLists']); x = x.replace('0.05 to 2.00.', '0.05 to 1.30.'); wr(SH['QLists'], x)
# ---------- 3. Summary: J column, ETa/ETc
s = rd(SH['Summary'])
for r in range(9, 15):
    mk = CELL(f'K{r}').search(s); newj = re.sub(r'^<c r="K%d"' % r, f'<c r="J{r}"', mk.group(0))
    mj = CELL(f'J{r}').search(s); s = s[:mj.start()] + newj + s[mj.end():] if mj else add_cell(s, f'J{r}', newj)
    s = blank(s, f'K{r}'); s = s.replace(f'<mergeCell ref="K{r}:N{r}"/>', f'<mergeCell ref="J{r}:N{r}"/>')
s = s.replace('sqref="K10:N14"', 'sqref="J10:N14"'); nsw = 0
for r in range(18, 23):
    for a, b in (('G', 'H'), ('I', 'J')):
        for amp in ('&amp;', '&'):
            o = f'TEXT(${a}${r+32},"0.00"){amp}"/"{amp}TEXT(${b}${r+32},"0.00")'; n = f'TEXT(${b}${r+32},"0.00"){amp}"/"{amp}TEXT(${a}${r+32},"0.00")'
            if o in s: s = s.replace(o, n); nsw += 1
wr(SH['Summary'], s); LOG.append(f'Summary J moved; ETa/ETc swapped {nsw}')
# ---------- 4. Water Balance / Charts: stage dates; Charts H3:I6 hidden, no fill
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
        if 'applyNumberFormat' not in nx: nx = nx.replace('<xf ', '<xf applyNumberFormat="1" ', 1)
        xfs.append(nx); sid = len(xfs) - 1
        stl = stl.replace(xm.group(0), f'<cellXfs count="{len(xfs)}">' + ''.join(xfs) + '</cellXfs>'); wr(P('xl/styles.xml'), stl)
        for r in range(3, 7):
            for c in 'HI':
                m = CELL(f'{c}{r}').search(x); head = f'<c r="{c}{r}"'; attrs = re.sub(r'\ss="\d+"', '', m.group(1)) + f' s="{sid}"'
                x = x[:m.start()] + head + attrs + m.group(0)[len(head) + len(m.group(1)):] + x[m.end():]
    wr(SH[nm], x)
LOG.append('stage dates removed; Charts H3:I6 hidden')
# ---------- 5. other texts (exact cells)
def put(sheet, ref, old_sub, new_sub):
    t = WB[sheet][ref].value; assert isinstance(t, str) and old_sub in t, (sheet, ref, old_sub)
    p = SH[sheet]; wr(p, set_s(rd(p), ref, t.replace(old_sub, new_sub)))
put('Water Balance', 'A10', 'water used since field capacity', 'water used relative to field capacity')


t = WB['Charts']['A11'].value.replace('Root-zone depletion as in FAO-56 (2025) Figure 8.8: rain and irrigation', 'Rain and irrigation').replace('above the FAO RAW stress threshold (orange line)', 'above the crop depletion threshold (orange line)')
wr(SH['Charts'], set_s(rd(SH['Charts']), 'A11', t))
put('Charts', 'A57', ' Weeks start on the "From" date.', '')
put('Observations', 'J5', ' (Field Data tab, rows "… USED")', '')
o = rd(SH['Observations']); o = set_s(o, 'E4', 'Notes (optional)'); o = blank(blank(o, 'J13'), 'J14'); wr(SH['Observations'], o)
put('Summary', 'A43', 'comes from the Crops tab, or from the date you record', 'comes from the Crops tab, the date you enter on the Questions tab, or the date you record')
c2 = ("Reference values only. Choosing a crop on the Questions tab copies these values into that field (filled in, grey). To change a value for one field only, type it in section 5 of the Questions tab. Editing a row here changes the values of every field using that crop. "
      "Add your own crops in the yellow rows below the library (rows 17–28). Give each a name not already in the list, and pick its Group (Single-harvest annual). Each crop name must be unique – for your own version of a library crop, use a new name, e.g. 'Processing tomato – late planting'.")
x = rd(SH['Crops']); x = set_s(x, 'A2', c2)
a3 = WB['Crops']['A3'].value.replace('typical for the Fresno area', 'typical for the MAGSA region').replace("enter them in the advisors' section (5) of the Questions tab", 'enter them in section 5 of the Questions tab').replace('Verify with UC Cooperative Extension before use.', 'Verify with UC farm advisors before use.')
x = set_s(x, 'A3', a3)
C = WB['Crops']; n = 0
for r in range(5, 29):
    v = C[f'P{r}'].value
    if not isinstance(v, str) or not C[f'A{r}'].value: continue
    if MODE == 'grower': x = set_s(x, f'P{r}', "Check these values with your UC farm advisor before using them."); n += 1
    elif '(change it on Field Data)' in v: x = set_s(x, f'P{r}', v.replace('(change it on Field Data)', '(change it in section 5 of the Questions tab)')); n += 1
wr(SH['Crops'], x); LOG.append(f'Crops texts; notes {n}')
# ---------- 6. Lookups: lists to QLists, notes removed
L = WB['Lookups']; obs = [L[f'J{r}'].value for r in range(4, 11)]; grp = [L[f'L{r}'].value for r in range(4, 8)]
q = rd(SH['QLists']); q = set_s(q, 'B2020', L['J3'].value)
for i, v in enumerate(obs): q = set_s(q, f'C{2021+i}', v)
q = set_s(q, 'B2030', L['L3'].value)
for i, v in enumerate(grp):
    if v: q = set_s(q, f'C{2031+i}', v)
wr(SH['QLists'], q)
for nm, p in SH.items():
    x = rd(p); x2 = x.replace('Lookups!$J$4:$J$10', 'QLists!$C$2021:$C$2027').replace('Lookups!$L$4:$L$7', 'QLists!$C$2031:$C$2034')
    if x2 != x: wr(p, x2); LOG.append(f'repointed {nm}')
x = rd(SH['Lookups'])
for r in range(3, 11):
    for c in 'JKL': x = re.sub(r'<c r="%s%d"(?:[^>]*/>|[^>]*>.*?</c>)' % (c, r), f'<c r="{c}{r}"/>', x, 1, re.S)
x = re.sub(r'<mergeCell ref="J\d+:L\d+"/>', '', x)
x = set_s(x, 'A1', 'Reference tables (blue values may be adjusted for your soil type and irrigation system)'); x = set_s(x, 'G3', 'Irrigation system')
wr(SH['Lookups'], x)
for r in (21, 20, 19, 18): delete_row(d, 'Lookups', r)
SH = sheets(); LOG.append('Lookups lists moved; rows 18-21 deleted')
# ---------- 7. grower: Crops and Lookups hidden but not protected; structure locked; opens on Questions
if MODE == 'grower':
    for nm in ('Crops', 'Lookups'): wr(SH[nm], re.sub(r'<sheetProtection[^>]*/>', '', rd(SH[nm])))
    wb = rd(P('xl/workbook.xml'))
    tags = re.findall(r'<sheet [^>]*/>', wb); names = [html.unescape(re.search(r'name="([^"]+)"', t).group(1)) for t in tags]
    wb = re.sub(r'activeTab="\d+"', f'activeTab="{names.index("Questions")}"', wb); wr(P('xl/workbook.xml'), wb)
    for nm, p in SH.items():
        x = rd(p); x2 = x.replace(' tabSelected="1"', '')
        if nm == 'Questions': x2 = x2.replace('<sheetView ', '<sheetView tabSelected="1" ', 1)
        if x2 != x: wr(p, x2)
for nm, p in SH.items():   # drop empty mergeCells
    x = rd(p); x2 = re.sub(r'<mergeCells count="0"\s*/>|<mergeCells count="\d+">\s*</mergeCells>', '', x)
    if x2 != x: wr(p, x2)
wb = rd(P('xl/workbook.xml')); wb = re.sub(r'<calcPr([^>]*)/>', lambda m: '<calcPr' + re.sub(r'\sfullCalcOnLoad="\d"', '', m.group(1)) + ' fullCalcOnLoad="1"/>', wb); wr(P('xl/workbook.xml'), wb)
tmp = OUT + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, files in os.walk(d):
        for fn in files:
            full = os.path.join(root, fn); o.write(full, os.path.relpath(full, d))
os.replace(tmp, OUT); print(MODE, LOG)
