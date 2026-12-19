import sys, os, re, zipfile, tempfile, html, json
sys.path.insert(0, '/home/claude/m5'); from rowdel import delete_row; from xmlh import set_s, CELL, add_cell, style_at
SRC, OUT, MODE = sys.argv[1:4]          # MODE = grower | analysis
d = tempfile.mkdtemp(); z = zipfile.ZipFile(SRC); z.extractall(d); P = lambda p: os.path.join(d, p)
rd = lambda p: open(p, encoding='utf8').read()
def wr(p, s): open(p, 'w', encoding='utf8').write(s)
LOG = []
def sheets():
    wb = rd(P('xl/workbook.xml')); rels = rd(P('xl/_rels/workbook.xml.rels'))
    return {html.unescape(m.group(1)): P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % m.group(2), rels).group(1).replace('/xl/', ''))
            for m in re.finditer(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb)}
SH = sheets()
# ---------- 1. texts
FULL = []   # (old full text, new full text)
if MODE == 'analysis':   # port the user's grower edits (old -> new), skipping texts that differ in the analysis copy
    for s, c, o, n in json.load(open('/home/claude/u1/tchg.json')):
        if (s, c) in (('Questions', 'A1'), ('Questions', 'A2'), ('Irrigation Log', 'A2')): continue
        pass
FIX = [  # grammar / typo fixes on the user's new texts
 ("Optional. Needed only to log irrigation in gallons, acre-feet, or hours, and calculate inches to ac-ft.", "Optional. Needed only to log irrigation in gallons, acre-feet or hours, and to convert inches to acre-feet."),
 ("Young trees and vines use less water and have shallower roots. Leave the cell Blank if the orchard is mature. The list ends the year before the crop is mature; the values for each leaf year are on the Crops tab.",
  "Young trees and vines use less water and have shallower roots. Leave the cell blank if the orchard or vineyard is mature. The list ends the year before the crop is mature; the values for each leaf year are on the Crops tab."),
 ("Check the MAGSA soil map for your orchard soil types. Squeeze a handful of moist soil, then press it between your thumb and finger to form a ribbon; choose the description that fits best. ",
  "Check the MAGSA soil map for the soil types in your orchard or vineyard. Squeeze a handful of moist soil, then press it between your thumb and finger to form a ribbon; choose the description that fits best."),
 ("Drip/microsprinkler area wetted by irrigation (%): ", "      Drip or microsprinkler: area wetted by irrigation (%)"),
 ("Flow rate unit (if flow rate is given above)", "Flow rate unit (if a flow rate is given above)"),
 ("This is the target depletion, TAW × MAD", "This is the target depletion, TAW × MAD."),
 ("0.05 to 1.3.", "0.05 to 1.30."),
 ("0.05 to 2.00.", "0.05 to 1.30."),
 ("the effective depth of the root zone at planting or germination.", "The effective root-zone depth at the start of the season. For trees and vines it is normally the same as the root depth to manage."),
 ("(leaf drop) or date you entered in the Questions tab, or from the date you record", "(leaf drop), the date you enter on the Questions tab, or the date you record"),
 ("Stress begins when root-zone soil water is depleted past a crop-specific threshold (FAO Readily Available Water (RAW) = TAW × p), where p is the crop-specific threshold. When crops experience water stress, the water stress coefficient (Ks) falls below 1, and the crop uses less than full ETc.",
  "Stress begins when the root-zone depletion passes the readily available water (FAO RAW = TAW × p, where p is the crop-specific depletion threshold). Under water stress the water stress coefficient (Ks) falls below 1 and the crop uses less than full ETc."),
 ("ETc (crop ET under standard conditions, unstressed, well-watered crop) = Kc × ETo; ETa (actual crop ET, ETa) =", "ETc (crop ET under standard conditions: an unstressed, well-watered crop) = Kc × ETo; ETa (actual crop ET, shown as ETc act in the tables) ="),
 ("from leafout (the date used on Field Data) to the latest weather date, and stop at the end of the season.", "from leafout (the leafout date used for the block) to the latest weather date; they stop at the end of the season."),
 ("Select the right Zone from MAGSA weather station network for your location.", "Select the zone of the MAGSA weather station network that covers your location."),
 ("Irrigation comes early in the day, so the blue line drops at the start of the day with water", "Rain and irrigation come early in the day, so the blue line drops at the start of a day with water"),
 ("type it in section 5 (Your own values) on the Questions tab", "type it in section 5 of the Questions tab"),
 (' (Field Data tab, rows "… USED")', ''),
 ("ETc / ETa, latest day (in)", "ETa / ETc, latest day (in)"),
 ("ETc / ETa, last 7 days (in)", "ETa / ETc, last 7 days (in)"),
]
FULLD = {"Answer in the yellow cells. Leave a cell blank to use the usual value shown in grey. ": "Answer in the yellow cells. Leave a cell blank to use the usual value shown in grey."}
if MODE == 'analysis':
    import openpyxl as _ox
    _a = _ox.load_workbook(SRC)
    for s_, c_, o_, n_ in json.load(open('/home/claude/u1/tchg.json')):
        if (s_, c_) in (('Questions', 'A1'), ('Questions', 'A2'), ('Irrigation Log', 'A2')): continue
        col = re.match(r'[A-Z]+', c_).group(0); r_ = int(c_[len(col):])
        if s_ == 'Questions' and r_ >= 37: r_ += 3
        ref = f'{col}{r_}'
        if str(_a[s_][ref].value) != o_: LOG.append(f'skip {s_}!{ref}'); continue
        p_ = SH[s_]; x_ = rd(p_); m_ = CELL(ref).search(x_)
        if n_ == 'None':
            st_ = re.search(r'\ss="\d+"', m_.group(1)); x_ = x_[:m_.start()] + f'<c r="{ref}"{st_.group(0) if st_ else ""}/>' + x_[m_.end():]
        else: x_ = set_s(x_, ref, n_)
        wr(p_, x_)
    LOG.append('ported user edits by cell')
HIT = {}
def fix(t):
    if t in FULLD: HIT[t[:40]] = HIT.get(t[:40], 0) + 1; t = FULLD[t]
    for o, n in FIX:
        if o in t: HIT[o[:40]] = HIT.get(o[:40], 0) + 1; t = t.replace(o, n)
    return t
for p in [P('xl/sharedStrings.xml')] + list(SH.values()):
    if not os.path.exists(p): continue
    s = rd(p)
    s2 = re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)', lambda m: m.group(1) + html.escape(fix(html.unescape(m.group(2))), quote=False) + m.group(3), s)
    # rich-text shared strings: whole <si> text could be split in runs – handle plain <si><t> only (checked below)
    if s2 != s: wr(p, s2)
# ---------- 2. Questions: delete the "Irrigate today ..." result row
import openpyxl
qws = openpyxl.load_workbook(SRC)['Questions']
row = [r for r in range(1, 80) if str(qws.cell(r, 1).value or '').startswith('Irrigate today when about this much water')][0]
kc_rows = [r for r in range(1, 80) if str(qws.cell(r, 1).value or '') in ('Kc at leafout', 'Kc full cover (peak)', 'Kc at end of season')]
delete_row(d, 'Questions', row); LOG.append(f'Questions row {row} deleted')
SH = sheets()
q = rd(SH['Questions']); k1, k3 = kc_rows[0] - 1, kc_rows[-1] - 1
q, n0 = re.subn(r'(<dataValidation [^>]*>\s*<formula1>0\.05</formula1>\s*<formula2>)2(</formula2>)', r'\g<1>1.3\2', q)
q = q.replace('Kc must be between 0.05 and 2', 'Kc must be between 0.05 and 1.3')
wr(SH['Questions'], q); LOG.append(f'Kc validation rows {k1}-{k3}: max 1.3 ({n0} rule)')
fdp = SH['Field Data']; f = rd(fdp)
n1 = f.count('MAX(C98:C100)>2),')
for c in 'CDEFG': f = f.replace(f'MAX({c}98:{c}100)&gt;2),', f'MAX({c}98:{c}100)&gt;1.3),').replace(f'MAX({c}98:{c}100)>2),', f'MAX({c}98:{c}100)>1.3),')
f = f.replace('Kc values must be between 0.05 and 2.00', 'Kc values must be between 0.05 and 1.30')
wr(fdp, f)
# ---------- 3. Summary: drop empty column J of "Today – what to do" (move K:N -> J:N); swap ETc/ETa order
sp = SH['Summary']; s = rd(sp)
for r in range(9, 15):
    mk = CELL(f'K{r}').search(s); kcell = mk.group(0)
    newj = re.sub(r'^<c r="K%d"' % r, f'<c r="J{r}"', kcell)
    mj = CELL(f'J{r}').search(s)
    s = s[:mj.start()] + newj + s[mj.end():] if mj else add_cell(s, f'J{r}', newj)
    mk = CELL(f'K{r}').search(s); kst = re.search(r'\ss="\d+"', mk.group(1)); s = s[:mk.start()] + f'<c r="K{r}"{kst.group(0) if kst else ""}/>' + s[mk.end():]
    s = s.replace(f'<mergeCell ref="K{r}:N{r}"/>', f'<mergeCell ref="J{r}:N{r}"/>')
s = s.replace('sqref="K10:N14"', 'sqref="J10:N14"')
nsw = 0
for r in range(18, 23):
    for col, a, b in (('F', 'G', 'H'), ('G', 'I', 'J')):
        o = f'TEXT(${a}${r+32},"0.00")&amp;"/"&amp;TEXT(${b}${r+32},"0.00")'; n = f'TEXT(${b}${r+32},"0.00")&amp;"/"&amp;TEXT(${a}${r+32},"0.00")'
        if o in s: s = s.replace(o, n); nsw += 1
        o2 = o.replace('&amp;', '&'); n2 = n.replace('&amp;', '&')
        if o2 in s: s = s.replace(o2, n2); nsw += 1
wr(sp, s); LOG.append(f'Summary J moved; ETa/ETc swapped in {nsw} cells')
# ---------- 4. Water Balance and Charts: remove the Stage dates line; Charts helper H3:I6 hidden
for nm in ('Water Balance', 'Charts'):
    p = SH[nm]; x = rd(p)
    for ref in ('A5', 'C5'):
        m = CELL(ref).search(x); st = re.search(r'\ss="\d+"', m.group(1)); x = x[:m.start()] + f'<c r="{ref}"{st.group(0) if st else ""}/>' + x[m.end():]
    if nm == 'Charts':
        stl = rd(P('xl/styles.xml'))
        if 'formatCode=";;;"' not in stl:
            nf = re.search(r'<numFmts count="(\d+)">', stl)
            nid = 300
            stl = stl.replace(nf.group(0), f'<numFmts count="{int(nf.group(1))+1}"><numFmt numFmtId="{nid}" formatCode=";;;"/>') if nf else stl.replace('<fonts', f'<numFmts count="1"><numFmt numFmtId="{nid}" formatCode=";;;"/></numFmts><fonts', 1)
        else: nid = int(re.search(r'numFmtId="(\d+)" formatCode=";;;"', stl).group(1))
        xm = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', stl, re.S); xfs = re.findall(r'<xf [^>]*?(?:/>|>.*?</xf>)', xm.group(2), re.S)
        cache = {}
        for r in range(3, 7):
            for c in 'HI':
                m = CELL(f'{c}{r}').search(x); st = int(re.search(r'\ss="(\d+)"', m.group(1)).group(1)) if re.search(r'\ss="(\d+)"', m.group(1)) else 0
                if st not in cache:
                    nx = re.sub(r'numFmtId="\d+"', f'numFmtId="{nid}"', xfs[st]) if 'numFmtId' in xfs[st] else xfs[st].replace('<xf ', f'<xf numFmtId="{nid}" ', 1)
                    if 'applyNumberFormat' not in nx: nx = nx.replace('<xf ', '<xf applyNumberFormat="1" ', 1)
                    xfs.append(nx); cache[st] = len(xfs) - 1
                head = f'<c r="{c}{r}"'; attrs = re.sub(r'\ss="\d+"', '', m.group(1)) + f' s="{cache[st]}"'
                x = x[:m.start()] + head + attrs + m.group(0)[len(head) + len(m.group(1)):] + x[m.end():]
        stl = stl.replace(xm.group(0), f'<cellXfs count="{len(xfs)}">' + ''.join(xfs) + '</cellXfs>'); wr(P('xl/styles.xml'), stl)
    wr(p, x)
LOG.append('Stage dates removed; Charts H3:I6 hidden')
# ---------- 5. Crops notes (grower only)
if MODE == 'grower':
    p = SH['Crops']; x = rd(p)
    gen_o = "Values are typical for mature, clean-floor orchards and vineyards in the MAGSA region (FAO-56, 2025 revision, and UC research). Check with your UC farm advisor or irrigation consultant before changing them."
    gen_ah = "Young-block values: UC young-orchard handbook (almond, walnut, pistachio) and general UC values for the other crops. Change them to suit your block."
    sto = style_at(x, 'O5')
    for r in range(5, 29):
        for c in ('O', 'AH'):
            m = CELL(f'{c}{r}').search(x)
            if m:
                st = re.search(r'\ss="\d+"', m.group(1)); x = x[:m.start()] + f'<c r="{c}{r}"{st.group(0) if st else ""}/>' + x[m.end():]
    x = set_s(x, 'O5', gen_o); x = set_s(x, 'AH5', gen_ah)
    x = x.replace('width="113.42578125"', 'width="60"').replace('<col min="34" max="34" width="90"', '<col min="34" max="34" width="60"')
    wr(p, x); LOG.append('Crops notes condensed')
    # re-protect Crops and lock the workbook structure
    if '<sheetProtection' not in x:
        x = rd(p); prot = '<sheetProtection sheet="1" objects="1" scenarios="1"/>'
        x = x.replace('</sheetData>', '</sheetData>' + prot, 1); wr(p, x)
    wb = rd(P('xl/workbook.xml'))
    if '<workbookProtection' not in wb:
        wb = wb.replace('<bookViews>', '<workbookProtection lockStructure="1"/><bookViews>', 1); wr(P('xl/workbook.xml'), wb)
    LOG.append('Crops protected; structure locked')
wb = rd(P('xl/workbook.xml')); wb = re.sub(r'<calcPr([^>]*)/>', lambda m: '<calcPr' + re.sub(r'\sfullCalcOnLoad="\d"', '', m.group(1)) + ' fullCalcOnLoad="1"/>', wb); wr(P('xl/workbook.xml'), wb)
tmp = OUT + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, files in os.walk(d):
        for fn in files:
            full = os.path.join(root, fn); arc = os.path.relpath(full, d)
            o.write(full, arc)
os.replace(tmp, OUT)
print(MODE, LOG); print('text hits', HIT)
