# Annual forage workbook from the finished Vegetable/Field copy (same engine): crop library, wording, demo
import sys, os, re, zipfile, tempfile, html, datetime as dt, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5'); from xmlh import set_s, set_f, style_at, CELL, add_cell
import openpyxl
SRC, OUT, MODE = sys.argv[1:4]
CB = '/home/claude/checkbooks/'
C = openpyxl.load_workbook(CB + 'Checkbook_Corn_Sorghum_silage_English_FAO56-2025.xlsx')['Crops']
WF = openpyxl.load_workbook(CB + 'Checkbook_Winter_forage_English_FAO56-2025.xlsx')['Crops']
WFW = openpyxl.load_workbook(CB + 'Checkbook_Winter_forage_English_FAO56-2025.xlsx', data_only=True)['Weather Log']
CI = openpyxl.load_workbook(CB + 'Checkbook_Corn_Sorghum_silage_English_FAO56-2025.xlsx')['Instructions']
WI = openpyxl.load_workbook(CB + 'Checkbook_Winter_forage_English_FAO56-2025.xlsx')['Instructions']
V = openpyxl.load_workbook(SRC)
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d); P = lambda p: os.path.join(d, p)
rd = lambda p: open(p, encoding='utf8').read()
def wr(p, s): open(p, 'w', encoding='utf8').write(s)
wbx = rd(P('xl/workbook.xml')); rels = rd(P('xl/_rels/workbook.xml.rels'))
SH = {html.unescape(m.group(1)): P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % m.group(2), rels).group(1).replace('/xl/', '')) for m in re.finditer(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wbx)}
def setn(x, ref, v, style=None):
    m = CELL(ref).search(x); st = style if style is not None else (style_at(x, ref) if m else None)
    new = f'<c r="{ref}"' + (f' s="{st}"' if st else '') + f'><v>{v}</v></c>'
    return x[:m.start()] + new + x[m.end():] if m else add_cell(x, ref, new)
def blank(x, ref, style=None):
    m = CELL(ref).search(x); st = style if style is not None else (style_at(x, ref) if m else None)
    new = f'<c r="{ref}"' + (f' s="{st}"' if st else '') + '/>'
    return x[:m.start()] + new + x[m.end():] if m else add_cell(x, ref, new)
def put(x, ref, v, style=None):
    if v is None: return blank(x, ref, style)
    if isinstance(v, str) and v.startswith('='): return set_f(x, ref, v[1:], style=style)
    if isinstance(v, (int, float)): return setn(x, ref, v, style)
    return set_s(x, ref, str(v), style=style)
# ---------- Crops library ----------
x = rd(SH['Crops'])
src_rows = [(C, 5), (C, 6), (C, 7), (WF, 5)]
lib_style = {col: style_at(x, f'{col}5') for col in 'ABCDEFGHIJKLMNOP'}
for i, (ws, sr) in enumerate(src_rows):
    r = 5 + i
    for k, col in enumerate('ABCDEFGHIJKLMN', 1):
        x = put(x, f'{col}{r}', ws.cell(sr, k).value, style_at(x, f'{col}{r}') or lib_style[col])
    x = set_f(x, f'O{r}', f'IF(M{r}="","",M{r})', style=style_at(x, f'O{r}') or lib_style['O'])
    note = ws.cell(sr, 16).value or ''
    note = note.replace('(Days with no irrigation before harvest – change it on Field Data)', '(Days with no irrigation before harvest – change it in section 5 of the Questions tab)').replace('section 3 of the Field Data tab', 'section 5 of the Questions tab').replace('on the Field Data tab', 'on the Questions tab')
    if MODE == 'grower': note = 'Check these values with your UC farm advisor before using them.'
    x = set_s(x, f'P{r}', note, style=style_at(x, f'P{r}') or lib_style['P'])
US = {col: style_at(x, f'{col}17') for col in 'ABCDEFGHIJKLMNOP'}
for r in range(9, 17):   # former library rows become yellow user rows
    for col in 'ABCDEFGHIJKMNP': x = blank(x, f'{col}{r}', US[col])
    x = set_f(x, f'L{r}', f'IF(A{r}="","",6)', style=US['L']); x = set_f(x, f'O{r}', f'IF(M{r}="","",M{r})', style=US['O'])
    x = re.sub(r'<row r="%d"([^>]*)>' % r, lambda m: f'<row r="{r}"' + re.sub(r'\s(?:ht|customHeight)="[^"]*"', '', m.group(1)) + ' ht="15" customHeight="1">', x, 1)
a2 = V['Crops']['A2'].value.replace('(rows 17–28)', '(rows 9–28)').replace("'Processing tomato – late planting'", "'Corn silage – late planting'")
x = set_s(x, 'A2', a2)
wr(SH['Crops'], x)
# ---------- wording ----------
TITLE = 'Annual forage (silage and winter forage)'
SEASON_LONG = "Start on 11/01 for winter forage, or for winter forage followed by silage corn or sorghum on the same field, so the file runs through 10/31 of the next year; for spring-planted silage corn or sorghum alone, 01/01 also works."
ins = V['Instructions']
def irow(col, pred):
    return [r for r in range(1, ins.max_row + 1) if isinstance(ins.cell(r, col).value, str) and pred(ins.cell(r, col).value)][0]
NEW = {}
NEW[f'B1'] = ins['B1'].value.replace('Field and vegetable crops', TITLE)
r = irow(2, lambda t: t.startswith('You type the daily grass reference ET'))
NEW[f'B{r}'] = ("You type the daily grass reference ET (ETo) and rainfall on the Weather Log tab. The sheet turns them into crop water use (ETc = Kc × ETo) and a daily soil water balance for each field, and the Summary tab says when to irrigate and how much. "
                "It is set up for annual forage in the MAGSA area – silage corn (single crop, spring planted, or double crop after the winter forage harvest), sorghum silage and winter small-grain forage – from planting to harvest. "
                "Tree and vine crops, field and vegetable crops, and alfalfa have their own workbooks. This workbook has no macros or scripts and needs no internet connection or account – your data stays on your own computer.")
r = irow(3, lambda t: t.startswith('On the Questions tab (the dark green tab), answer section 1'))
NEW[f'C{r}'] = ("On the Questions tab (the dark green tab), answer section 1 first – the season start date (required – the first day of the season you want to track). The file covers one year (366 days) from this date. "
                + SEASON_LONG + " Several fields can share one file. A double-cropped field uses two columns – one for the winter forage and one for the corn or sorghum that follows; each keeps its own soil water balance from its planting date.")
r = irow(3, lambda t: t.startswith("The crop's depletion tolerance"))
NEW[f'C{r}'] = re.sub(r'The Crops tab uses the FAO-56 \(2025\) Table 8\.2 value for each crop \([^)]*\)\.', 'The Crops tab uses the FAO-56 (2025) Table 8.2 values: 50% for corn, and 55% for sorghum and winter small grains (barley, oats, rye; 50% for wheat).', ins.cell(r, 3).value)
assert NEW[f'C{r}'] != ins.cell(r, 3).value
r = irow(3, lambda t: t.startswith('Default: set for each crop on the Crops tab'))
NEW[f'C{r}'] = ins.cell(r, 3).value.replace('for example 21 days for processing tomatoes and 7 for lettuce', '10 days for each library crop')
r = irow(2, lambda t: t == 'Irrigation systems'); NEW[f'B{r}'] = 'Irrigating silage and winter forage'
NEW[f'B{r+1}'] = CI['B104'].value + '\n' + WI['B104'].value
r = irow(2, lambda t: t.startswith('Crop coefficients, stage lengths, root depths'))
NEW[f'B{r}'] = ("Crop coefficients, stage lengths, root depths, and soil water values are approximate starting points from FAO-56 (2025: Table 6.2 for root depths, Table 8.2 for p) and published University of California (UC) research "
                "(UC ANR Pub. 8551 Managing Irrigated Corn during Drought; UC Drought Management – Corn; UC silage corn cost studies; UC forage sorghum trials; UC ANR Pub. 8208 Small Grain Production Manual; UC Small Grains research). "
                "Values in orange italics in the crop library (Crops tab) are estimates with no direct published source. Check them against current local UC Cooperative Extension guidance for your crops and varieties before relying on the results. The sheet uses a fixed p for each field (it does not adjust p for the day's ETc).")
x = rd(SH['Instructions'])
for k, v in NEW.items(): x = set_s(x, k, v)
wr(SH['Instructions'], x)
h = rd(SH['Help']); H = V['Help']
hr = [r for r in range(1, 20) if H.cell(r, 2).value == 'Season start'][0]
h = set_s(h, f'C{hr}', "The first day the workbook tracks. The file covers one year (366 days) from this date. " + SEASON_LONG)
wr(SH['Help'], h)
s = rd(SH['Setup']); s = set_s(s, 'C8', "REQUIRED – First day this workbook tracks. " + SEASON_LONG + " The Weather Log dates follow this date; if you change it later, re-enter the ETo and rain."); wr(SH['Setup'], s)
ql = rd(SH['QLists']); ql = set_s(ql, 'B416', "Required. The first day the workbook tracks. Use November 1 for winter forage, or for winter forage followed by silage corn or sorghum on the same field; January 1 also works for spring-planted silage corn or sorghum alone."); wr(SH['QLists'], ql)
# ---------- Questions demo ----------
q = rd(SH['Questions'])
q = set_f(q, 'B5', 'HYPERLINK("#HC_season","Required. Usually 11/01 (01/01 for summer silage only). → More")')
q = setn(q, 'C5', (dt.date(2020, 11, 1) - dt.date(1899, 12, 30)).days)
FIELDS = [('Field 7 winter forage', 'Winter small-grain forage (soft dough)', 'Border / flood'),
          ('Field 7 corn after forage', 'Corn silage, double crop (after winter forage)', 'Furrow'),
          ('Field 3 corn silage', 'Corn silage, single crop (spring planted)', 'Furrow')]
for col, (nm, crop, sysn) in zip('CDE', FIELDS):
    q = set_s(q, f'{col}12', nm); q = set_s(q, f'{col}14', crop); q = set_s(q, f'{col}19', 'Sandy loam'); q = set_s(q, f'{col}22', sysn)
wr(SH['Questions'], q)
# ---------- Weather Log (11/01/2020 – 11/01/2021) ----------
w = rd(SH['Weather Log'])
for i in range(366):
    r = 5 + i; eto, rain = WFW.cell(r, 2).value, WFW.cell(r, 3).value
    w = put(w, f'B{r}', eto); w = put(w, f'C{r}', rain); w = blank(w, f'D{r}')
wr(SH['Weather Log'], w)
# selected field on Water Balance and Charts
for nm in ('Water Balance', 'Charts'):
    y = rd(SH[nm]); y = set_s(y, 'C3', 'F02 – Field 7 corn after forage'); wr(SH[nm], y)
wbx = rd(P('xl/workbook.xml')); wbx = re.sub(r'<calcPr([^>]*)/>', lambda m: '<calcPr' + re.sub(r'\sfullCalcOnLoad="\d"', '', m.group(1)) + ' fullCalcOnLoad="1"/>', wbx); wr(P('xl/workbook.xml'), wbx)
with zipfile.ZipFile(OUT + '.tmp', 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, fs in os.walk(d):
        for fn in fs: o.write(os.path.join(root, fn), os.path.relpath(os.path.join(root, fn), d))
os.replace(OUT + '.tmp', OUT); print(MODE, 'Instructions cells', len(NEW))
