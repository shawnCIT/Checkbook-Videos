# Add to Vegetable/Field: (1) "How much water to put on each time?" choice, (2) Weekly Water Balance chart
import sys, os, re, zipfile, tempfile, html, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5')
from xmlh import set_s, set_f, CELL, style_at, add_cell
from rowins import insert_row; from rowdel import delete_row
import openpyxl
SRC, OUT, MODE = sys.argv[1:4]
TREE = '/home/claude/final22/Checkbook_Tree_Vine_English_FAO56-2025.xlsx'
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d); P = lambda p: os.path.join(d, p)
td = tempfile.mkdtemp(); zipfile.ZipFile(TREE).extractall(td); TP = lambda p: os.path.join(td, p)
rd = lambda p: open(p, encoding='utf8').read()
def wr(p, s): open(p, 'w', encoding='utf8').write(s)
def sheets(base=d):
    wb = rd(os.path.join(base, 'xl/workbook.xml')); rels = rd(os.path.join(base, 'xl/_rels/workbook.xml.rels'))
    return {html.unescape(m.group(1)): os.path.join(base, 'xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % m.group(2), rels).group(1).replace('/xl/', ''))
            for m in re.finditer(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb)}
T = openpyxl.load_workbook(TREE); LOG = []
# ================= 1. amount choice (Alfalfa: blank = refill) =================
SH = sheets(); W0 = openpyxl.load_workbook(SRC); Q0 = W0['Questions']
lab = {str(Q0.cell(r, 1).value or '').strip(): r for r in range(1, Q0.max_row + 1)}
rEff = lab['Irrigation efficiency (%)']; NEWR = rEff + 2
assert Q0.cell(NEWR, 1).value is None
insert_row(d, 'Questions', NEWR); SH = sheets()
q = rd(SH['Questions'])
mrow = re.search(r'<row r="%d"[^>]*?(?:/>|>.*?</row>)' % rEff, q, re.S).group(0)
cells = re.findall(r'<c r="([A-Z]+)%d"([^>]*?)(?:/>|>.*?</c>)' % rEff, mrow, re.S)
newcells = ''.join('<c r="%s%d"%s/>' % (c, NEWR, (re.search(r' s="\d+"', a).group(0) if re.search(r' s="\d+"', a) else '')) for c, a in cells)
q = re.sub(r'<row r="%d"/>' % NEWR, f'<row r="{NEWR}" ht="30" customHeight="1">{newcells}</row>', q, 1)
q = set_s(q, f'A{NEWR}', 'How much water to put on each time?')
q = set_s(q, f'B{NEWR}', 'Blank = refill to field capacity (default).')
wr(SH['Questions'], q)
ql = rd(SH['QLists'])
ql = set_s(ql, 'B54', '(blank)'); ql = set_s(ql, 'C54', 'Refill to field capacity (default)'); ql = set_f(ql, 'F54', 'C54')
ql = set_s(ql, 'B55', 'Fixed amount'); ql = set_s(ql, 'C55', 'Fixed amount'); ql = set_f(ql, 'F55', 'C55')
if MODE == 'grower':
    ql = set_s(ql, 'A216', 'amtPos'); ql = set_s(ql, 'A217', 'refill')
    for c in 'CDEFG':
        ql = set_f(ql, f'{c}216', f'IF(Questions!{c}{NEWR}="",0,IFERROR(MATCH(Questions!{c}{NEWR},$C$54:$C$55,0),IFERROR(MATCH(Questions!{c}{NEWR},$D$54:$D$55,0),IFERROR(MATCH(Questions!{c}{NEWR},$E$54:$E$55,0),0))))')
        ql = set_f(ql, f'{c}217', f'IF({c}216=2,0,1)')
    wr(SH['QLists'], ql)
    q = rd(SH['Questions'])
    dv = f'<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="C{NEWR}:G{NEWR}"><formula1>QL_Amt</formula1></dataValidation>'
    q = re.sub(r'<dataValidations count="(\d+)">', lambda m: f'<dataValidations count="{int(m.group(1))+1}">' + dv, q, 1)
    wr(SH['Questions'], q)
    wb = rd(P('xl/workbook.xml')); wb = wb.replace('<definedName name="QL_Crops"', '<definedName name="QL_Amt">QLists!$F$54:$F$55</definedName><definedName name="QL_Crops"', 1); wr(P('xl/workbook.xml'), wb)
    # Summary Net to apply and Water Balance T follow the choice (formulas from the analysis copy)
    s = rd(SH['Summary'])
    for i, c in enumerate('CDEFG'):
        r = 55 + i
        s = set_f(s, f'R{r}', f'IF(OR(Q{r}="IRRIGATE NOW",Q{r}="Irrigate soon",Q{r}="OK",Q{r}="IRRIGATE – LAST BEFORE CUTTING",LEFT(Q{r},4)="HOLD"),IF(N(QLists!${c}$217)=1,AU{r},IF(LEFT(Q{r},15)="IRRIGATE – LAST",MIN(AS{r},AR{r}),AR{r})),"")')
    wr(SH['Summary'], s)
    w = rd(SH['Water Balance'])
    for r in range(13, 379):
        if CELL(f'T{r}').search(w) and '<f' in CELL(f'T{r}').search(w).group(0):
            w = set_f(w, f'T{r}', f'IF(OR(LEFT(W{r},12)="IRRIGATE NOW",LEFT(W{r},13)="Irrigate soon",LEFT(W{r},15)="IRRIGATE – LAST"),IF(N(INDEX(QLists!$C$217:$G$217,$AD$3))=1,IF(ISNUMBER(AP{r}),AP{r},""),IF(ISNUMBER(AF{r}),IF(LEFT(W{r},15)="IRRIGATE – LAST",MIN(AE{r},AF{r}),AF{r}),"")),"")')
    wr(SH['Water Balance'], w)
else:
    W1 = openpyxl.load_workbook(SRC); oldr = [r for r in range(1, 80) if str(W1['Questions'].cell(r, 1).value or '').startswith('How much water each automatic irrigation')][0] + 1
    wr(SH['QLists'], ql)
    for nm_, p_ in SH.items():
        y_ = rd(p_); y2_ = re.sub(r'Questions!(\$?)([C-G])(\$?)%d(?!\d)' % oldr, lambda m: f'Questions!{m.group(1)}{m.group(2)}{m.group(3)}{NEWR}', y_)
        if y2_ != y_: wr(p_, y2_)
    ql = rd(SH['QLists'])
    for c in 'CDEFG':
        ql = set_f(ql, f'{c}216', f'IF(Questions!{c}{NEWR}="",0,IFERROR(MATCH(Questions!{c}{NEWR},$C$54:$C$55,0),IFERROR(MATCH(Questions!{c}{NEWR},$D$54:$D$55,0),IFERROR(MATCH(Questions!{c}{NEWR},$E$54:$E$55,0),0))))')
        ql = set_f(ql, f'{c}217', f'IF({c}216=2,0,1)')
    wr(SH['QLists'], ql)
    q = rd(SH['Questions']); q = q.replace(f'sqref="C{oldr}:G{oldr}"', f'sqref="C{NEWR}:G{NEWR}"'); wr(SH['Questions'], q)
    delete_row(d, 'Questions', oldr); SH = sheets()
for nm in ('Summary',):
    s = rd(SH[nm]); s = set_s(s, 'D9', 'Net to apply (in)'); s = set_s(s, 'R54', 'Net to apply (in)'); wr(SH[nm], s)
LOG.append(f'amount question row {NEWR}')
# ================= 2. Weekly Water Balance chart =================
TS = sheets(td); tcd = rd(TS['Chart Data']); cd = rd(SH['Chart Data'])
TCD = T['Chart Data']
for r in range(401, 455):
    st = style_at(cd, f'F{r}')
    for c in 'GHI':
        v = TCD[f'{c}{r}'].value
        if v is None: continue
        if isinstance(v, str) and v.startswith('='): cd = set_f(cd, f'{c}{r}', v[1:], style=st)
        else: cd = set_s(cd, f'{c}{r}', str(v), style=st)
for r, t in ((15, 'ETc act – crop water use (out)'), (16, 'Deep percolation (out)'), (17, 'Change in soil water (in − out)')):
    cd = set_s(cd, f'AD{r}', t, style=style_at(cd, 'AD14'))
wr(SH['Chart Data'], cd)
# chart part
c4 = rd(TP('xl/charts/chart4.xml')); c4 = re.sub(r'<c:numCache>.*?</c:numCache>', '', c4, flags=re.S); c4 = re.sub(r'<c:strCache>.*?</c:strCache>', '', c4, flags=re.S)
n = 1
while os.path.exists(P(f'xl/charts/chart{n}.xml')): n += 1
wr(P(f'xl/charts/chart{n}.xml'), c4)
ct = rd(P('[Content_Types].xml'))
ct = ct.replace('</Types>', f'<Override PartName="/xl/charts/chart{n}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>'); wr(P('[Content_Types].xml'), ct)
chrels = rd(SH['Charts'].replace('worksheets/', 'worksheets/_rels/') + '.rels'); drw = re.search(r'Target="\.\./drawings/(drawing\d+\.xml)"', chrels).group(1)
dr = rd(P(f'xl/drawings/{drw}')); drr = rd(P(f'xl/drawings/_rels/{drw}.rels'))
ids = [int(i) for i in re.findall(r'Id="rId(\d+)"', drr)]; rid = f'rId{max(ids)+1}'
drr = drr.replace('</Relationships>', f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart{n}.xml"/></Relationships>'); wr(P(f'xl/drawings/_rels/{drw}.rels'), drr)
tdr = rd(TP('xl/drawings/drawing1.xml')); anc = [a for a in re.findall(r'<xdr:twoCellAnchor.*?</xdr:twoCellAnchor>', tdr, re.S) if 'r:id="rId4"' in a][0]
maxid = max(int(i) for i in re.findall(r'<xdr:cNvPr id="(\d+)"', dr)); anc = re.sub(r'<xdr:cNvPr id="\d+"', f'<xdr:cNvPr id="{maxid+1}"', anc).replace('r:id="rId4"', f'r:id="{rid}"')
dr = dr.replace('</xdr:wsDr>', anc + '</xdr:wsDr>'); wr(P(f'xl/drawings/{drw}'), dr)
# Charts sheet note row 84 (merged A84:L84)
ch = rd(SH['Charts']); st = style_at(ch, 'A80')
note = T['Charts']['A84'].value
if not re.search(r'<row r="84"', ch):
    m = re.search(r'</sheetData>', ch); ch = ch[:m.start()] + '<row r="84" ht="63.95" customHeight="1"></row>' + ch[m.start():]
else: ch = re.sub(r'<row r="84"[^>]*?(/?)>', lambda mm: '<row r="84" ht="63.95" customHeight="1">' if mm.group(1) == '' else '<row r="84" ht="63.95" customHeight="1"></row>', ch, 1)
ch = set_s(ch, 'A84', note, style=st)
ch = re.sub(r'<mergeCells count="(\d+)">', lambda m: f'<mergeCells count="{int(m.group(1))+1}"><mergeCell ref="A84:L84"/>', ch, 1)
ch = re.sub(r'<dimension ref="A1:([A-Z]+)(\d+)"', lambda m: f'<dimension ref="A1:{m.group(1)}{max(int(m.group(2)), 103)}"', ch)
wb_ = rd(P('xl/workbook.xml')); wr(P('xl/workbook.xml'), wb_.replace('Charts!$A$1:$L$82', 'Charts!$A$1:$L$104'))
wr(SH['Charts'], ch); LOG.append(f'chart{n}.xml added ({rid}); Chart Data G:I weekly; Charts note A84')
wb = rd(P('xl/workbook.xml')); wb = re.sub(r'<calcPr([^>]*)/>', lambda m: '<calcPr' + re.sub(r'\sfullCalcOnLoad="\d"', '', m.group(1)) + ' fullCalcOnLoad="1"/>', wb); wr(P('xl/workbook.xml'), wb)
tmp = OUT + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, files in os.walk(d):
        for fn in files:
            full = os.path.join(root, fn); o.write(full, os.path.relpath(full, d))
os.replace(tmp, OUT); print(MODE, LOG)
