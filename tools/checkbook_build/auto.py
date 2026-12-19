"""auto.py FAMILY IN.xlsx OUT.xlsx -> analysis version: the sheet irrigates automatically and fills the Irrigation Log.
FAMILY: veg | silage | winter | tree | alfalfa.  IN = English workbook built with build_qx MODE auto (+ design_logs, fix_refs)."""
import sys, re, os, json, zipfile, tempfile, html
import openpyxl
from openpyxl.utils import get_column_letter as gl, column_index_from_string as ci

FAMILY, SRC, OUT = sys.argv[1:4]
ALF, TREE = FAMILY == 'alfalfa', FAMILY == 'tree'
RJ = json.load(open(SRC + '.rows.json')); HR = RJ['HR']
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d)
P = lambda p: os.path.join(d, p)
rd = lambda p: open(P(p), encoding='utf8').read()
def wr(p, s): open(P(p), 'w', encoding='utf8').write(s)
esc = lambda s: html.escape(s, quote=False)
unesc = html.unescape
wbx, rels = rd('xl/workbook.xml'), rd('xl/_rels/workbook.xml.rels')
def spath(name):
    rid = re.search(r'<sheet [^>]*name="%s"[^>]*r:id="([^"]+)"' % re.escape(name), wbx).group(1)
    return 'xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', '')
WB = openpyxl.load_workbook(SRC)
FC = 'CDEFG'

# ------------------------------------------------------------------ layout of this family
BLOCK = 21 if ALF else 18
FDR = dict(start=93, end=96, eff=116, label=92) if ALF else (dict(start=87, end=90, eff=104, label=86) if TREE else dict(start=84, end=88, eff=104, label=83))
fdws = WB['Field Data']
assert fdws.cell(FDR['eff'], 1).value == 'Application efficiency used' and fdws.cell(FDR['label'], 1).value == 'Irrigation Log label'
assert str(fdws.cell(FDR['start'], 1).value).endswith('USED') and str(fdws.cell(FDR['end'], 1).value).endswith('USED')
dcws = WB['Daily Calc']
def dcol(f, off): return gl(6 + f * BLOCK + off)            # field f = 0..4
for f in range(5):
    assert dcws[f'{dcol(f, 9)}4'].value.endswith('Net irr. (in)'), dcws[f'{dcol(f, 9)}4'].value
    assert dcws[f'{dcol(f, 4)}4'].value.endswith('Target depletion (in)')
    assert dcws[f'{dcol(f, BLOCK - 1)}4'].value.endswith('Irrigation window')
LASTC = dcws.max_column
HC = [gl(LASTC + 2 + k) for k in range(6)]                   # helpers: running count of fields irrigated that day (5) + cumulative
FDQ = lambda X, r: f"'Field Data'!${X}${r}"

def onet(f, r):
    X = FC[f]; c = lambda off: f'{dcol(f, off)}{r}'
    H, J, K, L = c(2), c(4), c(5), c(6)
    Dm = f'MAX({L}-N($D{r}),0)'
    refill = f'N(QLists!${X}${HR["refill"]})=1'
    last = f'QLists!${X}${HR["lastIrr"]}'
    no = [f'$A{r}<{FDQ(X, FDR["start"])}', f'$A{r}>={FDQ(X, FDR["end"])}', f'AND(ISNUMBER({last}),$A{r}>{last})']
    if ALF:
        W, Xn, Z = c(17), c(18), c(20)
        no += [f'{Z}<>""', f'AND({FDQ(X, 98)}="Yes",$A{r}>=N({FDQ(X, 96)})-N({FDQ(X, 111)}))']
    elif not TREE:
        no += [f'{c(17)}="DRY-DOWN"']
    lastpart = '0'
    if ALF:
        eto7 = f'IFERROR(AVERAGEIFS($B$5:$B$370,$A$5:$A$370,">="&($A{r}-7),$A$5:$A$370,"<"&$A{r}),N($B{r}))'
        kc = dcol(f, 0)
        HAY = (f'IF({FDQ(X,98)}="Yes",(N({FDQ(X,105)})*N({FDQ(X,112)})+(N({FDQ(X,106)})-N({FDQ(X,105)}))*(MAX(0,MIN(N({FDQ(X,112)}),N({FDQ(X,109)}))-N({FDQ(X,108)}))'
               f'*(MAX(0,MIN(N({FDQ(X,112)}),N({FDQ(X,109)}))-N({FDQ(X,108)}))-1)/2/MAX(1,N({FDQ(X,109)})-N({FDQ(X,108)}))+MAX(0,N({FDQ(X,112)})-N({FDQ(X,109)})))),0)')
        AL = f'{Dm}+{eto7}*(SUMIFS(${kc}$5:${kc}$370,$A$5:$A$370,">="&$A{r},$A$5:$A$370,"<"&{Xn})+{HAY})'
        lastpart = (f'IF(AND({FDQ(X,98)}="Yes",ISNUMBER({Xn}),$A{r}=N({Xn})-N({FDQ(X,111)})-1,N({FDQ(X,117)})>=0,{Dm}>0.05,{Dm}>=N({FDQ(X,117)})*N({FDQ(X,118)}),'
                    f'OR(N({FDQ(X,117)})=0,{AL}>={J})),IF({refill},MIN({H},{Dm}),MIN({Dm},{J})),0)')
    return (f'IF({K}="","",IF(OR({L}="",NOT(ISNUMBER({J})),N({J})<=0),0,IF(OR({",".join(no)}),0,'
            f'IF({Dm}>={J},IF({refill},MIN({H},{Dm}),{J}),{lastpart}))))')

def balanced(f):
    dep = 0
    for part in re.split(r'("(?:[^"]|"")*")', f)[::2]:
        for ch in part:
            dep += (ch == '(') - (ch == ')')
            if dep < 0: return False
    return dep == 0
CELL = lambda ref: re.compile(r'<c r="%s"(?=[ />])([^>]*?)(?:/>|>[\s\S]*?</c>)' % ref)
def set_f(x, ref, f, style=None):
    assert balanced(f), (ref, f[:200])
    m = CELL(ref).search(x)
    attrs = re.sub(r'\s+t="[^"]*"', '', m.group(1)) if m else ''
    if style is not None: attrs = re.sub(r'\s+s="\d+"', '', attrs) + f' s="{style}"'
    new = f'<c r="{ref}"{attrs}><f>{esc(f)}</f></c>'
    if m: return x[:m.start()] + new + x[m.end():]
    return add_cell(x, ref, new)
def set_s(x, ref, text, style=None):
    m = CELL(ref).search(x)
    attrs = re.sub(r'\s+t="[^"]*"', '', m.group(1)) if m else ''
    if style is not None: attrs = re.sub(r'\s+s="\d+"', '', attrs) + f' s="{style}"'
    new = f'<c r="{ref}"{attrs} t="inlineStr"><is><t xml:space="preserve">{esc(text)}</t></is></c>'
    if m: return x[:m.start()] + new + x[m.end():]
    return add_cell(x, ref, new)
def add_cell(x, ref, new):
    col, row = re.match(r'([A-Z]+)(\d+)', ref).groups(); row = int(row)
    m = re.search(r'<row r="%d"([^>]*?)(/>|>([\s\S]*?)</row>)' % row, x)
    if not m:
        nxt = [int(n) for n in re.findall(r'<row r="(\d+)"', x) if int(n) > row]
        pos = x.index(f'<row r="{min(nxt)}"') if nxt else x.index('</sheetData>')
        return x[:pos] + f'<row r="{row}">{new}</row>' + x[pos:]
    body = m.group(3) or ''
    cells = re.findall(r'<c r="[A-Z]+\d+"[^>]*?(?:/>|>[\s\S]*?</c>)', body) + [new]
    cells.sort(key=lambda c: ci(re.match(r'<c r="([A-Z]+)', c).group(1)))
    return x[:m.start()] + f'<row r="{row}"{m.group(1).rstrip("/")}>' + ''.join(cells) + '</row>' + x[m.end():]
def style_at(x, ref):
    m = CELL(ref).search(x); s = re.search(r'\ss="(\d+)"', m.group(1)) if m else None
    return s.group(1) if s else None

# ------------------------------------------------------------------ Daily Calc: automatic net irrigation + helpers
dp = spath('Daily Calc'); x = rd(dp)
for f in range(5):
    col = dcol(f, 9)
    for r in range(5, 371): x = set_f(x, f'{col}{r}', onet(f, r))
hs = style_at(x, f'{dcol(0, 9)}6')
labels = [f'F0{f+1} irrigated – running count that day (helper)' for f in range(5)] + ['Irrigations to date, all fields (helper)']
hdr_style = style_at(x, f'{dcol(0, 9)}4')
for k, h in enumerate(HC): x = set_s(x, f'{h}4', labels[k], hdr_style)
for r in range(5, 371):
    for f in range(5):
        prev = f'{HC[f-1]}{r}+' if f else ''
        x = set_f(x, f'{HC[f]}{r}', f'{prev}IF(N({dcol(f, 9)}{r})>0,1,0)', hs)
    x = set_f(x, f'{HC[5]}{r}', (f'{HC[5]}{r-1}+' if r > 5 else '') + f'{HC[4]}{r}', hs)
wr(dp, x)
CUM = f"'Daily Calc'!${HC[5]}$5:${HC[5]}$370"
ROWS = f"'Daily Calc'!${HC[0]}$5:${HC[4]}$370"

# ------------------------------------------------------------------ Irrigation Log: filled in by the sheet
lp = spath('Irrigation Log'); x = rd(lp); lws = WB['Irrigation Log']
assert lws['A4'].value == 'Date' and lws['B4'].value.startswith('Field') and lws['G4'].value.startswith('Inches applied')
HP, HQ = gl(lws.max_column + 2), gl(lws.max_column + 3)
sA = re.search(r'\ss="(\d+)"', CELL('A5').search(rd(dp)).group(1)).group(1)     # grey date style of Daily Calc column A
sT, sN = style_at(x, 'F5'), style_at(x, 'G5')
ocols = [dcol(f, 9) for f in range(5)]
for i in range(1, 301):
    r = 4 + i; Pc, Qc = f'{HP}{r}', f'{HQ}{r}'
    x = set_f(x, Pc, f'IF({i}>MAX({CUM}),"",IFERROR(MATCH({i - 1},{CUM},1),0)+1)')
    x = set_f(x, Qc, f'IF({Pc}="","",IFERROR(MATCH({i}-IF({Pc}>1,INDEX({CUM},{Pc}-1),0)-1,INDEX({ROWS},{Pc},0),1),0)+1)')
    net = 'CHOOSE(' + Qc + ',' + ','.join(f"INDEX('Daily Calc'!${c}$5:${c}$370,{Pc})" for c in ocols) + ')'
    x = set_f(x, f'A{r}', f"IF({Pc}=\"\",\"\",INDEX('Daily Calc'!$A$5:$A$370,{Pc}))", sA)
    x = set_f(x, f'B{r}', f"IF({Pc}=\"\",\"\",INDEX('Field Data'!$C${FDR['label']}:$G${FDR['label']},1,{Qc}))", sT)
    x = set_f(x, f'C{r}', f"IF({Pc}=\"\",\"\",{net}/INDEX('Field Data'!$C${FDR['eff']}:$G${FDR['eff']},1,{Qc}))", sN)
    x = set_f(x, f'D{r}', f'IF({Pc}="","","Gross inches")', sT)
    x = set_f(x, f'E{r}', f'IF({Pc}="","","Automatic")', sT)
# validations on the typing columns go; helper columns hidden
def keep_dv(sq):
    for part in sq.split():
        m = re.match(r'([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?', part)
        c1, r1 = m.group(1), int(m.group(2)); c2 = m.group(3) or c1
        if r1 >= 5 and ci(c1) <= 9 and ci(c2) >= 1 and ci(c1) <= ci('I'): return False
    return True
x = re.sub(r'<dataValidation [^>]*sqref="([^"]+)"[^>]*>[\s\S]*?</dataValidation>', lambda m: m.group(0) if keep_dv(m.group(1)) else '', x)
x = re.sub(r'<x14:dataValidation\b[\s\S]*?</x14:dataValidation>', lambda m: m.group(0) if keep_dv(re.search(r'<xm:sqref>(.*?)</xm:sqref>', m.group(0)).group(1)) else '', x)
n1 = len(re.findall(r'<dataValidation ', x)); x = re.sub(r'<dataValidations count="\d+">', f'<dataValidations count="{n1}">', x)
x = re.sub(r'<dataValidations count="0">\s*</dataValidations>', '', x)
n2 = len(re.findall(r'<x14:dataValidation ', x))
if n2 == 0: x = re.sub(r'<ext [^>]*>\s*<x14:dataValidations\b[^>]*>\s*</x14:dataValidations>\s*</ext>', '', x)
else: x = re.sub(r'(<x14:dataValidations\b[^>]*?)count="\d+"', lambda m: m.group(1) + f'count="{n2}"', x)
x = re.sub(r'<extLst>\s*</extLst>', '', x)
x = x.replace('</cols>', f'<col min="{ci(HP)}" max="{ci(HQ)}" width="10" hidden="1" customWidth="1"/></cols>', 1)
x = set_s(x, f'{HP}4', 'Day # (helper)'); x = set_s(x, f'{HQ}4', 'Field # (helper)')
x = set_s(x, 'A1', 'Irrigation Log – filled in automatically (analysis version)')
x = set_s(x, 'A2', "Do not type here. Each morning, for each field, the sheet irrigates when the depletion (after that day's rain) has reached the target depletion – the amount you chose on the Questions tab (target amount or refill to field capacity) – except in the no-irrigation days before harvest or a cutting and after the last irrigation date. Rows are in date order; amounts are gross inches (net ÷ efficiency).")
x = set_f(x, 'G3', f'IF(MAX({CUM})>300,"Only the first 300 of "&MAX({CUM})&" irrigations are listed; the Summary and the water balance use all of them.","")', style_at(x, 'A3'))
wr(lp, x)

# ------------------------------------------------------------------ Summary: season totals from the water balance (no 300-row limit)
sp = spath('Summary'); x = rd(sp); sws = WB['Summary']
TS = [r for r in range(1, sws.max_row + 1) if str(sws.cell(r, 1).value or '').startswith('Calculation table')][0]
def call_span(f, start):
    i = f.index('(', start); dep = 0
    for j in range(i, len(f)):
        dep += (f[j] == '(') - (f[j] == ')')
        if dep == 0: return start, j + 1
cnt = 0
for r in range(TS + 2, TS + 7):
    for c in range(1, sws.max_column + 1):
        v = sws.cell(r, c).value
        if not (isinstance(v, str) and v.startswith('=') and "'Irrigation Log'" in v and 'Pre-irrigation"' not in v.replace('"<>Pre-irrigation"', '')): continue
        f = v[1:]
        for fn in ('COUNTIFS', 'SUMIFS'):
            k = f.find(fn + "('Irrigation Log'")
            if k < 0: continue
            a, b = call_span(f, k); call = f[a:b]
            X = re.search(r"'Field Data'!\$([C-G])\$4", call).group(1); fi = FC.index(X)
            lo = re.search(r'">="&(\'Field Data\'!\$[C-G]\$\d+)', call).group(1); hi = re.search(r'"<="&(\'Field Data\'!\$[C-G]\$\d+)', call).group(1)
            oc = ocols[fi]
            crit = f"'Daily Calc'!$A$5:$A$370,\">=\"&{lo},'Daily Calc'!$A$5:$A$370,\"<=\"&{hi}"
            new = (f"COUNTIFS('Daily Calc'!${oc}$5:${oc}$370,\">0\",{crit})" if fn == 'COUNTIFS'
                   else f"SUMIFS('Daily Calc'!${oc}$5:${oc}$370,{crit})/N({FDQ(X, FDR['eff'])})")
            f = f[:a] + new + f[b:]; cnt += 1
        x = set_f(x, f'{gl(c)}{r}', f)
assert cnt == 10, cnt
x = x.replace(esc('2. Irrigated a field? Log it (Irrigation Log)'), esc('2. Irrigations are automatic – see the Irrigation Log'))
wr(sp, x)

# ------------------------------------------------------------------ Alfalfa: cuttings happen on the dates used (planned or estimated)
if ALF:
    cp = spath('Cutting Calc'); x = rd(cp); cws = WB['Cutting Calc']
    for X in FC:
        for k in range(10):
            ru, rc = 63 + k, 74 + k
            used, conf = cws[f'{X}{ru}'].value[1:], cws[f'{X}{rc}'].value[1:]
            pat = f'IF(ISNUMBER({X}{rc}),{X}{rc},'
            assert pat in used, (X, ru)
            x = set_f(x, f'{X}{rc}', used.replace(pat, f'IF(ISNUMBER({conf}),{conf},', 1))
    wr(cp, x)
    cup = spath('Cuttings'); x = rd(cup)
    x = set_s(x, 'B2', 'Analysis version: each cutting happens on its planned date (or the estimated date when none is planned) – a cut on date is optional. Type skip in Planned date to end the season. The irrigations follow the cutting dates automatically.')
    wr(cup, x)

# ------------------------------------------------------------------ titles
ip = spath('Instructions'); x = rd(ip)
tref = 'A1' if WB['Instructions']['A1'].value else 'B1'
x = set_s(x, tref, WB['Instructions'][tref].value + ' – ANALYSIS VERSION (automatic irrigation, not for growers)')
wr(ip, x)

# ------------------------------------------------------------------ clear stored results, drop calcChain, zip
for fn in os.listdir(P('xl/worksheets')):
    if not fn.endswith('.xml'): continue
    p = 'xl/worksheets/' + fn; s = rd(p)
    s = re.sub(r'<c r="[A-Z]+\d+"(?:\s+[A-Za-z:]+="[^"]*")*>[\s\S]*?</c>', lambda c: c.group(0) if '<f' not in c.group(0) else re.sub(r'\s+t="(?:str|n|b|e)"', '', re.sub(r'<v>[^<]*</v>', '', c.group(0)), count=1), s)
    wr(p, s)
if os.path.exists(P('xl/calcChain.xml')):
    os.remove(P('xl/calcChain.xml'))
    wr('xl/_rels/workbook.xml.rels', re.sub(r'<Relationship [^>]*calcChain[^>]*/>', '', rd('xl/_rels/workbook.xml.rels')))
    wr('[Content_Types].xml', re.sub(r'<Override [^>]*calcChain[^>]*/>', '', rd('[Content_Types].xml')))
if os.path.exists(OUT): os.remove(OUT)
with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as z:
    for nm in sorted((os.path.relpath(os.path.join(a, f), d) for a, _, fs in os.walk(d) for f in fs), key=lambda x: (x != '[Content_Types].xml', x)):
        z.write(P(nm), nm)
print('built', OUT)
