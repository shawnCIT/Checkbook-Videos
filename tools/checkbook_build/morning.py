"""morning.py IN.xlsx OUT.xlsx : morning-decision rules (FAO-56 2025 + pyfao56 timing).

1. Ks (Daily Calc, every field): from the depletion carried from yesterday (before the day's rain and irrigation).
2. Trigger: irrigate when the depletion this morning >= today's target depletion (today's rain not in the decision).
   - Analysis (auto) copies: Daily Calc net irrigation.
   - Summary Status / Net to apply, Water Balance advice / Net to apply.
3. Refill = depletion this morning + Ks x today's Kc x average ETo of the last 7 days (up to yesterday).
4. Instructions: corrected texts + new section 11.
"""
import sys, re, os, zipfile, tempfile, html, math
import openpyxl
from openpyxl.utils import get_column_letter as gl, column_index_from_string as ci

SRC, OUT = sys.argv[1:3]
NAME = os.path.basename(SRC)
ALF, TREE, AUTO = 'Alfalfa' in NAME, 'Tree_Vine' in NAME, 'Auto-Irrigation' in NAME
ANNUAL = not (ALF or TREE)
BLOCK = 21 if ALF else 18
END = 12 if ALF else 11                                   # offset of "Depletion end of day"
FC = 'CDEFG'
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d)
P = lambda p: os.path.join(d, p)
rd = lambda p: open(P(p), encoding='utf8').read()
def wr(p, s): open(P(p), 'w', encoding='utf8').write(s)
esc = lambda s: html.escape(s, quote=False)
wbx, rels = rd('xl/workbook.xml'), rd('xl/_rels/workbook.xml.rels')
def spath(name):
    rid = re.search(r'<sheet [^>]*name="%s"[^>]*r:id="([^"]+)"' % re.escape(name), wbx).group(1)
    return 'xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', '')
WB = openpyxl.load_workbook(SRC)
LOG = []

def balanced(f):
    dep = 0
    for part in re.split(r'("(?:[^"]|"")*")', f)[::2]:
        for ch in part:
            dep += (ch == '(') - (ch == ')')
            if dep < 0: return False
    return dep == 0
CELL = lambda ref: re.compile(r'<c r="%s"(?=[ />])([^>]*?)(?:/>|>[\s\S]*?</c>)' % ref)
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
    head = re.sub(r'\s+spans="[^"]*"', '', m.group(1).rstrip('/'))
    return x[:m.start()] + f'<row r="{row}"{head}>' + ''.join(cells) + '</row>' + x[m.end():]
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
def style_at(x, ref):
    m = CELL(ref).search(x); s = re.search(r'\ss="(\d+)"', m.group(1)) if m else None
    return s.group(1) if s else None
def fget(ws, ref):
    v = ws[ref].value
    assert isinstance(v, str) and v.startswith('='), (ws.title, ref, v)
    return v[1:]
def fix_orphans(x, ws):
    """Shared-formula dependents whose master was replaced -> explicit formulas."""
    masters = set(re.findall(r'<f t="shared" ref="[^"]+" si="(\d+)"', x)) | set(re.findall(r'<f t="shared" si="(\d+)" ref="', x))
    n = 0
    def rep(m):
        nonlocal n
        if m.group(3) in masters: return m.group(0)
        n += 1
        attrs = re.sub(r'\s+t="[^"]*"', '', m.group(2))
        return '<c r="%s"%s><f>%s</f></c>' % (m.group(1), attrs, esc(fget(ws, m.group(1))))
    x = re.sub(r'<c r="([A-Z]+\d+)"([^>]*)><f t="shared" si="(\d+)"/>(?:<v>[^<]*</v>)?</c>', rep, x)
    if n: LOG.append(f'{ws.title}: {n} shared-formula cells made explicit')
    return x
def rep1(s, old, new, n=None, where=''):
    k = s.count(old)
    assert k and (n is None or k == n), (where, old, k, s[:300])
    return s.replace(old, new)

dc = WB['Daily Calc']
def dcol(f, off): return gl(6 + f * BLOCK + off)
for f in range(5):
    assert dc[f'{dcol(f, 7)}4'].value.endswith(' Ks'), dc[f'{dcol(f, 7)}4'].value
    assert dc[f'{dcol(f, 6)}4'].value.endswith('Depletion carried from yesterday (in)')
    assert dc[f'{dcol(f, END)}4'].value.endswith('Depletion end of day (in)')
# start deficit / wetted-area rows on Field Data (from the carried-depletion formula)
mm = re.search(r"'Field Data'!\$C\$(\d+)\*MAX\(0,G100-G99\)\*'Field Data'!\$C\$(\d+)", fget(dc, 'L100'))
SD, WET = mm.groups()
RFROW = int(re.search(r"N\(QLists!\$C\$(\d+)\)=1", fget(dc, 'O100')).group(1)) if AUTO else None
E7 = lambda r: f'IFERROR(AVERAGEIFS($B$5:$B$370,$A$5:$A$370,">="&($A{r}-7),$A$5:$A$370,"<"&$A{r}),0)'

# ------------------------------------------------------------------ 1+2. Daily Calc
p = spath('Daily Calc'); x = rd(p)
for f in range(5):
    c = lambda off, r: f'{dcol(f, off)}{r}'
    for r in range(5, 371):
        Kc, H, I, L, M, O = c(0, r), c(2, r), c(3, r), c(6, r), c(7, r), c(9, r)
        old = f'IF({L}="","",IF(MAX(0,{L}-N($D{r})-{O})<={I},1,MAX(0,MIN(1,({H}-MAX(0,{L}-N($D{r})-{O}))/MAX(0.0001,{H}-{I})))))'
        assert fget(dc, M) == old, (M, fget(dc, M))
        x = set_f(x, M, f'IF({L}="","",IF({L}<={I},1,MAX(0,MIN(1,({H}-{L})/MAX(0.0001,{H}-{I})))))')
        # water balance as in pyfao56 / FAO-56 (2025) eq. 8.15: drainage after the day's ETc act
        N_, DPc, ENc, DFc = c(8, r), c(11 if ALF else 10, r), c(END, r), c(END + 4, r)
        olddp = f'IF({L}="","",MAX(0,N($D{r})+{O}-{L}))'
        assert fget(dc, DPc) == olddp, (DPc, fget(dc, DPc))
        x = set_f(x, DPc, f'IF({L}="","",MAX(0,N($D{r})+{O}-{N_}-{L}))')
        for cc in (ENc, DFc):
            x = set_f(x, cc, rep1(fget(dc, cc), f'MAX(0,{L}-N($D{r})-{O})+{N_}', f'MAX(0,{L}-N($D{r})-{O}+{N_})', 1, cc))
        if AUTO:
            s = fget(dc, O)
            s = rep1(s, f'MAX({L}-N($D{r}),0)', L, where=O)
            s = rep1(s, f'MIN({H},{L})', f'{L}+{M}*{Kc}*{E7(r)}', n=(2 if ALF else 1), where=O)
            assert 'N($D' not in s, (O, s)
            x = set_f(x, O, s)
x = fix_orphans(x, dc); wr(p, x)
LOG.append('Daily Calc: Ks' + (' + automatic irrigation' if AUTO else ''))

# ------------------------------------------------------------------ Field Data: "Target depletion today" = today (latest weather date + 1)
fd = WB['Field Data']; p = spath('Field Data'); x = rd(p)
tr = [r for r in range(1, 60) if str(fd.cell(r, 1).value or '').startswith('Target depletion today')]
assert len(tr) == 1, tr
for X in FC:
    ref = f'{X}{tr[0]}'; s = fget(fd, ref)
    x = set_f(x, ref, rep1(s, "MATCH('Daily Calc'!$C$1,", "MATCH('Daily Calc'!$C$1+1,", 1, ref))
x = fix_orphans(x, fd); wr(p, x)

# ------------------------------------------------------------------ Summary: helpers + Status + Net to apply
sm = WB['Summary']; p = spath('Summary'); x = rd(p)
HDR = [r for r in range(40, 80) if sm.cell(r, 17).value == 'Status'][0]
R0 = HDR + 1
nc = sm.max_column
TT, MD, EX, RF = (gl(nc + 1 + k) for k in range(4))
hs, cs = style_at(x, f'AC{HDR}') or style_at(x, f'Q{HDR}'), style_at(x, f'K{R0}')
for col, lab in ((TT, 'Target depletion today (helper)'), (MD, 'Depletion this morning (helper)'),
                 (EX, 'Expected crop water use today (helper)'), (RF, 'Refill amount today (helper)')):
    x = set_s(x, f'{col}{HDR}', lab, hs)
DCA = "'Daily Calc'!$A$5:$A$370"
DCv = lambda col: f"'Daily Calc'!${col}$5:${col}$370"
TOD = lambda col: f'INDEX({DCv(col)},MATCH($C$2+1,{DCA},0))'
YES = lambda col: f'INDEX({DCv(col)},MATCH($C$2,{DCA},0))'
for i in range(5):
    R, X = R0 + i, FC[i]
    J, G, H, I, Kc = dcol(i, 4), dcol(i, 1), dcol(i, 2), dcol(i, 3), dcol(i, 0)
    x = set_f(x, f'{TT}{R}', f'IF(OR(A{R}="",$C$2=0),"",IFERROR({TOD(J)},""))', cs)
    x = set_f(x, f'{MD}{R}', f"IF(NOT(ISNUMBER(K{R})),\"\",IFERROR(MIN({TOD(H)},K{R}+N('Field Data'!${X}${SD})*MAX(0,{TOD(G)}-{YES(G)})*N('Field Data'!${X}${WET})),K{R}))", cs)
    ks = f'IF({MD}{R}<={TOD(I)},1,MAX(0,MIN(1,({TOD(H)}-{MD}{R})/MAX(0.0001,{TOD(H)}-{TOD(I)}))))'
    eto7 = f'IFERROR(AVERAGEIFS({DCv("B")},{DCA},">="&($C$2-6),{DCA},"<="&$C$2),0)'
    x = set_f(x, f'{EX}{R}', f'IF(NOT(ISNUMBER({MD}{R})),"",IFERROR({ks}*N({TOD(Kc)})*{eto7},0))', cs)
    x = set_f(x, f'{RF}{R}', f'IF(NOT(ISNUMBER({MD}{R})),"",{MD}{R}+N({EX}{R}))', cs)
    q = fget(sm, f'Q{R}')
    q = rep1(q, f'IF(OR(K{R}="",N{R}=""),""', f'IF(OR({MD}{R}="",{TT}{R}=""),""', 1, 'Q')
    q = rep1(q, f'K{R}>=0.8*N{R}', f'{MD}{R}>=0.8*{TT}{R}', 1, 'Q')
    q = rep1(q, f'K{R}>=N{R}', f'{MD}{R}>={TT}{R}', 1 if ALF else 2, 'Q')
    if ALF:
        q = rep1(q, f'K{R}>0.05,K{R}>=', f'{MD}{R}>0.05,{MD}{R}>=', 1, 'Q')
    assert not re.search(r'(?<![A-Z$])K%d\b' % R, q), q
    x = set_f(x, f'Q{R}', q)
    rr = fget(sm, f'R{R}')
    AF_ = f'N(QLists!${X}${RFROW})=1' if AUTO else None
    if ALF:
        amt = f'IF({AF_},{RF}{R},IF(LEFT(Q{R},15)="IRRIGATE – LAST",MIN({MD}{R},{TT}{R}),{TT}{R}))' if AUTO else f'{RF}{R}'
        rr = rep1(rr, f'),K{R},"")', f'),{amt},"")', 1, 'R')
    elif TREE:
        rr = rep1(rr, f',K{R},N{R}),"")', f',{RF}{R},{TT}{R}),"")', 1, 'R')
        if AUTO: rr = rep1(rr, "'Field Data'!$%s$27=\"Refill to field capacity\"" % X, AF_, 1, 'R')
    else:
        rr = rep1(rr, f'),N{R},"")', (f'),IF({AF_},{RF}{R},{TT}{R}),"")' if AUTO else f'),{TT}{R},"")'), 1, 'R')
    x = set_f(x, f'R{R}', rr)
    if ALF:
        ad = fget(sm, f'AD{R}')
        ad = rep1(ad, f'ISNUMBER(K{R}),ISNUMBER(N{R})),IF(K{R}>1.1*N{R},', f'ISNUMBER({RF}{R}),ISNUMBER(N{R})),IF({RF}{R}>1.1*N{R},', 1, 'AD')
        ad = rep1(ad, f'FIXED(K{R},1)', f'FIXED({RF}{R},1)', 1, 'AD')
        x = set_f(x, f'AD{R}', ad)
# widths for the new helper columns: as the column holding the last one
cols = re.search(r'<cols>([\s\S]*?)</cols>', x)
if cols:
    ref = [c for c in re.findall(r'<col [^>]*/>', cols.group(1)) if int(re.search(r'min="(\d+)"', c).group(1)) <= nc <= int(re.search(r'max="(\d+)"', c).group(1))]
    if ref:
        newc = re.sub(r'min="\d+"', f'min="{nc+1}"', re.sub(r'max="\d+"', f'max="{nc+4}"', ref[0]))
        x = x[:cols.end(1)] + newc + x[cols.end(1):]
x = fix_orphans(x, sm); wr(p, x)
LOG.append(f'Summary: helpers {TT}-{RF}, Status, Net to apply')

# ------------------------------------------------------------------ Water Balance: advice of that morning
wbs = WB['Water Balance']; p = spath('Water Balance'); x = rd(p)
hr = 12
assert wbs['W12'].value == 'Irrigation advice for this day' and wbs['T12'].value == 'Net to apply (in)'
ZC, AC_ = ('AE', 'AF') if ALF else ('Z', 'AA')
assert wbs[f'{ZC}12'].value == 'Depletion end of previous day (helper)' and wbs[f'{AC_}12'].value == 'Trigger previous day (helper)'
rows = [r for r in range(13, wbs.max_row + 1) if isinstance(wbs[f'{ZC}{r}'].value, str) and wbs[f'{ZC}{r}'].value.startswith('=')]
x = set_s(x, f'{ZC}12', 'Depletion this morning (helper)')
x = set_s(x, f'{AC_}12', 'Target depletion this day (helper)')
RFW = gl(wbs.max_column + 1) if (ALF or TREE or AUTO) else None
if RFW: x = set_s(x, f'{RFW}12', 'Refill amount this day (helper)', style_at(x, f'{ZC}12'))
for r in rows:
    z = fget(wbs, f'{ZC}{r}')
    m = re.fullmatch(r'IF\(OR\((\$[A-Z]+%d)="",N\(\1\)<2\),"",INDEX\(((\'Daily Calc\'!\$F\$5:\$[A-Z]+\$370),\1-1,(\d+\*\(\$[A-Z]+\$3-1\))\+%d)\)\)' % (r, END + 1), z)
    assert m, (r, z)
    xr, rng, sel = m.group(1), m.group(3), m.group(4)
    fsel = re.search(r'\((\$[A-Z]+\$3)-1\)', sel).group(1)
    ix = lambda rowexpr, k: f'INDEX({rng},{rowexpr},{sel}+{k})'
    prevQ = ix(f'{xr}-1', END + 1)
    znew = (f'IF(OR({xr}="",N({xr})<2),"",IF({prevQ}="","",IFERROR(MIN({ix(xr, 3)},{prevQ}'
            f"+N(INDEX('Field Data'!$C${SD}:$G${SD},{fsel}))*MAX(0,N({ix(xr, 2)})-N({ix(f'{xr}-1', 2)}))*N(INDEX('Field Data'!$C${WET}:$G${WET},{fsel}))),{prevQ})))")
    x = set_f(x, f'{ZC}{r}', znew)
    a = fget(wbs, f'{AC_}{r}')
    x = set_f(x, f'{AC_}{r}', rep1(a, f'INDEX({rng},{xr}-1,{sel}+5)', f'INDEX({rng},{xr},{sel}+5)', 1, f'{AC_}{r}'))
    if RFW:
        x = set_f(x, f'{RFW}{r}', (f'IF(NOT(ISNUMBER({ZC}{r})),"",{ZC}{r}+IF({ZC}{r}<=N(L{r}),1,MAX(0,MIN(1,(N(K{r})-{ZC}{r})/MAX(0.0001,N(K{r})-N(L{r})))))*N(F{r})'
                                   f"*IFERROR(AVERAGEIFS('Daily Calc'!$B$5:$B$370,'Daily Calc'!$A$5:$A$370,\">=\"&(A{r}-7),'Daily Calc'!$A$5:$A$370,\"<\"&A{r}),0))"),
                  style_at(x, f'{ZC}{r}'))
        t = fget(wbs, f'T{r}')
        AFW = f'N(INDEX(QLists!$C${RFROW}:$G${RFROW},{fsel}))=1' if AUTO else None
        if ALF:
            t = rep1(t, f'IF(ISNUMBER(AE{r}),AE{r},"")',
                     (f'IF({AFW},IF(ISNUMBER({RFW}{r}),{RFW}{r},""),IF(ISNUMBER(AF{r}),IF(LEFT(W{r},15)="IRRIGATE – LAST",MIN(AE{r},AF{r}),AF{r}),""))' if AUTO
                      else f'IF(ISNUMBER({RFW}{r}),{RFW}{r},"")'), 1, 'T')
        elif TREE:
            t = rep1(t, f'IF(ISNUMBER(Z{r}),Z{r},"")', f'IF(ISNUMBER({RFW}{r}),{RFW}{r},"")', 1, 'T')
            if AUTO: t = rep1(t, "INDEX('Field Data'!$C$27:$G$27,%s)=\"Refill to field capacity\"" % fsel, AFW, 1, 'T')
        else:
            t = rep1(t, f'IF(ISNUMBER(AA{r}),AA{r},"")', f'IF({AFW},IF(ISNUMBER({RFW}{r}),{RFW}{r},""),IF(ISNUMBER(AA{r}),AA{r},""))', 1, 'T')
        x = set_f(x, f'T{r}', t)
if RFW:
    cols = re.search(r'<cols>([\s\S]*?)</cols>', x); nc = wbs.max_column
    ref = [c for c in re.findall(r'<col [^>]*/>', cols.group(1)) if int(re.search(r'min="(\d+)"', c).group(1)) <= ci(ZC) <= int(re.search(r'max="(\d+)"', c).group(1))]
    if ref:
        newc = re.sub(r'min="\d+"', f'min="{nc+1}"', re.sub(r'max="\d+"', f'max="{nc+1}"', ref[0]))
        x = x[:cols.end(1)] + newc + x[cols.end(1):]
x = fix_orphans(x, wbs); wr(p, x)
LOG.append(f'Water Balance: {len(rows)} rows')

# ------------------------------------------------------------------ texts (shared strings and inline strings, any sheet)
SEC = 'section 11 of the Instructions'
TX = [
    ("(FAO-56 2025, eq. 8.6): Ks = 1 while the depletion after the day's rain and irrigation is at or below FAO RAW, then falls in a straight line to 0 at TAW.",
     "(FAO-56 2025, eq. 8.6, with the timing used by pyfao56): Ks = 1 while the depletion carried from yesterday – the depletion this morning, before the day's rain and irrigation – is at or below FAO RAW, then falls in a straight line to 0 at TAW. An irrigation set can run for many hours and the water takes time to reach the roots, so it relieves stress from the next day on (section 11)."),
    ("The status is based on the soil water at the end of the latest weather day (normally yesterday), so it tells you whether to irrigate today.",
     "The status compares the depletion this morning (the depletion at the end of the latest weather day, normally yesterday) with today's target depletion, so it tells you whether to irrigate today (section 11)."),
    (" Ks is calculated from this value.",
     " Ks is calculated from the depletion before the day's rain and irrigation (the depletion carried from yesterday – section 11)."),
    ("The status the Summary showed that morning (from the soil water at the end of the day before).",
     "The status the Summary showed that morning: the depletion at the end of the day before compared with that day's target depletion (section 11)."),
    ("If Irrigation amount on Field Data is Refill to field capacity, Net to apply = the whole depletion at the time instead.",
     "If Irrigation amount on Field Data is Refill to field capacity, Net to apply = the depletion this morning + today's expected crop water use (Ks × Kc × the average ETo of the last 7 days), so the root zone is back at field capacity at the end of the day (section 11)."),
    ("the target depletion, or the whole depletion at the time if Irrigation amount on Field Data is Refill to field capacity.",
     "that day's target depletion, or – if Irrigation amount on Field Data is Refill to field capacity – the depletion that morning + that day's expected crop water use (section 11)."),
    ("Refill to field capacity: apply the whole depletion at the time. Both net.",
     "Refill to field capacity: apply the depletion this morning + today's expected crop water use. Both net."),
    ("Net water to refill = the depletion at the end of the latest weather day (normally yesterday); gross",
     "Net water to refill = the depletion this morning (the depletion at the end of the latest weather day, normally yesterday) + today's expected crop water use (Ks × Kc × the average ETo of the last 7 days), so the root zone is back at field capacity at the end of the day (section 11); gross"),
    (" The crop keeps using water today, so if you irrigate late in the day, add about one day of crop water use (Summary: ETc act latest day).", ""),
    ("Water to refill the root zone, shown on IRRIGATE NOW",
     "Water to refill the root zone by the end of the day (the depletion that morning + that day's expected crop water use), shown on IRRIGATE NOW"),
    ("the sheet irrigates when the depletion (after that day's rain) has reached the target depletion – the amount you chose on the Questions tab (target amount or refill to field capacity)",
     "the sheet irrigates when the depletion that morning (carried from the day before – that day's rain is not part of the decision) has reached that day's target depletion – the amount you chose on the Questions tab (target amount, or refill: the depletion that morning + that day's expected crop water use)"),
    ("Refill to field capacity: each irrigation puts back the whole depletion of that morning.",
     "Refill to field capacity: each irrigation puts back the depletion of that morning + that day's expected crop water use (Ks × Kc × the average ETo of the last 7 days)."),
    ("(FAO-56 2025, eq. 8.7 and Example 8.3, with rain and irrigation early in the day), each day in this order: (1) depletion carried from yesterday, plus the starting deficit of any soil newly reached by roots; (2) effective rainfall and net irrigation (gross × efficiency) refill the root zone, and any water beyond field capacity counts as deep percolation; (3) ETc act is taken from the root zone. Depletion is held between 0 and TAW.",
     "(FAO-56 2025, eq. 8.7 and 8.15, as in pyfao56), each day in this order: (1) depletion carried from yesterday (the depletion this morning), plus the starting deficit of any soil newly reached by roots; (2) effective rainfall and net irrigation (gross × efficiency) are added and ETc act is taken from the root zone; (3) water beyond field capacity after the day's ETc act drains as deep percolation. Depletion is held between 0 and TAW (section 11)."),
    ("(FAO-56 2025, Example 8.3): rain and irrigation beyond what refills the root zone to field capacity drain the same day: deep percolation = effective rain + net irrigation − depletion at the start of the day. Reported per field.",
     "(FAO-56 2025, eq. 8.15, as in pyfao56): water beyond field capacity drains the same day, after the day's crop water use: deep percolation = effective rain + net irrigation − ETc act − depletion this morning (never below 0). Reported per field."),
    ("Depletion early in the day, after that day's effective rain and net irrigation (FAO-56 2025, Example 8.3: rain and irrigation early in the day) = depletion at the end of the previous day − effective rain − net irrigation (never below 0).",
     "Depletion after that day's effective rain and net irrigation, before the day's crop water use = depletion at the end of the previous day − effective rain − net irrigation (never below 0)."),
    ("Water needed to refill the root zone to field capacity at the end of the day = depletion at the start of the day + ETc act (on a day with a soil water reading, the measured depletion).",
     "Water needed to refill the root zone to field capacity at the end of the day = depletion at the end of the previous day − effective rain − net irrigation + ETc act, never below 0 – water beyond field capacity drains after the day's crop water use (FAO-56 2025, eq. 8.15). On a day with a soil water reading, the measured depletion."),
]
def fix_text(t):
    for o, n in TX:
        if o in t: t = t.replace(o, n); HIT[o] = HIT.get(o, 0) + 1
    return t
HIT = {}
sp = 'xl/sharedStrings.xml'
if os.path.exists(P(sp)):
    s = rd(sp)
    s = re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)', lambda m: m.group(1) + esc(fix_text(html.unescape(m.group(2)))) + m.group(3), s)
    wr(sp, s)
for nm in re.findall(r'<sheet [^>]*name="([^"]+)"', wbx):
    pp = spath(html.unescape(nm)); s = rd(pp)
    s2 = re.sub(r'(<is><t(?: [^>]*)?>)([^<]*)(</t></is>)', lambda m: m.group(1) + esc(fix_text(html.unescape(m.group(2)))) + m.group(3), s)
    if s2 != s: wr(pp, s2)
must = [0, 1, 2, 3, 12, 13, 14, 15] + ([4, 5, 6] if TREE else []) + ([7, 8, 9] if ALF else []) + ([10, 11] if AUTO and not TREE else []) + ([10] if AUTO and TREE else [])
for k in must: assert HIT.get(TX[k][0]), ('text not found', k, TX[k][0][:60])
LOG.append(f'texts: {sum(HIT.values())} replacements')

# ------------------------------------------------------------------ Instructions: section 11
ins = WB['Instructions']; p = spath('Instructions'); x = rd(p)
def rowof(label): return [r for r in range(1, ins.max_row + 1) if ins.cell(r, 2).value == label][0]
r_ws, r_hdr = rowof('Water stress'), rowof('Water Balance columns')
last = ins.max_row
assert str(ins.cell(last, 2).value).startswith('=HYPERLINK("#IC_top"')
S_hdr, S_hdrC = style_at(x, f'B{r_hdr}'), style_at(x, f'C{r_hdr}')
S_lab, S_txt = style_at(x, f'B{r_ws}'), style_at(x, f'C{r_ws}')
S_top = style_at(x, f'B{last}')
S_cB, S_cC = style_at(x, 'B14'), style_at(x, 'C14')
refill_txt = ("Net to apply when the irrigation amount is Refill to field capacity = the depletion this morning + today's expected crop water use, "
              "where expected crop water use = Ks (above) × today's Kc × the average ETo of the last 7 days (up to yesterday). If today's ETo turns out equal to that average, "
              "the root zone ends the day at field capacity with no deep percolation. pyfao56 adds yesterday's actual crop coefficient × today's ETo; the sheet uses the 7-day "
              "average because today's ETo is not known in the morning. With the target amount, Net to apply = today's target depletion.")
if ANNUAL and not AUTO:
    refill_txt = ("Net to apply = today's target depletion (TAW for today's root depth × MAD) – your standard irrigation. The analysis copy of this workbook also offers "
                  "Refill to field capacity: the depletion this morning + today's expected crop water use (Ks × today's Kc × the average ETo of the last 7 days, up to yesterday).")
where = "Summary (Status and Net to apply) and Water Balance (Irrigation advice for this day and Net to apply)"
if AUTO: where += (", and the automatic irrigations on the Irrigation Log (Daily Calc, Net irr.). In this analysis copy, Net to apply on the Summary and the Water Balance "
                   "follows the amount chosen for the automatic irrigation on the Questions tab (target amount or refill)")
where += ". Ks is used in the daily water balance of every field."
SECTION = [
    ('Why', "The Summary is read in the morning, before the day's ETo and rain are known, and an irrigation set can run for many hours. "
            "So the irrigation decision, the water stress and the refill amount use only what is known that morning. The rules follow FAO-56 (2025), "
            "chapter 8 (eq. 8.6, 8.7 and 8.15), as in the pyfao56 model (github.com/kthorp/pyfao56); the only difference is the ETo used for the refill amount (below)."),
    ('Irrigation trigger', "Irrigate today when the depletion this morning is at or above today's target depletion (TAW for today's root depth × MAD). "
            "Depletion this morning = the depletion at the end of yesterday, plus the starting deficit of any soil the roots reach today. Today's rain is not part "
            "of the decision; it is still counted in today's water balance. FAO-56 (2025): irrigate before or when the readily available water is used up (p. 274, Example 8.3)."),
    ('Water stress (Ks)', "Ks for today comes from the depletion this morning, before today's rain and irrigation (as in pyfao56): Ks = 1 while it is at or below "
            "FAO RAW (TAW × p), then (TAW − depletion) ÷ (TAW − RAW), between 0 and 1. The water from an irrigation relieves stress from the next day on. "
            "When MAD is below p (irrigating before stress begins), Ks is 1 on irrigation days anyway."),
    ('Refill amount', refill_txt),
    ('Daily water balance', "FAO-56 (2025) eq. 8.7 with eq. 8.15, as in pyfao56: depletion at the end of the day = depletion this morning − effective rain − "
            "net irrigation + ETc act, never below 0 or above TAW. Water beyond field capacity drains as deep percolation after the day's crop water use, so an "
            "irrigation that puts back the morning depletion plus the day's crop water use ends the day at field capacity without drainage."),
    ('Where it is used', where),
]
H0 = last + 2
x = re.sub(r'<rowBreaks count="(\d+)" manualBreakCount="(\d+)">', lambda m: f'<rowBreaks count="{int(m.group(1))+1}" manualBreakCount="{int(m.group(2))+1}">', x)
x = x.replace('</rowBreaks>', f'<brk id="{H0-1}" max="16383" man="1"/></rowBreaks>')
def rowattrs(r, ht): return f' ht="{ht}" customHeight="1"'
newrows = [f'<row r="{H0}" spans="2:3"{rowattrs(H0, 24)}><c r="B{H0}" s="{S_hdr}" t="inlineStr"><is><t>Irrigation timing, water stress and refill (morning decision)</t></is></c>' + (f'<c r="C{H0}" s="{S_hdrC}"/>' if S_hdrC else '') + '</row>']
r = H0
for lab, txt in SECTION:
    r += 1
    ht = max(33, 16.5 * math.ceil(len(txt) / 95) + 1.5)
    newrows.append(f'<row r="{r}" spans="2:3"{rowattrs(r, ht)}><c r="B{r}" s="{S_lab}" t="inlineStr"><is><t>{esc(lab)}</t></is></c>'
                   f'<c r="C{r}" s="{S_txt}" t="inlineStr"><is><t xml:space="preserve">{esc(txt)}</t></is></c></row>')
r += 1
newrows.append(f'<row r="{r}" spans="2:3" ht="14.1" customHeight="1"><c r="B{r}" s="{S_top}"><f>HYPERLINK("#IC_top","↑ Back to top")</f></c></row>')
x = x.replace('</sheetData>', ''.join(newrows) + '</sheetData>')
x = re.sub(r'<dimension ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/>', lambda m: f'<dimension ref="{m.group(1)}{m.group(2)}:{m.group(3)}{r}"/>', x)
# contents line in the spacer row 15
m = re.search(r'<row r="15"[^>]*?(?:/>|>[\s\S]*?</row>)', x); assert m and '<c ' not in m.group(0), m.group(0) if m else None
x = x[:m.start()] + (f'<row r="15" spans="2:3" ht="17.100000000000001" customHeight="1"><c r="B15" s="{S_cB}"><f>HYPERLINK("#IC_morning","11.  Irrigation timing, water stress and refill")</f></c>'
                     f'<c r="C15" s="{S_cC}"/></row>') + x[m.end():]
x = re.sub(r'<mergeCells count="(\d+)">', lambda m: f'<mergeCells count="{int(m.group(1))+2}">', x)
x = x.replace('</mergeCells>', f'<mergeCell ref="B15:C15"/><mergeCell ref="B{H0}:C{H0}"/></mergeCells>')
# print area, if any, to the new last row
wr(p, x)
wbx2 = rd('xl/workbook.xml')
wbx2 = re.sub(r"(<definedName name=\"_xlnm.Print_Area\" localSheetId=\"\d+\">'?Instructions'?!\$[A-Z]+\$\d+:\$[A-Z]+\$)(\d+)", lambda m: m.group(1) + str(r), wbx2)
dn = f'<definedName name="IC_morning">Instructions!$B${H0}</definedName>'
names = re.findall(r'<definedName [^>]*>[^<]*</definedName>', wbx2)
assert 'IC_morning' not in wbx2
# keep defined names sorted by name (Excel order)
allnames = sorted(names + [dn], key=lambda s: re.search(r'name="([^"]+)"', s).group(1).lower())
blk = re.search(r'<definedNames>[\s\S]*?</definedNames>', wbx2)
wbx2 = wbx2[:blk.start()] + '<definedNames>' + ''.join(allnames) + '</definedNames>' + wbx2[blk.end():]
wr('xl/workbook.xml', wbx2)
LOG.append(f'Instructions: section 11 at row {H0}')

# ------------------------------------------------------------------ calcChain out, full recalc on load
if os.path.exists(P('xl/calcChain.xml')):
    os.remove(P('xl/calcChain.xml'))
    ct = rd('[Content_Types].xml'); wr('[Content_Types].xml', re.sub(r'<Override PartName="/xl/calcChain.xml"[^>]*/>', '', ct))
    rl = rd('xl/_rels/workbook.xml.rels'); wr('xl/_rels/workbook.xml.rels', re.sub(r'<Relationship [^>]*calcChain[^>]*/>', '', rl))
w = rd('xl/workbook.xml')
if '<calcPr' in w and 'fullCalcOnLoad' not in w: w = w.replace('<calcPr', '<calcPr fullCalcOnLoad="1"', 1)
wr('xl/workbook.xml', w)
if os.path.exists(OUT): os.remove(OUT)
with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as z:
    for nm in sorted((os.path.relpath(os.path.join(a, f), d) for a, _, fs in os.walk(d) for f in fs), key=lambda q: (q != '[Content_Types].xml', q)):
        z.write(P(nm), nm)
print(NAME, '|', '; '.join(LOG))
