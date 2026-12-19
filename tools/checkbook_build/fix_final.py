"""fix_final.py IN OUT [AUTO_FOR_LOG] [EN_FOR_ANSWERS]
1  Summary / Field Data 'today' values fall back to the latest day when today is past the calendar end.
2  Calendar warning (Field Data row 19) shown on the Questions Check row and as a Summary data note.
3  Irrigation Log Check: entries after the end of the season are flagged (farmer copies).
4  Demo Irrigation Log = the analysis copy's automatic irrigations (farmer copies; Pre-irrigation rows kept).
5  Multilingual copies with blank Questions get the English copy's answers.
"""
import sys, re, os, zipfile, tempfile, html, datetime as dt, warnings
warnings.filterwarnings('ignore')
import openpyxl
sys.path.insert(0, '/home/claude/m5')
from xmlh import set_f, set_s, style_at, fget, fix_orphans, rep1, add_cell, CELL, esc, LOG
from openpyxl.utils import get_column_letter as gl, column_index_from_string as ci

SRC, OUT = sys.argv[1:3]
AUTOSRC = sys.argv[3] if len(sys.argv) > 3 and sys.argv[3] != '-' else None
ENSRC = sys.argv[4] if len(sys.argv) > 4 else None
NAME = os.path.basename(SRC)
ALF, TREE, AUTO, ML = 'Alfalfa' in NAME, 'Tree_Vine' in NAME, 'Auto-Irrigation' in NAME, 'Multilingual' in NAME
PR, HR = (93, 96) if ALF else ((87, 90) if TREE else (84, 88))      # Field Data rows: planting / end of season USED
FC = 'CDEFG'
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d)
P = lambda p: os.path.join(d, p)
rd = lambda p: open(P(p), encoding='utf8').read()
def wr(p, s): open(P(p), 'w', encoding='utf8').write(s)
wbx, rels = rd('xl/workbook.xml'), rd('xl/_rels/workbook.xml.rels')
def spath(name):
    rid = re.search(r'<sheet [^>]*name="%s"[^>]*r:id="([^"]+)"' % re.escape(name), wbx).group(1)
    return 'xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', '')
WB = openpyxl.load_workbook(SRC)
def set_n(x, ref, v, style=None):
    m = CELL(ref).search(x)
    attrs = re.sub(r'\s+t="[^"]*"', '', m.group(1)) if m else ''
    if style is not None: attrs = re.sub(r'\s+s="\d+"', '', attrs) + f' s="{style}"'
    new = f'<c r="{ref}"{attrs}><v>{v}</v></c>'
    if m: return x[:m.start()] + new + x[m.end():]
    return add_cell(x, ref, new)
def clear(x, ref):
    m = CELL(ref).search(x)
    if not m: return x
    attrs = re.sub(r'\s+t="[^"]*"', '', m.group(1))
    return x[:m.start()] + f'<c r="{ref}"{attrs}/>' + x[m.end():]
def serial(v):
    if isinstance(v, dt.datetime): return (v - dt.datetime(1899, 12, 30)).days + (v - dt.datetime(1899, 12, 30)).seconds / 86400
    return v

# ---- translations (Multilingual): new QLists rows
TXT = {
    'p1': ('Season ends ', 'La temporada termina el ', 'ਸੀਜ਼ਨ ਖ਼ਤਮ ਹੁੰਦਾ ਹੈ '),
    'p2': (', after the calendar end (', ', después del fin del calendario (', ', ਕੈਲੰਡਰ ਦੇ ਅੰਤ ('),
    'p3': (') – the balance stops at the calendar end. A crop with a different season needs its own file.',
           ') – el balance se detiene al fin del calendario. Un cultivo con otra temporada necesita su propio archivo.',
           ') ਤੋਂ ਬਾਅਦ – ਹਿਸਾਬ ਕੈਲੰਡਰ ਦੇ ਅੰਤ \'ਤੇ ਰੁਕ ਜਾਂਦਾ ਹੈ। ਵੱਖਰੇ ਸੀਜ਼ਨ ਵਾਲੀ ਫ਼ਸਲ ਲਈ ਵੱਖਰੀ ਫ਼ਾਈਲ ਚਾਹੀਦੀ ਹੈ।'),
    'ah': ('After the end of the season – not counted', 'Después del fin de la temporada – no cuenta', 'ਸੀਜ਼ਨ ਖ਼ਤਮ ਹੋਣ ਤੋਂ ਬਾਅਦ – ਗਿਣਿਆ ਨਹੀਂ'),
}
QROW = {}
if ML:
    p = spath('QLists'); x = rd(p); ql = WB['QLists']
    r0 = ql.max_row + 1
    for k, (en, es, pa) in TXT.items():
        QROW[k] = r0
        x = set_s(x, f'B{r0}', en); x = set_s(x, f'C{r0}', en); x = set_s(x, f'D{r0}', es); x = set_s(x, f'E{r0}', pa)
        r0 += 1
    wr(p, x)
def T(k):  # formula text of a message in the current language
    return f'INDEX(QLists!$C${QROW[k]}:$E${QROW[k]},1,QLists!$H$1)' if ML else '"' + TXT[k][0].replace('"', '""') + '"'
def calmsg(X):  # calendar warning for field column X (Field Data)
    if not ML: return f"'Field Data'!{X}19"
    return f"{T('p1')}&TEXT('Field Data'!${X}${HR},\"mm/dd/yyyy\")&{T('p2')}&TEXT(Setup!$B$8+365,\"mm/dd/yyyy\")&{T('p3')}"

# ---- 1. 'today' fallback: Field Data and Summary helpers
fd = WB['Field Data']; p = spath('Field Data'); x = rd(p)
tr = [r for r in range(1, 60) if str(fd.cell(r, 1).value or '').startswith('Target depletion today')][0]
for X in FC:
    ref = f'{X}{tr}'; s = fget(fd, ref)
    m = re.fullmatch(r"IFERROR\((INDEX\('Daily Calc'!\$J\$5:\$J\$370,MATCH\('Daily Calc'!\$C\$1)\+1(,'Daily Calc'!\$A\$5:\$A\$370,0\)\))," + '""' + r"\)", s)
    if not m:   # alfalfa / tree: other target column
        m = re.fullmatch(r"IFERROR\((INDEX\('Daily Calc'!\$[A-Z]+\$5:\$[A-Z]+\$370,MATCH\('Daily Calc'!\$C\$1)\+1(,'Daily Calc'!\$A\$5:\$A\$370,0\)\))," + '""' + r"\)", s)
    assert m, (ref, s)
    x = set_f(x, ref, f'IFERROR({m.group(1)}+1{m.group(2)},IFERROR({m.group(1)}{m.group(2)},""))')
x = fix_orphans(x, fd); wr(p, x)

sm = WB['Summary']; p = spath('Summary'); x = rd(p)
HDR = [r for r in range(40, 80) if sm.cell(r, 17).value == 'Status'][0]; R0 = HDR + 1
hcols = [c for c in range(1, sm.max_column + 1) if sm.cell(HDR, c).value == 'Target depletion today (helper)']
assert len(hcols) == 1
TT = hcols[0]
for c in range(TT, TT + 3):
    for i in range(5):
        ref = f'{gl(c)}{R0 + i}'; s = fget(sm, ref)
        s2 = re.sub(r"INDEX\(('Daily Calc'!\$[A-Z]+\$5:\$[A-Z]+\$370),MATCH\(\$C\$2\+1,('Daily Calc'!\$A\$5:\$A\$370),0\)\)",
                    lambda m: f"IFERROR(INDEX({m.group(1)},MATCH($C$2+1,{m.group(2)},0)),INDEX({m.group(1)},MATCH($C$2,{m.group(2)},0)))", s)
        assert s2 != s, ref
        x = set_f(x, ref, s2)
# ---- 2a. calendar note helper + display
CN = gl(TT + 4)
assert sm.cell(HDR, TT + 4).value in (None, ''), sm.cell(HDR, TT + 4).value
x = set_s(x, f'{CN}{HDR}', 'Calendar note (helper)', style_at(x, f'{gl(TT)}{HDR}'))
for i in range(5):
    R = R0 + i; X = FC[i]
    x = set_f(x, f'{CN}{R}', f"IF(OR(A{R}=\"\",'Field Data'!${X}$19=\"\",'Field Data'!${X}$19=\"OK\"),\"\",{calmsg(X).replace(chr(39)+'Field Data'+chr(39)+'!'+X+'19', chr(39)+'Field Data'+chr(39)+'!$'+X+'$19')})", style_at(x, f'{gl(TT)}{R}'))
cols = re.search(r'<cols>([\s\S]*?)</cols>', x)
ref = [c for c in re.findall(r'<col [^>]*/>', cols.group(1)) if int(re.search(r'min="(\d+)"', c).group(1)) <= TT <= int(re.search(r'max="(\d+)"', c).group(1))]
if ref:
    mx = int(re.search(r'max="(\d+)"', ref[0]).group(1))
    if mx < TT + 4:
        newc = re.sub(r'min="\d+"', f'min="{mx+1}"', re.sub(r'max="\d+"', f'max="{TT+4}"', ref[0]))
        x = x[:cols.end(1)] + newc + x[cols.end(1):]
for i in range(5):
    ref = f'K{10 + i}'; s = fget(sm, ref)
    m = re.fullmatch(r'IF\(\$([A-Z]+)\$(\d+)="","",\$\1\$\2\)', s); assert m, (ref, s)
    b = f'${m.group(1)}${m.group(2)}'; c = f'${CN}${m.group(2)}'
    x = set_f(x, ref, f'IF(AND({b}="",{c}=""),"",{b}&IF(AND({b}<>"",{c}<>"")," · ","")&{c})')
x = fix_orphans(x, sm); wr(p, x)
# ---- 2b. Questions Check row and the result rows under it
q = WB['Questions']; p = spath('Questions'); x = rd(p)
chk = None
for r in range(20, 70):
    s = q.cell(r, 3).value
    if isinstance(s, str) and "IF('Field Data'!C18=\"OK\",\"OK\"," in s: chk = r
assert chk, 'no check row'
qrow = int(re.search(r'IF\(QLists!C(\d+)<>"",QLists!C\1,', fget(q, f'C{chk}')).group(1))
nres = 0
for X in FC:
    s = fget(q, f'{X}{chk}')
    s = rep1(s, f"IF('Field Data'!{X}18=\"OK\",\"OK\",", f"IF('Field Data'!{X}18=\"OK\",IF(OR('Field Data'!{X}19=\"\",'Field Data'!{X}19=\"OK\"),\"OK\",{calmsg(X)}),", 1, 'check')
    x = set_f(x, f'{X}{chk}', s)
    for r in range(chk + 1, chk + 8):
        v = q[f'{X}{r}'].value
        if isinstance(v, str) and v.startswith('=') and f'{X}{chk}="OK"' in v:
            x = set_f(x, f'{X}{r}', v[1:].replace(f'{X}{chk}="OK"', f"AND(QLists!{X}{qrow}=\"\",'Field Data'!{X}18=\"OK\")")); nres += 1
# other references to the Check row anywhere?
others = []
for ws in WB.worksheets:
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if isinstance(v, str) and v.startswith('=') and re.search(r"Questions!\$?[C-G]\$?%d\b" % chk, v): others.append(f'{ws.title}!{c.coordinate}')
x = fix_orphans(x, q); wr(p, x)
LOG.append(f'Questions check row {chk} (+{nres} result cells); other refs: {others[:5]}')

if not AUTO:
    # ---- 3. Irrigation Log check: after the end of the season
    il = WB['Irrigation Log']; p = spath('Irrigation Log'); x = rd(p)
    n3 = 0
    for r in range(5, 305):
        s = fget(il, f'H{r}')
        m = re.search(r"IF\(AND\(([A-Z]+)%d<>\"Pre-irrigation\",A%d<INDEX\('Field Data'!\$C\$%d:\$G\$%d,MATCH\(F%d,'Field Data'!\$C\$4:\$G\$4,0\)\)\),((?:\"[^\"]*\")|(?:INDEX\(QLists!\$C\$\d+:\$E\$\d+,1,QLists!\$H\$1\))),((?:\"OK\")|(?:INDEX\(QLists!\$C\$\d+:\$E\$\d+,1,QLists!\$H\$1\)))\)" % (r, r, PR, PR, r), s)
        assert m, (r, s[-300:])
        u, bp, ok = m.group(1), m.group(2), m.group(3)
        hv = f"INDEX('Field Data'!$C${HR}:$G${HR},MATCH(F{r},'Field Data'!$C$4:$G$4,0))"
        new = m.group(0)[:-len(ok) - 1] + f'IF(AND({u}{r}<>"Pre-irrigation",ISNUMBER({hv}),A{r}>{hv}),{T("ah")},{ok}))'
        x = set_f(x, f'H{r}', s.replace(m.group(0), new)); n3 += 1
    # ---- 4. demo log = automatic irrigations of the analysis copy (Pre-irrigation rows kept)
    av = openpyxl.load_workbook(AUTOSRC, data_only=True)['Irrigation Log']
    ev = [(av.cell(r, 1).value, av.cell(r, 2).value, av.cell(r, 3).value) for r in range(5, 305) if av.cell(r, 1).value]
    iv = openpyxl.load_workbook(SRC, data_only=True)['Irrigation Log']
    keep = []
    for r in range(0):
        vals = [il.cell(r, c).value for c in (1, 2, 3, 4, 5, 9)]
        if vals[0] and str(vals[3] or '') in ('Pre-irrigation',) or (ML and iv.cell(r, ci('O') if not ALF else ci('N')).value == 'Pre-irrigation' and vals[0]):
            keep.append(vals)
    fdv = openpyxl.load_workbook(SRC, data_only=True)['Field Data']
    LR = [r for r in range(1, 130) if fdv.cell(r, 1).value == 'Irrigation Log label'][0]
    labels = set(str(fdv[f'{X}{LR}'].value) for X in FC if fdv[f'{X}{LR}'].value)
    assert all(b in labels for _, b, _ in ev) or not labels, (set(b for _, b, _ in ev) - labels, labels)
    stA, stB, stC = style_at(x, 'A5'), style_at(x, 'B5'), style_at(x, 'C5')
    for r in range(5, 305):
        for col in ('A', 'B', 'C', 'D', 'E', 'I'): x = clear(x, f'{col}{r}')
    r = 5
    for vals in keep:
        x = set_n(x, f'A{r}', serial(vals[0])); x = set_s(x, f'B{r}', vals[1]); x = set_n(x, f'C{r}', vals[2]); x = set_s(x, f'D{r}', vals[3])
        if vals[4]: x = set_s(x, f'E{r}', vals[4])
        r += 1
    for dte, lab, g in sorted(ev, key=lambda e: (e[0], e[1])):
        x = set_n(x, f'A{r}', serial(dte)); x = set_s(x, f'B{r}', lab); x = set_n(x, f'C{r}', g); r += 1
    x = fix_orphans(x, il); wr(p, x)
    LOG.append(f'Irrigation Log: {n3} checks; demo log {len(keep)} pre-irrigation + {len(ev)} irrigations')

# ---- 5. Multilingual copy with blank answers: the English copy's answers
if ENSRC and ML:
    ev_ = openpyxl.load_workbook(ENSRC); eq = ev_['Questions']
    p = spath('Questions'); x = rd(p); n5 = 0
    tgt = [(r, c) for r in range(5, eq.max_row + 1) for c in range(3, 8) if eq.cell(r, c).value not in (None, '') and not (isinstance(eq.cell(r, c).value, str) and eq.cell(r, c).value.startswith('='))]
    blank = all(q.cell(r + 1, c).value in (None, '') for r, c in tgt if not (isinstance(q.cell(r + 1, c).value, str) and q.cell(r + 1, c).value.startswith('=')))
    if blank:
        for r in range(5, eq.max_row + 1):
            for c in range(3, 8):
                v = eq.cell(r, c).value; t = q.cell(r + 1, c)
                if v in (None, '') or (isinstance(v, str) and v.startswith('=')) or type(t).__name__ == 'MergedCell' or (isinstance(t.value, str) and t.value.startswith('=')): continue
                ref = f'{gl(c)}{r + 1}'
                x = set_s(x, ref, v) if isinstance(v, str) else set_n(x, ref, serial(v)); n5 += 1
        wr(p, x)
    LOG.append(f'answers copied: {n5}')

# ---- write
if os.path.exists(P('xl/calcChain.xml')):
    os.remove(P('xl/calcChain.xml'))
    ct = rd('[Content_Types].xml'); wr('[Content_Types].xml', re.sub(r'<Override PartName="/xl/calcChain.xml"[^>]*/>', '', ct))
    rl = rd('xl/_rels/workbook.xml.rels'); wr('xl/_rels/workbook.xml.rels', re.sub(r'<Relationship [^>]*calcChain[^>]*/>', '', rl))
if os.path.exists(OUT): os.remove(OUT)
with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as z:
    for nm in sorted((os.path.relpath(os.path.join(a, f), d) for a, _, fs in os.walk(d) for f in fs), key=lambda q: (q != '[Content_Types].xml', q)):
        z.write(P(nm), nm)
print(NAME, '|', '; '.join(LOG))
