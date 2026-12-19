import sys, os, re, zipfile, tempfile, html
sys.path.insert(0, '/home/claude/m5'); from xmlh import set_f, set_s
SRC, OUT = sys.argv[1:3]; N = os.path.basename(SRC); AN = 'Analysis' in N
d = tempfile.mkdtemp(); z = zipfile.ZipFile(SRC); z.extractall(d); P = lambda p: os.path.join(d, p)
wb = open(P('xl/workbook.xml'), encoding='utf8').read(); rels = open(P('xl/_rels/workbook.xml.rels'), encoding='utf8').read()
def path(name):
    rid = re.search(r'<sheet [^>]*name="%s"[^>]*r:id="([^"]+)"' % re.escape(name), wb).group(1)
    return P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', ''))
CNT = {}
def bump(k, n=1): CNT[k] = CNT.get(k, 0) + n
def edit_formulas(x, fn):
    def rep(m):
        t = html.unescape(m.group(2)); t2 = fn(t)
        return m.group(0) if t2 == t else '<f%s>%s</f>' % (m.group(1), html.escape(t2, quote=False))
    return re.sub(r'<f([^>]*)>([^<]*)</f>', rep, x)
AVG_DC = re.compile(r'IFERROR\(AVERAGEIFS\(\$B\$5:\$B\$370,\$A\$5:\$A\$370,">="&\(\$A(\d+)-7\),\$A\$5:\$A\$370,"<"&\$A\1\),0\)')
TRIG_DC = re.compile(r'IF\(([A-Z]+)(\d+)>=([A-Z]+)\2,IF\(N\(QLists!\$[A-Z]+\$\d+\)=1,\1\2\+([A-Z]+)\2\*([A-Z]+)\2\*')
def f_dc(t):
    if 'AVERAGEIFS($B$5' not in t or 'QLists!' not in t: return t
    def tr(m):
        L, r, J, M, F = m.groups(); bump('dc_trig')
        return f'IF(OR({L}{r}>={J}{r},{L}{r}+N({M}{r})*{F}{r}*N($EJ{r})>{J}{r}),' + m.group(0)[len(f'IF({L}{r}>={J}{r},'):]
    t = TRIG_DC.sub(tr, t)
    t, n = AVG_DC.subn(lambda m: f'N($EJ{m.group(1)})', t); bump('dc_avg', n)
    return t
# ---- Daily Calc
sp = path('Daily Calc'); x = open(sp, encoding='utf8').read()
x = set_s(x, 'EJ4', "ETo for today's look-ahead: yesterday's ETo, or the most recent ETo before it (helper)")
for r in range(5, 371):
    x = set_f(x, f'EJ{r}', f'IF($A{r}="","",IF(ISNUMBER($B{r}),$B{r},""))' if r == 5 else f'IF($A{r}="","",IF(ISNUMBER($B{r-1}),$B{r-1},EJ{r-1}))')
if AN: x = edit_formulas(x, f_dc)
open(sp, 'w', encoding='utf8').write(x)
# ---- Summary
sp = path('Summary'); x = open(sp, encoding='utf8').read()
YDAY = "N(IFERROR(INDEX('Daily Calc'!$EJ$5:$EJ$370,MATCH($C$2+1,'Daily Calc'!$A$5:$A$370,0)),INDEX('Daily Calc'!$B$5:$B$370,MATCH($C$2,'Daily Calc'!$A$5:$A$370,0))))"
AVG_S = "IFERROR(AVERAGEIFS('Daily Calc'!$B$5:$B$370,'Daily Calc'!$A$5:$A$370,\">=\"&($C$2-6),'Daily Calc'!$A$5:$A$370,\"<=\"&$C$2),0)"
def nxt(c):  # next column letter
    n = 0
    for ch in c: n = n * 26 + ord(ch) - 64
    n += 1; s = ''
    while n: n, rem = divmod(n - 1, 26); s = chr(65 + rem) + s
    return s
def f_sum(t):
    if AVG_S in t: t = t.replace(AVG_S, YDAY); bump('sum_avg')
    def now(m, lab):
        X, r, Y = m.groups(); E = nxt(X); bump('sum_' + lab[:4])
        return f'IF(OR({X}{r}>={Y}{r},{X}{r}+N({E}{r})>{Y}{r}),"{lab}'
    t = re.sub(r'IF\((A[A-Z])(\d+)>=(A[A-Z])\2,"IRRIGATE NOW', lambda m: now(m, 'IRRIGATE NOW'), t)
    t = re.sub(r'IF\((A[A-Z])(\d+)>=(A[A-Z])\2,"HARVEST SOON', lambda m: now(m, 'HARVEST SOON'), t)
    def soon(m):
        X, r, Y = m.groups(); bump('sum_soon'); return f'IF({X}{r}+2*N({nxt(X)}{r})>{Y}{r},"Irrigate soon"'
    t = re.sub(r'IF\((A[A-Z])(\d+)>=0\.8\*(A[A-Z])\2,"Irrigate soon"', soon, t)
    return t
x = edit_formulas(x, f_sum); open(sp, 'w', encoding='utf8').write(x)
# ---- Water Balance
sp = path('Water Balance'); x = open(sp, encoding='utf8').read()
IDX = re.search(r'IF\(OR\(\$([A-Z]+)13="",N\(\$\1\d*13\)<2\)', html.unescape(x)).group(1)
hdr = {html.unescape(m.group(2)): m.group(1) for m in re.finditer(r'<c r="([A-Z]+)12"[^>]*t="inlineStr"[^>]*><is><t[^>]*>([^<]*)</t>', x)}
REF = [v for k, v in hdr.items() if k.startswith('Refill amount this day')]
if not REF:  # shared strings
    ss = re.findall(r'<si>(.*?)</si>', open(P('xl/sharedStrings.xml'), encoding='utf8').read(), re.S)
    for m in re.finditer(r'<c r="([A-Z]+)12"[^>]*t="s"[^>]*><v>(\d+)</v>', x):
        if 'Refill amount this day' in html.unescape(re.sub('<[^>]+>', '', ss[int(m.group(2))])): REF = [m.group(1)]
R = REF[0] if REF else None
def EXPR(Z, r):  # depletion this morning + today's expected crop use (Ks x Kc x yesterday's ETo)
    if R: return f'N({R}{r})'
    bump('wb_noref')
    return f"({Z}{r}+IF({Z}{r}<=N(L{r}),1,MAX(0,MIN(1,(N(K{r})-{Z}{r})/MAX(0.0001,N(K{r})-N(L{r})))))*N(F{r})*N(INDEX('Daily Calc'!$EJ$5:$EJ$370,${IDX}{r})))"
AVG_W = re.compile(r"IFERROR\(AVERAGEIFS\('Daily Calc'!\$B\$5:\$B\$370,'Daily Calc'!\$A\$5:\$A\$370,\">=\"&\(A(\d+)-7\),'Daily Calc'!\$A\$5:\$A\$370,\"<\"&A\1\),0\)")
def f_wb(t):
    t, n = AVG_W.subn(lambda m: f"N(INDEX('Daily Calc'!$EJ$5:$EJ$370,${IDX}{m.group(1)}))", t); bump('wb_avg', n)
    def now(m, lab):
        Z, r, A = m.groups(); bump('wb_' + lab[:4]); return f'IF(OR({Z}{r}>={A}{r},{EXPR(Z, r)}>{A}{r}),"{lab}'
    t = re.sub(r'IF\(([A-Z]+)(\d+)>=([A-Z]+)\2,"IRRIGATE NOW', lambda m: now(m, 'IRRIGATE NOW'), t)
    t = re.sub(r'IF\(([A-Z]+)(\d+)>=([A-Z]+)\2,"HARVEST SOON', lambda m: now(m, 'HARVEST SOON'), t)
    def soon(m):
        Z, r, A = m.groups(); bump('wb_soon'); return f'IF(2*{EXPR(Z, r)}-{Z}{r}>{A}{r},"Irrigate soon"'
    t = re.sub(r'IF\(([A-Z]+)(\d+)>=0\.8\*([A-Z]+)\2,"Irrigate soon"', soon, t)
    if 'Irrigate now – soil has reached MAD' in t: t = t.replace('Irrigate now – soil has reached MAD', 'Irrigate now – the soil reaches MAD today'); bump('wb_msg')
    return t
x = edit_formulas(x, f_wb); open(sp, 'w', encoding='utf8').write(x)
# ---- texts
TX = [
 ("The status compares the depletion this morning (the depletion at the end of the latest weather day, normally yesterday) with today's target depletion, so it tells you whether to irrigate today (section 11).",
  "The status adds today's expected crop water use to the depletion this morning (the depletion at the end of the latest weather day, normally yesterday) and compares it with today's target depletion, so it tells you to irrigate today, before the soil passes the target (section 11)."),
 ("Irrigate today when the depletion this morning is at or above today's target depletion (TAW for today's root depth × MAD).",
  "Irrigate today when the depletion this morning plus today's expected crop water use (today's Kc × yesterday's ETo) would pass today's target depletion (TAW for today's root depth × MAD), or when the depletion this morning is already at or above it. With MAD = p the soil then stays at or below FAO RAW, so the crop is not stressed. Yesterday's ETo = the ETo of the day before today; if it is missing, the most recent ETo before it."),
 ("where expected crop water use = Ks (above) × today's Kc × the average ETo of the last 7 days (up to yesterday). If today's ETo turns out equal to that average, the root zone ends the day at field capacity with no deep percolation. pyfao56 adds yesterday's actual crop coefficient × today's ETo; the sheet uses the 7-day average because today's ETo is not known in the morning.",
  "where expected crop water use = Ks (above) × today's Kc × yesterday's ETo (the most recent ETo before today). If today's ETo turns out equal to yesterday's, the root zone ends the day at field capacity with no deep percolation; a hotter day leaves it slightly short, a cooler day drains a little. Today's ETo is not known in the morning, so the latest measured ETo is used; the water balance itself always uses today's actual ETo."),
 ("(Ks × today's Kc × the average ETo of the last 7 days, up to yesterday)", "(Ks × today's Kc × yesterday's ETo)"),
 ("(Ks × Kc × the average ETo of the last 7 days)", "(Ks × Kc × yesterday's ETo)"),
 ("Irrigate when the blue line reaches the Target MAD trigger (red line);", "Irrigate on the day the blue line would cross the Target MAD trigger (red line);"),
 ("Riegue cuando la línea azul llegue a la meta MAD (línea roja);", "Riegue el día en que la línea azul pasaría la meta MAD (línea roja);"),
 ("ਜਦੋਂ ਨੀਲੀ ਲਾਈਨ ਟੀਚਾ MAD (ਲਾਲ ਲਾਈਨ) ਤੱਕ ਪਹੁੰਚੇ ਤਾਂ ਪਾਣੀ ਲਾਓ;", "ਜਿਸ ਦਿਨ ਨੀਲੀ ਲਾਈਨ ਟੀਚਾ MAD (ਲਾਲ ਲਾਈਨ) ਤੋਂ ਪਾਰ ਜਾਣੀ ਹੋਵੇ, ਉਸ ਦਿਨ ਪਾਣੀ ਲਾਓ;"),
]
def fixt(t):
    for i, (o, n) in enumerate(TX):
        if o in t: t = t.replace(o, n); bump(f'tx{i}')
    return t
for nm in z.namelist():
    if nm == 'xl/sharedStrings.xml' or nm.startswith('xl/worksheets/sheet'):
        p = P(nm); s = open(p, encoding='utf8').read()
        s2 = re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)', lambda m: m.group(1) + html.escape(fixt(html.unescape(m.group(2))), quote=False) + m.group(3), s)
        s2 = re.sub(r'<f([^>]*)>([^<]*)</f>', lambda m: '<f%s>%s</f>' % (m.group(1), html.escape(fixt(html.unescape(m.group(2))), quote=False)) if any(o in html.unescape(m.group(2)) for o, _ in TX) else m.group(0), s2)
        if s2 != s: open(p, 'w', encoding='utf8').write(s2)
tmp = OUT + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
    for it in z.infolist(): o.write(P(it.filename), it.filename)
os.replace(tmp, OUT); print(N[10:50], 'IDX', IDX, 'REF', R, dict(sorted(CNT.items())))
