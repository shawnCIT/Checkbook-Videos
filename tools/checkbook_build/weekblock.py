import sys, os, re, zipfile, tempfile
sys.path.insert(0, '/home/claude/m5'); from xmlh import set_f
SRC, OUT = sys.argv[1:3]
d = tempfile.mkdtemp(); z = zipfile.ZipFile(SRC); z.extractall(d); P = lambda p: os.path.join(d, p)
wb = open(P('xl/workbook.xml'), encoding='utf8').read(); rels = open(P('xl/_rels/workbook.xml.rels'), encoding='utf8').read()
rid = re.search(r'<sheet [^>]*name="Chart Data"[^>]*r:id="([^"]+)"', wb).group(1)
sp = P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', ''))
x = open(sp, encoding='utf8').read()
dstyle = re.search(r'<c r="A402"[^>]*\ss="(\d+)"', x).group(1)
# each week = 7 day-rows (rows 4..374). Columns: AV date | AW net irr (days 0-2) | AX eff rain (3-5) | AY ETc act line (day 3) | AZ ETc line (day 3)
# BA net irr stacked (0-4) | BB eff rain (0-4) | BC ETc act out (0-4) | BD deep perc out (0-4)
SER = {'AW': ('C', range(0, 3)), 'AX': ('D', range(3, 6)), 'AY': ('E', [3]),
       'BA': ('C', range(0, 5)), 'BB': ('D', range(0, 5)), 'BC': ('G', range(0, 5)), 'BD': ('H', range(0, 5))}
x = set_f(x, 'AV3', '"Weekly chart helper: one row per day (7 per week) so the weekly bars can use a date axis"') if False else x
for i in range(371):
    r = 4 + i; w = i // 7; j = i % 7; a = f'$A${402 + w}'
    x = set_f(x, f'AV{r}', f'IF({a}="",IF(COUNT($A$402:$A$454)=0,NA(),MAX($A$402:$A$454)+6),{a}+{j})', style=dstyle)
    for col, (src, days) in SER.items():
        x = set_f(x, f'{col}{r}', f'IF({a}="",NA(),N(${src}${402 + w}))' if j in days else 'NA()')
    x = set_f(x, f'BF{r}', f'IF({a}="",NA(),N($C${402 + w})+N($D${402 + w}))' if j == 0 else (f'IF({a}="",NA(),N($G${402 + w})+N($H${402 + w}))' if j == 1 else 'NA()'))
    for col, src in (('AZ', 'B'), ('BE', 'E')):
        v = lambda k: f'N(${src}${402 + k})'; aw = f'$A${402 + w}'
        if j == 3: f = f'IF({aw}="",NA(),{v(w)})'
        elif j > 3:
            an = f'$A${403 + w}' if w < 52 else None; t = (j - 3) / 7
            f = 'NA()' if an is None else f'IF(OR({aw}="",{an}=""),NA(),{v(w)}+{t!r}*({v(w + 1)}-{v(w)}))'
        else:
            ap = f'$A${401 + w}' if w > 0 else None; t = (j + 4) / 7
            f = 'NA()' if ap is None else f'IF(OR({aw}="",{ap}=""),NA(),{v(w - 1)}+{t!r}*({v(w)}-{v(w - 1)}))'
        x = set_f(x, f'{col}{r}', f)
open(sp, 'w', encoding='utf8').write(x)
R = lambda c: f"'Chart Data'!${c}$4:${c}$374"
M1 = {'ChartWeekC': 'AW', 'ChartWeekD': 'AX', 'ChartWeekE': 'BE', 'ChartWeekB': 'AZ'}
M4 = {'ChartWeekC': 'BA', 'ChartWeekD': 'BB', 'ChartWeekG': 'BC', 'ChartWeekH': 'BD'}
for cf in sorted(os.listdir(P('xl/charts'))):
    if not re.match(r'chart\d+\.xml$', cf): continue
    p = P('xl/charts/' + cf); s = open(p, encoding='utf8').read()
    if 'ChartWeek' not in s: continue
    M = M4 if '<c:grouping val="stacked"/>' in s else M1
    s = re.sub(r'<c:(num|str)Cache>.*?</c:\1Cache>', '', s, flags=re.S)
    s = s.replace("<c:cat><c:strRef><c:f>[0]!ChartWeekF</c:f></c:strRef></c:cat>", f"<c:cat><c:numRef><c:f>{R('AV')}</c:f></c:numRef></c:cat>")
    for k, v in M.items(): s = s.replace(f'<c:f>[0]!{k}</c:f>', f'<c:f>{R(v)}</c:f>')
    assert 'ChartWeek' not in s, cf
    if M is M4:  # invisible series with the weekly in/out totals so LibreOffice scales the axis to the stacked bars
        ids = re.findall(r'<c:axId val="(\d+)"/>', re.search(r'<c:barChart>.*?</c:barChart>', s, re.S).group(0))
        ln = (f'<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/><c:ser><c:idx val="4"/><c:order val="4"/>'
              f'<c:tx><c:v>Axis range (hidden)</c:v></c:tx><c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker>'
              f"<c:cat><c:numRef><c:f>{R('AV')}</c:f></c:numRef></c:cat><c:val><c:numRef><c:f>{R('BF')}</c:f></c:numRef></c:val><c:smooth val=\"0\"/></c:ser>"
              f'<c:marker val="1"/><c:axId val="{ids[0]}"/><c:axId val="{ids[1]}"/></c:lineChart>')
        s = s.replace('</c:barChart>', '</c:barChart>' + ln, 1)
        s = re.sub(r'(<c:legend><c:legendPos val="[a-z]+"/>)', r'\1<c:legendEntry><c:idx val="4"/><c:delete val="1"/></c:legendEntry>', s, count=1)
        assert '<c:legendEntry>' in s
    if M is M1:  # ETc act: smooth line without markers + weekly markers-only series hidden from the legend
        sers = re.findall(r'<c:ser>.*?</c:ser>', s, re.S)
        e = [t for t in sers if R('BE') in t][0]
        mk = re.search(r'<c:marker>.*?</c:marker>', e, re.S).group(0)
        e2 = e.replace(mk, '<c:marker><c:symbol val="none"/></c:marker>')
        s = s.replace(e, e2)
        dots = re.sub(r'<c:idx val="\d+"/><c:order val="\d+"/>', '<c:idx val="4"/><c:order val="4"/>', e)
        dots = dots.replace(R('BE'), R('AY'))
        dots = re.sub(r'(<c:tx>.*?</c:tx>)(<c:spPr>)<a:ln w="\d+">.*?</a:ln>', r'\1\2<a:ln><a:noFill/></a:ln>', dots, 1, flags=re.S)
        dots = re.sub(r'<c16:uniqueId val="\{[0-9A-F]{8}', '<c16:uniqueId val="{00000004', dots)
        s = s.replace(e2, e2 + dots, 1) if False else s
        lc = s.index('</c:lineChart>'); first = s.rfind('</c:ser>', 0, lc) + len('</c:ser>')
        s = s[:first] + dots + s[first:]
        s = re.sub(r'(<c:legend><c:legendPos val="[a-z]+"/>)', r'\1<c:legendEntry><c:idx val="4"/><c:delete val="1"/></c:legendEntry>', s, 1)
        assert '<c:legendEntry>' in s
    s = re.sub(r'<c:gapWidth val="\d+"/>(<c:overlap val="-?\d+"/>)?', '<c:gapWidth val="0"/><c:overlap val="100"/>', s)
    m = re.search(r'<c:catAx>.*?</c:catAx>', s, re.S); ax = m.group(0)
    ax = ax.replace('<c:catAx>', '<c:dateAx>').replace('</c:catAx>', '</c:dateAx>')
    ax = re.sub(r'<c:numFmt [^>]*/>', '<c:numFmt formatCode="mm/dd" sourceLinked="0"/>', ax)
    ax = ax.replace('<c:auto val="1"/>', '<c:auto val="0"/>')
    ax = re.sub(r'<c:lblAlgn [^>]*/>|<c:noMultiLvlLbl [^>]*/>', '', ax)
    ax = ax.replace('</c:dateAx>', '<c:baseTimeUnit val="days"/><c:majorUnit val="7"/><c:majorTimeUnit val="days"/></c:dateAx>')
    s = s.replace(m.group(0), ax)
    open(p, 'w', encoding='utf8').write(s); print(os.path.basename(SRC)[:40], cf, 'stacked' if M is M4 else 'clustered')
tmp = OUT + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
    for it in z.infolist(): o.write(P(it.filename), it.filename)
os.replace(tmp, OUT)
