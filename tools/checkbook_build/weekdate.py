import sys, os, re, zipfile, tempfile
sys.path.insert(0, '/home/claude/m5'); from xmlh import set_f
SRC, OUT = sys.argv[1:3]
d = tempfile.mkdtemp(); z = zipfile.ZipFile(SRC); z.extractall(d); P = lambda p: os.path.join(d, p)
wb = open(P('xl/workbook.xml'), encoding='utf8').read(); rels = open(P('xl/_rels/workbook.xml.rels'), encoding='utf8').read()
def sheet(name):
    rid = re.search(r'<sheet [^>]*name="%s"[^>]*r:id="([^"]+)"' % re.escape(name), wb).group(1)
    return P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', ''))
sp = sheet('Chart Data'); x = open(sp, encoding='utf8').read()
H = {'AN': None, 'AO': 'B', 'AP': 'C', 'AQ': 'D', 'AR': 'E', 'AS': 'G', 'AT': 'H'}
dstyle = re.search(r'<c r="A402"[^>]*\ss="(\d+)"', x).group(1)
for r in range(402, 455):
    x = set_f(x, f'AN{r}', f'IF($A{r}="",IF(COUNT($A$402:$A$454)=0,NA(),MAX($A$402:$A$454)),$A{r})', style=dstyle)
    for col, src in H.items():
        if src: x = set_f(x, f'{col}{r}', f'IF($A{r}="",NA(),N(${src}{r}))')
x = set_f(x, 'AN401', None) if False else x
open(sp, 'w', encoding='utf8').write(x)
MAP = {'ChartWeekB': 'AO', 'ChartWeekC': 'AP', 'ChartWeekD': 'AQ', 'ChartWeekE': 'AR', 'ChartWeekG': 'AS', 'ChartWeekH': 'AT'}
for cf in sorted(os.listdir(P('xl/charts'))):
    if not cf.startswith('chart') or not cf.endswith('.xml'): continue
    p = P('xl/charts/' + cf); s = open(p, encoding='utf8').read()
    if 'ChartWeek' not in s: continue
    s = re.sub(r'<c:(num|str)Cache>.*?</c:\1Cache>', '', s, flags=re.S)
    s = s.replace("<c:cat><c:strRef><c:f>[0]!ChartWeekF</c:f></c:strRef></c:cat>", "<c:cat><c:numRef><c:f>'Chart Data'!$AN$402:$AN$454</c:f></c:numRef></c:cat>")
    for k, v in MAP.items(): s = s.replace(f'<c:f>[0]!{k}</c:f>', f"<c:f>'Chart Data'!${v}$402:${v}$454</c:f>")
    assert 'ChartWeek' not in s, cf
    m = re.search(r'<c:catAx>.*?</c:catAx>', s, re.S); ax = m.group(0)
    ax = ax.replace('<c:catAx>', '<c:dateAx>').replace('</c:catAx>', '</c:dateAx>')
    ax = re.sub(r'<c:numFmt [^>]*/>', '<c:numFmt formatCode="mm/dd" sourceLinked="0"/>', ax)
    ax = re.sub(r'<c:auto val="1"/>', '<c:auto val="0"/>', ax)
    ax = re.sub(r'<c:lblAlgn [^>]*/>|<c:noMultiLvlLbl [^>]*/>', '', ax)
    ax = ax.replace('</c:dateAx>', '<c:baseTimeUnit val="days"/><c:majorUnit val="7"/><c:majorTimeUnit val="days"/></c:dateAx>')
    s = s.replace(m.group(0), ax)
    open(p, 'w', encoding='utf8').write(s); print('chart', cf)
open(P('xl/workbook.xml'), 'w', encoding='utf8').write(re.sub(r'<calcPr([^>]*)/>', lambda m: '<calcPr' + re.sub(r'\sfullCalcOnLoad="\d"', '', m.group(1)) + ' fullCalcOnLoad="1"/>', wb))
if os.path.exists(P('xl/calcChain.xml')): pass
tmp = OUT + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
    for it in z.infolist(): o.write(P(it.filename), it.filename)
os.replace(tmp, OUT)
