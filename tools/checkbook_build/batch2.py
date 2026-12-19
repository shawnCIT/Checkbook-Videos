# "usual" -> "typical", tighter date checks, Kc message fix
import sys, os, re, zipfile, tempfile, html, warnings; warnings.filterwarnings('ignore')
import openpyxl
F = sys.argv[1]
W = openpyxl.load_workbook(F); Q = W['Questions']
lab = {str(Q.cell(r, 1).value or '').strip(): r for r in range(1, Q.max_row + 1)}
d = tempfile.mkdtemp(); zipfile.ZipFile(F).extractall(d); P = lambda p: os.path.join(d, p)
rd = lambda p: open(p, encoding='utf8').read()
def wr(p, s): open(p, 'w', encoding='utf8').write(s)
wb = rd(P('xl/workbook.xml')); rels = rd(P('xl/_rels/workbook.xml.rels'))
SH = {html.unescape(m.group(1)): P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % m.group(2), rels).group(1).replace('/xl/', '')) for m in re.finditer(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb)}
# ---- 1. usual -> typical (text nodes and string literals in formulas)
hits = []
def ty(t):
    def rep(m):
        w = m.group(0); hits.append(w); return {'usual': 'typical', 'Usual': 'Typical'}[w]
    return re.sub(r'\b[Uu]sual\b', rep, t)
for root, _, fs in os.walk(d):
    for fn in fs:
        if fn.endswith('.xml') and ('worksheets' in root or fn == 'sharedStrings.xml'):
            p = os.path.join(root, fn); s = rd(p)
            s2 = re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)', lambda m: m.group(1) + ty(m.group(2)) + m.group(3), s)
            s2 = re.sub(r'(<f[^>]*>)([^<]*)(</f>)', lambda m: m.group(1) + re.sub(r'(&quot;|")([^"&]*?)(&quot;|")', lambda mm: mm.group(1) + ty(mm.group(2)) + mm.group(3), m.group(2)) + m.group(3), s2)
            if s2 != s: wr(p, s2)
# ---- 2. date checks
def dv_custom(sqref, f1, title, msg):
    return (f'<dataValidation type="custom" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="{html.escape(title)}" error="{html.escape(msg)}" sqref="{sqref}">'
            f'<formula1>{html.escape(f1, quote=False)}</formula1></dataValidation>')
def replace_dv(x, cells_regex, newdv):
    # drop existing dataValidation elements whose sqref covers these cells, then add the new one
    def drop(m):
        sq = re.search(r'sqref="([^"]+)"', m.group(0)).group(1)
        keep = [t for t in sq.split() if not re.fullmatch(cells_regex, t)]
        if len(keep) == len(sq.split()): return m.group(0)
        if not keep: return ''
        return m.group(0).replace(f'sqref="{sq}"', f'sqref="{" ".join(keep)}"')
    x = re.sub(r'<dataValidation [^>]*>.*?</dataValidation>', drop, x, flags=re.S)
    x = re.sub(r'<dataValidations count="\d+"(\s*)>', lambda m: '<dataValidations count="0">' + newdv, x, 1)
    n = len(re.findall(r'<dataValidation ', x)); return re.sub(r'<dataValidations count="\d+"', f'<dataValidations count="{n}"', x, 1)
q = rd(SH['Questions'])
first = lab.get('Planting date (month/day/year)') or lab.get('Leafout date (month/day/year)') or lab.get('Green-up date, or planting date for a new stand (month/day/year)')
second = lab.get('Expected harvest date (month/day/year)') or lab.get('End of season – leaf drop (month/day/year)') or lab.get('End of season – after the last cutting (month/day/year)')
INS = "Enter the season start date (row 5) first, then a date from that day to one year later. Check the year."
q = replace_dv(q, r'C5', dv_custom('C5', 'AND(ISNUMBER(C5),C5>=DATE(2020,1,1),C5<=DATE(2040,12,31))', 'Season start', 'Enter a date between 01/01/2020 and 12/31/2040 (month/day/year).'))
q = replace_dv(q, rf'C{first}(:G{first})?', dv_custom(f'C{first}:G{first}', f'AND(ISNUMBER(C{first}),ISNUMBER($C$5),C{first}>=$C$5,C{first}<=$C$5+365)', 'Date outside the season', "This date must fall within the season: from the season start date (row 5) to one year later. Check the year."))
q = replace_dv(q, rf'C{second}(:G{second})?', dv_custom(f'C{second}:G{second}', f'AND(ISNUMBER(C{second}),ISNUMBER($C$5),C{second}<=$C$5+365,C{second}>IF(ISNUMBER(C{first}),C{first},$C$5))', 'Date outside the season', "This date must be after the date above (or the season start) and no later than one year after the season start. Check the year."))
if 'Last irrigation date – optional (month/day/year)' in lab:
    r = lab['Last irrigation date – optional (month/day/year)']
    q = replace_dv(q, rf'C{r}(:G{r})?', dv_custom(f'C{r}:G{r}', f'AND(ISNUMBER(C{r}),ISNUMBER($C$5),C{r}>=$C$5,C{r}<=$C$5+365)', 'Date outside the season', "This date must fall within the season: from the season start date (row 5) to one year later. Check the year."))
q, nk = re.subn(r'error="Enter 0\.05 to 2\.00\."', 'error="Enter 0.05 to 1.30."', q)
wr(SH['Questions'], q)
o = rd(SH['Observations'])
o = replace_dv(o, r'A5:A54', dv_custom('A5:A54', 'AND(ISNUMBER(A5),ISNUMBER(Questions!$C$5),A5>=Questions!$C$5,A5<=Questions!$C$5+365)', 'Date outside the season', "Enter a date within the season: from the season start date (Questions tab) to one year later, as mm/dd/yyyy. Check the year."))
wr(SH['Observations'], o)
nk2 = 0
for nm, p in SH.items():
    x = rd(p); x2, k = re.subn(r'Enter 0\.05 to 2\.00', 'Enter 0.05 to 1.30', x); nk2 += k
    if x2 != x: wr(p, x2)
with zipfile.ZipFile(F + '.tmp', 'w', zipfile.ZIP_DEFLATED) as o2:
    for root, _, fs in os.walk(d):
        for fn in fs: o2.write(os.path.join(root, fn), os.path.relpath(os.path.join(root, fn), d))
os.replace(F + '.tmp', F); print(F[-58:], '| usual->typical', len(hits), '| date rows', first, second, '| Kc msgs', nk + nk2)
