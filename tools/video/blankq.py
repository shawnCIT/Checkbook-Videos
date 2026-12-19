"""Clear every answer on the Questions tab (season and all field columns), keeping formulas and helper rows.
Usage: python3 blankq.py SRC OUT"""
import sys, os, re, zipfile, tempfile, html, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5'); from xmlh import CELL
import openpyxl
SRC, OUT = sys.argv[1:3]
F = openpyxl.load_workbook(SRC)['Questions']
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d); P = lambda p: os.path.join(d, p)
wb = open(P('xl/workbook.xml')).read(); rels = open(P('xl/_rels/workbook.xml.rels')).read()
SH = {html.unescape(m.group(1)): P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % m.group(2), rels).group(1).replace('/xl/', '')) for m in re.finditer(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb)}
q = open(SH['Questions'], encoding='utf8').read(); n = 0
hdr = next(r for r in range(1, 20) if F.cell(r, 2).value == 'Help')          # the "Question | Help | F01" row
for r in range(4, F.max_row + 1):
    lab = str(F.cell(r, 1).value or '')
    if lab.startswith('helper') or r == hdr: continue
    for c in 'CDEFG':
        v = F[f'{c}{r}'].value
        if v is None or (isinstance(v, str) and v.startswith('=')): continue
        m = CELL(f'{c}{r}').search(q); st = re.search(r'\ss="\d+"', m.group(1))
        q = q[:m.start()] + f'<c r="{c}{r}"{st.group(0) if st else ""}/>' + q[m.end():]; n += 1
open(SH['Questions'], 'w', encoding='utf8').write(q)
wb = re.sub(r'<calcPr([^>]*)/>', lambda m: '<calcPr' + re.sub(r'\sfullCalcOnLoad="\d"', '', m.group(1)) + ' fullCalcOnLoad="1"/>', wb); open(P('xl/workbook.xml'), 'w').write(wb)
with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, fs in os.walk(d):
        for fn in fs: o.write(os.path.join(root, fn), os.path.relpath(os.path.join(root, fn), d))
print(OUT, 'answers cleared', n)
