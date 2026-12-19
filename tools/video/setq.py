"""Set or clear one answer on the Questions tab, found by its label in column A.
Usage: python3 setq.py SRC OUT "label start" COL [value]   (no value = clear)"""
import sys, os, re, zipfile, tempfile, html, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5'); from xmlh import set_s, CELL
import openpyxl
SRC, OUT, LAB, COL = sys.argv[1:5]; VAL = sys.argv[5] if len(sys.argv) > 5 else None
Q = openpyxl.load_workbook(SRC)['Questions']
row = next(r for r in range(1, Q.max_row + 1) if str(Q.cell(r, 1).value or '').strip().startswith(LAB))
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d); P = lambda p: os.path.join(d, p)
wb = open(P('xl/workbook.xml')).read(); rels = open(P('xl/_rels/workbook.xml.rels')).read()
SH = {html.unescape(m.group(1)): P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % m.group(2), rels).group(1).replace('/xl/', '')) for m in re.finditer(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb)}
q = open(SH['Questions'], encoding='utf8').read(); ref = f'{COL}{row}'
m = CELL(ref).search(q); st = re.search(r'\ss="\d+"', m.group(1)) if m else None; s = st.group(0) if st else ''
if VAL is None: new = f'<c r="{ref}"{s}/>'
else:
    try: float(VAL); new = f'<c r="{ref}"{s}><v>{VAL}</v></c>'
    except ValueError: new = None
if new is None: q = set_s(q, ref, VAL)
else: q = q[:m.start()] + new + q[m.end():]
open(SH['Questions'], 'w', encoding='utf8').write(q)
wb = re.sub(r'<calcPr([^>]*)/>', lambda m: '<calcPr' + re.sub(r'\sfullCalcOnLoad="\d"', '', m.group(1)) + ' fullCalcOnLoad="1"/>', wb); open(P('xl/workbook.xml'), 'w').write(wb)
with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, fs in os.walk(d):
        for fn in fs: o.write(os.path.join(root, fn), os.path.relpath(os.path.join(root, fn), d))
print(OUT, ref, 'cleared' if VAL is None else f'= {VAL}')
