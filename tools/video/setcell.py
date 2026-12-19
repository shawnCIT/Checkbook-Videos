"""Set or clear cells in any sheet, keeping styles and formulas elsewhere.
Usage: python3 setcell.py SRC OUT "Sheet!A5=d:2021-06-08" "Sheet!B5=F01 – Almond" "Sheet!D5=19" "Sheet!E18="
  d:YYYY-MM-DD = date, a number = number, empty = clear, anything else = text."""
import sys, os, re, zipfile, tempfile, html, datetime as dt, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5'); from xmlh import set_s, CELL, add_cell
SRC, OUT = sys.argv[1:3]
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d); P = lambda p: os.path.join(d, p)
wb = open(P('xl/workbook.xml')).read(); rels = open(P('xl/_rels/workbook.xml.rels')).read()
SH = {html.unescape(m.group(1)): P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % m.group(2), rels).group(1).replace('/xl/', '')) for m in re.finditer(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb)}
for a in sys.argv[3:]:
    loc, val = a.split('=', 1); sheet, ref = loc.rsplit('!', 1)
    x = open(SH[sheet], encoding='utf8').read(); m = CELL(ref).search(x)
    st = re.search(r'\ss="\d+"', m.group(1)) if m else None; s = st.group(0) if st else ''
    if val.startswith('d:'): val = str((dt.date.fromisoformat(val[2:]) - dt.date(1899, 12, 30)).days)
    if val == '': new = f'<c r="{ref}"{s}/>'
    else:
        try: float(val); new = f'<c r="{ref}"{s}><v>{val}</v></c>'
        except ValueError: new = None
    if new is None: x = set_s(x, ref, val)
    elif m: x = x[:m.start()] + new + x[m.end():]
    else: x = add_cell(x, ref, new)
    open(SH[sheet], 'w', encoding='utf8').write(x)
wb = re.sub(r'<calcPr([^>]*)/>', lambda m: '<calcPr' + re.sub(r'\sfullCalcOnLoad="\d"', '', m.group(1)) + ' fullCalcOnLoad="1"/>', wb); open(P('xl/workbook.xml'), 'w').write(wb)
with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, fs in os.walk(d):
        for fn in fs: o.write(os.path.join(root, fn), os.path.relpath(os.path.join(root, fn), d))
print(OUT, len(sys.argv) - 3, 'cells')
