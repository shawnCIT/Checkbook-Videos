import sys, os, re, zipfile, tempfile, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5'); from xmlh import set_s, style_at
import openpyxl
SRC, OUT = sys.argv[1:3]; ML = 'Multilingual' in SRC
ws = openpyxl.load_workbook(SRC)['Instructions']; v = lambda r: ws[r].value
assert v('B32') == 'Blue' and v('B31') == 'Tabs are colored:', (v('B31'), v('B32'))
m = re.search(r'applies back to (.+?), so use it to fix a mistake\. (For changes from a date onward.*)$', v('C32')); assert m, v('C32')
calc = re.search(r'calculation tabs \(([^)]*)\)', v('B38')).group(1)
assert v('B39').startswith('•  You can change the dates') and v('B40').startswith('•  The formulas are locked')
NEW = {
 'B32': 'Dark green',
 'C32': f'Questions – answer at the beginning of the season; your answers fill in the hidden Setup and Field Data tabs. If you change an answer during the growing season, the change applies back to {m.group(1)}, so use it to fix a mistake. {m.group(2)}',
 'B38': f'•  Hidden and protected in this grower copy: Setup, Field Data, the crop library (Crops), the reference table (Lookups) and the calculation tabs ({calc}). They fill in automatically. To look at them: Review → Unprotect Workbook, then right-click any tab → Unhide.',
 'B39': '•  Advisers can change the dates and values in Crops and Lookups (soil and irrigation systems): unhide the tab, then Review > Unprotect Sheet. Do not change the calculation tabs.',
 'B40': '•  The hidden tabs are protected so their formulas cannot be overwritten by accident – there is no password (Excel: Review > Unprotect Sheet; LibreOffice: Tools > Protect Sheet). On the visible tabs, type only in the yellow cells.',
}
if ML: NEW['B31'] = 'Tabs are colored (the Instrucciones and ਹਦਾਇਤਾਂ tabs, dark blue-grey, are short guides in Spanish and Punjabi):'
d = tempfile.mkdtemp(); z = zipfile.ZipFile(SRC); z.extractall(d); P = lambda p: os.path.join(d, p)
wb = open(P('xl/workbook.xml'), encoding='utf8').read(); rels = open(P('xl/_rels/workbook.xml.rels'), encoding='utf8').read()
rid = re.search(r'<sheet [^>]*name="Instructions"[^>]*r:id="([^"]+)"', wb).group(1)
sp = P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', ''))
x = open(sp, encoding='utf8').read()
# new style for B32: copy its xf with a dark-green fill
st = open(P('xl/styles.xml'), encoding='utf8').read()
s0 = int(style_at(x, 'B32'))
fills = re.search(r'<fills count="(\d+)">(.*?)</fills>', st, re.S); nf = int(fills.group(1))
st = st.replace(fills.group(0), f'<fills count="{nf+1}">' + fills.group(2) + '<fill><patternFill patternType="solid"><fgColor rgb="FF2E7D32"/><bgColor indexed="64"/></patternFill></fill></fills>')
xfs = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', st, re.S); nx = int(xfs.group(1))
items = re.findall(r'<xf [^>]*?(?:/>|>.*?</xf>)', xfs.group(2), re.S); assert len(items) == nx
newxf = re.sub(r'fillId="\d+"', f'fillId="{nf}"', items[s0])
if 'applyFill' not in newxf: newxf = newxf.replace('<xf ', '<xf applyFill="1" ', 1)
st = st.replace(xfs.group(0), f'<cellXfs count="{nx+1}">' + xfs.group(2) + newxf + '</cellXfs>')
open(P('xl/styles.xml'), 'w', encoding='utf8').write(st)
for ref, t in NEW.items(): x = set_s(x, ref, t, style=nx if ref == 'B32' else None)
open(sp, 'w', encoding='utf8').write(x)
tmp = OUT + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
    for it in z.infolist(): o.write(P(it.filename), it.filename)
os.replace(tmp, OUT); print(os.path.basename(SRC)[:45], 'ok', calc, '|', m.group(1))
