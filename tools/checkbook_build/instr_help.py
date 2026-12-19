import sys, os, re, zipfile, tempfile, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5'); from xmlh import set_s, style_at
from rowins import insert_row
import openpyxl
F = sys.argv[1]
W = openpyxl.load_workbook(F)['Instructions']
r0 = [r for r in range(25, 45) if W.cell(r, 2).value == 'Dark green'][0]
d = tempfile.mkdtemp(); zipfile.ZipFile(F).extractall(d); P = lambda p: os.path.join(d, p)
insert_row(d, 'Instructions', r0 + 1)
wb = open(P('xl/workbook.xml')).read(); rels = open(P('xl/_rels/workbook.xml.rels')).read()
rid = re.search(r'<sheet [^>]*name="Instructions"[^>]*r:id="([^"]+)"', wb).group(1)
sp = P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', ''))
x = open(sp, encoding='utf8').read(); nr = r0 + 1
sb, sc = style_at(x, f'B{r0+2}'), style_at(x, f'C{r0+2}')
# light green swatch from the Green row's style
st = open(P('xl/styles.xml'), encoding='utf8').read()
fills = re.search(r'<fills count="(\d+)">(.*?)</fills>', st, re.S); nf = int(fills.group(1))
st = st.replace(fills.group(0), f'<fills count="{nf+1}">' + fills.group(2) + '<fill><patternFill patternType="solid"><fgColor rgb="FF81C784"/><bgColor indexed="64"/></patternFill></fill></fills>')
xm = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', st, re.S); xfs = re.findall(r'<xf [^>]*?(?:/>|>.*?</xf>)', xm.group(2), re.S)
nx = re.sub(r'fillId="\d+"', f'fillId="{nf}"', xfs[int(sb)]); nx = nx if 'applyFill' in nx else nx.replace('<xf ', '<xf applyFill="1" ', 1)
xfs.append(nx); st = st.replace(xm.group(0), f'<cellXfs count="{len(xfs)}">' + ''.join(xfs) + '</cellXfs>'); open(P('xl/styles.xml'), 'w', encoding='utf8').write(st)
x = re.sub(r'<row r="%d"/>' % nr, f'<row r="{nr}" ht="33" customHeight="1"><c r="B{nr}" s="{len(xfs)-1}"/><c r="C{nr}" s="{sc}"/></row>', x, 1)
x = set_s(x, f'B{nr}', 'Light green')
x = set_s(x, f'C{nr}', 'Help – more detail on each question. The blue → links on the Questions tab open the right part of it.')
open(sp, 'w', encoding='utf8').write(x)
with zipfile.ZipFile(F + '.tmp', 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, fs in os.walk(d):
        for fn in fs: o.write(os.path.join(root, fn), os.path.relpath(os.path.join(root, fn), d))
os.replace(F + '.tmp', F); print('Instructions row', nr)
