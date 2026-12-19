import sys, os, re, zipfile, tempfile, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5')
from wrapest import lines, colpx
from xmlh import CELL, add_cell
import openpyxl
SRC, OUT = sys.argv[1:3]
ws = openpyxl.load_workbook(SRC)['Instructions']
W = {k: v.width for k, v in ws.column_dimensions.items()}
mer = {r.min_row for r in ws.merged_cells.ranges if r.min_col == 2 and r.max_col == 3}
SEP = '<bottom style="thin"><color rgb="FFD9D9D9"/></bottom>'
def txt(c): return c.value if isinstance(c.value, str) and not c.value.startswith('=') else None
def kind(r):
    b, c = ws.cell(r, 2), ws.cell(r, 3)
    if b.value in (None, '') and c.value in (None, ''): return 'blank'
    if isinstance(b.value, str) and b.value.startswith('='): return 'link'
    if b.fill.fill_type == 'solid' and b.fill.fgColor.rgb == 'FF1F4E79': return 'head'
    if b.font.sz and b.font.sz > 11.2: return 'sub'
    return 'body'
K = {r: kind(r) for r in range(1, ws.max_row + 1)}
first = min(r for r in K if K[r] == 'head')   # body rows from the first section on
heights, seps = {}, []
for r in range(first, ws.max_row + 1):
    if K[r] != 'body': continue
    b, c = ws.cell(r, 2), ws.cell(r, 3)
    if r in mer: L = lines(b.value, b.font.b, b.font.sz or 11, colpx(W['B']) + colpx(W['C']) - 12)
    else: L = max(lines(b.value or '', b.font.b, b.font.sz or 11, colpx(W['B']) - 12), lines(c.value or '', c.font.b, c.font.sz or 11, colpx(W['C']) - 12))
    heights[r] = round(max(20.25, L * 15 + 5.25), 2)
    t = str(b.value).strip(); nxt = r + 1
    lead = t.endswith(':') and K.get(nxt) == 'body'
    bullet_run = t.startswith('•') and K.get(nxt) == 'body' and str(ws.cell(nxt, 2).value).startswith('•')
    if not (lead or bullet_run): seps.append(r)
d = tempfile.mkdtemp(); z = zipfile.ZipFile(SRC); z.extractall(d); P = lambda p: os.path.join(d, p)
wb = open(P('xl/workbook.xml'), encoding='utf8').read(); rels = open(P('xl/_rels/workbook.xml.rels'), encoding='utf8').read()
rid = re.search(r'<sheet [^>]*name="Instructions"[^>]*r:id="([^"]+)"', wb).group(1)
sp = P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', ''))
x = open(sp, encoding='utf8').read(); st = open(P('xl/styles.xml'), encoding='utf8').read()
bm = re.search(r'<borders count="(\d+)">(.*?)</borders>', st, re.S)
borders = re.findall(r'<border(?: [^>]*)?/>|<border(?: [^>]*)?>.*?</border>', bm.group(2), re.S); assert len(borders) == int(bm.group(1))
xm = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', st, re.S)
xfs = re.findall(r'<xf [^>]*?(?:/>|>.*?</xf>)', xm.group(2), re.S); assert len(xfs) == int(xm.group(1))
cache = {}
def sep_style(s):
    s = int(s or 0)
    if s in cache: return cache[s]
    xf = xfs[s]; bid = int(re.search(r'borderId="(\d+)"', xf).group(1)) if 'borderId' in xf else 0
    bd = borders[bid]
    if bd.endswith('/>'): bd = bd[:-2] + '><left/><right/><top/>' + SEP + '<diagonal/></border>'
    elif re.search(r'<bottom\b', bd): bd = re.sub(r'<bottom\b[^>]*/>|<bottom\b[^>]*>.*?</bottom>', SEP, bd, 1, flags=re.S)
    elif '<diagonal' in bd: bd = bd.replace('<diagonal', SEP + '<diagonal', 1)
    else: bd = bd.replace('</border>', SEP + '</border>')
    borders.append(bd); nb = len(borders) - 1
    nx = re.sub(r'borderId="\d+"', f'borderId="{nb}"', xf) if 'borderId' in xf else xf.replace('<xf ', f'<xf borderId="{nb}" ', 1)
    if 'applyBorder' not in nx: nx = nx.replace('<xf ', '<xf applyBorder="1" ', 1)
    xfs.append(nx); cache[s] = len(xfs) - 1; return cache[s]
for r in ([] if os.environ.get("NOSEP") else seps):
    for col in 'BC':
        ref = f'{col}{r}'; m = CELL(ref).search(x)
        if m:
            s = re.search(r'\ss="(\d+)"', m.group(1)); ns = sep_style(s.group(1) if s else 0)
            attrs = re.sub(r'\ss="\d+"', '', m.group(1)) + f' s="{ns}"'
            head = f'<c r="{ref}"'; x = x[:m.start()] + head + attrs + m.group(0)[len(head) + len(m.group(1)):] + x[m.end():]
        else:
            mb = CELL(f'B{r}').search(x); s = re.search(r'\ss="(\d+)"', mb.group(1)) if mb else None
            x = add_cell(x, ref, f'<c r="{ref}" s="{sep_style(s.group(1) if s else 0)}"/>')
for r, h in heights.items():
    m = re.search(r'<row r="%d"[^>]*>' % r, x); tag = m.group(0)
    t2 = re.sub(r'\s(ht|customHeight)="[^"]*"', '', tag).replace(f'<row r="{r}"', f'<row r="{r}" ht="{h}" customHeight="1"', 1)
    x = x.replace(tag, t2, 1)
st = st.replace(bm.group(0), f'<borders count="{len(borders)}">' + ''.join(borders) + '</borders>')
xm = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', st, re.S)
st = st.replace(xm.group(0), f'<cellXfs count="{len(xfs)}">' + ''.join(xfs) + '</cellXfs>')
open(sp, 'w', encoding='utf8').write(x); open(P('xl/styles.xml'), 'w', encoding='utf8').write(st)
tmp = OUT + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
    for it in z.infolist(): o.write(P(it.filename), it.filename)
os.replace(tmp, OUT); print(os.path.basename(SRC)[:50], 'rows sized', len(heights), 'separators', len(seps))
