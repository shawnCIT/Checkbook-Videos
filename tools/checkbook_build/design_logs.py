"""Redesign the Weather Log, Irrigation Log and Observations tabs.
Inserts K banner rows at the top of each (title, what to do, status), moves every reference that points into them,
hides helper columns, adds visual cues and a help panel.  Usage: design_logs.py IN.xlsx OUT.xlsx"""
import sys, re, os, zipfile, tempfile
from xml.sax.saxutils import escape

SRC, OUT = sys.argv[1], sys.argv[2]
K = 3
TARGETS = ['Weather Log', 'Irrigation Log', 'Observations']
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d)
P = lambda p: os.path.join(d, p)
rd = lambda p: open(P(p), encoding='utf8').read()
def wr(p, s): open(P(p), 'w', encoding='utf8').write(s)
xa = lambda s: escape(s, {'"': '&quot;'})

wb = rd('xl/workbook.xml'); rels = rd('xl/_rels/workbook.xml.rels')
SHEETS = {}
for n, rid in re.findall(r'<sheet name="([^"]+)"[^>]*r:id="([^"]+)"', wb):
    SHEETS[n] = 'xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', '')
ORDER = re.findall(r'<sheet name="([^"]+)"', wb)

# ------------------------------------------------------------------ reference shifting
REF = re.compile(r"(?<![A-Za-z0-9_.$'\]])((?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?(?![A-Za-z0-9_(!])")
def sheet_of(prefix, here):
    if not prefix: return here
    p = prefix[:-1]
    return p[1:-1].replace("''", "'") if p.startswith("'") else p
def shift_formula(f, here):
    out, parts = [], re.split(r'("(?:[^"]|"")*")', f)  # keep string literals untouched
    for i, part in enumerate(parts):
        if i % 2: out.append(part); continue
        def rep(m):
            if sheet_of(m.group(1), here) not in TARGETS: return m.group(0)
            s = (m.group(1) or '') + m.group(2) + m.group(3) + m.group(4) + str(int(m.group(5)) + K)
            if m.group(7): s += ':' + m.group(6) + m.group(7) + m.group(8) + str(int(m.group(9)) + K)
            return s
        out.append(REF.sub(rep, part))
    return ''.join(out)
def shift_area(a):  # "A1:B2" or "A1" (no sheet)
    return re.sub(r'([A-Z]{1,3})(\d+)', lambda m: m.group(1) + str(int(m.group(2)) + K), a)
def shift_sqref(s): return ' '.join(shift_area(x) for x in s.split())
def unesc(s): return s.replace('&lt;', '<').replace('&gt;', '>').replace('&quot;', '"').replace('&apos;', "'").replace('&amp;', '&')
def esc_f(s): return s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
def fix_formulas(xml, here):
    xml = re.sub(r'(<f\b[^>]*>)([^<]*)(</f>)', lambda m: m.group(1) + esc_f(shift_formula(unesc(m.group(2)), here)) + m.group(3), xml)
    xml = re.sub(r'(<formula[12]?>)([^<]*)(</formula[12]?>)', lambda m: m.group(1) + esc_f(shift_formula(unesc(m.group(2)), here)) + m.group(3), xml)
    xml = re.sub(r'(<xm:f>)([^<]*)(</xm:f>)', lambda m: m.group(1) + esc_f(shift_formula(unesc(m.group(2)), here)) + m.group(3), xml)
    return xml
changed = 0
for name, path in SHEETS.items():
    s = rd(path); s2 = fix_formulas(s, name)
    if name in TARGETS:
        s2 = re.sub(r'<row r="(\d+)"', lambda m: f'<row r="{int(m.group(1)) + K}"', s2)
        s2 = re.sub(r'<c r="([A-Z]+)(\d+)"', lambda m: f'<c r="{m.group(1)}{int(m.group(2)) + K}"', s2)
        s2 = re.sub(r'(<f\b[^>]*\bref=")([^"]+)(")', lambda m: m.group(1) + shift_area(m.group(2)) + m.group(3), s2)
        s2 = re.sub(r'(<dimension ref=")([^"]+)(")', lambda m: m.group(1) + shift_area(m.group(2)) + m.group(3), s2)
        s2 = re.sub(r'(<mergeCell ref=")([^"]+)(")', lambda m: m.group(1) + shift_area(m.group(2)) + m.group(3), s2)
        s2 = re.sub(r'(\ssqref=")([^"]+)(")', lambda m: m.group(1) + shift_sqref(m.group(2)) + m.group(3), s2)
        s2 = re.sub(r'(<xm:sqref>)([^<]+)(</xm:sqref>)', lambda m: m.group(1) + shift_sqref(m.group(2)) + m.group(3), s2)
        s2 = re.sub(r'(\sactiveCell=")([^"]+)(")', lambda m: m.group(1) + shift_area(m.group(2)) + m.group(3), s2)
        s2 = re.sub(r'(<hyperlink [^>]*\bref=")([^"]+)(")', lambda m: m.group(1) + shift_area(m.group(2)) + m.group(3), s2)
        assert '<autoFilter' not in s2 and '<rowBreaks' not in s2
    if s2 != s: wr(path, s2); changed += 1
# defined names pointing into the tabs
wb = re.sub(r'(<definedName\b[^>]*>)([^<]*)(</definedName>)', lambda m: m.group(1) + esc_f(shift_formula(unesc(m.group(2)), None)) + m.group(3), wb)
wr('xl/workbook.xml', wb)
print('sheets with moved references:', changed)

# ------------------------------------------------------------------ styles
st = rd('xl/styles.xml')
def add(tag, xml):
    global st
    m = re.search(r'<%s count="(\d+)"([^>]*)>' % tag, st); n = int(m.group(1))
    st = st.replace(m.group(0), f'<{tag} count="{n + 1}"{m.group(2)}>', 1).replace(f'</{tag}>', xml + f'</{tag}>', 1)
    return n
font = lambda sz, color, b=False, i=False: add('fonts', '<font>' + ('<b/>' if b else '') + ('<i/>' if i else '') + f'<sz val="{sz}"/><color rgb="FF{color}"/><name val="Arial"/><family val="2"/></font>')
fill = lambda color: add('fills', f'<fill><patternFill patternType="solid"><fgColor rgb="FF{color}"/><bgColor indexed="64"/></patternFill></fill>')
B_NONE = 0
B_BOT = add('borders', '<border><left/><right/><top/><bottom style="thin"><color rgb="FFB7C9DA"/></bottom><diagonal/></border>')
B_BOX = add('borders', '<border><left style="thin"><color rgb="FFC9D6E3"/></left><right style="thin"><color rgb="FFC9D6E3"/></right><top style="thin"><color rgb="FFC9D6E3"/></top><bottom style="thin"><color rgb="FFC9D6E3"/></bottom><diagonal/></border>')
NUMFMT_DATE = re.search(r'<numFmt numFmtId="(\d+)" formatCode="mm/dd/yyyy"/>', st)
if NUMFMT_DATE: DATEFMT = int(NUMFMT_DATE.group(1))
else:
    ids = [int(x) for x in re.findall(r'numFmtId="(\d+)"', re.search(r'<numFmts[^>]*>.*?</numFmts>', st, re.S).group(0))]
    DATEFMT = max(ids + [163]) + 1
    m = re.search(r'<numFmts count="(\d+)">', st); st = st.replace(m.group(0), f'<numFmts count="{int(m.group(1)) + 1}">').replace('</numFmts>', f'<numFmt numFmtId="{DATEFMT}" formatCode="mm/dd/yyyy"/></numFmts>')
def xf(fnt, fil=0, brd=0, fmt=0, h='left', v='center', wrap=False, indent=0):
    al = f'<alignment horizontal="{h}" vertical="{v}"' + (' wrapText="1"' if wrap else '') + (f' indent="{indent}"' if indent else '') + '/>'
    return add('cellXfs', f'<xf numFmtId="{fmt}" fontId="{fnt}" fillId="{fil}" borderId="{brd}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">{al}</xf>')
F_TITLE = font(15, 'FFFFFF', b=True); F_INSTR = font(11, '1D2329'); F_LAB = font(10, '5B6670'); F_VAL = font(12, '1B5E20', b=True)
F_CARDH = font(11, 'FFFFFF', b=True); F_CARD = font(10, '1D2329'); F_CARD9 = font(9, '1D2329'); F_CARDB = font(10, '1D2329', b=True)
FI_TITLE = fill('1F4E78'); FI_INSTR = fill('EAF1F8'); FI_STAT = fill('F3F8F3'); FI_CARDH = fill('2E7D32'); FI_CARD = fill('F7F9FA')
X = dict(
  title=xf(F_TITLE, FI_TITLE, indent=1), instr=xf(F_INSTR, FI_INSTR, wrap=True, indent=1),
  lab=xf(F_LAB, FI_STAT, B_BOT, h='right'), val=xf(F_VAL, FI_STAT, B_BOT), valDate=xf(F_VAL, FI_STAT, B_BOT, fmt=DATEFMT), stat=xf(F_LAB, FI_STAT, B_BOT),
  cardH=xf(F_CARDH, FI_CARDH, indent=1), card=xf(F_CARD, FI_CARD, B_BOX, v='top', wrap=True, indent=1), cardB=xf(F_CARDB, FI_CARD, B_BOX, indent=1),
  cardVal=xf(F_CARDB, FI_CARD, B_BOX, fmt=2, h='right'), cardInt=xf(F_CARDB, FI_CARD, B_BOX, fmt=1, h='right'), card9=xf(F_CARD9, FI_CARD, B_BOX, v='top', wrap=True, indent=1), cardDate=xf(F_CARDB, FI_CARD, B_BOX, fmt=DATEFMT, h='right'))
def dxf(x): return add('dxfs', '<dxf>' + x + '</dxf>')
D = dict(today=dxf('<font><b/><color rgb="FF0B3D91"/></font><fill><patternFill><bgColor rgb="FFCFE2F3"/></patternFill></fill>'),
         month=dxf('<border><top style="thin"><color rgb="FF1F4E78"/></top></border>'),
         missing=dxf('<fill><patternFill><bgColor rgb="FFFDE2E1"/></patternFill></fill>'),
         pre=dxf('<font><i/><color rgb="FF7F7F7F"/></font>'),
         ok=dxf('<font><b/><color rgb="FF1B5E20"/></font>'),
         f=[dxf(f'<fill><patternFill><bgColor rgb="FF{c}"/></patternFill></fill>') for c in ('DCEBFA', 'FFE6C7', 'DDF2DE', 'EBDDF3', 'FADCE6')])
wr('xl/styles.xml', st)

# ------------------------------------------------------------------ sheet editing helpers
def cell(ref, s, value=None, formula=None):
    if formula is not None: return f'<c r="{ref}" s="{s}"><f>{esc_f(formula)}</f></c>'
    if value is None: return f'<c r="{ref}" s="{s}"/>'
    if isinstance(value, (int, float)): return f'<c r="{ref}" s="{s}"><v>{value}</v></c>'
    return f'<c r="{ref}" s="{s}" t="inlineStr"><is><t xml:space="preserve">{xa(value)}</t></is></c>'
def colnum(c):
    n = 0
    for ch in c: n = n * 26 + ord(ch) - 64
    return n
def set_cells(xml, cells, heights=None):
    """cells: list of <c> xml strings (replace or insert, rows created when missing)"""
    heights = heights or {}
    by_row = {}
    for c in cells:
        ref = re.match(r'<c r="([A-Z]+)(\d+)"', c); by_row.setdefault(int(ref.group(2)), []).append((ref.group(1), c))
    for r in sorted(set(by_row) | set(heights)):
        new = by_row.get(r, [])
        m = re.search(r'<row r="%d"([^>]*?)(/>|>([\s\S]*?)</row>)' % r, xml)
        h = f' ht="{heights[r]}" customHeight="1"' if r in heights else None
        if m:
            attrs = m.group(1).rstrip('/')
            if h: attrs = re.sub(r'\s(ht|customHeight)="[^"]*"', '', attrs) + h
            existing = [(x.group(1), x.group(0)) for x in re.finditer(r'<c r="([A-Z]+)\d+"[^>]*?(?:/>|>[\s\S]*?</c>)', m.group(3) or '')]
            keep = {c: x for c, x in existing}
            for c, x in new: keep[c] = x
            row = f'<row r="{r}"{attrs}>' + ''.join(keep[c] for c in sorted(keep, key=colnum)) + '</row>'
            xml = xml[:m.start()] + row + xml[m.end():]
        else:
            row = f'<row r="{r}"{h or ""}>' + ''.join(x for c, x in sorted(new, key=lambda t: colnum(t[0]))) + '</row>'
            nxt = None
            for mm in re.finditer(r'<row r="(\d+)"', xml):
                if int(mm.group(1)) > r: nxt = mm; break
            if nxt: xml = xml[:nxt.start()] + row + xml[nxt.start():]
            else: xml = xml.replace('</sheetData>', row + '</sheetData>', 1) if '</sheetData>' in xml else xml.replace('<sheetData/>', '<sheetData>' + row + '</sheetData>', 1)
    return xml
def set_cols(xml, spec):  # spec: list of (min, max, width, hidden)
    cols = '<cols>' + ''.join(f'<col min="{a}" max="{b}" width="{w}" customWidth="1"' + (' hidden="1"' if hid else '') + '/>' for a, b, w, hid in spec) + '</cols>'
    return re.sub(r'<cols>[\s\S]*?</cols>', cols, xml, 1) if '<cols>' in xml else xml.replace('<sheetData', cols + '<sheetData', 1)
def add_merges(xml, refs):
    if '<mergeCells' in xml:
        old = re.findall(r'<mergeCell ref="[^"]+"/>', re.search(r'<mergeCells[\s\S]*?</mergeCells>', xml).group(0))
        allm = old + [f'<mergeCell ref="{r}"/>' for r in refs]
        return re.sub(r'<mergeCells[\s\S]*?</mergeCells>', f'<mergeCells count="{len(allm)}">' + ''.join(allm) + '</mergeCells>', xml, 1)
    blk = f'<mergeCells count="{len(refs)}">' + ''.join(f'<mergeCell ref="{r}"/>' for r in refs) + '</mergeCells>'
    for anchor in ('<phoneticPr', '<conditionalFormatting', '<dataValidations', '<hyperlinks', '<printOptions', '<pageMargins'):
        if anchor in xml: return xml.replace(anchor, blk + anchor, 1)
    raise Exception('no anchor')
PRIO = [1000]
def add_cf(xml, sqref, rules):
    txt = ''
    for kind, dxf_id, formula in rules:
        PRIO[0] += 1
        if kind == 'expr': txt += f'<cfRule type="expression" dxfId="{dxf_id}" priority="{PRIO[0]}"><formula>{esc_f(formula)}</formula></cfRule>'
        else: txt += f'<cfRule type="cellIs" dxfId="{dxf_id}" priority="{PRIO[0]}" operator="equal"><formula>{esc_f(formula)}</formula></cfRule>'
    blk = f'<conditionalFormatting sqref="{sqref}">{txt}</conditionalFormatting>'
    for anchor in ('<dataValidations', '<hyperlinks', '<printOptions', '<pageMargins'):
        if anchor in xml: return xml.replace(anchor, blk + anchor, 1)
    raise Exception('no anchor')
def freeze(xml, top_row):
    view = (f'<sheetView zoomScaleNormal="100" workbookViewId="0"><pane ySplit="{top_row - 1}" topLeftCell="A{top_row}" activePane="bottomLeft" state="frozen"/>'
            f'<selection pane="bottomLeft" activeCell="A{top_row}" sqref="A{top_row}"/></sheetView>')
    return re.sub(r'<sheetViews>[\s\S]*?</sheetViews>', '<sheetViews>' + view + '</sheetViews>', xml, 1)
def restyle(xml, refs, s):
    for ref in refs: xml = re.sub(r'(<c r="%s"[^>]*?)\ss="\d+"' % ref, r'\g<1> s="%d"' % s, xml, 1)
    return xml
def banner(xml, title, instr, last_col, status, instr_h=34):
    cells = [cell('A1', X['title'], title)] + [cell(f'{c}1', X['title']) for c in 'BCDEFGH'[:colnum(last_col) - 1]]
    cells += [cell('A2', X['instr'], instr)] + [cell(f'{c}2', X['instr']) for c in 'BCDEFGH'[:colnum(last_col) - 1]]
    used = set()
    for ref, s, v, f in status: cells.append(cell(ref, X[s], v, f)); used.add(re.match(r'[A-Z]+', ref).group(0))
    cells += [cell(f'{c}3', X['stat']) for c in 'ABCDEFGH'[:colnum(last_col)] if c not in used]
    xml = set_cells(xml, cells, {1: 30, 2: instr_h, 3: 22})
    return add_merges(xml, [f'A1:{last_col}1', f'A2:{last_col}2'])
DATA0 = 1 + K + 1  # first data row (was 2)

# ------------------------------------------------------------------ Weather Log
p = SHEETS['Weather Log']; w = rd(p); L = DATA0 + 365  # last data row
w = banner(w, 'Weather Log – daily ETo and rain',
           'Each morning, type yesterday’s ETo and rain (inches) in the yellow cells. Today’s row is highlighted in blue; a red cell means a typing problem – the Check column says what to fix.',
           'E', [('A3', 'lab', 'Filled in through:', None), ('C3', 'valDate', None, f'IF(MAX($K${DATA0}:$K${L})>0,MAX($K${DATA0}:$K${L}),"")'),
                 ('D3', 'lab', 'Days with no ETo before then:', None), ('E3', 'val', None, f'IF(ISNUMBER(C3),COUNTIFS($A${DATA0}:$A${L},"<="&C3,$I${DATA0}:$I${L},""),"")')], instr_h=36)
w = add_merges(w, ['A3:B3'])
# the old note in G1 moves into a help panel
w = re.sub(r'<c r="G4"[^>]*?(?:/>|>[\s\S]*?</c>)', '', w)
card = [cell('G4', X['cardH'], 'This season so far'), cell('H4', X['cardH']),
        cell('G5', X['cardB'], 'ETo total (inches)'), cell('H5', X['cardVal'], None, f'SUM($I${DATA0}:$I${L})'),
        cell('G6', X['cardB'], 'Rain total (inches)'), cell('H6', X['cardVal'], None, f'SUM($J${DATA0}:$J${L})'),
        cell('G7', X['cardB'], 'Days with ETo entered'), cell('H7', X['cardInt'], None, f'COUNT($I${DATA0}:$I${L})'),
        cell('G9', X['cardH'], 'Tips'), cell('H9', X['cardH'])]
tips = ['Where to get ETo and rain: your own weather station, the CIMIS station nearest your fields, or your water district (for example the MAGSA report).',
        'The dates start on the season start date you gave on the Questions tab. Set it before you enter weather – if you change it later, type the weather again.',
        'Missed a few days? Just fill them in – the whole season is recalculated. Leave days blank until you have the numbers; never type 0 for a missing day.',
        'Rain smaller than the minimum on the Questions tab is not counted.']
tip_rows = []
r = 10
for t in tips:
    n = 3 if len(t) > 90 else 2
    card += [cell(f'G{r}', X['card'], '• ' + t)] + [cell(f'{c}{rr}', X['card']) for rr in range(r, r + n) for c in 'GH' if not (c == 'G' and rr == r)]
    tip_rows.append(f'G{r}:H{r + n - 1}'); r += n
w = set_cells(w, card, {4: 36})
w = add_merges(w, ['G4:H4', 'G9:H9'] + tip_rows)
w = set_cols(w, [(1, 1, 13, 0), (2, 2, 11, 0), (3, 3, 12, 0), (4, 4, 30, 0), (5, 5, 24, 0), (6, 6, 3, 0), (7, 7, 44, 0), (8, 8, 12, 0), (9, 11, 12, 1)])
w = add_cf(w, f'A{DATA0}:E{L}', [('expr', D['today'], f'$A{DATA0}=TODAY()'), ('expr', D['month'], f'AND(ISNUMBER($A{DATA0}),DAY($A{DATA0})=1,ROW()>{DATA0})')])
w = add_cf(w, f'B{DATA0}:B{L}', [('expr', D['missing'], f'AND(ISNUMBER($C$3),ISNUMBER($A{DATA0}),$A{DATA0}<=$C$3,$I{DATA0}="")')])
w = add_cf(w, f'E{DATA0}:E{L}', [('cell', D['ok'], '"OK"')])
w = freeze(w, DATA0)
wr(p, w)

# ------------------------------------------------------------------ Irrigation Log
p = SHEETS['Irrigation Log']; w = rd(p); L = DATA0 + 299
w = banner(w, 'Irrigation Log – one row for each irrigation',
           'Type the date, pick the field, then type the amount and pick the unit (blank = inches). Rows can be in any order. A red Check cell means something to fix. The calculator on the right converts hours or gallons to inches.',
           'H', [('A3', 'lab', 'Irrigations recorded:', None), ('C3', 'val', None, f'COUNT($A${DATA0}:$A${L})'),
                 ('D3', 'lab', 'Latest:', None), ('E3', 'valDate', None, f'IF(COUNT($A${DATA0}:$A${L})>0,MAX($A${DATA0}:$A${L}),"")')], instr_h=36)
w = add_merges(w, ['A3:B3'])
w = re.sub(r'(<c r="G4"[^>]*?)(?: t="[^"]*")?>[\s\S]*?</c>', lambda m: m.group(1) + ' t="inlineStr"><is><t>Inches applied (gross)</t></is></c>', w, count=1)
w = set_cells(w, [], {4: 36})
w = set_cols(w, [(1, 1, 12, 0), (2, 2, 27, 0), (3, 3, 10, 0), (4, 4, 16, 0), (5, 5, 30, 0), (6, 6, 9, 1), (7, 7, 15, 0), (8, 8, 30, 0), (9, 9, 3, 0),
                 (10, 10, 36.1, 0), (11, 11, 11.7, 0), (12, 12, 29, 0)])
w = add_cf(w, f'A{DATA0}:E{L}', [('expr', D['pre'], f'$D{DATA0}="Pre-irrigation"')])
w = add_cf(w, f'B{DATA0}:B{L}', [('expr', D['f'][i], f'$F{DATA0}="F0{i + 1}"') for i in range(5)])
w = add_cf(w, f'H{DATA0}:H{L}', [('cell', D['ok'], '"OK"')])
w = freeze(w, DATA0)
wr(p, w)

# ------------------------------------------------------------------ Observations
p = SHEETS['Observations']; w = rd(p); L = DATA0 + 49
w = banner(w, 'Observations – crop stages, target changes and sensor readings',
           'Record what you see: the real date of a crop stage, a new irrigation target (MAD %), or a soil moisture sensor reading. Pick the field and what you observed from the lists; the notes on the right explain each choice.',
           'H', [('A3', 'lab', 'Notes recorded:', None), ('C3', 'val', None, f'COUNT($A${DATA0}:$A${L})')], instr_h=36)
w = add_merges(w, ['A3:B3'])
# help panel: heading + bigger text
hdr = re.search(r'<c r="J4"[^>]*?(?:/>|>[\s\S]*?</c>)', w)
w = restyle(w, ['J4'], X['cardH'])
w = restyle(w, [f'J{r}' for r in range(5, 4 + 20) if re.search(r'<c r="J%d"[^>]*>(?:<is>|<v>)' % r, w)], X['card9'])
w = set_cells(w, [], {4: 42})
w = set_cols(w, [(1, 1, 12, 0), (2, 2, 27, 0), (3, 3, 44, 0), (4, 4, 18, 0), (5, 5, 30, 0), (6, 6, 9, 1), (7, 7, 11, 0), (8, 8, 32, 0), (9, 9, 3, 0),
                 (10, 10, 100, 0), (11, 11, 8.7, 0), (12, 18, 13, 1)])
w = add_cf(w, f'B{DATA0}:B{L}', [('expr', D['f'][i], f'$F{DATA0}="F0{i + 1}"') for i in range(5)])
w = add_cf(w, f'H{DATA0}:H{L}', [('cell', D['ok'], '"OK"')])
w = freeze(w, DATA0)
wr(p, w)

# ------------------------------------------------------------------ clear stored results, calcChain, zip
for f in os.listdir(P('xl/worksheets')):
    if not f.endswith('.xml'): continue
    pth = 'xl/worksheets/' + f; s = rd(pth)
    s = re.sub(r'<c r="[A-Z]+\d+"(?:\s+[A-Za-z:]+="[^"]*")*>[\s\S]*?</c>', lambda c: c.group(0) if '<f' not in c.group(0) else re.sub(r'\s+t="(?:str|n|b|e)"', '', re.sub(r'<v>[^<]*</v>', '', c.group(0)), count=1), s)
    wr(pth, s)
if os.path.exists(P('xl/calcChain.xml')):
    os.remove(P('xl/calcChain.xml'))
    wr('xl/_rels/workbook.xml.rels', re.sub(r'<Relationship [^>]*calcChain[^>]*/>', '', rd('xl/_rels/workbook.xml.rels')))
    wr('[Content_Types].xml', re.sub(r'<Override [^>]*calcChain[^>]*/>', '', rd('[Content_Types].xml')))
if os.path.exists(OUT): os.remove(OUT)
with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as z:
    names = sorted((os.path.relpath(os.path.join(r, f), d) for r, _, fs in os.walk(d) for f in fs), key=lambda x: (x != '[Content_Types].xml', x))
    for nm in names: z.write(P(nm), nm)
print('built', OUT)
