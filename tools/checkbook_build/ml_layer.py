"""Multilingual layer for a forage Checkbook that already has the Questions tab (multilingual build) and the redesigned logs.
  ml_layer.py extract FAMILY IN.xlsx phrases_out.json          -> every English phrase that farmers can see on the switching tabs
  ml_layer.py build   FAMILY IN.xlsx OUT.xlsx [language]       -> the switching workbook (language = English | Español | ਪੰਜਾਬੀ)"""
import sys, re, os, json, zipfile, tempfile, html
import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string as colnum
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from flit import literals, replace_outputs

MODE, FAMILY, SRC, OUT = sys.argv[1:5]
LANG = sys.argv[5] if len(sys.argv) > 5 else 'English'
ALF = FAMILY == 'alfalfa'
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d)
P = lambda p: os.path.join(d, p)
rd = lambda p: open(P(p), encoding='utf8').read()
def wr(p, s): open(P(p), 'w', encoding='utf8').write(s)
unesc = html.unescape
def esc(s): return s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
def escq(s): return esc(s).replace('"', '&quot;')
LETTERS = re.compile(r'[A-Za-z]{2}')

wbx = rd('xl/workbook.xml'); rels = rd('xl/_rels/workbook.xml.rels')
SHEETS = {}
for n, rid in re.findall(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wbx):
    SHEETS[unesc(n)] = 'xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', '')
XML = {n: rd(p) for n, p in SHEETS.items()}
WB = openpyxl.load_workbook(SRC)      # constants (shared strings resolved)

CELL = re.compile(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>([\s\S]*?)</c>)')
def cells(sheet):
    for m in CELL.finditer(XML[sheet]):
        yield m.group(1), int(m.group(2)), m
def formula_of(sheet, ref):
    m = re.search(r'<c r="%s"(?=[ />])[^>]*?(?:/>|>([\s\S]*?)</c>)' % ref, XML[sheet])
    if not m or not m.group(1): return None, None
    f = re.search(r'<f\b([^>]*)>([^<]*)</f>', m.group(1))
    if f: return unesc(f.group(2)), f.group(1)
    if re.search(r'<f\b[^>]*/>', m.group(1)): return '', 'shared-child'
    return None, None
def const_text(sheet, ref):
    v = WB[sheet][ref].value
    return v if isinstance(v, str) and not v.startswith('=') else None

# ------------------------------------------------------------------ target selection
def summary_calc_row():
    ws = WB['Summary']
    for r in range(1, ws.max_row + 1):
        if str(ws.cell(r, 1).value or '').startswith('Calculation table'): return r
    raise Exception('no calc table')
TS = summary_calc_row()           # title row of the calculation table; header TS+1; fields TS+2..TS+6
HDR = {str(WB['Summary'].cell(TS + 1, c).value): get_column_letter(c) for c in range(1, WB['Summary'].max_column + 1) if WB['Summary'].cell(TS + 1, c).value}
NOTE_COLS = [HDR['Data note']] + [HDR[k] for k in ('Data note detail (helper)', 'Last-irrigation note (helper)') if k in HDR]
if ALF: NOTE_COLS += ['AF', 'AG']   # unnamed helpers that only feed the Data note
CONST, INPLACE, WRAP = [], [], []   # (sheet, ref)
def in_rect(c, r, c1, r1, c2, r2): return colnum(c1) <= colnum(c) <= colnum(c2) and r1 <= r <= r2
def collect():
    for sheet, rects_const, rects_formula_inplace, rects_wrap in [
        ('Weather Log', [('A', 1, 'E', 4), ('G', 1, 'H', 40)], [('E', 5, 'E', 370)], []),
        ('Irrigation Log', [('A', 1, 'H', 4), ('J', 1, 'L', 40)], [('H', 5, 'H', 304), ('J', 1, 'L', 40)], []),
        ('Observations', [('A', 1, 'H', 4), ('J', 1, 'J', 40)], [('G', 5, 'H', 54)], []),
        ('Summary', [('A', 1, 'AZ', TS - 1)], [], [('A', 1, 'AZ', TS - 1)]),
        ('Charts', [('A', 1, 'Z', 120)], [('C', 9, 'C', 9)], [('C', 4, 'C', 6)]),
        ('Chart Data', [('AD', 1, 'AD', 20)], [], []),
    ] + ([('Cuttings', [('B', 1, 'F', 15)], [('B', 3, 'B', 3), ('C', 16, 'C', 16), ('E', 12, 'E', 12)], [('B', 6, 'B', 8), ('D', 11, 'E', 13), ('F', 16, 'F', 25)])] if ALF else []):
        for c, r, m in cells(sheet):
            ref = f'{c}{r}'
            f, kind = formula_of(sheet, ref)
            if f is None:
                if sheet == 'Charts' and ref == 'C3': continue          # the field picked by the farmer
                t = const_text(sheet, ref)
                if t and LETTERS.search(t) and any(in_rect(c, r, *x) for x in rects_const): CONST.append((sheet, ref))
            elif any(in_rect(c, r, *x) for x in rects_formula_inplace): INPLACE.append((sheet, ref))
            elif any(in_rect(c, r, *x) for x in rects_wrap):
                if sheet == 'Summary' and 'HYPERLINK' in f: INPLACE.append((sheet, ref))
                else: WRAP.append((sheet, ref))
    for col in NOTE_COLS:
        for r in range(TS + 2, TS + 7): INPLACE.append(('Summary', f'{col}{r}'))
collect()
REF = re.compile(r"(?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_ .]*))?!?\$?([A-Z]{1,3})\$?(\d+)")
def sources(sheet, f):
    """cells whose text the display formula f shows: referenced cells (first cell of a range)"""
    out = []
    for m in re.finditer(r"(?:('(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?[A-Z]{1,3}\$?\d+)?(?![A-Za-z0-9_(])", f):
        sh = m.group(1); sh = (sh[1:-1].replace("''", "'") if sh and sh.startswith("'") else sh) or sheet
        if sh in XML: out.append((sh, f'{m.group(2)}{m.group(3)}'))
    return out
CROPS = [str(WB['Crops'][f'A{r}'].value) for r in range(5, 29) if WB['Crops'][f'A{r}'].value and not str(WB['Crops'][f'A{r}'].value).startswith('=')]
def good_fragment(t): return bool(t) and LETTERS.search(t) and len(t.strip()) >= 4 and not t.startswith(('<', '>', '='))
def fragments_of(sheet, ref):
    """output text written in the formula of a source cell (never typed values: field names are the farmer's own)"""
    f, _ = formula_of(sheet, ref)
    if not f: return []
    frs = [t for _, _, t, o in literals(f) if o and good_fragment(t)]
    if re.search(r"'Field Data'!\$?[C-G]?\$?8\b|'Field Data'!\$C\$8:\$G\$8", f): frs += CROPS
    return frs
INPLACE_SET = set(INPLACE)
WRAP_FR = {}
for sheet, ref in WRAP:
    f, _ = formula_of(sheet, ref)
    srcs = [s for s in sources(sheet, f) if s != (sheet, ref)]
    if srcs and all(s in INPLACE_SET for s in srcs): continue          # already translated where it is built
    frs = set(fr for s in srcs for fr in fragments_of(*s)) | set(t for _, _, t, o in literals(f) if o and good_fragment(t))
    if re.search(r"'Field Data'!\$?[C-G]?\$?8\b|'Field Data'!\$C\$8:\$G\$8", f): frs |= set(CROPS)
    if frs: WRAP_FR[(sheet, ref)] = sorted(frs, key=lambda x: -len(x))
# Field check messages of Field Data, shown translated on the Questions tab
FD18_FR = sorted(set(fragments_of('Field Data', 'C18')), key=lambda x: -len(x))
# choice lists of the logs
def dv_list(sheet, col):
    x = XML[sheet]
    for m in re.finditer(r'<x14:dataValidation\b[\s\S]*?</x14:dataValidation>', x):
        if re.search(r'<xm:sqref>%s\d+' % col, m.group(0)):
            return re.search(r'<xm:f>([^<]*)</xm:f>', m.group(0)).group(1)
    for m in re.finditer(r'<dataValidation [^>]*sqref="%s\d+[^"]*"[^>]*>[\s\S]*?</dataValidation>' % col, x):
        return unesc(re.search(r'<formula1>([^<]*)</formula1>', m.group(0)).group(1))
def list_items(src):
    src = unesc(src)
    if src.startswith('"'): return src.strip('"').split(',')
    m = re.match(r"'?([^'!]+)'?!\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)", src)
    ws = WB[m.group(1)]
    return [str(ws[f'{m.group(2)}{r}'].value) for r in range(int(m.group(3)), int(m.group(5)) + 1) if ws[f'{m.group(2)}{r}'].value not in (None, '')]
UNITS = list_items(dv_list('Irrigation Log', 'D')); OBS = list_items(dv_list('Observations', 'C'))
# chart titles
CHART_TITLES = []
for n in sorted(x for x in os.listdir(P('xl/charts')) if x.startswith('chart')):
    s = rd('xl/charts/' + n)
    for t in re.findall(r'<c:title>([\s\S]*?)</c:title>', s):
        tt = ''.join(unesc(x) for x in re.findall(r'<a:t>([^<]*)</a:t>', t))
        if tt: CHART_TITLES.append(tt)

# ------------------------------------------------------------------ the phrases
PH = []
def ph(t, where):
    if t and LETTERS.search(t): PH.append((t, where))
for s, r in CONST: ph(const_text(s, r), f'{s}!{r} label')
for s, r in INPLACE:
    f, _ = formula_of(s, r)
    for _, _, t, o in literals(f or ''):
        if o: ph(t, f'{s}!{r} message piece')
for k, frs in WRAP_FR.items():
    for t in frs: ph(t, f'{k[0]}!{k[1]} shown text')
for t in FD18_FR: ph(t, 'Field check message (Questions tab)')
FDREF = re.compile(r"'(Field Data|Cutting Calc)'!\$?([C-G])\$?(18|119|60)(?![0-9:])")
FD18RANGE = re.compile(r"'Field Data'!\$?C\$?18:\$?G\$?18(?![0-9])")
FD_FR = {}
for s_, r_ in INPLACE:
    f_, _ = formula_of(s_, r_)
    for m_ in FDREF.finditer(f_ or ''):
        key = (m_.group(1), m_.group(2) + m_.group(3))
        if key not in FD_FR: FD_FR[key] = sorted(set(fragments_of(*key)), key=lambda x: -len(x))
# the cutting checks reach the Data note without their "Check: " prefix (MID(...,8,200) in Cutting Calc row 60)
for k_ in list(FD_FR):
    if k_[0] == 'Cutting Calc':
        extra = set()
        for r_ in range(12, 52):
            f_, _ = formula_of('Cutting Calc', f'C{r_}')
            extra |= {t[7:] for t in re.findall(r'"(Check: [^"]+)"', f_ or '')}
        FD_FR[k_] = sorted(set(FD_FR[k_]) | extra, key=lambda x: -len(x))
for k_, frs_ in FD_FR.items():
    for t in frs_: ph(t, f'{k_[0]}!{k_[1]} text taken into a message')
for t in UNITS: ph(t, 'Irrigation Log unit choice')
for t in OBS: ph(t, 'Observations choice')
for t in CHART_TITLES: ph(t, 'chart title')
seen = {}
for t, w in PH: seen.setdefault(t, w)
if MODE == 'extract':
    json.dump(seen, open(OUT, 'w'), ensure_ascii=False, indent=0)
    print(FAMILY, 'phrases:', len(seen), '| labels', len(CONST), 'message cells', len(INPLACE), 'shown cells', len(WRAP), 'units', UNITS, 'obs', len(OBS), 'titles', len(CHART_TITLES))
    sys.exit()

# ================================================================== BUILD
from phrases import TR           # English -> (Spanish, Punjabi)
from guide import GUIDE, TAB_NAMES
missing = sorted(t for t in seen if t not in TR)
ROWOF = {}
qrows = {}
k = 1000
for t in sorted(seen):
    ROWOF[t] = k; es, pa = TR.get(t, ('', ''))
    qrows[k] = [f'<c r="B{k}" t="inlineStr"><is><t xml:space="preserve">{escq(t)}</t></is></c>',
                f'<c r="C{k}" t="inlineStr"><is><t xml:space="preserve">{escq(t)}</t></is></c>',
                f'<c r="D{k}" t="inlineStr"><is><t xml:space="preserve">{escq(es or t)}</t></is></c>',
                f'<c r="E{k}" t="inlineStr"><is><t xml:space="preserve">{escq(pa or t)}</t></is></c>']
    k += 1
LASTPH = k - 1
def T(t): return f'INDEX(QLists!$C${ROWOF[t]}:$E${ROWOF[t]},1,QLists!$H$1)'
def subst_chain(expr, frs):
    for fr in frs:
        if fr in ROWOF: expr = f'SUBSTITUTE({expr},"{fr.replace(chr(34), chr(34) * 2)}",{T(fr)})'
    return expr
def wrap(f, frs):
    o = f
    return f'IF(ISTEXT({o}),{subst_chain(o, frs)},{o})'
def set_formula(sheet, ref, f, keep_style=True):
    x = XML[sheet]
    m = re.search(r'<c r="%s"(?=[ />])([^>]*?)(?:/>|>[\s\S]*?</c>)' % ref, x); assert m, (sheet, ref)
    attrs = re.sub(r'\s+t="[^"]*"', '', m.group(1))
    XML[sheet] = x[:m.start()] + f'<c r="{ref}"{attrs}><f>{esc(f)}</f></c>' + x[m.end():]
def replace_master_text(sheet, ref, newf):
    x = XML[sheet]
    m = re.search(r'(<c r="%s"(?=[ />])[^>]*?>[\s\S]*?<f\b[^>]*>)([^<]*)(</f>)' % ref, x); assert m, (sheet, ref)
    XML[sheet] = x[:m.start()] + m.group(1) + esc(newf) + m.group(3) + x[m.end():]
FDROW = 1990
# 1. labels
for s, r in CONST: set_formula(s, r, T(const_text(s, r)))
# 2. message pieces in place (shared-formula masters carry their children along)
for s, r in INPLACE:
    f, kind = formula_of(s, r)
    if not f: continue
    nf, done = replace_outputs(f, lambda t: T(t) if t in ROWOF and LETTERS.search(t) else None)
    parts = re.split(r'("(?:[^"]|"")*")', nf)
    nf2 = ''.join(p if i % 2 else FDREF.sub(lambda m: f'QLists!${m.group(2)}${FDROW}' if m.group(1) == 'Field Data' and m.group(3) == '18' else subst_chain(m.group(0), FD_FR.get((m.group(1), m.group(2) + m.group(3)), [])), FD18RANGE.sub(f'QLists!$C${FDROW}:$G${FDROW}', p)) for i, p in enumerate(parts))
    if done or nf2 != f: replace_master_text(s, r, nf2)
# 3. shown cells translate what they show
for (s, r), frs in WRAP_FR.items():
    f, kind = formula_of(s, r)
    if f and frs: set_formula(s, r, wrap(f, frs))
# 4. Field check on the Questions tab: QLists helper row 'fd18' shows Field Data C18..G18 translated
rows_json = json.load(open(SRC + '.rows.json')) if os.path.exists(SRC + '.rows.json') else None
# 5. choice lists of the logs: farmers pick in their language, a hidden column holds the English value used by the formulas
def remap_col(f, here, sheet, c_from, c_to):
    def rep(m):
        sh = m.group(1); shn = (sh[1:-1].replace("''", "'") if sh and sh.startswith("'") else sh[:-0] if sh else None)
        shn = shn[:-1] if shn and shn.endswith('!') else shn
        target = (shn or here) == sheet
        if not target: return m.group(0)
        c1, c2 = m.group(3), m.group(7)
        if c2 is None:
            return m.group(0) if c1 != c_from else (m.group(1) or '') + m.group(2) + c_to + m.group(4) + m.group(5)
        if c1 == c_from and c2 == c_from:
            return (m.group(1) or '') + m.group(2) + c_to + m.group(4) + m.group(5) + ':' + m.group(6) + c_to + m.group(8) + m.group(9)
        assert not (colnum(c1) <= colnum(c_from) <= colnum(c2)), ('range spans the choice column', f[:200])
        return m.group(0)
    RX = re.compile(r"(?<![A-Za-z0-9_.$'\]])((?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?(?![A-Za-z0-9_(!])")
    def rep2(m):
        pre = m.group(1)
        shn = None
        if pre:
            p = pre[:-1]; shn = p[1:-1].replace("''", "'") if p.startswith("'") else p
        if (shn or here) != sheet: return m.group(0)
        c1, c2 = m.group(3), m.group(7)
        if c2 is None:
            return m.group(0) if c1 != c_from else (pre or '') + m.group(2) + c_to + m.group(4) + m.group(5)
        if c1 == c_from and c2 == c_from:
            return (pre or '') + m.group(2) + c_to + m.group(4) + m.group(5) + ':' + m.group(6) + c_to + m.group(8) + m.group(9)
        assert not (colnum(c1) <= colnum(c_from) <= colnum(c2)), ('range spans the choice column', sheet, c_from, f[:160])
        return m.group(0)
    parts = re.split(r'("(?:[^"]|"")*")', f)
    return ''.join(p if i % 2 else RX.sub(rep2, p) for i, p in enumerate(parts))
def remap_everywhere(sheet, c_from, c_to, skip_rows=()):
    for name in list(XML):
        x = XML[name]
        def fx(m): return m.group(1) + esc(remap_col(unesc(m.group(2)), name, sheet, c_from, c_to)) + m.group(3)
        x = re.sub(r'(<f\b[^>]*>)([^<]*)(</f>)', fx, x)
        x = re.sub(r'(<formula[12]?>)([^<]*)(</formula[12]?>)', fx, x)
        x = re.sub(r'(<xm:f>)([^<]*)(</xm:f>)', fx, x)
        XML[name] = x
    wbn = rd('xl/workbook.xml')
    wbn = re.sub(r'(<definedName\b[^>]*>)([^<]*)(</definedName>)', lambda m: m.group(1) + esc(remap_col(unesc(m.group(2)), None, sheet, c_from, c_to)) + m.group(3), wbn)
    wr('xl/workbook.xml', wbn)
LISTROW = {}
def list_block(first, items):
    for i, t in enumerate(items):
        r = first + i; es, pa = TR.get(t, ('', ''))
        qrows[r] = [f'<c r="B{r}" t="inlineStr"><is><t xml:space="preserve">{escq(t)}</t></is></c>', f'<c r="C{r}" t="inlineStr"><is><t xml:space="preserve">{escq(t)}</t></is></c>',
                    f'<c r="D{r}" t="inlineStr"><is><t xml:space="preserve">{escq(es or t)}</t></is></c>', f'<c r="E{r}" t="inlineStr"><is><t xml:space="preserve">{escq(pa or t)}</t></is></c>',
                    f'<c r="F{r}"><f>INDEX(C{r}:E{r},1,$H$1)</f></c>']
    return first, first + len(items) - 1
U1, U2 = list_block(160, UNITS); O1, O2 = list_block(175, OBS)
SHADOW = [('Irrigation Log', 'D', 'N', 5, 304, U1, U2, 'QL_Units'), ('Observations', 'C', 'S', 5, 54, O1, O2, 'QL_Obs')]
SHADOW_COL = {}
for sheet, cf_, ct, r1, r2, a, b, name in SHADOW:
    while any(re.search(r'<c r="%s%d"' % (ct, r), XML[sheet]) for r in range(1, r2 + 1)):
        ct = get_column_letter(colnum(ct) + 1)          # first free column (newer logs have helper columns)
    SHADOW_COL[sheet] = ct
    remap_everywhere(sheet, cf_, ct)
    x = XML[sheet]
    # the choice cells keep their own validation: point it at the translated list
    x = re.sub(r'<x14:dataValidation\b[\s\S]*?</x14:dataValidation>', lambda m: '' if re.search(r'<xm:sqref>%s\d+' % cf_, m.group(0)) else m.group(0), x)
    n2 = len(re.findall(r'<x14:dataValidation ', x))
    if n2 == 0: x = re.sub(r'<ext [^>]*>\s*<x14:dataValidations\b[^>]*>\s*</x14:dataValidations>\s*</ext>', '', x)
    else: x = re.sub(r'(<x14:dataValidations\b[^>]*?)count="\d+"', lambda m: m.group(1) + f'count="{n2}"', x)
    x = re.sub(r'<extLst>\s*</extLst>', '', x)
    x = re.sub(r'<dataValidation [^>]*sqref="%s%d:%s%d"[^>]*>[\s\S]*?</dataValidation>' % (cf_, r1, cf_, r2), '', x)
    dvx = (f'<dataValidation type="list" allowBlank="1" showErrorMessage="1" errorTitle="List / Lista / ਸੂਚੀ" '
           f'error="Pick from the list. / Escoja de la lista. / ਸੂਚੀ ਵਿੱਚੋਂ ਚੁਣੋ।" sqref="{cf_}{r1}:{cf_}{r2}"><formula1>{name}</formula1></dataValidation>')
    if '<dataValidations' in x:
        x = re.sub(r'<dataValidations count="(\d+)">', lambda m: f'<dataValidations count="{int(m.group(1)) + 1}">' + dvx, x, count=1)
    else:
        x = x.replace('<pageMargins', f'<dataValidations count="1">{dvx}</dataValidations><pageMargins', 1)
    x = re.sub(r'<dataValidations count="\d+">([\s\S]*?)</dataValidations>', lambda m: f'<dataValidations count="{len(re.findall(r"<dataValidation ", m.group(1)))}">{m.group(1)}</dataValidations>', x, count=1)
    # hidden English column
    def canon(r):
        q = f'{cf_}{r}'
        return (f'IF({q}="","",IFERROR(INDEX(QLists!$B${a}:$B${b},MATCH({q},QLists!$C${a}:$C${b},0)),IFERROR(INDEX(QLists!$B${a}:$B${b},MATCH({q},QLists!$D${a}:$D${b},0)),'
                f'IFERROR(INDEX(QLists!$B${a}:$B${b},MATCH({q},QLists!$E${a}:$E${b},0)),{q}))))')
    for r in range(r1, r2 + 1):
        m = re.search(r'<row r="%d"([^>]*?)(/>|>([\s\S]*?)</row>)' % r, x)
        body = (m.group(3) or '') + f'<c r="{ct}{r}"><f>{esc(canon(r))}</f></c>'
        cl = sorted(re.findall(r'<c r="[A-Z]+\d+"[^>]*?(?:/>|>[\s\S]*?</c>)', body), key=lambda c: colnum(re.match(r'<c r="([A-Z]+)', c).group(1)))
        x = x[:m.start()] + f'<row r="{r}"{m.group(1).rstrip("/")}>' + ''.join(cl) + '</row>' + x[m.end():]
    hdr = re.search(r'<row r="4"([^>]*?)>([\s\S]*?)</row>', x)
    cl = sorted(re.findall(r'<c r="[A-Z]+\d+"[^>]*?(?:/>|>[\s\S]*?</c>)', hdr.group(2)) + [f'<c r="{ct}4" t="inlineStr"><is><t>Helper: English value of column {cf_}</t></is></c>'], key=lambda c: colnum(re.match(r'<c r="([A-Z]+)', c).group(1)))
    x = x.replace(hdr.group(0), f'<row r="4"{hdr.group(1)}>' + ''.join(cl) + '</row>', 1)
    x = x.replace('</cols>', f'<col min="{colnum(ct)}" max="{colnum(ct)}" width="12" hidden="1" customWidth="1"/></cols>', 1)
    XML[sheet] = x
# 6. chart titles and axis titles: linked to cells (Chart Data AE1..) that switch language
CT = {}
for i, t in enumerate(dict.fromkeys(CHART_TITLES)):
    CT[t] = f'AE{1 + i}'
x = XML['Chart Data']
for t, ref in CT.items():
    r = int(ref[2:])
    m = re.search(r'<row r="%d"([^>]*?)(/>|>([\s\S]*?)</row>)' % r, x)
    newc = f'<c r="{ref}"><f>{esc(T(t))}</f></c>'
    if m:
        cl = sorted(re.findall(r'<c r="[A-Z]+\d+"[^>]*?(?:/>|>[\s\S]*?</c>)', m.group(3) or '') + [newc], key=lambda c: colnum(re.match(r'<c r="([A-Z]+)', c).group(1)))
        x = x[:m.start()] + f'<row r="{r}"{m.group(1).rstrip("/")}>' + ''.join(cl) + '</row>' + x[m.end():]
    else: raise Exception('Chart Data row missing %d' % r)
XML['Chart Data'] = x
for n in sorted(x for x in os.listdir(P('xl/charts')) if x.startswith('chart')):
    s = rd('xl/charts/' + n)
    def ttl(m):
        body = m.group(1); t = ''.join(unesc(z) for z in re.findall(r'<a:t>([^<]*)</a:t>', body))
        if t not in CT: return m.group(0)
        rpr = re.search(r'<a:defRPr[^>]*(?:/>|>[\s\S]*?</a:defRPr>)', body) or re.search(r'<a:rPr[^>]*(?:/>|>[\s\S]*?</a:rPr>)', body)
        tx = (f'<c:tx><c:strRef><c:f>\'Chart Data\'!${CT[t][:2]}${CT[t][2:]}</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>{esc(t)}</c:v></c:pt></c:strCache></c:strRef></c:tx>')
        rest = re.sub(r'<c:tx>[\s\S]*?</c:tx>', '', body, count=1)
        txpr = ''
        if rpr and '<c:txPr>' not in rest:
            dr = rpr.group(0).replace('<a:rPr', '<a:defRPr').replace('</a:rPr>', '</a:defRPr>')
            txpr = f'<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr>{dr}</a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>'
        rest = re.sub(r'(<c:overlay [^>]*/>)', r'\1' + txpr, rest, count=1) if txpr and '<c:overlay' in rest else rest + txpr
        return '<c:title>' + tx + rest + '</c:title>'
    s2 = re.sub(r'<c:title>([\s\S]*?)</c:title>', ttl, s)
    if s2 != s: wr('xl/charts/' + n, s2)

# ================================================================== QLists: phrase table + Field-check helper; Questions: guide link
ql = XML['QLists']
def put_rows(x, rows):
    for r in sorted(rows):
        m = re.search(r'<row r="%d"([^>]*?)(/>|>([\s\S]*?)</row>)' % r, x)
        if m:
            cl = re.findall(r'<c r="[A-Z]+\d+"[^>]*?(?:/>|>[\s\S]*?</c>)', m.group(3) or '')
            keep = {re.match(r'<c r="([A-Z]+)', c).group(1): c for c in cl}
            for c in rows[r]: keep[re.match(r'<c r="([A-Z]+)', c).group(1)] = c
            x = x[:m.start()] + f'<row r="{r}"{m.group(1).rstrip("/")}>' + ''.join(keep[c] for c in sorted(keep, key=colnum)) + '</row>' + x[m.end():]
        else:
            nxt = next((mm for mm in re.finditer(r'<row r="(\d+)"', x) if int(mm.group(1)) > r), None)
            row = f'<row r="{r}">' + ''.join(sorted(rows[r], key=lambda c: colnum(re.match(r'<c r="([A-Z]+)', c).group(1)))) + '</row>'
            x = x[:nxt.start()] + row + x[nxt.start():] if nxt else x.replace('</sheetData>', row + '</sheetData>', 1)
    return x
# Field check of each field, translated (the Questions check row reads QLists!C..G of row 'fd18')
FDROW = 1990
fd18 = {FDROW: [f'<c r="A{FDROW}" t="inlineStr"><is><t>Field check, translated</t></is></c>'] +
        [f'<c r="{X}{FDROW}"><f>{esc(wrap(chr(39) + "Field Data" + chr(39) + "!" + X + "18", FD18_FR))}</f></c>' for X in 'CDEFG']}
assert LASTPH < FDROW
ql = put_rows(ql, {**qrows, **fd18})
XML['QLists'] = ql
q = XML['Questions']
q = q.replace('&amp;IFERROR(INDEX(QLists!$C$1000:$E$1199,MATCH(', '&amp;IFERROR(INDEX(QLists!$C$1000:$E$1199,MATCH(')
q, n = re.subn(r"IFERROR\(INDEX\(QLists!\$C\$1000:\$E\$1199,MATCH\('Field Data'!([C-G])18,QLists!\$B\$1000:\$B\$1199,0\),QLists!\$H\$1\),'Field Data'!\1\d+\)",
               lambda m: f'QLists!{m.group(1)}{FDROW}', q)
assert n == 5, ('Questions check formulas not found', n)
XML['Questions'] = q

# ================================================================== the two farmer guides (Spanish, Punjabi)
st = rd('xl/styles.xml')
def addx(tag, xml_):
    global st
    m = re.search(r'<%s count="(\d+)"([^>]*)>' % tag, st); n = int(m.group(1))
    st = st.replace(m.group(0), f'<{tag} count="{n + 1}"{m.group(2)}>', 1).replace(f'</{tag}>', xml_ + f'</{tag}>', 1); return n
fT = addx('fonts', '<font><b/><sz val="16"/><color rgb="FFFFFFFF"/><name val="Arial"/><family val="2"/></font>')
fH = addx('fonts', '<font><b/><sz val="13"/><color rgb="FF1F4E78"/><name val="Arial"/><family val="2"/></font>')
fB = addx('fonts', '<font><sz val="12"/><color rgb="FF1D2329"/><name val="Arial"/><family val="2"/></font>')
fK = addx('fonts', '<font><b/><sz val="12"/><color rgb="FF1D2329"/><name val="Arial"/><family val="2"/></font>')
fiT = addx('fills', '<fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/><bgColor indexed="64"/></patternFill></fill>')
fiH = addx('fills', '<fill><patternFill patternType="solid"><fgColor rgb="FFEAF1F8"/><bgColor indexed="64"/></patternFill></fill>')
def xfs(font, fill=0, wrap=True, indent=1):
    return addx('cellXfs', f'<xf numFmtId="0" fontId="{font}" fillId="{fill}" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1">'
                           f'<alignment vertical="center"{" wrapText=" + chr(34) + "1" + chr(34) if wrap else ""} indent="{indent}"/></xf>')
GS = dict(title=xfs(fT, fiT), head=xfs(fH, fiH), body=xfs(fB), key=xfs(fK))
wr('xl/styles.xml', st)
def guide_sheet(li):
    rows, hts, merges = [], [], []
    for i, (kind, texts) in enumerate(GUIDE(ALF, FAMILY), start=1):
        t = texts[li] or texts[0]
        rows.append(f'<row r="{i}" ht="{ {"title": 34, "head": 26, "body": max(20, 17 * (1 + len(t) // 95) * (1.2 if li == 2 else 1)), "gap": 8, "key": 22}[kind] }" customHeight="1">'
                    + (f'<c r="A{i}" s="{GS["body" if kind == "gap" else kind]}" t="inlineStr"><is><t xml:space="preserve">{escq(t)}</t></is></c><c r="B{i}" s="{GS["body" if kind == "gap" else kind]}"/>' if kind != 'gap' else '') + '</row>')
        if kind != 'gap': merges.append(f'A{i}:B{i}')
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetPr><tabColor rgb="FF1F4E78"/></sheetPr>'
            '<sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>'
            '<cols><col min="1" max="1" width="100" customWidth="1"/><col min="2" max="2" width="4" customWidth="1"/></cols><sheetData>' + ''.join(rows) + '</sheetData>'
            f'<mergeCells count="{len(merges)}">' + ''.join(f'<mergeCell ref="{m}"/>' for m in merges) + '</mergeCells>'
            '<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/></worksheet>')
for name, path in SHEETS.items(): wr(path, XML[name])
nums = [int(m) for m in re.findall(r'sheet(\d+)\.xml', ' '.join(os.listdir(P('xl/worksheets'))))]
n0 = max(nums) + 1
wbn = rd('xl/workbook.xml'); relx = rd('xl/_rels/workbook.xml.rels'); ct = rd('[Content_Types].xml')
rid0 = max(int(x) for x in re.findall(r'Id="rId(\d+)"', relx)) + 1; sid0 = max(int(x) for x in re.findall(r'sheetId="(\d+)"', wbn)) + 1
new_entries = ''
for i, (li, tab) in enumerate(((1, TAB_NAMES[1]), (2, TAB_NAMES[2]))):
    path = f'worksheets/sheet{n0 + i}.xml'; wr('xl/' + path, guide_sheet(li))
    relx = relx.replace('</Relationships>', f'<Relationship Id="rId{rid0 + i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="{path}"/></Relationships>')
    ct = ct.replace('</Types>', f'<Override PartName="/xl/{path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
    new_entries += f'<sheet name="{escq(tab)}" sheetId="{sid0 + i}" r:id="rId{rid0 + i}"/>'
qtag = re.search(r'<sheet name="Questions"[^>]*/>', wbn).group(0)
wbn = wbn.replace(qtag, qtag + new_entries, 1)
wbn = re.sub(r'localSheetId="(\d+)"', lambda m: f'localSheetId="{int(m.group(1)) + (2 if int(m.group(1)) >= 2 else 0)}"', wbn)
wbn = re.sub(r'<workbookView ([^>]*?)activeTab="\d+"', r'<workbookView \1activeTab="1"', wbn)
names = f'<definedName name="QL_Units">QLists!$F${U1}:$F${U2}</definedName><definedName name="QL_Obs">QLists!$F${O1}:$F${O2}</definedName>'
wbn = wbn.replace('<definedNames>', '<definedNames>' + names, 1)
wr('xl/workbook.xml', wbn); wr('xl/_rels/workbook.xml.rels', relx); wr('[Content_Types].xml', ct)
# link to the farmer guide in the chosen language, next to the language choice on the Questions tab
qp = SHEETS['Questions']; qx = rd(qp)
lr = int(re.search(r'<c r="C(\d+)"[^>]*t="inlineStr"><is><t xml:space="preserve">English</t>', qx).group(1))
link = (f'IF(QLists!$H$1=2,HYPERLINK("#\'{TAB_NAMES[1]}\'!A1","→ Instrucciones para el agricultor"),IF(QLists!$H$1=3,HYPERLINK("#\'{TAB_NAMES[2]}\'!A1","→ ਕਿਸਾਨ ਲਈ ਹਦਾਇਤਾਂ"),'
        f'HYPERLINK("#\'Instructions\'!A1","→ Instructions")))')
m = re.search(r'<row r="%d"([^>]*?)>([\s\S]*?)</row>' % lr, qx)
sty = re.search(r'<c r="B%d"[^>]*?\ss="(\d+)"' % lr, qx).group(1)
qx = qx.replace(m.group(0), f'<row r="{lr}"{m.group(1)}>' + m.group(2) + f'<c r="D{lr}" s="{sty}"><f>{esc(link)}</f></c></row>', 1)
# chosen language for this copy
qx = re.sub(r'(<c r="C%d"[^>]*t="inlineStr"><is><t xml:space="preserve">)English(</t>)' % lr, lambda m: m.group(1) + escq(LANG) + m.group(2), qx, count=1)
wr(qp, qx)

# ================================================================== clear stored results, zip
for f in os.listdir(P('xl/worksheets')):
    if not f.endswith('.xml'): continue
    p = 'xl/worksheets/' + f; s = rd(p)
    s = re.sub(r'<c r="[A-Z]+\d+"(?:\s+[A-Za-z:]+="[^"]*")*>[\s\S]*?</c>', lambda c: c.group(0) if '<f' not in c.group(0) else re.sub(r'\s+t="(?:str|n|b|e)"', '', re.sub(r'<v>[^<]*</v>', '', c.group(0)), count=1), s)
    wr(p, s)
if os.path.exists(P('xl/calcChain.xml')):
    os.remove(P('xl/calcChain.xml'))
if os.path.exists(OUT): os.remove(OUT)
with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as z:
    for nm in sorted((os.path.relpath(os.path.join(a, f), d) for a, _, fs in os.walk(d) for f in fs), key=lambda x: (x != '[Content_Types].xml', x)):
        z.write(P(nm), nm)
print('built', OUT, '| phrases', len(seen), '| untranslated', len(missing))
json.dump(missing, open(OUT + '.missing.json', 'w'), ensure_ascii=False, indent=0)
