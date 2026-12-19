"""Add a Questions tab (and a hidden QLists helper tab) to a forage Checkbook.
Usage: build_qx.py FAMILY(annual|alfalfa) LANGS(en|ml) SRC.xlsx OUT.xlsx [answers.json]
en = English only; ml = English / Español / ਪੰਜਾਬੀ switch on the Questions tab."""
import sys, re, os, json, zipfile, tempfile, math
from xml.sax.saxutils import escape
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from texts import T, SOIL, SYS, CROP, START, LAST, LANG_NAMES, AGE, AMT

FAMILY, MODE, SRC, OUT = sys.argv[1:5]
ANS = json.load(open(sys.argv[5])) if len(sys.argv) > 5 else None
ML = MODE == 'ml'; AUTO = MODE == 'auto'
ALF = FAMILY == 'alfalfa'; TREE = FAMILY == 'tree'
assert FAMILY in ('silage', 'winter', 'alfalfa', 'veg', 'tree')
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d)
P = lambda p: os.path.join(d, p)
rd = lambda p: open(P(p), encoding='utf8').read()
def wr(p, s): open(P(p), 'w', encoding='utf8').write(s)
FC = ['C', 'D', 'E', 'F', 'G']
xa = lambda s: escape(s, {'"': '&quot;'})

# ------------------------------------------------------------------ workbook layout of this family
if TREE:
    FD = dict(name=6, acres=7, crop=8, soil=9, fc=10, wp=11, smM=12, smV=13, sys=14, flow=15, unit=16, wet=17, root=22, mad=24, eff=26, amt=27,
              kc1=59, kc2=60, kc3=61, age=62, shade=63, canopy=64, rini=65, p=66, check=18, net=32, gross=33, today=34, rate=85, recRoot=21, recMad=23, recEff=25)
    DATE_ROWS = [55, 56, 57, 58]; STAGE_COLS = ['F', 'H', 'I', 'J']
elif ALF:
    FD = dict(name=6, acres=7, crop=8, soil=9, fc=10, wp=11, smM=12, smV=13, sys=14, flow=15, unit=16, wet=17, root=22, mad=24, eff=26,
              last=27, share=28, hours=37, kc1=63, kc2=64, kc3=65, low=66, full=67, fall=68, dry=69, hay=70, rini=71, p=72,
              check=18, net=33, gross=34, rate=91, note=36, recRoot=21, recMad=23, recEff=25)
    DATE_ROWS = [59, 60, 61, 62]; STAGE_COLS = ['F', 'H', 'I', 'J']
    CROPCOL = dict(dry='Q', hay='R')
else:
    FD = dict(name=6, acres=7, crop=8, soil=9, fc=10, wp=11, smM=12, smV=13, sys=14, flow=15, unit=16, wet=17, root=22, mad=24, eff=26,
              kc1=58, kc2=59, kc3=60, dry=61, rini=62, p=63, check=18, net=31, gross=32, rate=82, recRoot=21, recMad=23, recEff=25)
    DATE_ROWS = [53, 54, 55, 56, 57]; STAGE_COLS = ['F', 'G', 'H', 'I', 'J']
NST = len(DATE_ROWS)

wb = rd('xl/workbook.xml'); rels = rd('xl/_rels/workbook.xml.rels')
def sheet_path(name, wbx=None, relx=None):
    wbx = wbx or wb; relx = relx or rels
    rid = re.search(r'<sheet [^>]*name="%s"[^>]*r:id="([^"]+)"' % re.escape(name), wbx).group(1)
    return 'xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, relx).group(1).replace('/xl/', '')
fd0, su0 = rd(sheet_path('Field Data')), rd(sheet_path('Setup'))
# size of the crop library (rows 5..CEND of the Crops tab) and the list blocks on QLists
CEND = max(int(x) for x in re.findall(r'Crops!\$A\$5:\$A\$(\d+)', fd0)); CROPN = CEND - 4
LR = {}; _r = 5
for _k, _n in (('crops', CROPN), ('soils', 12), ('sys', 10), ('start', 4)) + ((('last', 4),) if ALF else ()) + ((('age', 4),) if TREE else ()) + ((('amt', 2),) if (TREE or AUTO) else ()):
    LR[_k] = (_r, _r + _n - 1); _r += _n + 1
assert _r <= 299
def style_of(xml, ref):
    m = re.search(r'<c r="%s"(?=[ />])[^>]*?\ss="(\d+)"' % ref, xml); assert m, ref; return int(m.group(1))
S = dict(title=style_of(fd0, 'A1'), intro=style_of(fd0, 'A2'), intro2=style_of(fd0, 'A3'), sec=style_of(fd0, 'A5'), secB=style_of(fd0, 'B5'),
         hdrA=style_of(fd0, 'A4'), hdrB=style_of(fd0, 'B4'), hdrC=style_of(fd0, 'C4'), q=style_of(fd0, 'A6'), help=style_of(fd0, 'B6'),
         aText=style_of(fd0, 'C6'), a1=style_of(fd0, 'C7'), a2=style_of(fd0, 'C13'), a0=style_of(fd0, f'C{FD["dry"] if "dry" in FD else FD["rini"]}'), aDate=style_of(fd0, f'C{DATE_ROWS[0]}'),
         gDate=style_of(fd0, 'C39' if ALF else ('C37' if TREE else 'C36')), g0=style_of(fd0, 'C21'), g2=style_of(fd0, f'C{FD["net"]}'), gText=style_of(fd0, 'C18'), gPct=style_of(fd0, 'C23'),
         res=style_of(fd0, f'C{FD["gross"]}'), suNote=style_of(su0, 'A2'), suDate=style_of(su0, 'B11'))

# ------------------------------------------------------------------ text helpers
L = 3 if ML else 1
def tx(key, i=0):
    v = T[key]; return v[i] if i < len(v) and v[i] else v[0]
TROW = {}
def txt(key):   # formula text (multilingual) – only used when ML
    return f'INDEX(QLists!$B${TROW[key]}:$D${TROW[key]},1,QLists!$H$1)'
def balanced(f):
    depth = 0
    for part in re.split(r'("(?:[^"]|"")*")', f)[::2]:
        for ch in part:
            depth += (ch == '(') - (ch == ')')
            if depth < 0: return False
    return depth == 0
def fcell(ref, formula, s=None):
    assert balanced(formula), (ref, formula[:300])
    return f'<c r="{ref}"' + (f' s="{s}"' if s is not None else '') + f'><f>{xa(formula)}</f></c>'
def scell(ref, text, s=None):
    return f'<c r="{ref}"' + (f' s="{s}"' if s is not None else '') + f' t="inlineStr"><is><t xml:space="preserve">{xa(text)}</t></is></c>'
def ncell(ref, v, s=None): return f'<c r="{ref}"' + (f' s="{s}"' if s is not None else '') + f'><v>{v}</v></c>'
def ecell(ref, s): return f'<c r="{ref}" s="{s}"/>'
def tcell(ref, key, s):  # a text cell: constant in English-only, switching formula in multilingual
    return fcell(ref, txt(key), s) if ML else scell(ref, tx(key), s)
def msg(key):            # message inside a formula
    return txt(key) if ML else '"' + tx(key).replace('"', '""') + '"'

# ================================================================== question rows (numbered automatically)
SPEC = []   # (kind, key, help, style, extra)
def add(*a): SPEC.append(a)
V = FAMILY == 'veg'
add('title', 'title'); add('intro', 'intro')
if ML: add('lang', 'lang', 'langH')
add('blank',)
add('sec', 'secSeason')
add('single', 'qStart', {'silage': 'hStart', 'winter': 'hStartW', 'alfalfa': 'hStartA', 'veg': 'hStartV', 'tree': 'hStartT'}[FAMILY], 'aDate', 'start'); add('single', 'qWeather', 'hWeather', 'aText', 'weather')
add('single', 'qMinRain', 'hMinRain', 'a2', 'minRain'); add('single', 'qEffRain', 'hEffRain', 'a0', 'effRain')
if ALF: add('single', 'qRegrow', 'hRegrow', 'a0', 'regrow')
add('blank',); add('sec', 'secFieldsT' if TREE else 'secFields'); add('hdr',)
if TREE:
    add('field', 'qNameT', 'hNameT', 'aText', 'name'); add('field', 'qAcresT', 'hAcres', 'a1', 'acres'); add('field', 'qCropT', 'hCrop', 'aText', 'crop')
    add('field', 'qAge', 'hAge', 'aText', 'age')
    add('field', 'qPlantT', 'hPlantT', 'aDate', 'plant'); add('grey', 'uPlantT', None, 'gDate', 'usualPlant')
    add('field', 'qHarvT', 'hHarv', 'aDate', 'harv'); add('grey', 'uHarvT', None, 'gDate', 'usualHarv')
    add('field', 'qSoil', 'hSoil', 'aText', 'soil'); add('field', 'qFullT', 'hFullT', 'aText', 'full'); add('field', 'qFullV', 'hFullV', 'a2', 'fullV')
    add('field', 'qSys', 'hSys', 'aText', 'sys'); add('field', 'qWetT', 'hWetT', 'a0', 'wet'); add('field', 'qFlowT', 'hFlow', 'a1', 'flow'); add('field', 'qUnit', 'hUnit', 'aText', 'unit')
else:
    add('field', 'qName', 'hName', 'aText', 'name'); add('field', 'qAcres', 'hAcres', 'a1', 'acres'); add('field', 'qCrop', 'hCrop', 'aText', 'crop')
    add('field', 'qPlantA' if ALF else 'qPlant', 'hPlant', 'aDate', 'plant'); add('grey', 'uPlantA' if ALF else 'uPlant', None, 'gDate', 'usualPlant')
    add('field', 'qHarvA' if ALF else 'qHarv', 'hHarv', 'aDate', 'harv'); add('grey', 'uHarvA' if ALF else 'uHarv', None, 'gDate', 'usualHarv')
    add('field', 'qSoil', 'hSoil', 'aText', 'soil'); add('field', 'qFullA' if ALF else 'qFull', 'hFull', 'aText', 'full'); add('field', 'qFullV', 'hFullV', 'a2', 'fullV')
    add('field', 'qSys', 'hSys', 'aText', 'sys'); add('field', 'qWet', 'hWet', 'a0', 'wet'); add('field', 'qFlow', 'hFlow', 'a1', 'flow'); add('field', 'qUnit', 'hUnit', 'aText', 'unit')
if ALF: add('field', 'qHours', 'hHours', 'a1', 'hours')
add('blank',); add('sec', 'secTarget')
add('field', 'qRoot', 'hRoot', 'a0', 'root'); add('grey', 'rec', None, 'g0', 'recRoot')
add('field', 'qMad', 'hMad', 'a0', 'mad'); add('grey', 'rec', None, 'g0', 'recMad')
add('field', 'qEff', 'hEff', 'a0', 'eff'); add('grey', 'rec', None, 'g0', 'recEff')
if TREE: add('field', 'qAmt', 'hAmt', 'aText', 'amt')
if AUTO:
    add('blank',); add('sec', 'secAuto')
    if not TREE: add('field', 'qAutoAmt', 'hAutoAmt', 'aText', 'autoAmt')
    add('field', 'qLastIrr', 'hLastIrr', 'aDate', 'lastIrr')
if ALF:
    add('blank',); add('sec', 'secCut')
    add('field', 'qLast', 'hLast', 'aText', 'last'); add('field', 'qShare', 'hShare', 'a0', 'share')
    add('field', 'qDryD', 'hDryD', 'a0', 'dry'); add('grey', 'usual', None, 'g0', 'usualDry')
    add('field', 'qHayD', 'hHayD', 'a0', 'hay'); add('grey', 'usual', None, 'g0', 'usualHay')
add('blank',); add('sec', 'secResultA' if ALF else 'secResult')
add('result', 'rCheck', 'hCheck', 'gText', 'check'); add('result', 'rNet', 'hNetT' if TREE else 'hNet', 'res', 'net'); add('result', 'rGross', 'hGross', 'res', 'gross')
add('result', 'rHours', 'hHours2', 'res', 'hoursRes')
if TREE: add('result', 'rToday', 'hToday', 'res', 'today')
if ALF: add('result', 'rNote', 'hNote', 'gText', 'note')
add('blank',); add('sec', 'secAdvA' if ALF else 'secAdv')
add('field', 'aFc', 'hFc', 'a1', 'fc'); add('field', 'aWp', 'hWp', 'a1', 'wp')
add('field', 'aKc1A' if ALF else ('aKc1T' if TREE else 'aKc1'), 'hKc', 'a2', 'kc1'); add('field', 'aKc2', 'hKc', 'a2', 'kc2'); add('field', 'aKc3A' if ALF else ('aKc3T' if TREE else 'aKc3'), 'hKc', 'a2', 'kc3')
if ALF:
    add('field', 'aLow', 'hLow', 'a0', 'low'); add('field', 'aFull', 'hFullD', 'a0', 'fullD'); add('field', 'aFall', 'hFall', 'a0', 'fall')
elif TREE:
    add('field', 'aShade', 'hShade', 'a0', 'shade'); add('field', 'aCanopy', 'hCanopy', 'a0', 'canopy')
else:
    add('field', 'aDry', 'hDry', 'a0', 'dryH')
add('field', 'aRini', 'hRini', 'a0', 'rini'); add('field', 'aP', 'hP', 'a0', 'p')
add('blank',); add('helper', 'hSys'); add('helper', 'hStartPos')
ROW = {}; KINDROW = []
r = 1
for sp in SPEC:
    kind = sp[0]
    if kind in ('title', 'intro'): ROW[kind] = r
    elif kind == 'lang': ROW['lang'] = r
    elif kind == 'hdr': ROW['hdr'] = r
    elif kind in ('single', 'field', 'grey', 'result'): ROW[sp[4]] = r
    elif kind == 'helper': ROW[sp[1]] = r
    KINDROW.append((r, sp)); r += 1
LASTROW = r - 1
Q = lambda key, X='C': f'Questions!{X}{ROW[key]}'
SEC_LANG = ROW.get('lang')
ANSWER_KEYS = [sp[4] for _, sp in KINDROW if sp[0] == 'field']

# ================================================================== QLists sheet
rows = {}
def put(rr, c): rows.setdefault(rr, []).append(c)
put(1, scell('A1', 'Lists and helper values for the Questions tab – do not edit.'))
put(1, scell('G1', 'Language #')); put(1, fcell('H1', (f'IF({Q("lang")}="{LANG_NAMES[1]}",2,IF({Q("lang")}="{LANG_NAMES[2]}",3,1))' if ML else '1')))
# text table first (row numbers needed by every formula)
rr = 300
put(299, scell('A299', 'key')); put(299, scell('B299', 'English')); put(299, scell('C299', 'Español')); put(299, scell('D299', 'ਪੰਜਾਬੀ'))
for k, v in T.items():
    TROW[k] = rr
    put(rr, scell(f'A{rr}', k))
    for i, col in enumerate('BCD'):
        if i < len(v) and v[i]: put(rr, scell(f'{col}{rr}', v[i]))
    rr += 1
def disp(rr):   # display column F = chosen language, English when a translation is missing
    return f'IF(INDEX(C{rr}:E{rr},1,$H$1)="",C{rr},INDEX(C{rr}:E{rr},1,$H$1))' if ML else f'C{rr}'
# translation table J..O (name, es name, pa name, en description, es description, pa description)
TR = 60
put(59, scell('J59', 'Name'))
trow = {}
for name, vals in list(CROP.items()) + list(SOIL.items()) + list(SYS.items()):
    put(TR, scell(f'J{TR}', name)); trow[name] = TR
    for col, v in zip('KLMNO', vals):
        if v: put(TR, scell(f'{col}{TR}', v))
    TR += 1
assert TR <= 140
TRANGE = '$J$60:$O$140'
def lookup(c, idx): return f'VLOOKUP({c},{TRANGE},{idx},FALSE)'
# crops 5-18 / soils 20-31 / systems 33-42 : B workbook name, C English, D Spanish, E Punjabi, F display
def list_block(first, n, src_sheet, src_col, src_first, with_desc):
    for i in range(n):
        rr = first + i; b = f'B{rr}'
        put(rr, fcell(b, f'IF({src_sheet}!{src_col}{src_first + i}="","",{src_sheet}!{src_col}{src_first + i})'))
        if with_desc:
            put(rr, fcell(f'C{rr}', f'IF({b}="","",{b}&IFERROR(" – "&{lookup(b, 4)},""))'))
            if ML:
                put(rr, fcell(f'D{rr}', f'IF({b}="","",IFERROR({lookup(b, 2)}&" – "&{lookup(b, 5)},""))'))
                put(rr, fcell(f'E{rr}', f'IF({b}="","",IFERROR({lookup(b, 3)}&" – "&{lookup(b, 6)},""))'))
        else:
            put(rr, fcell(f'C{rr}', b))
            if ML:
                put(rr, fcell(f'D{rr}', f'IF({b}="","",IFERROR({lookup(b, 2)},""))'))
                put(rr, fcell(f'E{rr}', f'IF({b}="","",IFERROR({lookup(b, 3)},""))'))
        put(rr, fcell(f'F{rr}', disp(rr)))
list_block(LR['crops'][0], CROPN, 'Crops', 'A', 5, False)
list_block(LR['soils'][0], 12, 'Lookups', 'A', 4, True)
list_block(LR['sys'][0], 10, 'Lookups', 'G', 4, True)
def fixed_block(first, items):
    for i, it in enumerate(items):
        rr = first + i
        put(rr, scell(f'B{rr}', it['canon'] or '(blank)'))
        for col, v in zip('CDE', it['text']):
            if v and (ML or col == 'C'): put(rr, scell(f'{col}{rr}', v))
        put(rr, fcell(f'F{rr}', disp(rr)))
fixed_block(LR['start'][0], START)
if ALF: fixed_block(LR['last'][0], LAST)
if TREE: fixed_block(LR['age'][0], AGE)
if TREE or AUTO: fixed_block(LR['amt'][0], AMT)
# per-field helper rows (columns C..G)
HR = {}; h = 200
for key in ['crop', 'start'] + [f'lib{i}' for i in range(NST)] + ['P', 'H', 'use'] + [f'st{i}' for i in range(NST)] + ['startPos', 'lastPos', 'agePos', 'amtPos', 'refill', 'lastIrr', 'pre']:
    HR[key] = h; put(h, scell(f'A{h}', key)); h += 1
def place(X, col, ref):
    t = f'INDEX(Crops!${col}$5:${col}${CEND},MATCH({X}${HR["crop"]},Crops!$A$5:$A${CEND},0))'
    m, dd = f'VALUE(LEFT({t},2))', f'VALUE(RIGHT({t},2))'
    return f'DATE(YEAR({ref})+IF(DATE(YEAR({ref}),{m},{dd})<{ref},1,0),{m},{dd})'
ANS_RANGE = {}
for X in FC:
    q = lambda key: Q(key, X)
    put(HR['crop'], fcell(f'{X}{HR["crop"]}', f"'Field Data'!{X}{FD['crop']}"))
    put(HR['start'], fcell(f'{X}{HR["start"]}', 'Setup!$B$8'))
    l0 = f'{X}{HR["lib0"]}'
    sref = f'{X}{HR["start"]}'
    put(HR['lib0'], fcell(l0, f'IF(OR({X}{HR["crop"]}="",NOT(ISNUMBER({sref}))),"",IFERROR({place(X, STAGE_COLS[0], sref)},""))'))
    for k in range(1, NST):
        prev = f'{X}{HR["lib0"]}:{X}{HR[f"lib{k-1}"]}'
        put(HR[f'lib{k}'], fcell(f'{X}{HR[f"lib{k}"]}', f'IF(NOT(ISNUMBER({l0})),"",IFERROR({place(X, STAGE_COLS[k], f"MAX({prev})")},""))'))
    lN = f'{X}{HR[f"lib{NST-1}"]}'; Pc, Hc = f'{X}{HR["P"]}', f'{X}{HR["H"]}'
    put(HR['P'], fcell(Pc, f'IF(ISNUMBER({q("plant")}),{q("plant")},{l0})'))
    put(HR['H'], fcell(Hc, f'IF(ISNUMBER({q("harv")}),{q("harv")},IF(AND(ISNUMBER({lN}),ISNUMBER({Pc})),{lN}+({Pc}-{l0}),""))'))
    put(HR['use'], fcell(f'{X}{HR["use"]}', f'AND(OR(ISNUMBER({q("plant")}),ISNUMBER({q("harv")})),ISNUMBER({l0}),ISNUMBER({lN}),ISNUMBER({Pc}),ISNUMBER({Hc}))'))
    for k in range(NST):
        lk = f'{X}{HR[f"lib{k}"]}'
        put(HR[f'st{k}'], fcell(f'{X}{HR[f"st{k}"]}', f'IF(AND({X}${HR["use"]},ISNUMBER({lk})),ROUND({Pc}+({lk}-{l0})*({Hc}-{Pc})/({lN}-{l0}),0),"")'))
    def pos(ans, first, n):
        return (f'IF({ans}="",0,IFERROR(MATCH({ans},$C${first}:$C${first+n-1},0),IFERROR(MATCH({ans},$D${first}:$D${first+n-1},0),'
                f'IFERROR(MATCH({ans},$E${first}:$E${first+n-1},0),0))))')
    put(HR['startPos'], fcell(f'{X}{HR["startPos"]}', pos(q('full'), LR['start'][0], 4)))
    put(HR['lastPos'], fcell(f'{X}{HR["lastPos"]}', pos(q('last'), LR['last'][0], 4) if ALF else '0'))
    put(HR['agePos'], fcell(f'{X}{HR["agePos"]}', pos(q('age'), LR['age'][0], 4) if TREE else '0'))
    put(HR['amtPos'], fcell(f'{X}{HR["amtPos"]}', pos(q('amt'), LR['amt'][0], 2) if TREE else (pos(q('autoAmt'), LR['amt'][0], 2) if AUTO else '0')))
    put(HR['refill'], fcell(f'{X}{HR["refill"]}', (f"IF('Field Data'!{X}{FD['amt']}=\"{AMT[1]['canon']}\",1,0)" if TREE else f'IF({X}{HR["amtPos"]}=2,1,0)') if AUTO else '0'))
    put(HR['lastIrr'], fcell(f'{X}{HR["lastIrr"]}', f'IF(ISNUMBER({q("lastIrr")}),{q("lastIrr")},"")' if AUTO else '""'))
    ans_cells = ','.join(f'Questions!{X}{ROW[k]}' for k in ANSWER_KEYS)
    ANS_RANGE[X] = ans_cells
    pre = (f'IF(COUNTA({ans_cells})=0,"",IF({q("name")}="",{msg("mName")},'
           f'IF(AND({q("crop")}<>"",ISNA(MATCH(\'Field Data\'!{X}{FD["crop"]},Crops!$A$5:$A${CEND},0))),{msg("mCrop")},'
           f'IF(AND({q("soil")}<>"",ISNA(MATCH(\'Field Data\'!{X}{FD["soil"]},Lookups!$A$4:$A$15,0))),{msg("mSoil")},'
           f'IF(AND({q("sys")}<>"",ISNA(MATCH(\'Field Data\'!{X}{FD["sys"]},Lookups!$G$4:$G$13,0))),{msg("mSys")},'
           f'IF(AND({q("full")}<>"",{X}{HR["startPos"]}=0),{msg("mFull")},'
           + (f'IF(AND({q("last")}<>"",{X}{HR["lastPos"]}=0),{msg("mLast")},' if ALF else '')
           + (f'IF(AND({q("age")}<>"",{X}{HR["agePos"]}=0),{msg("mAge")},IF(AND({q("amt")}<>"",{X}{HR["amtPos"]}=0),{msg("mAmt")},' if TREE else '')
           + (f'IF(AND({q("autoAmt")}<>"",{X}{HR["amtPos"]}=0),{msg("mAmt")},' if (AUTO and not TREE) else '')
           + (f'IF(AND({q("lastIrr")}<>"",NOT(ISNUMBER({q("lastIrr")}))),{msg("mLastIrr")},' if AUTO else '') +
           f'IF(AND(ISNUMBER({Pc}),ISNUMBER({Hc}),{Hc}<={Pc}),{msg("mDates")},"")' + (')' if ALF else '') + ('))' if TREE else '') + (')' if (AUTO and not TREE) else '') + (')' if AUTO else '') + '))))))')
    put(HR['pre'], fcell(f'{X}{HR["pre"]}', pre))
qlists_rows = rows

# ================================================================== styles: greyed-out, OK and problem
st = rd('xl/styles.xml')
def add_dxf(x):
    global st
    m = re.search(r'<dxfs count="(\d+)">', st); n = int(m.group(1))
    st = st.replace(m.group(0), f'<dxfs count="{n+1}">').replace('</dxfs>', f'<dxf>{x}</dxf></dxfs>'); return n
GREY = add_dxf('<font><color rgb="FFA6A6A6"/></font><fill><patternFill><bgColor rgb="FFF2F2F2"/></patternFill></fill>')
OKD = add_dxf('<font><b/><color rgb="FF1B5E20"/></font><fill><patternFill><bgColor rgb="FFE2F3E4"/></patternFill></fill>')
BADD = add_dxf('<font><b/><color rgb="FFB3261E"/></font><fill><patternFill><bgColor rgb="FFFDECEA"/></patternFill></fill>')
wr('xl/styles.xml', st)

# ================================================================== Questions sheet
rows = {}; heights = {}
def qrow(rr, key, helpkey, sq='q'):
    put(rr, tcell(f'A{rr}', key, S[sq]))
    put(rr, tcell(f'B{rr}', helpkey, S['help']) if helpkey else ecell(f'B{rr}', S['help']))
def est_h(rr, key, helpkey, extra=0):
    lines = 1
    for k, cpl, fac in ((key, 50, 1.0), (helpkey, 60, 1.0)):
        if not k: continue
        for i, s in enumerate(T[k][:L]):
            if not s: continue
            f = 1.15 if i == 2 else 1.0          # Gurmukhi is wider and taller
            lines = max(lines, math.ceil(len(s) * f / cpl))
    heights[rr] = max(16.5, 3 + (15.5 if ML else 13.5) * lines + extra)
def sec_row(rr, key):
    put(rr, tcell(f'A{rr}', key, S['sec'])); [put(rr, ecell(f'{c}{rr}', S['secB'])) for c in 'BCDEFG']
    heights[rr] = 22 if ML else 18
GREYF = {
  'usualPlant': lambda X: f'IF(ISNUMBER(QLists!{X}{HR["lib0"]}),QLists!{X}{HR["lib0"]},"")',
  'usualHarv': lambda X: f'IF(ISNUMBER(QLists!{X}{HR[f"lib{NST-1}"]}),QLists!{X}{HR[f"lib{NST-1}"]}+IF(ISNUMBER({Q("plant", X)}),{Q("plant", X)}-QLists!{X}{HR["lib0"]},0),"")',
  'recRoot': lambda X: f"IF(ISNUMBER('Field Data'!{X}{FD['recRoot']}),'Field Data'!{X}{FD['recRoot']},\"\")",
  'recMad': lambda X: f"IF(ISNUMBER('Field Data'!{X}{FD['recMad']}),ROUND('Field Data'!{X}{FD['recMad']}*100,1),\"\")",
  'recEff': lambda X: f"IF(ISNUMBER('Field Data'!{X}{FD['recEff']}),ROUND('Field Data'!{X}{FD['recEff']}*100,1),\"\")",
}
if ALF:
    for k, col in (('usualDry', 'Q'), ('usualHay', 'R')):
        GREYF[k] = (lambda col: lambda X: f"IF('Field Data'!{X}{FD['crop']}=\"\",\"\",IFERROR(IF(INDEX(Crops!${col}$5:${col}${CEND},MATCH('Field Data'!{X}{FD['crop']},Crops!$A$5:$A${CEND},0))=\"\",\"\",INDEX(Crops!${col}$5:${col}${CEND},MATCH('Field Data'!{X}{FD['crop']},Crops!$A$5:$A${CEND},0))),\"\"))")(col)
for rr, sp in KINDROW:
    kind = sp[0]
    if kind == 'title':
        put(rr, tcell('A1', 'titleAuto' if AUTO else ('titleA' if ALF else ('titleT' if TREE else 'title')), S['title'])); heights[rr] = 24
    elif kind == 'intro':
        put(rr, tcell(f'A{rr}', 'intro', S['intro'])); heights[rr] = 50 if ML else 36
    elif kind == 'lang':
        put(rr, scell(f'A{rr}', 'Language / Idioma / ਭਾਸ਼ਾ', S['q'])); put(rr, tcell(f'B{rr}', 'langH', S['help'])); put(rr, scell(f'C{rr}', 'English', S['aText'])); est_h(rr, 'lang', 'langH')
    elif kind == 'sec': sec_row(rr, sp[1])
    elif kind == 'hdr':
        put(rr, tcell(f'A{rr}', 'hdrQ', S['hdrA'])); put(rr, tcell(f'B{rr}', 'hdrH', S['hdrB']))
        for X in FC: put(rr, fcell(f'{X}{rr}', f"'Field Data'!{X}4", S['hdrC']))
    elif kind == 'single':
        qrow(rr, sp[1], sp[2]); put(rr, ecell(f'C{rr}', S[sp[3]])); est_h(rr, sp[1], sp[2])
    elif kind == 'field':
        qrow(rr, sp[1], sp[2])
        for X in FC: put(rr, ecell(f'{X}{rr}', S[sp[3]]))
        est_h(rr, sp[1], sp[2])
    elif kind == 'grey':
        put(rr, tcell(f'A{rr}', sp[1], S['help'])); put(rr, ecell(f'B{rr}', S['help']))
        for X in FC: put(rr, fcell(f'{X}{rr}', GREYF[sp[4]](X), S[sp[3]]))
    elif kind == 'result':
        qrow(rr, sp[1], sp[2]); est_h(rr, sp[1], sp[2])
    elif kind == 'helper':
        put(rr, scell(f'A{rr}', {'hSys': 'helper: irrigation system', 'hStartPos': 'helper: start-moisture choice #'}[sp[1]], S['help']))
        for X in FC:
            put(rr, fcell(f'{X}{rr}', f"'Field Data'!{X}{FD['sys']}&\"\"" if sp[1] == 'hSys' else f'QLists!{X}{HR["startPos"]}', S['help']))
# answer rows that need more room (long list answers)
for key, hgt in (('crop', 48), ('soil', 80 if ML else 76), ('full', 34), ('sys', 48), ('last', 48), ('age', 34), ('amt', 48), ('autoAmt', 48)):
    if key in ROW: heights[ROW[key]] = max(heights.get(ROW[key], 0), hgt)
# results
for X in FC:
    chk = f'IF(COUNTA({ANS_RANGE[X]})=0,"",IF(QLists!{X}{HR["pre"]}<>"",QLists!{X}{HR["pre"]},IF(\'Field Data\'!{X}{FD["check"]}="OK","OK",'
    chk += (f'{msg("mFix")}&IFERROR(INDEX(QLists!$C$1000:$E$1199,MATCH(\'Field Data\'!{X}{FD["check"]},QLists!$B$1000:$B$1199,0),QLists!$H$1),\'Field Data\'!{X}{FD["check"]}))))' if ML
            else f"'Field Data'!{X}{FD['check']})))")
    put(ROW['check'], fcell(f'{X}{ROW["check"]}', chk, S['gText']))
    ok = f'{X}{ROW["check"]}="OK"'
    put(ROW['net'], fcell(f'{X}{ROW["net"]}', f"IF(AND({ok},ISNUMBER('Field Data'!{X}{FD['net']})),'Field Data'!{X}{FD['net']},\"\")", S['res']))
    put(ROW['gross'], fcell(f'{X}{ROW["gross"]}', f"IF(AND({ok},ISNUMBER('Field Data'!{X}{FD['gross']})),'Field Data'!{X}{FD['gross']},\"\")", S['res']))
    g = f'{X}{ROW["gross"]}'
    put(ROW['hoursRes'], fcell(f'{X}{ROW["hoursRes"]}', f"IF(AND(ISNUMBER({g}),ISNUMBER('Field Data'!{X}{FD['rate']})),IF('Field Data'!{X}{FD['rate']}>0,{g}/'Field Data'!{X}{FD['rate']},\"\"),\"\")", S['res']))
    if TREE:
        put(ROW['today'], fcell(f'{X}{ROW["today"]}', f"IF(AND({ok},ISNUMBER('Field Data'!{X}{FD['today']})),'Field Data'!{X}{FD['today']},\"\")", S['res']))
    if ALF:
        put(ROW['note'], fcell(f'{X}{ROW["note"]}', f"IF({ok},'Field Data'!{X}{FD['note']}&\"\",\"\")", S['gText']))
heights[ROW['check']] = 46
if ALF: heights[ROW['note']] = 62
# demo answers
if ANS:
    styl = {sp[4]: sp[3] for _, sp in KINDROW if sp[0] in ('single', 'field')}
    for key, cols in ANS.items():
        rr = ROW[key]
        for X, v in cols.items():
            rows[rr] = [c for c in rows[rr] if not c.startswith(f'<c r="{X}{rr}"')]
            put(rr, scell(f'{X}{rr}', v, S[styl[key]]) if isinstance(v, str) else ncell(f'{X}{rr}', v, S[styl[key]]))
# conditional formats (same-sheet references only)
yes = [START[0]['text'][i] for i in range(L) if START[0]['text'][i]]
R = ROW
cf = (f'<conditionalFormatting sqref="C{R["fullV"]}:G{R["fullV"]}"><cfRule type="expression" dxfId="{GREY}" priority="1"><formula>{xa("C%d<2" % R["hStartPos"])}</formula></cfRule></conditionalFormatting>'
      f'<conditionalFormatting sqref="C{R["wet"]}:G{R["wet"]}"><cfRule type="expression" dxfId="{GREY}" priority="2"><formula>{xa("NOT(OR(ISNUMBER(SEARCH(\"drip\",C%d)),ISNUMBER(SEARCH(\"micro\",C%d))))" % (R["hSys"], R["hSys"]))}</formula></cfRule></conditionalFormatting>'
      f'<conditionalFormatting sqref="C{R["check"]}:G{R["check"]}"><cfRule type="expression" dxfId="{BADD}" priority="3"><formula>{xa("AND(C%d<>\"\",C%d<>\"OK\")" % (R["check"], R["check"]))}</formula></cfRule>'
      f'<cfRule type="cellIs" dxfId="{OKD}" priority="4" operator="equal"><formula>"OK"</formula></cfRule></conditionalFormatting>')
if ALF:
    cf += f'<conditionalFormatting sqref="C{R["hours"]}:G{R["hours"]}"><cfRule type="expression" dxfId="{GREY}" priority="5"><formula>{xa("ISERROR(SEARCH(\"Border\",C%d))" % R["hSys"])}</formula></cfRule></conditionalFormatting>'
def dv(sqref, typ, f1, f2=None, title='', m=''):
    return (f'<dataValidation type="{typ}"' + (' operator="between"' if typ not in ('list',) else '') + ' allowBlank="1" showErrorMessage="1"'
            f' errorTitle="{xa(title[:32])}" error="{xa(m[:250])}" sqref="{sqref}"><formula1>{xa(f1)}</formula1>' + (f'<formula2>{xa(f2)}</formula2>' if f2 else '') + '</dataValidation>')
def rng(key): return f'C{R[key]}:G{R[key]}'
PICK = 'Pick from the list. / Escoja de la lista. / ਸੂਚੀ ਵਿੱਚੋਂ ਚੁਣੋ।' if ML else 'Pick from the list.'
def rngmsg(lo, hi, unit_en, unit_es='', unit_pa=''):
    if ML: return f'Enter {lo} to {hi}{unit_en}. / Escriba de {lo} a {hi}{unit_es}. / {lo} ਤੋਂ {hi}{unit_pa} ਲਿਖੋ।'
    return f'Enter {lo} to {hi}{unit_en}.'
DATEMSG = 'Enter a date (month/day/year). / Escriba una fecha (mes/día/año). / ਤਾਰੀਖ਼ ਲਿਖੋ (ਮਹੀਨਾ/ਦਿਨ/ਸਾਲ)।' if ML else 'Enter a date (month/day/year).'
DV = [dv(f'C{R["start"]}', 'date', 'DATE(2000,1,1)', 'DATE(2100,12,31)', 'Date', DATEMSG),
      dv(f'C{R["minRain"]}', 'decimal', '0', '2', '0 – 2', rngmsg(0, 2, ' inches', ' pulgadas', ' ਇੰਚ')),
      dv(f'C{R["effRain"]}', 'decimal', '0', '100', '0 – 100', rngmsg(0, 100, ' (%)', ' (%)', ' (%)')),
      dv(rng('acres'), 'decimal', '0.01', '1000000', 'Acres', rngmsg('0.01', '1000000', ' acres', ' acres', ' ਏਕੜ')),
      dv(rng('crop'), 'list', 'QL_Crops', None, 'Crop', PICK),
      dv(f'{rng("plant")} {rng("harv")}', 'date', 'DATE(2000,1,1)', 'DATE(2100,12,31)', 'Date', DATEMSG),
      dv(rng('soil'), 'list', 'QL_Soils', None, 'Soil', PICK), dv(rng('full'), 'list', 'QL_Start', None, 'Soil water', PICK),
      dv(rng('fullV'), 'decimal', '0', '100', '0 – 100', rngmsg(0, 100, '')), dv(rng('sys'), 'list', 'QL_Sys', None, 'Irrigation', PICK),
      dv(rng('wet'), 'decimal', '5', '100', '5 – 100 %', rngmsg(5, 100, ' (%)', ' (%)', ' (%)')),
      dv(rng('flow'), 'decimal', '0', '1000000', 'Flow', rngmsg(0, '1000000', '')), dv(rng('unit'), 'list', '"gpm,cfs"', None, 'gpm / cfs', 'gpm / cfs'),
      dv(rng('root'), 'decimal', '1', '180', '1 – 180 in', rngmsg(1, 180, ' inches', ' pulgadas', ' ਇੰਚ')),
      dv(rng('mad'), 'decimal', '5', '100', '5 – 100 %', rngmsg(5, 100, ' (%)', ' (%)', ' (%)')),
      dv(rng('eff'), 'decimal', '30', '100', '30 – 100 %', rngmsg(30, 100, ' (%)', ' (%)', ' (%)')),
      dv(f'{rng("fc")} {rng("wp")}', 'decimal', '0', '60', '0 – 60 %', rngmsg(0, 60, ' (vol %)', ' (% vol)', ' (vol %)')),
      dv(f'{rng("kc1")} {rng("kc2")} {rng("kc3")}', 'decimal', '0.05', '2', 'Kc', rngmsg('0.05', '2.00', '')),
      dv(rng('rini'), 'decimal', '1', '180', '1 – 180 in', rngmsg(1, 180, ' inches', ' pulgadas', ' ਇੰਚ')),
      dv(rng('p'), 'decimal', '10', '80', '10 – 80 %', rngmsg(10, 80, ' (%)', ' (%)', ' (%)'))]
if AUTO:
    if not TREE: DV.append(dv(rng('autoAmt'), 'list', 'QL_Amt', None, 'Amount', PICK))
    DV.append(dv(rng('lastIrr'), 'date', 'DATE(2000,1,1)', 'DATE(2100,12,31)', 'Date', DATEMSG))
if ML: DV.append(dv(f'C{R["lang"]}', 'list', '"' + ','.join(LANG_NAMES) + '"', None, 'Language', 'English / Español / ਪੰਜਾਬੀ'))
if ALF:
    DV += [dv(f'C{R["regrow"]}', 'decimal', '0', '100', '0 – 100', rngmsg(0, 100, ' (%)', ' (%)', ' (%)')),
           dv(rng('hours'), 'decimal', '0.1', '1000', '0.1 – 1000', rngmsg('0.1', 1000, ' hours', ' horas', ' ਘੰਟੇ')),
           dv(rng('last'), 'list', 'QL_Last', None, 'Last irrigation', PICK),
           dv(rng('share'), 'decimal', '10', '100', '10 – 100 %', rngmsg(10, 100, ' (%)', ' (%)', ' (%)')),
           dv(f'{rng("dry")} {rng("low")} {rng("fall")}', 'whole', '0', '30', '0 – 30', rngmsg(0, 30, ' days', ' días', ' ਦਿਨ')),
           dv(rng('hay'), 'whole', '0', '21', '0 – 21', rngmsg(0, 21, ' days', ' días', ' ਦਿਨ')),
           dv(rng('fullD'), 'whole', '1', '60', '1 – 60', rngmsg(1, 60, ' days', ' días', ' ਦਿਨ'))]
elif TREE:
    DV += [dv(rng('age'), 'list', 'QL_Age', None, 'Age', PICK), dv(rng('amt'), 'list', 'QL_Amt', None, 'Amount', PICK),
           dv(f'{rng("shade")} {rng("canopy")}', 'decimal', '1', '100', '1 – 100 %', rngmsg(1, 100, ' (%)', ' (%)', ' (%)'))]
else:
    DV.append(dv(rng('dryH'), 'whole', '0', '30', '0 – 30', rngmsg(0, 30, ' days', ' días', ' ਦਿਨ')))
extra = (f'<mergeCells count="1"><mergeCell ref="A{R["intro"]}:G{R["intro"]}"/></mergeCells>' + cf +
         f'<dataValidations count="{len(DV)}">' + ''.join(DV) + '</dataValidations>')
top = R['lang'] if ML else R['intro'] + 1
views = (f'<sheetViews><sheetView tabSelected="1" zoomScaleNormal="100" workbookViewId="0"><pane xSplit="2" topLeftCell="C1" activePane="topRight" state="frozen"/>'
         f'<selection pane="topRight" activeCell="C{R["lang"] if ML else R["start"]}" sqref="C{R["lang"] if ML else R["start"]}"/></sheetView></sheetViews>')
def sheet_xml(rows, cols, extra='', views='', heights=None, pre='', fmt='', hidden_rows=()):
    heights = heights or {}
    colkey = lambda c: (len(re.match(r'<c r="([A-Z]+)', c).group(1)), re.match(r'<c r="([A-Z]+)', c).group(1))
    body = []
    for rr in sorted(set(rows) | set(heights)):
        a = (f' ht="{heights[rr]}" customHeight="1"' if rr in heights else '') + (' hidden="1"' if rr in hidden_rows else '')
        body.append(f'<row r="{rr}"{a}>' + ''.join(sorted(rows.get(rr, []), key=colkey)) + '</row>')
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f'{pre}{views}{fmt}<cols>{cols}</cols><sheetData>' + ''.join(body) + f'</sheetData>{extra}'
            '<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup orientation="landscape" fitToHeight="0"/></worksheet>')
qsheet = sheet_xml(rows, '<col min="1" max="1" width="46" customWidth="1"/><col min="2" max="2" width="42" customWidth="1"/><col min="3" max="7" width="30" customWidth="1"/>',
                   extra, views, heights, pre=f'<sheetPr><tabColor rgb="FF2E7D32"/><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:G{LASTROW}"/>',
                   fmt='<sheetFormatPr defaultRowHeight="15"/>', hidden_rows=(R['hSys'], R['hStartPos']))
# Field-check messages of the Field Data tab, translated (multilingual): rows 1000+ of QLists
if ML:
    from texts import FIELD_CHECK
    for i, (en, es, pa) in enumerate(FIELD_CHECK):
        rr = 1000 + i
        put_ = qlists_rows.setdefault(rr, [])
        put_ += [scell(f'B{rr}', en), scell(f'C{rr}', en)] + ([scell(f'D{rr}', es)] if es else []) + ([scell(f'E{rr}', pa)] if pa else [])
ql = sheet_xml(qlists_rows, '<col min="1" max="1" width="22" customWidth="1"/><col min="2" max="15" width="36" customWidth="1"/>', views='<sheetViews><sheetView workbookViewId="0"/></sheetViews>')

# ================================================================== package
nums = [int(m) for m in re.findall(r'sheet(\d+)\.xml', ' '.join(os.listdir(P('xl/worksheets'))))]
n = max(nums) + 1
qpath, lpath = f'worksheets/sheet{n}.xml', f'worksheets/sheet{n+1}.xml'
wr('xl/' + qpath, qsheet); wr('xl/' + lpath, ql)
rids = [int(x) for x in re.findall(r'Id="rId(\d+)"', rels)]
rq, rl = f'rId{max(rids)+1}', f'rId{max(rids)+2}'
WS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet'
rels = rels.replace('</Relationships>', f'<Relationship Id="{rq}" Type="{WS}" Target="{qpath}"/><Relationship Id="{rl}" Type="{WS}" Target="{lpath}"/></Relationships>')
rels = re.sub(r'<Relationship [^>]*calcChain[^>]*/>', '', rels); wr('xl/_rels/workbook.xml.rels', rels)
ct = rd('[Content_Types].xml'); SHCT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'
ct = ct.replace('</Types>', f'<Override PartName="/xl/{qpath}" ContentType="{SHCT}"/><Override PartName="/xl/{lpath}" ContentType="{SHCT}"/></Types>')
ct = re.sub(r'<Override [^>]*calcChain[^>]*/>', '', ct); wr('[Content_Types].xml', ct)
if os.path.exists(P('xl/calcChain.xml')): os.remove(P('xl/calcChain.xml'))
sid = max(int(x) for x in re.findall(r'sheetId="(\d+)"', wb)) + 1
first = re.search(r'<sheet [^>]*/>', wb).group(0)
wb = wb.replace(first, first + f'<sheet name="Questions" sheetId="{sid}" r:id="{rq}"/>', 1)
wb = wb.replace('</sheets>', f'<sheet name="QLists" sheetId="{sid+1}" state="hidden" r:id="{rl}"/></sheets>', 1)
wb = re.sub(r'localSheetId="(\d+)"', lambda m: f'localSheetId="{int(m.group(1)) + (1 if int(m.group(1)) >= 1 else 0)}"', wb)
def _off(nm, k): a, b = LR[k]; return f'<definedName name="{nm}">OFFSET(QLists!$F${a},0,0,MAX(1,COUNTIF(QLists!$B${a}:$B${b},&quot;?*&quot;)),1)</definedName>'
def _fix(nm, k): a, b = LR[k]; return f'<definedName name="{nm}">QLists!$F${a}:$F${b}</definedName>'
names = (_off('QL_Crops', 'crops') + _off('QL_Soils', 'soils') + _off('QL_Sys', 'sys') + _fix('QL_Start', 'start')
         + (_fix('QL_Last', 'last') if ALF else '') + (_fix('QL_Age', 'age') if TREE else '') + (_fix('QL_Amt', 'amt') if (TREE or AUTO) else ''))
wb = wb.replace('<definedNames>', '<definedNames>' + names, 1) if '<definedNames>' in wb else wb.replace('</sheets>', '</sheets><definedNames>' + names + '</definedNames>', 1)
wb = re.sub(r'<workbookView ([^>]*?)(/?)>', lambda m: '<workbookView ' + re.sub(r'\s*activeTab="\d+"', '', m.group(1)) + ' activeTab="1"' + m.group(2) + '>', wb, count=1)
wr('xl/workbook.xml', wb)
for name in re.findall(r'<sheet [^>]*name="([^"]+)"', wb):
    if name in ('Questions', 'QLists'): continue
    p = sheet_path(name, wb, rels); s = rd(p); s2 = s.replace(' tabSelected="1"', '')
    if s2 != s: wr(p, s2)

# ================================================================== Field Data and Setup now come from the Questions tab
def set_cell(xml, ref, new):
    m = re.search(r'<c r="%s"(?=[ />])[^>]*?(?:/>|>[\s\S]*?</c>)' % ref, xml); assert m, ref
    return xml[:m.start()] + new + xml[m.end():]
def mapf(q, lo, hi):
    return (f'IF({q}="","",IFERROR(INDEX(QLists!$B${lo}:$B${hi},MATCH({q},QLists!$C${lo}:$C${hi},0)),IFERROR(INDEX(QLists!$B${lo}:$B${hi},MATCH({q},QLists!$D${lo}:$D${hi},0)),'
            f'IFERROR(INDEX(QLists!$B${lo}:$B${hi},MATCH({q},QLists!$E${lo}:$E${hi},0)),{q}))))')
num = lambda q: f'IF(ISNUMBER({q}),{q},"")'
pct = lambda q: f'IF(ISNUMBER({q}),{q}/100,"")'
fdp = sheet_path('Field Data', wb, rels); fd = rd(fdp)
INPUT_ROWS = set()
for X in FC:
    q = lambda key: Q(key, X)
    F = {FD['name']: (f'IF(OR({q("name")}="",QLists!{X}{HR["pre"]}<>""),"",{q("name")}&"")', S['gText']),
         FD['acres']: (num(q('acres')), S['g2']), FD['crop']: (mapf(q('crop'), *LR['crops']), S['gText']), FD['soil']: (mapf(q('soil'), *LR['soils']), S['gText']),
         FD['fc']: (num(q('fc')), S['g2']), FD['wp']: (num(q('wp')), S['g2']),
         FD['smM']: (f'CHOOSE(QLists!{X}{HR["startPos"]}+1,IF({q("full")}="","",{q("full")}),"","{START[1]["canon"]}","{START[2]["canon"]}","{START[3]["canon"]}")', S['gText']),
         FD['smV']: (f'IF(QLists!{X}{HR["startPos"]}>=2,{num(q("fullV"))},"")', S['g2']), FD['sys']: (mapf(q('sys'), *LR['sys']), S['gText']),
         FD['flow']: (num(q('flow')), S['g0']), FD['unit']: (f'IF({q("unit")}="cfs","cfs","")', S['gText']), FD['wet']: (pct(q('wet')), S['gPct']),
         FD['root']: (num(q('root')), S['g0']), FD['mad']: (pct(q('mad')), S['gPct']), FD['eff']: (pct(q('eff')), S['gPct']),
         FD['kc1']: (num(q('kc1')), S['g2']), FD['kc2']: (num(q('kc2')), S['g2']), FD['kc3']: (num(q('kc3')), S['g2']),
         FD['rini']: (num(q('rini')), S['g0']), FD['p']: (pct(q('p')), S['gPct'])}
    for k, row in enumerate(DATE_ROWS): F[row] = (f'QLists!{X}{HR[f"st{k}"]}', S['gDate'])
    if ALF:
        F.update({FD['last']: (f'IF(QLists!{X}{HR["lastPos"]}=0,IF({q("last")}="","",{q("last")}),INDEX(QLists!$B${LR['last'][0]}:$B${LR['last'][1]},QLists!{X}{HR["lastPos"]}))', S['gText']),
                  FD['share']: (pct(q('share')), S['gPct']), FD['hours']: (num(q('hours')), S['g2']),
                  FD['low']: (num(q('low')), S['g0']), FD['full']: (num(q('fullD')), S['g0']), FD['fall']: (num(q('fall')), S['g0']),
                  FD['dry']: (num(q('dry')), S['g0']), FD['hay']: (num(q('hay')), S['g0'])})
    elif TREE:
        a0, _ = LR['age']; m0, _ = LR['amt']
        F.update({FD['age']: (f'IF(QLists!{X}{HR["agePos"]}=0,IF({q("age")}="","",{q("age")}),CHOOSE(QLists!{X}{HR["agePos"]},"","{AGE[1]["canon"]}","{AGE[2]["canon"]}","{AGE[3]["canon"]}"))', S['gText']),
                  FD['amt']: (f'IF(QLists!{X}{HR["amtPos"]}=0,IF({q("amt")}="","",{q("amt")}),CHOOSE(QLists!{X}{HR["amtPos"]},"","{AMT[1]["canon"]}"))', S['gText']),
                  FD['shade']: (pct(q('shade')), S['gPct']), FD['canopy']: (pct(q('canopy')), S['gPct'])})
    else:
        F[FD['dry']] = (num(q('dryH')), S['g0'])
    for row, (f, sty) in F.items():
        fd = set_cell(fd, f'{X}{row}', fcell(f'{X}{row}', f, sty)); INPUT_ROWS.add(row)
def keep_dv(sqref): return not any(int(x) in INPUT_ROWS for x in re.findall(r'[A-Z]+(\d+)', sqref))
def drop_dvs(xml):
    xml = re.sub(r'<dataValidation [^>]*sqref="([^"]+)"[^>]*>[\s\S]*?</dataValidation>', lambda m: m.group(0) if keep_dv(m.group(1)) else '', xml)
    xml = re.sub(r'<x14:dataValidation\b[\s\S]*?</x14:dataValidation>', lambda m: m.group(0) if keep_dv(re.search(r'<xm:sqref>(.*?)</xm:sqref>', m.group(0)).group(1)) else '', xml)
    n1 = len(re.findall(r'<dataValidation ', xml)); xml = re.sub(r'<dataValidations count="\d+">', f'<dataValidations count="{n1}">', xml)
    xml = re.sub(r'<dataValidations count="0">\s*</dataValidations>', '', xml)
    n2 = len(re.findall(r'<x14:dataValidation ', xml))
    if n2 == 0: xml = re.sub(r'<ext [^>]*>\s*<x14:dataValidations\b[^>]*>\s*</x14:dataValidations>\s*</ext>', '', xml)
    else: xml = re.sub(r'(<x14:dataValidations\b[^>]*?)count="\d+"', lambda m: m.group(1) + f'count="{n2}"', xml)
    return re.sub(r'<extLst>\s*</extLst>', '', xml)
fd = drop_dvs(fd)
fd = set_cell(fd, 'A2', scell('A2', 'Your answers on the Questions tab fill in this sheet. Change them there – typing here would break the link to the Questions tab.', S['intro']))
fd = set_cell(fd, 'A3', scell('A3', 'Grey = filled in from the Questions tab, or calculated.', S['intro2']))
wr(fdp, fd)
sup = sheet_path('Setup', wb, rels); su = rd(sup)
su = set_cell(su, 'B4', fcell('B4', f'IF({Q("weather")}="","",{Q("weather")}&"")', S['suDate']))
su = set_cell(su, 'B8', fcell('B8', f'IF(ISNUMBER({Q("start")}),{Q("start")},"")', S['suDate']))
su = set_cell(su, 'B9', fcell('B9', f'IF(ISNUMBER({Q("minRain")}),{Q("minRain")},0.1)', S['g2']))
su = set_cell(su, 'B10', fcell('B10', f'IF(ISNUMBER({Q("effRain")}),{Q("effRain")}/100,1)', S['gPct']))
if ALF: su = set_cell(su, 'B12', fcell('B12', f'IF(ISNUMBER({Q("regrow")}),{Q("regrow")}/100,0.5)', S['gPct']))
su = set_cell(su, 'A2', scell('A2', 'These settings come from your answers on the Questions tab (section 1). Change them there.', S['suNote']))
su = re.sub(r'<dataValidation [^>]*sqref="([^"]+)"[^>]*>[\s\S]*?</dataValidation>', lambda m: '' if re.search(r'\bB(4|8|9|10|12)\b', m.group(1)) else m.group(0), su)
su = re.sub(r'<dataValidations count="\d+">', lambda m: f'<dataValidations count="{len(re.findall(r"<dataValidation ", su))}">', su)
su = re.sub(r'<dataValidations count="0">\s*</dataValidations>', '', su)
wr(sup, su)

# ================================================================== Instructions: setup steps now point to the Questions tab
import openpyxl
_ins = openpyxl.load_workbook(SRC, read_only=True)['Instructions']; _ins.reset_dimensions()
_txt = {c.coordinate: c.value for row in _ins.iter_rows(min_row=17, max_row=52) for c in row if isinstance(c.value, str)}
sec_adv = '6' if ALF else '5'
EDITS = {
 'C18': [('On the Setup tab, enter the calendar start date in cell B8', 'On the Questions tab (the green tab), answer section 1 – the season start date')],
 'C19': [(None, 'Answer section 2 of the Questions tab for each field (one column per field) until its Check says OK. The Setup and Field Data tabs fill in from your answers – do not type there.')],
 'C20': [('the calendar start date on the Setup tab', 'the season start date on the Questions tab'), ('Set the calendar start date', 'Set the season start date')],
 'B46': [(None, 'This tab now fills in from your answers on the Questions tab – it shows the values in use. Change your answers on the Questions tab, not here. ')],
 'C47': [(None, 'Your field – filled in from section 2 of the Questions tab (name, crop, dates, soil, starting soil water, irrigation system, acres and flow rate). The Field check below it must say OK.')],
 'C50': [(None, f'Your own values – filled in from section {sec_adv} of the Questions tab (for advisors); they replace the values in section 2 for this field.')],
}
ip = sheet_path('Instructions', wb, rels); ins = rd(ip)
for ref, reps in EDITS.items():
    t0 = _txt.get(ref, '')
    for a, b in reps:
        if a is None: t0 = (b + t0) if ref == 'B46' else b
        else:
            assert a in t0, (ref, a); t0 = t0.replace(a, b)
    m = re.search(r'<c r="%s"(?=[ />])([^>]*?)(?:/>|>[\s\S]*?</c>)' % ref, ins); assert m, ref
    sty = re.search(r'\ss="(\d+)"', m.group(1)).group(1)
    ins = ins[:m.start()] + scell(ref, t0, sty) + ins[m.end():]
m = re.search(r'<row r="46"([^>]*?)>', ins)
if m and 'ht="' in m.group(1):
    hh = re.search(r'ht="([\d.]+)"', m.group(1)).group(1)
    ins = ins.replace(m.group(0), m.group(0).replace(f'ht="{hh}"', f'ht="{float(hh) + 26}"'), 1)
wr(ip, ins)
# other places that still point to the Setup or Field Data tab for typing (shared strings keep their bold/italic runs)
PHRASES = [('in the Irrigation target block on the Field Data tab (MAD – your choice)', 'on the Questions tab (irrigation target section)'),
           ('in section 3 of the Field Data tab', f"in the advisors' section ({sec_adv}) of the Questions tab"),
           ('(needs the field flow rate on the Field Data tab)', '(needs the flow rate on the Questions tab)'),
           ('(needs the acres on the Field Data tab)', '(needs the acres on the Questions tab)'),
           ('and record it on the Setup tab', 'and record it on the Questions tab'),
           ('(Setup tab, default 100%)', '(Questions tab, default 100%)'), ('minimum rain event on the Setup tab', 'minimum rain on the Questions tab'),
           ('enter the new calendar start date on the Setup tab', 'enter the new season start date on the Questions tab'),
           ('Changing p in section 3', "Changing p in the advisors' section of the Questions tab"),
           ('your own values in rows 69–70 replace them', 'your own values on the Questions tab (section 4) replace them'),
           ('(Setup tab; UC ISA', '(Questions tab, section 1; UC ISA')]
if os.path.exists(P('xl/sharedStrings.xml')):
    ss = rd('xl/sharedStrings.xml'); used = []
    for a, b in PHRASES:
        if xa(a) in ss: ss = ss.replace(xa(a), xa(b)); used.append(a)
    wr('xl/sharedStrings.xml', ss)
    print('Instructions phrases updated:', len(used), 'of', len(PHRASES))

# ================================================================== clear stored formula results, zip
for f in os.listdir(P('xl/worksheets')):
    if not f.endswith('.xml'): continue
    p = 'xl/worksheets/' + f; s = rd(p)
    s = re.sub(r'<c r="[A-Z]+\d+"(?:\s+[A-Za-z:]+="[^"]*")*>[\s\S]*?</c>', lambda c: c.group(0) if '<f' not in c.group(0) else re.sub(r'\s+t="(?:str|n|b|e)"', '', re.sub(r'<v>[^<]*</v>', '', c.group(0)), count=1), s)
    wr(p, s)
if os.path.exists(OUT): os.remove(OUT)
with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as z:
    for nm in sorted((os.path.relpath(os.path.join(a, f), d) for a, _, fs in os.walk(d) for f in fs), key=lambda x: (x != '[Content_Types].xml', x)):
        z.write(P(nm), nm)
json.dump({'ROW': ROW, 'HR': HR, 'LR': LR, 'CEND': CEND}, open(OUT + '.rows.json', 'w'))
print('built', OUT, '| Questions rows:', LASTROW)
