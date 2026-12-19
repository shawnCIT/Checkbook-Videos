"""answers_fx.py FAMILY WORKBOOK.xlsx OUT.json -> Questions answers that reproduce the workbook's Setup / Field Data inputs (English list texts)."""
import sys, json, os, datetime, openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from texts import SOIL, SYS, START, LAST, AGE, AMT
FAMILY, SRC, OUT = sys.argv[1:4]
ALF = FAMILY == 'alfalfa'; TREE = FAMILY == 'tree'
wb = openpyxl.load_workbook(SRC); fd = wb['Field Data']; su = wb['Setup']
ser = lambda d: (d - datetime.datetime(1899, 12, 30)).days if isinstance(d, datetime.datetime) else d
A = {}
def put(key, col, v):
    if v is not None and v != '': A.setdefault(key, {})[col] = v
put('start', 'C', ser(su['B8'].value)); put('weather', 'C', su['B4'].value)
if su['B9'].value not in (None, 0.1): put('minRain', 'C', su['B9'].value)
if su['B10'].value not in (None, 1): put('effRain', 'C', round(su['B10'].value * 100, 6))
if ALF and su['B12'].value not in (None, 0.5): put('regrow', 'C', round((su['B12'].value or 0) * 100, 6))
if TREE:
    DATES = [55, 56, 57, 58]
    NUM = dict(acres=7, flow=15, root=22, fc=10, wp=11, rini=65, kc1=59, kc2=60, kc3=61)
    PCT = dict(wet=17, mad=24, eff=26, p=66, shade=63, canopy=64)
else:
    DATES = [59, 60, 61, 62] if ALF else [53, 54, 55, 56, 57]
    NUM = dict(acres=7, flow=15, root=22, fc=10, wp=11, rini=71 if ALF else 62, kc1=63 if ALF else 58, kc2=64 if ALF else 59, kc3=65 if ALF else 60)
    PCT = dict(wet=17, mad=24, eff=26, p=72 if ALF else 63)
    if ALF: NUM.update(hours=37, low=66, fullD=67, fall=68, dry=69, hay=70); PCT.update(share=28)
    else: NUM.update(dryH=61)
for X in 'CDEFG':
    g = lambda r: fd[f'{X}{r}'].value
    if g(6) is None: continue
    put('name', X, g(6))
    for k, r in NUM.items(): put(k, X, g(r))
    for k, r in PCT.items():
        if g(r) is not None: put(k, X, round(g(r) * 100, 6))
    if g(8): put('crop', X, g(8))
    if g(9): put('soil', X, g(9) + ' – ' + SOIL[g(9)][2])
    if g(14): put('sys', X, g(14) + ' – ' + SYS[g(14)][2])
    if g(16) == 'cfs': put('unit', X, 'cfs')
    if g(13) is not None:
        k = [s['canon'] for s in START].index(g(12) or 'Available water remaining (%)'); put('full', X, START[k]['text'][0]); put('fullV', X, g(13))
    if TREE and g(62): put('age', X, [a['text'][0] for a in AGE if a['canon'] == g(62)][0] if g(62) != '4th leaf or older' else AGE[0]['text'][0])
    if TREE and g(27): put('amt', X, [a['text'][0] for a in AMT if a['canon'] == (g(27) if g(27) != 'Target depletion' else '')][0])
    if ALF and g(27): put('last', X, [l['text'][0] for l in LAST if l['canon'] == g(27)][0])
    if g(DATES[0]) is not None: put('plant', X, ser(g(DATES[0])))
    if g(DATES[-1]) is not None: put('harv', X, ser(g(DATES[-1])))
json.dump(A, open(OUT, 'w'), ensure_ascii=False); print(A)
