"""fill_test.py FS ANSWERS ROWS TARGET OUT LANGIDX(0/1/2): put a full test season into a workbook."""
import sys, json, datetime, openpyxl, warnings
warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/fg')
from phrases import TR
FS, ANS, ROWS, TGT, OUT, LI = sys.argv[1], sys.argv[2], sys.argv[3], sys.argv[4], sys.argv[5], int(sys.argv[6])
fs = openpyxl.load_workbook(FS); wb = openpyxl.load_workbook(TGT)
def tr(t): return t if LI == 0 or t not in TR else TR[t][LI - 1]
ROW = json.load(open(ROWS))['ROW']; q = wb['Questions']
for k, cols in json.load(open(ANS)).items():
    for c, v in cols.items(): q[f'{c}{ROW[k]}'] = v
def isf(v): return isinstance(v, str) and v.startswith('=')
n = 0
for s, K, lo in (('Weather Log', 3, 2), ('Irrigation Log', 3, 2), ('Observations', 3, 2), ('Cuttings', 0, 1)):
    if s not in fs.sheetnames: continue
    a, b = fs[s], wb[s]
    for row in a.iter_rows(min_row=lo):
        for c in row:
            v = c.value
            if v is None or isf(v): continue
            t = b.cell(c.row + K, c.column)
            if isf(t.value): continue
            if s == 'Cuttings' and isinstance(v, str) and v.lower() != 'skip': continue
            if s != 'Cuttings' and isinstance(v, str) and c.column > 5: continue   # help panels
            if s == 'Irrigation Log' and c.column == 4 or s == 'Observations' and c.column == 3: v = tr(v)
            t.value = v; n += 1
wb.save(OUT); print('filled', n, 'cells ->', OUT)
