"""lang.py FAM: English master vs Multilingual master shown in English, Spanish and Punjabi, same answers and logs."""
import sys, json, subprocess, datetime as dt, warnings; warnings.filterwarnings('ignore')
import openpyxl
sys.path.insert(0, '/home/claude/fg'); from phrases import TR
import harness as h
fam = sys.argv[1]; n = h.FAM[fam]
EN = f'/home/claude/final16/Checkbook_{n}_English_FAO56-2025.xlsx'; ML = f'/home/claude/final16/Checkbook_{n}_Multilingual_FAO56-2025.xlsx'
e = openpyxl.load_workbook(EN); ev = openpyxl.load_workbook(EN, data_only=True)
isf = lambda v: isinstance(v, str) and v.startswith('=')
res = {}
for li, lang in enumerate(('English', 'Español', 'ਪੰਜਾਬੀ')):
    m = openpyxl.load_workbook(ML); q = m['Questions']; ql = m['QLists']
    tmap = {}
    for r in range(1, ql.max_row + 1):
        c = ql.cell(r, 3).value
        if isinstance(c, str) and not isf(c): tmap.setdefault(c, (ql.cell(r, 4).value, ql.cell(r, 5).value))
    tr = lambda t: t if li == 0 or not isinstance(t, str) else (tmap[t][li - 1] if t in tmap and tmap[t][li - 1] else (TR[t][li - 1] if t in TR else t))
    q['C3'] = lang
    eq = e['Questions']
    for r in range(5, eq.max_row + 1):
        for c in range(3, 8):
            v = eq.cell(r, c).value
            t = q.cell(r + 1, c)
            if isf(v) or type(t).__name__ == 'MergedCell' or isf(t.value): continue
            t.value = tr(v)
    for s, lo in (('Weather Log', 5), ('Irrigation Log', 5), ('Observations', 5), ('Cuttings', 1)):
        if s not in e.sheetnames: continue
        a, b = e[s], m[s]
        for row in a.iter_rows(min_row=lo):
            for c in row:
                v = c.value; t = b.cell(c.row, c.column)
                if type(t).__name__ == 'MergedCell' or type(c).__name__ == 'MergedCell' or isf(v) or isf(t.value): continue
                if s == 'Cuttings' and isinstance(v, str) and v.lower() != 'skip': continue
                if s != 'Cuttings' and isinstance(v, str) and c.column > 9 and s != 'Irrigation Log': continue
                if s == 'Irrigation Log' and c.column > 9: continue
                if (s == 'Irrigation Log' and c.column == 4) or (s == 'Observations' and c.column == 3): v = tr(v)
                t.value = v
    out = f'/home/claude/tests2/lang_{fam}_{li}.xlsx'; m.save(out)
    j = json.loads(subprocess.run(['python3', h.RECALC, out, '900'], capture_output=True, text=True).stdout)
    mv = openpyxl.load_workbook(out, data_only=True)
    diffs = {}
    for s in ('Field Data', 'Setup', 'Daily Calc', 'Water Balance', 'Chart Data', 'Cutting Calc', 'Summary', 'Irrigation Log', 'Observations', 'Charts'):
        if s not in ev.sheetnames: continue
        A, B = ev[s], mv[s]; nn = bad = 0; ex = []
        for row in A.iter_rows():
            for c in row:
                x = c.value; y = B[c.coordinate].value
                if isinstance(x, bool) or not (isinstance(x, (int, float)) or isinstance(x, dt.datetime)): continue
                nn += 1
                ok = h.close(x, y, 1e-9) if isinstance(x, (int, float)) else x == y
                if not ok:
                    bad += 1
                    if len(ex) < 3: ex.append((c.coordinate, x, y))
        diffs[s] = (nn, bad, ex)
    res[lang] = dict(recalc=j.get('status'), errors=j.get('total_errors'), diffs=diffs)
    print(fam, lang, j.get('status'), j.get('total_errors'), {k: v[:2] for k, v in diffs.items()}, [v[2] for v in diffs.values() if v[1]][:2])
json.dump(res, open(f'/home/claude/tests2/lang_{fam}.json', 'w'), default=str, indent=1)
