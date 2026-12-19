import openpyxl, warnings, sys; warnings.filterwarnings('ignore')
fam = sys.argv[1]; d = '/home/claude/final23'
A = openpyxl.load_workbook(f'{d}/Checkbook_Analysis_Auto-Irrigation_{fam}_FAO56-2025.xlsx', data_only=True)
def num(x): return isinstance(x, (int, float)) and not isinstance(x, bool)
for v in ('English', 'Multilingual'):
    B = openpyxl.load_workbook(f'{d}/Checkbook_{fam}_{v}_FAO56-2025.xlsx', data_only=True); out = []
    for s in ('Daily Calc', 'Water Balance', 'Chart Data', 'Summary', 'Cutting Calc'):
        if s not in A.sheetnames: continue
        x, y = A[s], B[s]; n = bad = 0; ex = []
        for row in x.iter_rows():
            for c in row:
                u, w = c.value, y[c.coordinate].value
                if not (num(u) or hasattr(u, 'year')) and not (num(w) or hasattr(w, 'year')): continue
                n += 1
                ok = abs(u - w) <= 1e-9 * max(1, abs(u)) if num(u) and num(w) else u == w
                if not ok:
                    bad += 1
                    if len(ex) < 3: ex.append((c.coordinate, u, w))
        out.append(f'{s}: {n} numbers, {bad} differ {ex if ex else ""}')
    print(fam, v, '|', ' | '.join(out))
