"""verify_auto.py AUTO_RECALCED.xlsx MASTER.xlsx -> type the automatic irrigations into the master's Irrigation Log and compare the water balance."""
import sys, shutil, subprocess, json, warnings, openpyxl
warnings.filterwarnings('ignore')
R='/root/.claude/skills/synced/252e82da-7fb5-47d2-ba85-5be0b3b8621d_f7f363da-fda2-4175-b100-38c64b455d50/xlsx/scripts/recalc.py'
A, M = sys.argv[1:3]
a = openpyxl.load_workbook(A, data_only=True); L = a['Irrigation Log']
ev = [(L.cell(r,1).value, L.cell(r,2).value, L.cell(r,3).value) for r in range(5,305) if L.cell(r,1).value]
m = openpyxl.load_workbook(M); ml = m['Irrigation Log']
for r in range(5,305):
    for c in range(1,6): ml.cell(r,c).value = None
    if ml.cell(r,9).value is not None and r>4: ml.cell(r,9).value = None
for i,(d,b,g) in enumerate(ev):
    ml.cell(5+i,1).value=d; ml.cell(5+i,2).value=b; ml.cell(5+i,3).value=g; ml.cell(5+i,4).value='Gross inches'
m.save('/tmp/vm.xlsx'); j=json.loads(subprocess.run(['python3',R,'/tmp/vm.xlsx','600'],capture_output=True,text=True).stdout)
print('events', len(ev), '| manual copy recalc', j['status'], j['total_errors'])
b = openpyxl.load_workbook('/tmp/vm.xlsx', data_only=True)
for s in ('Daily Calc','Water Balance','Summary','Chart Data'):
    x, y = a[s], b[s]; n = bad = 0; ex = []
    for r in range(1, y.max_row+1):
        for c in range(1, y.max_column+1):
            u, v = x.cell(r,c).value, y.cell(r,c).value
            if u in (None,'') and v in (None,''): continue
            n += 1
            ok = (abs(u-v) <= 1e-9*max(1,abs(u))) if isinstance(u,(int,float)) and isinstance(v,(int,float)) and not isinstance(u,bool) else u == v
            if not ok:
                bad += 1
                if len(ex) < 4: ex.append((y.cell(r,c).coordinate, str(u)[:40], str(v)[:40]))
    print(f'  {s}: {n} cells, {bad} differ', ex)
