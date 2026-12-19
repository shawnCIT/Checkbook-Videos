"""cut_test.py FAMILY DAYS...: cut the test season after N days, recalc es/pa/en, print Summary notes."""
import sys, json, subprocess, shutil, warnings, openpyxl, datetime
warnings.filterwarnings('ignore')
R='/root/.claude/skills/synced/252e82da-7fb5-47d2-ba85-5be0b3b8621d_f7f363da-fda2-4175-b100-38c64b455d50/xlsx/scripts/recalc.py'
f=sys.argv[1]
for N in map(int, sys.argv[2:]):
    out={}
    for v in ('en','es','pa'):
        wb=openpyxl.load_workbook(f't_{v}_{f}.xlsx'); w=wb['Weather Log']
        for r in range(5+N, 372): w.cell(r,2).value=None; w.cell(r,3).value=None
        g=f'cut_{v}_{f}_{N}.xlsx'; wb.save(g)
        subprocess.run(['python3',R,g,'600'],capture_output=True)
        s=openpyxl.load_workbook(g,data_only=True)['Summary']
        out[v]=[(s.cell(r,1).value, s.cell(r,3).value, next((s.cell(r,c).value for c in range(9,12) if isinstance(s.cell(r,c).value,str) and len(s.cell(r,c).value)>25),None)) for r in range(10,15) if s.cell(r,1).value]
        if v=='en': print('== day', N, s['B2'].value)
    for i in range(len(out['en'])):
        for v in ('en','es','pa'): print(f'  {v}:', out[v][i][1], '|', out[v][i][2])
