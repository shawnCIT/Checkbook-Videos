import sys, json, subprocess, shutil, warnings, openpyxl
warnings.filterwarnings('ignore')
R='/root/.claude/skills/synced/252e82da-7fb5-47d2-ba85-5be0b3b8621d_f7f363da-fda2-4175-b100-38c64b455d50/xlsx/scripts/recalc.py'
W=[]
for g in sys.argv[1:3]:
    h='rc2_'+g; shutil.copy(g,h); j=json.loads(subprocess.run(['python3',R,h,'600'],capture_output=True,text=True).stdout); print(g,j['status'],j['total_errors'])
    W.append(openpyxl.load_workbook(h,data_only=True))
for s in W[0].sheetnames:
    A,B=W[0][s],W[1][s]; d=[]
    for r in range(1,A.max_row+1):
        for c in range(1,A.max_column+1):
            x,y=A.cell(r,c).value,B.cell(r,c).value
            if x!=y and not (isinstance(x,float) and isinstance(y,float) and abs(x-y)<1e-9): d.append((A.cell(r,c).coordinate,str(x)[:50],str(y)[:50]))
    if d: print(s,len(d),d[:3])
