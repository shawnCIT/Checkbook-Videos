"""cmp_all.py ORIGINAL NEW [K] -> compare every sheet of ORIGINAL with NEW (log tabs shifted down K rows in NEW)."""
import sys, shutil, subprocess, tempfile, openpyxl
SK='/root/.claude/skills/synced/252e82da-7fb5-47d2-ba85-5be0b3b8621d_f7f363da-fda2-4175-b100-38c64b455d50/xlsx/scripts'
K = int(sys.argv[3]) if len(sys.argv) > 3 else 0
def recalc(f):
    d=tempfile.mkdtemp(); g=d+'/w.xlsx'; shutil.copy(f,g)
    r=subprocess.run(['python3',SK+'/recalc.py',g,'600'],capture_output=True,text=True,timeout=1200)
    import json
    try: j=json.loads(r.stdout); print('  recalc', j.get('status'), 'errors', j.get('total_errors'), j.get('error_summary', '') if j.get('total_errors') else '')
    except Exception: print(r.stdout[:300])
    return g
a=openpyxl.load_workbook(recalc(sys.argv[1]),data_only=True); b=openpyxl.load_workbook(recalc(sys.argv[2]),data_only=True)
T={'Weather Log','Irrigation Log','Observations'}
for s in a.sheetnames:
    wa,wb_=a[s],b[s]; off=K if s in T else 0; n=bad=0; ex=[]
    for r in range(1,wa.max_row+1):
        for c in range(1,wa.max_column+1):
            x=wa.cell(r,c).value; y=wb_.cell(r+off,c).value
            if x in (None,'') and y in (None,''): continue
            n+=1
            same=(abs(x-y)<=1e-9*max(1,abs(x))) if isinstance(x,(int,float)) and isinstance(y,(int,float)) and not isinstance(x,bool) else x==y
            if not same:
                bad+=1
                if len(ex)<4: ex.append((wa.cell(r,c).coordinate,str(x)[:30],str(y)[:30]))
    print(f'  {s}: {n} cells, {bad} differ', ex if bad else '')
q=b['Questions']
for r in range(1,q.max_row+1):
    v=q.cell(r,1).value
    if v and any(k in str(v) for k in ('Check','Irrigate when about','Water to put','Hours per','Note')): print('  Q', r, str(v)[:40], [q.cell(r,c).value if not isinstance(q.cell(r,c).value,float) else round(q.cell(r,c).value,3) for c in range(3,8)])
