"""cmp_lang.py FAMILY: recalc t_{en,ml,es,pa}_FAMILY and compare."""
import sys, json, subprocess, shutil, warnings, openpyxl
warnings.filterwarnings('ignore')
R='/root/.claude/skills/synced/252e82da-7fb5-47d2-ba85-5be0b3b8621d_f7f363da-fda2-4175-b100-38c64b455d50/xlsx/scripts/recalc.py'
f=sys.argv[1]; W={}
for v in ('en','ml','es','pa'):
    g=f'rc_{v}_{f}.xlsx'; shutil.copy(f't_{v}_{f}.xlsx',g)
    j=json.loads(subprocess.run(['python3',R,g,'600'],capture_output=True,text=True).stdout)
    print(v, j['status'], j['total_errors'], j.get('error_summary','') if j['total_errors'] else '')
    W[v]=openpyxl.load_workbook(g,data_only=True)
CALC=['Field Data','Setup','Daily Calc','Water Balance','Chart Data','Cutting Calc','Lookups','Crops']
def same(x,y): return abs(x-y)<=1e-9*max(1,abs(x)) if isinstance(x,(int,float)) and isinstance(y,(int,float)) and not isinstance(x,bool) else x==y
def cmp(a,b,sheets,tag):
    for s in sheets:
        if s not in W[a].sheetnames: continue
        A,B=W[a][s],W[b][s]; n=bad=0; ex=[]
        for r in range(1,A.max_row+1):
            for c in range(1,A.max_column+1):
                x=A.cell(r,c).value; y=B.cell(r,c).value
                if x in (None,'') and y in (None,''): continue
                n+=1
                if not same(x,y):
                    bad+=1
                    if len(ex)<3: ex.append((A.cell(r,c).coordinate,str(x)[:40],str(y)[:40]))
        if bad or s in ('Daily Calc','Summary'): print(f'  {tag} {s}: {n} cells, {bad} differ', ex)
cmp('en','ml',W['en'].sheetnames,'en~ml')
cmp('en','es',CALC,'en~es'); cmp('en','pa',CALC,'en~pa')
# numbers on the farmer tabs must match too
for v in ('es','pa'):
    for s in ('Summary','Charts','Cuttings','Weather Log','Irrigation Log','Observations'):
        if s not in W['en'].sheetnames: continue
        A,B=W['en'][s],W[v][s]; bad=[]
        for r in range(1,A.max_row+1):
            for c in range(1,A.max_column+1):
                x=A.cell(r,c).value; y=B.cell(r,c).value
                if isinstance(x,(int,float)) and not isinstance(x,bool) or hasattr(x,'year'):
                    if not same(x,y): bad.append((A.cell(r,c).coordinate,x,y))
        print(f'  numbers en~{v} {s}: {len(bad)} differ', bad[:3])
s=W['en']['Summary']
print('Summary statuses en/es/pa:')
for r in range(1,s.max_row+1):
    for c in range(1,s.max_column+1):
        x=s.cell(r,c).value
        if isinstance(x,str) and x in ('IRRIGATE NOW','OK','Irrigate soon','HOLD – DRY-DOWN','HOLD – HAY ON FIELD','END OF SEASON','Not in season','IRRIGATE – LAST BEFORE CUTTING','SKIP – LAST IRRIGATION','HARVEST SOON – no irrigation'):
            print('  ',s.cell(r,c).coordinate,x,'|',W['es']['Summary'].cell(r,c).value,'|',W['pa']['Summary'].cell(r,c).value)
