import json,openpyxl,warnings,sys;warnings.filterwarnings('ignore')
C={c['crop']:c for c in json.load(open('crops_california.json'))['crops']}
COLS={'kc_ini':'C','kc_mid':'D','kc_end':'E','start':'F','end_ini':'G','mid':'H','late':'I','end':'J','root_max_in':'K','root_ini_in':'L','p':'M'}
FAM={'veg':('/home/claude/checkbooks/Checkbook_Demo_Full_Season_07_Processing_tomato_FAO56-2025.xlsx',{'dry_days':'N','mad':'O'}),
     'tree':('/home/claude/checkbooks/Almond_Demo_Full_Season_FAO56-2025.xlsx',{'mad':'N'}),
     'silage':('/home/claude/checkbooks/Checkbook_Corn_Sorghum_silage_English_FAO56-2025.xlsx',{'dry_days':'N','mad':'O'}),
     'winter':('/home/claude/checkbooks/Checkbook_Winter_forage_English_FAO56-2025.xlsx',{'dry_days':'N','mad':'O'}),
     'alfalfa':('/home/claude/checkbooks/Checkbook_Alfalfa_English_FAO56-2025.xlsx',{'cut_low_days':'N','cut_full_days':'O','cut_fall_days':'P','cut_dry_days':'Q','hay_days':'R','mad':'S'})}
def norm(v):
    if isinstance(v,str) and v.startswith('='): return 'formula'
    if v in (None,''): return None
    try: return round(float(v),4)
    except: return str(v)
for fam,(f,extra) in FAM.items():
    wb=openpyxl.load_workbook(f); w=openpyxl.load_workbook(f,data_only=True)
    cr=wb['Crops']; cv=w['Crops']; cols={**COLS,**extra}
    names=[cr.cell(r,1).value for r in range(5,cr.max_row+1) if cr.cell(r,1).value]
    print('=====',fam,names)
    for r in range(5,cr.max_row+1):
        n=cr.cell(r,1).value
        if not n: continue
        if n not in C: print('  NOT IN crop-data:',n); continue
        for k,col in cols.items():
            raw=cr[f'{col}{r}'].value; val=cv[f'{col}{r}'].value
            a=norm(val if not (isinstance(raw,str) and raw.startswith('=')) else val); b=norm(C[n][k])
            if a!=b and not (a is None and b is None): print(f'  {n[:30]:30s} {k:14s} wb={a} ({"formula" if isinstance(raw,str) and str(raw).startswith("=") else "value"})  crop-data={b}')
    grp={'veg':'Single-harvest annual','tree':'Tree and vine'}
