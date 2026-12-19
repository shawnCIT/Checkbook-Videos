import openpyxl,warnings,sys;warnings.filterwarnings('ignore')
def stats(f):
    wb=openpyxl.load_workbook(f,data_only=True); dc=wb['Daily Calc']; fd=wb['Field Data']; out={}
    for k in range(5):
        lab=fd.cell(4,3+k).value; nm=fd.cell(6,3+k).value
        if not nm: continue
        c0=6+18*k; et=eta=irr=dp=0; n=sd=0; first=None
        for r in range(5,371):
            Kc=dc.cell(r,c0).value; eto=dc.cell(r,2).value; N=dc.cell(r,c0+8).value; M=dc.cell(r,c0+7).value; O=dc.cell(r,c0+9).value; P=dc.cell(r,c0+10).value
            if isinstance(Kc,(int,float)) and isinstance(eto,(int,float)) and isinstance(N,(int,float)):
                et+=Kc*eto; eta+=N; sd+=M<0.999
                if isinstance(O,(int,float)) and O>0: n+=1; irr+=O; first=first or dc.cell(r,1).value.date()
                dp+=P if isinstance(P,(int,float)) else 0
        out[f'{lab} {nm}']=(n,round(irr,2),round(eta,2),round(et,2),round(dp,2),sd,str(first))
    return out
for fam in ('Vegetable_Field','Corn_Sorghum_silage','Winter_forage'):
    f=f'Checkbook_Analysis_Auto-Irrigation_{fam}_FAO56-2025.xlsx'
    a=stats('/home/claude/final9/'+f); b=stats('/home/claude/final10/'+f)
    print('==',fam,'(irrigations, net in, ETc act, ETc, deep perc, stress days, first irrigation)')
    for k in a: print('  ',k.ljust(28),'before',a[k],'\n  ',' '*28,'after ',b[k])
