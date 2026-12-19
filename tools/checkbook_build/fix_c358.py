import sys,os,re,zipfile,tempfile
sys.path.insert(0,'/home/claude/m5'); from xmlh import set_s
import openpyxl,warnings;warnings.filterwarnings('ignore')
F=sys.argv[1]; W=openpyxl.load_workbook(F); ql=W['QLists']
left=[(c.coordinate,c.value) for row in ql.iter_rows(min_col=3,max_col=3) for c in row if isinstance(c.value,str) and 'typical' in c.value]
d=tempfile.mkdtemp(); zipfile.ZipFile(F).extractall(d)
wb=open(d+'/xl/workbook.xml').read(); rels=open(d+'/xl/_rels/workbook.xml.rels').read()
rid=re.search(r'<sheet [^>]*name="QLists"[^>]*r:id="([^"]+)"',wb).group(1); p=d+'/xl/'+re.search(r'Id="%s"[^>]*Target="([^"]+)"'%rid,rels).group(1).replace('/xl/','')
x=open(p,encoding='utf8').read()
for ref,v in left: x=set_s(x,ref,v.replace('typical','usual'))
open(p,'w',encoding='utf8').write(x)
with zipfile.ZipFile(F+'.tmp','w',zipfile.ZIP_DEFLATED) as o:
    for root,_,fs in os.walk(d):
        for fn in fs: o.write(os.path.join(root,fn),os.path.relpath(os.path.join(root,fn),d))
os.replace(F+'.tmp',F); print(F[-45:],left)
