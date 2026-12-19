import sys, zipfile, re
from lxml import etree
X='/root/.claude/skills/synced/252e82da-7fb5-47d2-ba85-5be0b3b8621d_f7f363da-fda2-4175-b100-38c64b455d50/xlsx/scripts/office/schemas/ISO-IEC29500-4_2016/sml.xsd'
sch=etree.XMLSchema(etree.parse(X)); M='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
def clean(e):
    for c in list(e):
        if not isinstance(c.tag,str) or not c.tag.startswith('{%s}'%M): e.remove(c)
        else: clean(c)
    for a in list(e.attrib):
        if a.startswith('{') and not a.startswith('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'): del e.attrib[a]
    if e.tag=='{%s}worksheet'%M or e.tag=='{%s}workbook'%M: e.attrib.pop('{http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable',None)
z=zipfile.ZipFile(sys.argv[1]); out={}
for n in z.namelist():
    if n=='xl/workbook.xml' or re.match(r'xl/worksheets/sheet\d+\.xml$',n):
        r=etree.fromstring(z.read(n)); clean(r); r2=etree.fromstring(etree.tostring(r))
        ok=sch.validate(r2); errs=[str(e.message)[:160] for e in sch.error_log]
        if errs: out[n]=errs[:2]
print(len(out),'parts with errors'); [print(k,v) for k,v in out.items()]
