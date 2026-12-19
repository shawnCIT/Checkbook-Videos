"""render_tabs.py IN.xlsx OUTDIR 'Sheet A:range' ... -> one PNG per sheet (LibreOffice PDF of only those sheets/ranges)"""
import sys, re, zipfile, subprocess, os, shutil
src, out = sys.argv[1], sys.argv[2]; want = dict(a.split(':', 1) for a in sys.argv[3:])
os.makedirs(out, exist_ok=True)
zi = zipfile.ZipFile(src); tmp = os.path.join(out, 'v.xlsx'); zo = zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED)
wb = zi.read('xl/workbook.xml').decode()
names = re.findall(r'<sheet [^>]*?name="([^"]+)"', wb)
def hide(m):
    tag = m.group(0); n = re.search(r'name="([^"]+)"', tag).group(1)
    tag = re.sub(r'\s+state="[^"]*"', '', tag)
    return tag if n in want else tag.replace('<sheet ', '<sheet state="hidden" ', 1)
wb = re.sub(r'<sheet [^>]*/>', hide, wb)
wb = re.sub(r'<definedName name="_xlnm.Print_Area"[^>]*>[^<]*</definedName>', '', wb)
pa = ''.join(f'<definedName name="_xlnm.Print_Area" localSheetId="{names.index(n)}">\'{n}\'!{r.replace(":", ":")}</definedName>' for n, r in want.items())
wb = wb.replace('<definedNames>', '<definedNames>' + pa, 1) if '<definedNames>' in wb else wb.replace('</sheets>', '</sheets><definedNames>' + pa + '</definedNames>', 1)
wb = re.sub(r'activeTab="\d+"', f'activeTab="{names.index(list(want)[0])}"', wb)
rels = zi.read('xl/_rels/workbook.xml.rels').decode()
paths = {}
for n, rid in re.findall(r'<sheet [^>]*?name="([^"]+)"[^>]*r:id="([^"]+)"', zi.read('xl/workbook.xml').decode()):
    paths['xl/' + re.search(r'Target="([^"]+)"', re.search(r'<Relationship [^>]*Id="%s"[^>]*>' % rid, rels).group(0)).group(1).lstrip('/').replace('xl/','',1).replace('/xl/', '')] = n
def fit(x):
    x = re.sub(r'<pageSetup[^>]*/>', '', x)
    x = re.sub(r'<pageSetUpPr[^>]*/>', '', x)
    x = x.replace('<sheetPr>', '<sheetPr><pageSetUpPr fitToPage="1"/>', 1) if '<sheetPr>' in x else (re.sub(r'<sheetPr([^>]*)/>', r'<sheetPr\1><pageSetUpPr fitToPage="1"/></sheetPr>', x, count=1) if re.search(r'<sheetPr[^>]*/>', x) else re.sub(r'(<sheetPr[^>]*>)', r'\1<pageSetUpPr fitToPage="1"/>', x, count=1))
    if '<sheetPr' not in x: x = x.replace('<dimension', '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension', 1)
    return re.sub(r'(<pageMargins[^>]*/>)', r'\1<pageSetup orientation="landscape" fitToWidth="1" fitToHeight="1"/>', x, count=1)
for it in zi.infolist():
    b = zi.read(it.filename)
    if it.filename == 'xl/workbook.xml': b = wb.encode()
    elif paths.get(it.filename) in want: b = fit(b.decode()).encode()
    zo.writestr(it, b)
zo.close()
SK = '/root/.claude/skills/synced/252e82da-7fb5-47d2-ba85-5be0b3b8621d_f7f363da-fda2-4175-b100-38c64b455d50/xlsx/scripts/office/soffice.py'
subprocess.run(['python3', SK, '--headless', '--convert-to', 'pdf', '--outdir', out, tmp], capture_output=True, timeout=400)
subprocess.run(['pdftoppm', '-r', '110', '-png', os.path.join(out, 'v.pdf'), os.path.join(out, 'p')])
print(sorted(f for f in os.listdir(out) if f.endswith('.png')))
