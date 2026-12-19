import sys, os, re, zipfile, tempfile, html, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5'); from xmlh import set_f, set_s, style_at
import openpyxl
SRC, OUT = sys.argv[1:3]
wbo = openpyxl.load_workbook(SRC); w = wbo['Water Balance']; s = wbo['Summary']
idx = re.search(r',(\$[A-Z]+\$3)\)\)', str(w['C4'].value)).group(1)
# season window used by Summary's "ETc act this season"
hdr_row = [r for r in range(20, 70) if any(str(c.value).startswith('ETc act this season') for c in s[r])][0]
col = [c.column_letter for c in s[hdr_row] if str(c.value).startswith('ETc act this season')][0]
f = s[f'{col}{hdr_row + 1}'].value
start = re.search(r">=\"&'Field Data'!\$C\$(\d+)", f).group(1); end = re.search(r"MIN\('Field Data'!\$C\$(\d+),\$C\$2\)", f).group(1)
assert w['G12'].value == 'ETc (in)' and w['A12'].value == 'Date' and w['L6'].value == 'ETc act (in)' and w['P6'].value is None
last = max(r for r in range(13, 400) if w.cell(r, 1).value not in (None, ''))
form = (f'IF(O6="","",SUMIFS($G$13:$G${last},$A$13:$A${last},">="&INDEX(\'Field Data\'!$C${start}:$G${start},{idx}),'
        f'$A$13:$A${last},"<="&MIN(INDEX(\'Field Data\'!$C${end}:$G${end},{idx}),Summary!$C$2)))')
d = tempfile.mkdtemp(); z = zipfile.ZipFile(SRC); z.extractall(d); P = lambda p: os.path.join(d, p)
wbx = open(P('xl/workbook.xml'), encoding='utf8').read(); rels = open(P('xl/_rels/workbook.xml.rels'), encoding='utf8').read()
rid = re.search(r'<sheet [^>]*name="Water Balance"[^>]*r:id="([^"]+)"', wbx).group(1)
sp = P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', ''))
x = open(sp, encoding='utf8').read()
if '<mergeCell ref="P6:S6"/>' in x: x = x.replace('<mergeCell ref="P6:S6"/>', '<mergeCell ref="P6:R6"/>')
else:
    x = x.replace('</mergeCells>', '<mergeCell ref="P6:R6"/></mergeCells>'); x = re.sub(r'<mergeCells count="(\d+)"', lambda m: f'<mergeCells count="{int(m.group(1))+1}"', x)
x = set_s(x, 'P6', 'ETc, well-watered (in)', style=style_at(x, 'P5'))
for c in 'QR': x = set_s(x, f'{c}6', '', style=style_at(x, f'{c}5')) if False else x
x = set_f(x, 'S6', form, style=style_at(x, 'S5'))
open(sp, 'w', encoding='utf8').write(x)
tmp = OUT + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
    for it in z.infolist(): o.write(P(it.filename), it.filename)
os.replace(tmp, OUT); print(os.path.basename(SRC)[10:50], idx, start, end, last)
