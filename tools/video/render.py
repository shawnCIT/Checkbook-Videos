# Render one sheet region of a workbook to PNG via LibreOffice (draft screenshots)
import sys, os, re, zipfile, tempfile, html, subprocess, shutil
from PIL import Image, ImageChops
SRC, SHEET, RNG, OUT = sys.argv[1:5]; HIDE = sys.argv[5] if len(sys.argv) > 5 else ''   # e.g. "5-180"
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d); P = lambda p: os.path.join(d, p)
wb = open(P('xl/workbook.xml'), encoding='utf8').read(); rels = open(P('xl/_rels/workbook.xml.rels'), encoding='utf8').read()
tags = re.findall(r'<sheet [^>]*/>', wb); names = [html.unescape(re.search(r'name="([^"]+)"', t).group(1)) for t in tags]; idx = names.index(SHEET)
wb = re.sub(r'<workbookProtection[^>]*/>', '', wb)
def vis(m):
    t = re.sub(r'\sstate="\w+"', '', m.group(0)); return t if f'name="{html.escape(SHEET, quote=True)}"' in t or f'name="{SHEET}"' in t else t.replace('<sheet ', '<sheet state="hidden" ', 1)
wb = re.sub(r'<sheet [^>]*/>', vis, wb)
wb = re.sub(r'<definedName name="_xlnm.Print_Area"[^>]*>[^<]*</definedName>', '', wb)
q = "'" + SHEET.replace("'", "''") + "'" if ' ' in SHEET else SHEET
c1, r1, c2, r2 = re.fullmatch(r'([A-Z]+)(\d+):([A-Z]+)(\d+)', RNG).groups()
pa = f'<definedName name="_xlnm.Print_Area" localSheetId="{idx}">{q}!${c1}${r1}:${c2}${r2}</definedName>'
wb = wb.replace('<definedNames>', '<definedNames>' + pa, 1) if '<definedNames>' in wb else wb.replace('</sheets>', '</sheets><definedNames>' + pa + '</definedNames>', 1)
wb = re.sub(r'activeTab="\d+"', f'activeTab="{idx}"', wb); wb = re.sub(r'firstSheet="\d+"', f'firstSheet="{idx}"', wb)
open(P('xl/workbook.xml'), 'w', encoding='utf8').write(wb)
rid = re.search(r'<sheet [^>]*name="%s"[^>]*r:id="([^"]+)"' % re.escape(html.escape(SHEET, quote=True)), wb) or re.search(r'<sheet [^>]*name="%s"[^>]*r:id="([^"]+)"' % re.escape(SHEET), wb)
sp = P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid.group(1), rels).group(1).replace('/xl/', ''))
x = open(sp, encoding='utf8').read()
x = re.sub(r'<sheetProtection[^>]*/>', '', x)
if HIDE:
    a, b = [int(v) for v in HIDE.split('-')]
    def hid(m):
        r = int(m.group(1)); t = m.group(0)
        return t.replace('<row ', '<row hidden="1" ', 1) if a <= r <= b and 'hidden=' not in t else t
    x = re.sub(r'<row r="(\d+)"[^>]*>', hid, x)
x = re.sub(r'<pageSetup[^>]*/>', '', x)
x = re.sub(r'<rowBreaks.*?</rowBreaks>|<colBreaks.*?</colBreaks>', '', x, flags=re.S)
x = re.sub(r'<headerFooter.*?</headerFooter>|<headerFooter[^>]*/>', '', x, flags=re.S)
ps = '<pageSetup orientation="landscape" fitToWidth="1" fitToHeight="0"/>'
if '<pageMargins' in x: x = re.sub(r'(<pageMargins[^>]*/>)', r'\1' + ps, x, 1)
else: x = x.replace('</sheetData>', '</sheetData><pageMargins left="0.2" right="0.2" top="0.2" bottom="0.2" header="0" footer="0"/>' + ps, 1)
if '<sheetPr' in x:
    if 'fitToPage' not in x: x = re.sub(r'<sheetPr([^>]*)/>', r'<sheetPr\1><pageSetUpPr fitToPage="1"/></sheetPr>', x, 1) if re.search(r'<sheetPr[^>]*/>', x) else re.sub(r'(<sheetPr[^>]*>)', r'\1<pageSetUpPr fitToPage="1"/>', x, 1)
else: x = x.replace('<dimension', '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension', 1)
open(sp, 'w', encoding='utf8').write(x)
tmpd = tempfile.mkdtemp(); xl = os.path.join(tmpd, 'r.xlsx')
with zipfile.ZipFile(xl, 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, fs in os.walk(d):
        for fn in fs: o.write(os.path.join(root, fn), os.path.relpath(os.path.join(root, fn), d))
subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', tmpd, xl], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=240)
subprocess.run(['pdftoppm', '-r', '110', '-png', '-f', '1', '-l', '1', os.path.join(tmpd, 'r.pdf'), os.path.join(tmpd, 'p')], check=True)
png = [f for f in os.listdir(tmpd) if f.startswith('p') and f.endswith('.png')][0]
im = Image.open(os.path.join(tmpd, png)).convert('RGB'); bg = Image.new('RGB', im.size, (255, 255, 255))
bbox = ImageChops.difference(im, bg).getbbox()
if bbox: im = im.crop((max(0, bbox[0]-12), max(0, bbox[1]-12), min(im.width, bbox[2]+12), min(im.height, bbox[3]+12)))
im.save(OUT); print(OUT, im.size)
shutil.rmtree(d); shutil.rmtree(tmpd)
