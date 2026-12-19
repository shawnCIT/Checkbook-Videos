"""stamp.py IN OUT : note the crop-data versions on the Crops tab (cell A2) of a Checkbook."""
import sys, re, os, zipfile, tempfile, html, json
SRC, OUT = sys.argv[1:3]
C = json.load(open('crops_california.json')); I = json.load(open('irrigation_systems.json')); S = json.load(open('soil_textures.json'))
def us(d): y, m, dd = d.split('-'); return f'{m}/{dd}/{y}'
STAMP = (f' Source: crop-data (github.com/shawnCIT/crop-data) – crop table v{C["version"]} ({us(C["date"])}), '
         f'irrigation systems v{I["version"]} and soil textures v{S["version"]} ({us(S["date"])}).')
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d); P = lambda p: os.path.join(d, p)
rd = lambda p: open(P(p), encoding='utf8').read()
wb, rels = rd('xl/workbook.xml'), rd('xl/_rels/workbook.xml.rels')
rid = re.search(r'<sheet [^>]*name="Crops"[^>]*r:id="([^"]+)"', wb).group(1)
sp = 'xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', '')
x = rd(sp)
m = re.search(r'<c r="A2"(?=[ />])([^>]*?)(?:/>|>([\s\S]*?)</c>)', x); assert m
attrs, body = m.group(1), m.group(2) or ''
if 't="s"' in attrs:
    ss = rd('xl/sharedStrings.xml'); items = re.findall(r'<si>([\s\S]*?)</si>', ss)
    old = html.unescape(''.join(re.findall(r'<t[^>]*>([^<]*)</t>', items[int(re.search(r'<v>(\d+)</v>', body).group(1))])))
else:
    old = html.unescape(''.join(re.findall(r'<t[^>]*>([^<]*)</t>', body)))
old = re.sub(r' Source: crop-data .*$', '', old)
sty = re.search(r'\ss="(\d+)"', attrs)
new = f'<c r="A2"{" s=" + chr(34) + sty.group(1) + chr(34) if sty else ""} t="inlineStr"><is><t xml:space="preserve">{html.escape(old + STAMP, quote=False)}</t></is></c>'
x = x[:m.start()] + new + x[m.end():]
open(P(sp), 'w', encoding='utf8').write(x)
if os.path.exists(OUT): os.remove(OUT)
with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as z:
    for nm in sorted((os.path.relpath(os.path.join(a, f), d) for a, _, fs in os.walk(d) for f in fs), key=lambda x: (x != '[Content_Types].xml', x)):
        z.write(P(nm), nm)
print('stamped', OUT, '|', (old + STAMP)[-150:])
