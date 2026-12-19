import sys, re, os, zipfile, tempfile, openpyxl, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5')
from xmlh import set_f, set_s, fget
SRC = sys.argv[1]
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d)
P = lambda p: os.path.join(d, p); rd = lambda p: open(P(p), encoding='utf8').read()
def wr(p, s): open(P(p), 'w', encoding='utf8').write(s)
wbx, rels = rd('xl/workbook.xml'), rd('xl/_rels/workbook.xml.rels')
def spath(name):
    rid = re.search(r'<sheet [^>]*name="%s"[^>]*r:id="([^"]+)"' % re.escape(name), wbx).group(1)
    return 'xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', '')
WB = openpyxl.load_workbook(SRC); ql = WB['QLists']
p = spath('QLists'); x = rd(p)
for X in 'CDEFG':
    assert fget(ql, f'{X}217') == f'IF({X}216=2,1,0)', fget(ql, f'{X}217')
    x = set_f(x, f'{X}217', f'IF({X}216=1,0,1)')
assert ql['C54'].value.startswith('Target amount') and ql['C55'].value == 'Refill the root zone to field capacity'
x = set_s(x, 'C54', 'Target amount – put back the target depletion (TAW × MAD)')
x = set_s(x, 'C55', 'Refill the root zone to field capacity')
old = ql['B451'].value; assert old.startswith('Blank = the target amount')
NEW = ("Blank = refill the root zone to field capacity, as the farmer copy advises: each irrigation puts back the depletion of that morning + that day's expected crop water use "
       "(Ks × Kc × the average ETo of the last 7 days). Target amount: each irrigation puts back the target depletion (TAW × MAD), net.")
x = set_s(x, 'B451', NEW); wr(p, x)
q = WB['Questions']; p = spath('Questions'); x = rd(p)
if q['B38'].value == old: x = set_s(x, 'B38', NEW)
wr(p, x)
ss = rd('xl/sharedStrings.xml') if os.path.exists(P('xl/sharedStrings.xml')) else None
# validation list text: the data validation points to QLists C54:C55 (texts changed above)
for nm in ('xl/calcChain.xml',):
    if os.path.exists(P(nm)):
        os.remove(P(nm))
        wr('[Content_Types].xml', re.sub(r'<Override PartName="/xl/calcChain.xml"[^>]*/>', '', rd('[Content_Types].xml')))
        wr('xl/_rels/workbook.xml.rels', re.sub(r'<Relationship [^>]*calcChain[^>]*/>', '', rd('xl/_rels/workbook.xml.rels')))
os.remove(SRC)
with zipfile.ZipFile(SRC, 'w', zipfile.ZIP_DEFLATED) as z:
    for nm in sorted((os.path.relpath(os.path.join(a, f), d) for a, _, fs in os.walk(d) for f in fs), key=lambda q: (q != '[Content_Types].xml', q)):
        z.write(P(nm), nm)
print('alfalfa default amount -> refill; B38 updated:', q['B38'].value == old)
