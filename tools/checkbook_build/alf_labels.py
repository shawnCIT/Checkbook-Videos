import sys, os, re, zipfile, tempfile, html, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5'); from xmlh import set_s
import openpyxl
F, MODE = sys.argv[1:3]
Q = openpyxl.load_workbook(F)['Questions']
REN = {'Share of the rain that soaks in (%)': 'Effective rainfall: share of the rain that soaks in (%)',
 '      If not full: your number': '      If not full, enter your number',
 '      Drip or microsprinkler: share of the field wetted (%)': '      Drip or microsprinkler: area wetted by irrigation (%)',
 'Flow rate unit': 'Flow rate unit (if a flow rate is given above)',
 'Root depth to manage (inches)': 'Root depth to manage irrigation (inches)',
 'Irrigate when this share of the soil water is used (%)': 'Management Allowed Depletion (MAD), %',
 'Irrigation efficiency (%)': 'Irrigation application efficiency (%)',
 '6. For advisors (optional) – blank = crop library value': '6. For growers & advisors (optional) – blank = crop library value'}
d = tempfile.mkdtemp(); zipfile.ZipFile(F).extractall(d); P = lambda p: os.path.join(d, p)
wb = open(P('xl/workbook.xml')).read(); rels = open(P('xl/_rels/workbook.xml.rels')).read()
rid = re.search(r'<sheet [^>]*name="Questions"[^>]*r:id="([^"]+)"', wb).group(1); p = P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', ''))
x = open(p, encoding='utf8').read(); n = 0
for r in range(1, Q.max_row + 1):
    v = Q.cell(r, 1).value
    if v in REN: x = set_s(x, f'A{r}', REN[v]); n += 1
if MODE == 'grower':
    x = set_s(x, 'A1', 'Questions – set up your alfalfa fields')
    x = set_s(x, 'A2', 'Answer in the yellow cells. Leave a cell blank to use the typical value shown in grey.')
open(p, 'w', encoding='utf8').write(x)
with zipfile.ZipFile(F + '.tmp', 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, fs in os.walk(d):
        for fn in fs: o.write(os.path.join(root, fn), os.path.relpath(os.path.join(root, fn), d))
os.replace(F + '.tmp', F); print(F, 'renamed', n)
