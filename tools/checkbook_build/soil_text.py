import sys, os, re, zipfile, tempfile, html, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5'); from xmlh import set_s
import openpyxl
F, CROP = sys.argv[1:3]   # CROP = tree | veg
NEWD = {'Sand': "Very gritty; won't hold together in a ball.",
 'Loamy sand': "Very gritty; forms a weak ball but no ribbon.",
 'Sandy loam': "Very gritty; weak ribbon under 1 inch.",
 'Loam': "Neither gritty nor smooth; weak ribbon under 1 inch.",
 'Silt loam': "Very smooth (floury); weak ribbon under 1 inch.",
 'Silt': "Very smooth (floury), not sticky; rare – check the soil map.",
 'Sandy clay loam': "Very gritty; medium ribbon 1–2 inches.",
 'Clay loam': "Neither gritty nor smooth; medium ribbon 1–2 inches.",
 'Silty clay loam': "Very smooth; medium ribbon 1–2 inches.",
 'Sandy clay': "Very gritty; strong ribbon over 2 inches.",
 'Silty clay': "Very smooth; strong ribbon over 2 inches.",
 'Clay': "Neither gritty nor smooth; sticky; strong ribbon over 2 inches."}
place = 'orchard or vineyard' if CROP == 'tree' else 'field'
HELP_Q = f"Check the MAGSA soil map for the soil types in your {place} first. To check by feel: wet a handful of soil until it feels like putty and squeeze it – does it hold a ball? Push it out between your thumb and finger to make a ribbon and note how long it gets before it breaks. Then rub a very wet pinch in your palm: very gritty, very smooth, or neither?"
HELP_QL = "Check the MAGSA soil map first. To check by feel: wet a handful of soil until it feels like putty and squeeze it – does it hold a ball? Push it out between your thumb and finger to make a ribbon and note how long it gets before it breaks. Then rub a very wet pinch in your palm: very gritty, very smooth, or neither? Not sure? Try the free UC Davis SoilWeb app."
W = openpyxl.load_workbook(F); ql = W['QLists']; q = W['Questions']
rows = {ql[f'J{r}'].value: r for r in range(60, 141) if ql[f'J{r}'].value in NEWD and ql[f'M{r}'].value}
assert len(rows) == 12, rows
LAB = {f"{k} – {ql[f'M{r}'].value}": f"{k} – {NEWD[k]}" for k, r in rows.items()}
hr = [r for r in range(1, 40) if q.cell(r, 1).value == 'What is your soil like?'][0]
d = tempfile.mkdtemp(); zipfile.ZipFile(F).extractall(d); P = lambda p: os.path.join(d, p)
wb = open(P('xl/workbook.xml')).read(); rels = open(P('xl/_rels/workbook.xml.rels')).read()
SH = {html.unescape(m.group(1)): P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % m.group(2), rels).group(1).replace('/xl/', '')) for m in re.finditer(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb)}
x = open(SH['QLists'], encoding='utf8').read()
for k, r in rows.items(): x = set_s(x, f'M{r}', NEWD[k])
x = set_s(x, 'B338', HELP_QL); open(SH['QLists'], 'w', encoding='utf8').write(x)
x = open(SH['Questions'], encoding='utf8').read(); x = set_s(x, f'B{hr}', HELP_Q); open(SH['Questions'], 'w', encoding='utf8').write(x)
n = 0   # stored answers anywhere (exact full-label text nodes)
for root, _, fs in os.walk(d):
    for fn in fs:
        if fn.endswith('.xml') and ('worksheets' in root or fn == 'sharedStrings.xml'):
            p = os.path.join(root, fn); s = open(p, encoding='utf8').read()
            def rep(m):
                global n
                t = html.unescape(m.group(2))
                if t in LAB: n += 1; return m.group(1) + html.escape(LAB[t], quote=False) + m.group(3)
                return m.group(0)
            s2 = re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)', rep, s)
            if s2 != s: open(p, 'w', encoding='utf8').write(s2)
with zipfile.ZipFile(F + '.tmp', 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, fs in os.walk(d):
        for fn in fs: o.write(os.path.join(root, fn), os.path.relpath(os.path.join(root, fn), d))
os.replace(F + '.tmp', F); print(F[-60:], 'answers updated:', n)
