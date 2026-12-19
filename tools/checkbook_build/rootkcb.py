import sys, os, re, zipfile, tempfile, html
SRC, OUT = sys.argv[1:3]
d = tempfile.mkdtemp(); z = zipfile.ZipFile(SRC); z.extractall(d); P = lambda p: os.path.join(d, p)
wbx = open(P('xl/workbook.xml'), encoding='utf8').read(); rels = open(P('xl/_rels/workbook.xml.rels'), encoding='utf8').read()
rid = re.search(r'<sheet [^>]*name="Daily Calc"[^>]*r:id="([^"]+)"', wbx).group(1)
sp = P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', ''))
x = open(sp, encoding='utf8').read(); n = [0]
def rep(m):
    t = html.unescape(m.group(2))
    if "$102-'Field Data'!" not in t or 'NOT(' not in t: return m.group(0)
    t2 = re.sub(r"'Field Data'!\$([A-G])\$84", r"'Field Data'!$\1$85", t)
    if t2 != t: n[0] += 1
    return '<f%s>%s</f>' % (m.group(1), html.escape(t2, quote=False))
x = re.sub(r'<f([^>]*)>([^<]*)</f>', rep, x)
open(sp, 'w', encoding='utf8').write(x)
# texts
TX = [("Annual crops: root depth at planting (typically 6 in).", "Annual crops: root depth at planting (typically 6 in); it stays there until the end of the initial stage (FAO-56)."),]
H = [0]
def fix(t):
    for o, nw in TX:
        if o in t: t = t.replace(o, nw); H[0] += 1
    return t
for nm in os.listdir(P('xl/worksheets')):
    if nm.endswith('.xml'):
        p = P('xl/worksheets/' + nm); s = open(p, encoding='utf8').read()
        s2 = re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)', lambda m: m.group(1) + html.escape(fix(html.unescape(m.group(2))), quote=False) + m.group(3), s)
        if s2 != s: open(p, 'w', encoding='utf8').write(s2)
tmp = OUT + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
    for it in z.infolist(): o.write(P(it.filename), it.filename)
os.replace(tmp, OUT); print(os.path.basename(SRC)[10:50], 'root formulas changed', n[0], 'texts', H[0])
