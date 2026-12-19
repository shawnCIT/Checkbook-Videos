import sys, os, re, zipfile, tempfile, html
F = sys.argv[1]; d = tempfile.mkdtemp(); zipfile.ZipFile(F).extractall(d); n = [0]
SP = [('fecha typical', 'fecha usual'), ('fin typical', 'fin usual'), ('número typical', 'número usual'), ('valor typical', 'valor usual'), ('riego typical', 'riego usual'), ('Your typical irrigation', 'Your standard irrigation')]
def fx(t):
    for a, b in SP:
        if a in t: t = t.replace(a, b); n[0] += 1
    return t
for root, _, fs in os.walk(d):
    for fn in fs:
        if fn.endswith('.xml') and ('worksheets' in root or fn == 'sharedStrings.xml'):
            p = os.path.join(root, fn); s = open(p, encoding='utf8').read()
            s2 = re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)', lambda m: m.group(1) + fx(m.group(2)) + m.group(3), s)
            s2 = re.sub(r'(<f[^>]*>)([^<]*)(</f>)', lambda m: m.group(1) + fx(m.group(2)) + m.group(3), s2)
            if s2 != s: open(p, 'w', encoding='utf8').write(s2)
with zipfile.ZipFile(F + '.tmp', 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, fs in os.walk(d):
        for fn in fs: o.write(os.path.join(root, fn), os.path.relpath(os.path.join(root, fn), d))
os.replace(F + '.tmp', F); print(F[-50:], n[0])
