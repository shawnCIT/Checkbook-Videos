import sys, os, re, zipfile, tempfile, html
F = sys.argv[1]; d = tempfile.mkdtemp(); zipfile.ZipFile(F).extractall(d); n = [0]
SP = [('Fixed amount (recommended)', 'Fixed amount (default)'), ('fixed amount (recommended)', 'fixed amount (default)'),
      ('Measured values in vol %, from a lab or the field. Enter both; they replace the soil choice. The wilting point must be smaller than field capacity.', 'Measured values in vol %, from a lab or the field. Enter both; they replace the soil choice.'),
      ("It changes from one irrigation to the next; the Summary shows it each day (Net to apply).", "It changes from one irrigation to the next; the Summary shows it each day (Net to apply). Useful for drip, microsprinklers and pivots, after a delayed irrigation, or when you check the soil with moisture sensors.")]
def fx(t):
    for a, b in SP:
        a_e, b_e = html.escape(a, quote=False), html.escape(b, quote=False)
        if a_e in t: t = t.replace(a_e, b_e); n[0] += 1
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
