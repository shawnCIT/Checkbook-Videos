import sys, os, re, zipfile, html
SRC = sys.argv[1]
O = "If a block differs in another way (a cover crop, a different spacing or trellis), enter your own Kc values or your own adjustment (row 64) for that block in section 3."
N = ("The canopy / age adjustment (share of mature water use) is taken from the first of these that is filled in: "
     "1) your own % of mature Kc (Questions tab; Field Data row 64) – it overrides everything; "
     "2) the ground shaded at midday: the crop's shade multiplier (Crops tab, column P: 2 for orchards, the UC 2 : 1 rule; 1.7 ÷ peak Kc for grapes, Williams & Ayars) × the share shaded, up to 100%; "
     "3) the leaf year: the crop's % of mature water use for that year (Crops tab, columns R–Y); "
     "4) otherwise – a mature block, or a leaf year at or past the crop's 'Mature from' year (column Q) – 100%. "
     "The root depth limit always follows the leaf year (columns Z–AG), even when shade or your own % is used. "
     "If a block differs in another way (a cover crop, a different spacing or trellis), enter your own Kc values or your own adjustment for that block in section 3.")
H = [0]
def fix(t):
    if O in t: H[0] += 1; return t.replace(O, N)
    return t
z = zipfile.ZipFile(SRC); tmp = SRC + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zo:
    for it in z.infolist():
        b = z.read(it.filename)
        if it.filename.startswith('xl/worksheets/sheet') or it.filename == 'xl/sharedStrings.xml':
            b = re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)', lambda m: m.group(1) + html.escape(fix(html.unescape(m.group(2))), quote=False) + m.group(3), b.decode('utf8')).encode('utf8')
        zo.writestr(it, b)
os.replace(tmp, SRC); print(os.path.basename(SRC)[10:45], H)
