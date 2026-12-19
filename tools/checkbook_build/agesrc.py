import sys, os, re, zipfile, html
SRC = sys.argv[1]
H = "UC ANR WETA handbook Irrigation and Nutrient Management of Young Orchards (ed. A. Mohamed, 2024–25)"
TX = [("(UCCE Merced, Irrigation and Nutrient Management of Young Orchards, ch. 4)", f"({H}, ch. 4 Zuber, Table 11; the handbook gives no maturity year – 100% from the 5th leaf is this sheet's assumption)"),
 ("(UCCE Merced, Irrigation and Nutrient Management of Young Orchards, ch. 5; Sanden)", f"({H}, ch. 5 Oker, Tables 13–14; multipliers of mature peak ET)"),
 ("(UCCE, Water and Nutrient Management in Non-Bearing Walnuts; Fulton)", f"({H}, ch. 3 Mohamed, Table 8; UCCE Fulton)"),
 ("Shade table (same source): 20% shade = 41%, 40% = 67%, 60% = 92%, 70% = 100% (about 2 × shade).", "Shade table (same handbook, Table 9): 20% shade = 41%, 30% = 54%, 40% = 67%, 50% = 79%, 60% = 92%, 70% = 100% (about 2 × shade)."),
 ("(UCCE Merced young-orchard handbook, ch. 6; UC Drought Management)", f"({H}, ch. 6 Marino: Kr = 2 × fc when canopy cover is under 60%; UC Drought Management)"),
 ("(UCCE Merced young-orchard handbook, ch. 7)", f"({H}, ch. 7 Hillyer & Ashkan)"),
 ("general UC young-orchard values (walnut table, UCCE: 1st leaf 30%, 2nd 50%, 3rd 85%, 4th 100%)", f"general UC young-orchard values (walnut table, {H}, ch. 3: 1st leaf 30%, 2nd 50%, 3rd 85%, 4th 100%)")]
HIT = [0] * len(TX)
def fix(t):
    for i, (o, n) in enumerate(TX):
        if o in t: t = t.replace(o, n); HIT[i] += 1
    return t
z = zipfile.ZipFile(SRC); tmp = SRC + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zo:
    for it in z.infolist():
        b = z.read(it.filename)
        if it.filename.startswith('xl/worksheets/sheet') or it.filename == 'xl/sharedStrings.xml':
            b = re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)', lambda m: m.group(1) + html.escape(fix(html.unescape(m.group(2))), quote=False) + m.group(3), b.decode('utf8')).encode('utf8')
        zo.writestr(it, b)
os.replace(tmp, SRC); print(os.path.basename(SRC)[10:40], HIT)
