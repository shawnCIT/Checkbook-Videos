import sys, os, re, zipfile, tempfile, html
SRC = sys.argv[1]
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d)
SUB = [
 ("type it on the Questions tab (advisors' section, \"Days with no irrigation before harvest\").", "type it in section 5 of the Questions tab (\"Days with no irrigation before harvest\")."),
 ("Stress begins (FAO RAW = TAW × p) is where Ks starts to fall below 1 and the crop uses less than full ETc. Ks and RAW do not decide when to irrigate – Target MAD does.",
  "Stress begins when the root-zone depletion passes the readily available water (FAO RAW = TAW × p, where p is the crop-specific depletion threshold). Under water stress the water stress coefficient (Ks) falls below 1 and the crop uses less than full ETc. RAW does not decide when to irrigate – Target MAD does."),
 ("ETc (crop ET under standard conditions – an unstressed, well-watered crop) = Kc × ETo; ETc act (actual crop ET, ETa) = Ks × Kc × ETo, the water use after any water stress (ASCE-EWRI terms).",
  "ETc (crop ET under standard conditions: an unstressed, well-watered crop) = Kc × ETo; ETa (actual crop ET, shown as ETc act in the tables) = Ks × Kc × ETo, the water use after any water stress."),
 ("(the date used on Field Data) to the latest weather date, and stop at", "(the planting date used for the field) to the latest weather date; they stop at"),
 ("END of that day;  if you read", "END of that day; if you read"), ("previous day's date.  Average", "previous day's date. Average"),
]
H = [0] * len(SUB)
def fix(t):
    for i, (o, n) in enumerate(SUB):
        if o in t: t = t.replace(o, n); H[i] += 1
    return t
for root, _, files in os.walk(d):
    for fn in files:
        if fn.endswith('.xml') and ('worksheets' in root or fn == 'sharedStrings.xml'):
            p = os.path.join(root, fn); s = open(p, encoding='utf8').read()
            s2 = re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)', lambda m: m.group(1) + html.escape(fix(html.unescape(m.group(2))), quote=False) + m.group(3), s)
            if s2 != s: open(p, 'w', encoding='utf8').write(s2)
tmp = SRC + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, files in os.walk(d):
        for fn in files:
            full = os.path.join(root, fn); o.write(full, os.path.relpath(full, d))
os.replace(tmp, SRC); print(SRC[-50:], H)
