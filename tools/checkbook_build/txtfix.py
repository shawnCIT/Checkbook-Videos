import sys, re, os, zipfile, tempfile, html
SRC, OUT = sys.argv[1:3]; ML = 'Multilingual' in SRC
TX = [
 ("the crop is under water stress when the depletion after the morning's water is above the FAO RAW stress threshold (orange line).",
  "the crop is under water stress when the depletion this morning (carried from yesterday, before the day's rain and irrigation) is above the FAO RAW stress threshold (orange line); the water from an irrigation relieves stress from the next day on."),
 ("; Ks uses the depletion after the morning's rain and irrigation.", "; Ks uses the depletion this morning, before the day's rain and irrigation (see section 11)."),
 ("FAO-56 (2025) eq. 8.6 (Ks) and 8.7 (daily balance), with rain and irrigation applied early in the day and deep percolation as in FAO-56 (2025) Example 8.3.",
  "FAO-56 (2025) eq. 8.6 (Ks), 8.7 (daily balance) and 8.15 (deep percolation after the day's ET), as in pyfao56; Ks from the depletion carried from yesterday, before the day's rain and irrigation."),
 ("el cultivo tiene estrés hídrico cuando el agotamiento, después del agua de la mañana, pasa el umbral de estrés FAO RAW (línea naranja).",
  "el cultivo tiene estrés hídrico cuando el agotamiento de la mañana (el que viene de ayer, antes de la lluvia y el riego del día) pasa el umbral de estrés FAO RAW (línea naranja); el agua de un riego quita el estrés a partir del día siguiente."),
 ("ਜਦੋਂ ਕਮੀ FAO RAW ਹੱਦ (ਸੰਤਰੀ ਲਾਈਨ) ਤੋਂ ਉੱਪਰ ਹੋਵੇ ਤਾਂ ਫ਼ਸਲ ਨੂੰ ਪਾਣੀ ਦੀ ਤੰਗੀ ਹੁੰਦੀ ਹੈ।",
  "ਜਦੋਂ ਸਵੇਰ ਦੀ ਕਮੀ (ਕੱਲ੍ਹ ਤੋਂ ਆਈ, ਦਿਨ ਦੇ ਮੀਂਹ ਅਤੇ ਪਾਣੀ ਤੋਂ ਪਹਿਲਾਂ) FAO RAW ਹੱਦ (ਸੰਤਰੀ ਲਾਈਨ) ਤੋਂ ਉੱਪਰ ਹੋਵੇ ਤਾਂ ਫ਼ਸਲ ਨੂੰ ਪਾਣੀ ਦੀ ਤੰਗੀ ਹੁੰਦੀ ਹੈ; ਲਾਇਆ ਪਾਣੀ ਅਗਲੇ ਦਿਨ ਤੋਂ ਤੰਗੀ ਘਟਾਉਂਦਾ ਹੈ।"),
]
HIT = [0] * len(TX)
def fix(t):
    for i, (o, n) in enumerate(TX):
        if o in t: t = t.replace(o, n); HIT[i] += 1
    return t
d = tempfile.mkdtemp(); z = zipfile.ZipFile(SRC); z.extractall(d)
for nm in z.namelist():
    if not (nm == 'xl/sharedStrings.xml' or nm.startswith('xl/worksheets/sheet')): continue
    p = os.path.join(d, nm); s = open(p, encoding='utf8').read()
    s2 = re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)', lambda m: m.group(1) + html.escape(fix(html.unescape(m.group(2))), quote=False) + m.group(3), s)
    if s2 != s: open(p, 'w', encoding='utf8').write(s2)
need = [0, 1, 2] + ([3, 4] if ML else [])
assert all(HIT[i] for i in need), (SRC, HIT)
if os.path.exists(OUT): os.remove(OUT)
with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as o:
    for nm in z.namelist(): o.write(os.path.join(d, nm), nm)
print(os.path.basename(SRC), HIT)
