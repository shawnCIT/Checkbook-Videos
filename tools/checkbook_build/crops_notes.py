import sys, os, re, zipfile, tempfile, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5'); from xmlh import set_s
import openpyxl
SRC, OUT = sys.argv[1:3]
c = openpyxl.load_workbook(SRC)['Crops']
FD = ("on the Field Data tab", "on the Questions tab")
SUB = {
 'O5': [("Root depth 5 ft and MAD 50%: UC Drought Management ET scheduling example for almonds.",
         "Root depth 48 in and MAD 40% (= p): this project's values (the UC Drought Management ET scheduling example for almonds uses 5 ft and MAD 50%)."),
        ("p: FAO-56 (2025) Table 8.3: 45% (MAD 50% from UC is kept, slightly above p).",
         "p 40%: this project's value (FAO-56 (2025) Table 8.3 gives 45%); MAD is set equal to p.")],
 'O6': [("Root depth 5–6 ft and allowable depletion 50%: UCCE Kern/Fresno (Doll; Culumber).",
         "Root depth 48 in and MAD 40% (= p): this project's values (UCCE Kern/Fresno – Doll; Culumber – give a root depth of 5–6 ft and allowable depletion of 50%)."),
        ("p: FAO-56 (2025) Table 8.3: 40% (MAD 50% from UCCE is kept, above p).",
         "p: FAO-56 (2025) Table 8.3: 40%; MAD is set equal to p.")],
 'O7': [("Most roots in the top 6 ft (3–10 ft by soil); allowable depletion about 50% (Beede & Fulton).",
         "Root depth 48 in: this project's value (Beede & Fulton: most roots in the top 6 ft, 3–10 ft by soil); allowable depletion about 50% (Beede & Fulton).")],
 'O9': [("p: FAO-56 (2025) Table 8.3: 40% (table grapes – raisin grapes are not listed). MAD 50% (UC) is kept, above p.",
         "p 50%: this project's value (FAO-56 (2025) Table 8.3 gives 40% for table grapes – raisin grapes are not listed). MAD 50% (UC), equal to p.")],
 'O10': [("p: FAO-56 (2025) Table 8.3: 40% for table grapes. MAD 50% (UC) is kept, above p.",
          "p 50%: this project's value (FAO-56 (2025) Table 8.3 gives 40% for table grapes). MAD 50% (UC), equal to p.")],
 'O18': [("p 45%: FAO-56 (2025) Table 8.3.", "p 50%: this project's value (FAO-56 (2025) Table 8.3 gives 45%).")],
 'O19': [("p: FAO-56 (2025) Table 8.3: 45% for citrus (MAD 50% from UC is kept, above p).",
          "p 50%: this project's value (FAO-56 (2025) Table 8.3 gives 45% for citrus); MAD 50% (UC), equal to p.")],
}
NEW = {}
for r in range(5, 20):
    for col in ('O', 'AH'):
        ref = f'{col}{r}'; t = c[ref].value
        if not isinstance(t, str): continue
        t2 = t
        for o, n in SUB.get(ref, []):
            assert o in t2, (ref, o); t2 = t2.replace(o, n)
        t2 = t2.replace(*FD)
        if t2 != t: NEW[ref] = t2
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d); P = lambda p: os.path.join(d, p)
rd = lambda p: open(p, encoding='utf8').read()
wb = rd(P('xl/workbook.xml')); rels = rd(P('xl/_rels/workbook.xml.rels'))
rid = re.search(r'<sheet [^>]*name="Crops"[^>]*r:id="([^"]+)"', wb).group(1)
sp = P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', ''))
x = rd(sp)
for ref, t in NEW.items(): x = set_s(x, ref, t)
open(sp, 'w', encoding='utf8').write(x)
tmp = OUT + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, files in os.walk(d):
        for fn in files:
            full = os.path.join(root, fn); o.write(full, os.path.relpath(full, d))
os.replace(tmp, OUT); print(len(NEW), 'notes changed:', sorted(NEW, key=lambda k: (int(re.sub(r'\D', '', k)), k)))
