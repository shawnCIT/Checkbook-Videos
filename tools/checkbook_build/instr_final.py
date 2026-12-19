import sys, os, re, zipfile, tempfile, json, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5'); from xmlh import set_s, style_at, CELL
from rowdel import delete_row
import openpyxl
SRC, OUT, MODE, UP, BASE = sys.argv[1:6]   # BASE = previous grower (to find the user's changed cells)
A = openpyxl.load_workbook(BASE)['Instructions']; U = openpyxl.load_workbook(UP)['Instructions']
NEW = {}
for row in U.iter_rows():
    for c in row:
        if str(c.value) != str(A[c.coordinate].value) and c.column in (2, 3): NEW[c.coordinate] = c.value
FIX = {
 'C17': [("(it is free, download at: libreoffice.org)", "(free to download from libreoffice.org)")],
 'C18': [("answer section 1 first– the", "answer section 1 first – the")],
 'C19': [("Answer sections 2 and 3, and check section 5 of the Questions tab for each field (one column per field) until its Check says OK.", "Answer sections 2 and 3 of the Questions tab for each field (one column per field), and section 5 if you have your own values, until the field's Check in section 4 says OK.")],
 'C21': [("if they are different from the entered data", "if they differ from the planned dates")],
 'B38': [("There are hidden and protected pages in this workbook", "Some tabs in this workbook are hidden and protected"),
         ("These pages fill in automatically", "These tabs fill in automatically"),
         ("There are also two hidden unprotected pages: Crops and Lookups. These pages hold", "Two more tabs are hidden but not protected: Crops and Lookups. They hold"),
         ("You can change these two pages as necessary for your orchards.", "You can change these two tabs to suit your orchards and vineyards."),
         ("(in LibreOffice: Sheet →Show Sheet → Select the Sheet → OK)", "(in LibreOffice: Tools → Protect Spreadsheet Structure to unlock, then Sheet → Show Sheet, select the tab → OK)")],
 'C50': [("to calculate inches applied", "to convert inches to hours")],
 'C61': [("FAO RAW  = ", "FAO RAW = "),
         ("You can change the p in the Crops tab for all the fields or in the Questions tab for a particular field [FAO-56 lowers p when the crop uses more water; this workbook does not make that adjustment: it uses a fixed p].",
          "You can change p on the Crops tab for all fields of a crop, or on the Questions tab (section 5) for one field. (FAO-56 lowers p when the crop uses more water; this workbook does not make that adjustment – it uses a fixed p.)")],
 'C62': [("You can change the MAD on the Crops tab, or on the Questions tab.", "You can change MAD on the Crops tab for all fields of a crop, or on the Questions tab (section 3) for one field.")],
 'B65': [("48 in in the 3rd. Once", "48 in in the 3rd). Once")],
 'B67': [("2) the ground shaded at midday: the crop's shade multiplier;", "2) the ground shaded at midday: the crop's shade multiplier (Crops tab, column P) × the share shaded, up to 100%;")],
 'B69': [("Leave the Irrigation-wetted area blank for 100%.", "Leave \"Drip or microsprinkler: area wetted by irrigation\" on the Questions tab blank for 100%.")],
 'C80': [("ETc = ETo x Kc, and Kc is the (crop coefficient.", "ETc = Kc × ETo, where Kc is the crop coefficient."),
         ("Use the same zone all season if you can.", "Use the same weather zone all season if you can.")],
 'B92': [("You enter the field data (for example, effective full cover) at the beginning of the season. The purpose of the tab is to let you update the entered data with actual observations as you observe them. Use the Observations tab to update a block from a date onward.",
          "The planned stage dates (for example, effective full cover) come from the Questions and Crops tabs at the beginning of the season. Use the Observations tab to replace them with what you actually see in a block, from that date onward.")],
 'B101': [("The checkbook uses drip by default.", "The checkbook uses surface drip by default.")],
 'C109': [("Root-Zone Depletion versus Target MAD – root-zone depletion line drops", "Root-Zone Depletion versus Target MAD – the root-zone depletion line drops")],
 'C130': [("Ks = 1 while the depletion is at or below FAO RAW", "Ks = 1 while the depletion this morning is at or below FAO RAW"),
          ("so Ks reduces ETc where depletion is below RAW.", "so Ks reduces crop water use only when the depletion is greater than RAW.")],
 'C132': [("− depletion this morning.", "− depletion this morning (never below 0).")],
 'C173': [("then Ks= (TAW", "then Ks = (TAW")],
}
for ref, subs in FIX.items():
    t = NEW[ref]
    for o, n in subs:
        assert o in t, (ref, o); t = t.replace(o, n)
    NEW[ref] = t
for k in list(NEW):
    if isinstance(NEW[k], str): NEW[k] = re.sub(r'[ \t]+$', '', NEW[k]); NEW[k] = re.sub(r'[ \t]+\n', '\n', NEW[k])
if MODE == 'analysis':
    NEW['C32'] = NEW['C32'].replace("Questions – answer at the beginning of the season.", "Questions – answer at the beginning of the season; your answers fill in the Setup and Field Data tabs (blue – do not type there).")
    NEW['B38'] = "•  Crops and Lookups hold the base crop, soil and irrigation data – you can change them to suit your orchards and vineyards. Daily Calc and Chart Data fill in automatically – do not type in them. The dropdown lists (QLists) are hidden. No tab is protected in this analysis copy, so type only in the yellow cells."
    NEW['C19'] = NEW['C19'] + " The Setup and Field Data tabs fill in from your answers – do not type there."
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d); P = lambda p: os.path.join(d, p)
rd = lambda p: open(p, encoding='utf8').read()
def wr(p, s): open(p, 'w', encoding='utf8').write(s)
def sheet_path(name):
    wb = rd(P('xl/workbook.xml')); rels = rd(P('xl/_rels/workbook.xml.rels'))
    rid = re.search(r'<sheet [^>]*name="%s"[^>]*r:id="([^"]+)"' % re.escape(name), wb).group(1)
    return P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', ''))
sp = sheet_path('Instructions'); x = rd(sp)
for ref, t in NEW.items(): x = set_s(x, ref, t)
wr(sp, x)
# Questions note on hours
qp = sheet_path('Questions'); q = rd(qp); qr = 'B41' if MODE == 'grower' else 'B44'
q = set_s(q, qr, "Needs the acres and the flow rate (to convert inches to hours)."); wr(qp, q)
# Charts I3:I6 -> same look as H3 (no fill, hidden format)
cp = sheet_path('Charts'); c = rd(cp); s = style_at(c, 'H3')
for r in range(3, 7): c = re.sub(r'(<c r="I%d"[^>]*?)\ss="\d+"' % r, lambda m: m.group(1) + f' s="{s}"', c, 1)
wr(cp, c)
if MODE == 'grower':   # Crops and Lookups: hidden but not protected, as the Instructions now say
    for n in ('Crops', 'Lookups'):
        p = sheet_path(n); wr(p, re.sub(r'<sheetProtection[^>]*/>', '', rd(p)))
delete_row(d, 'Instructions', 40); delete_row(d, 'Instructions', 39)
tmp = OUT + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, files in os.walk(d):
        for fn in files:
            full = os.path.join(root, fn); o.write(full, os.path.relpath(full, d))
os.replace(tmp, OUT); print(MODE, len(NEW), 'cells')
json.dump(NEW, open(f'/home/claude/u3/new_{MODE}.json', 'w'), ensure_ascii=False, indent=0)
