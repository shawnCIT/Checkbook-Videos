import sys, os, re, zipfile, tempfile, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5'); from xmlh import set_s, style_at, CELL
from rowins import insert_row; from rowdel import delete_row
import openpyxl
F, MODE = sys.argv[1:3]
W = openpyxl.load_workbook(F)['Instructions']
T = openpyxl.load_workbook('/home/claude/final22/Checkbook_Tree_Vine_English_FAO56-2025.xlsx')['Instructions']
def rep(ref, *pairs):
    t = W[ref].value
    for o, n in pairs:
        assert o in t, (ref, o); t = t.replace(o, n)
    return t
NEW = {
 'B2': rep('B2', ('Silage corn, sorghum and winter forage have their own workbook (Irrigation Checkbook – Annual Forage Crops). The file has', 'Tree and vine crops, field and vegetable crops, and annual forage (silage and winter forage) have their own workbooks. This workbook has')),
 'C17': T['C17'].value,
 'C18': "On the Questions tab (the dark green tab), answer section 1 first – the season start date (required – the first day of the season you want to track). The file covers one year (366 days) from this date – for alfalfa, start on 01/01; this also covers a spring planting. Several alfalfa fields can share one file.",
 'C19': "Answer sections 2, 3 and 4 of the Questions tab for each field (one column per field), and section 6 if you have your own values, until the field's Check in section 5 says OK.",
 'C32': "Questions – answer at the beginning of the season. If you change an answer during the growing season, the change applies back to planting, so use it to fix a mistake. For changes from a date onward (for example, Management Allowable Depletion (MAD) changes, sensor readings, stage dates), use the Observations tab.",
 'B38': "•  Some tabs in this workbook are hidden and protected: Setup, Field Data, Cutting Calc, Daily Calc, Chart Data, and QLists. These tabs fill in automatically and should not be overwritten. Two more tabs are hidden but not protected: Crops and Lookups. They hold the base crop, soil, and irrigation data. You can change these two tabs to suit your fields. To look at them: Review → Unprotect Workbook, then right-click any tab → Unhide (in LibreOffice: Tools → Protect Spreadsheet Structure to unlock, then Sheet → Show Sheet, select the tab → OK).",
 'B41': T['B40'].value,
 'B45': "Questions tab",
 'B46': "Everything about your fields is set on the Questions tab, one column per field (up to 5). Each field has a permanent ID (F01–F05); the irrigation records and cuttings are matched by that ID, so you can rename a field without losing its history. Field names must be unique. The file has 5 field columns to keep it light on older computers; for more fields, use a second copy of the file.",
 'B47': "Section 1", 'C47': "The season: the start date (required), the weather source, the smallest rain to count, the share of the rain that soaks in (effective rainfall), and the alfalfa regrowth share.",
 'B48': "Section 2", 'C48': "Your fields: name, acres, crop, green-up (or planting) and end-of-season dates (blank = the typical dates in grey), soil, starting soil water, irrigation system, wetted area for drip or microsprinklers, flow rate, and for border / flood the hours to irrigate the whole field.",
 'B49': "Section 3", 'C49': "Your irrigation target: root depth to manage irrigation, MAD and application efficiency (blank = the recommended value in grey), and how much water to put on each time (refill to field capacity or fixed amount).",
 'B50': "Section 4", 'C50': "Irrigating around cuttings: what to do on the last day you can irrigate before a cutting, the days for the field to dry before cutting, and the days the hay lies on the field (blank = typical).",
 'B51': "Section 5", 'C51': "Result: the Check (it must say OK), the target depletion (TAW × MAD) at full root depth at which to irrigate, the gross water to put on each time, the hours per irrigation, and a note for a young stand.",
 'B53': "The crop's stage dates, Kc values, cutting-cycle settings, harvest windows, root depths, p (crop depletion threshold) and MAD fill in from the Crops tab, and the efficiency from the irrigation system (Lookups tab). To use a different value for one field, answer section 3 (root depth, MAD, efficiency), section 4 (harvest windows) or section 6 (Kc, regrowth, p and the other values) on the Questions tab; delete your answer to go back to the library value. Dates you record on the Observations tab replace the planned dates. Root depths are in inches.",
 'B55': "Section 3 of the Questions tab sets your standard irrigation. TAW (Total Available Water) = available water per foot × root depth × wetted area. The standard irrigation at full root depth: net = the target depletion (TAW × MAD); gross = net ÷ application efficiency – both are shown in section 5. A young stand's target depletion is smaller until its roots reach full depth.\nHow much water to put on each time: blank or Refill to field capacity = the depletion that morning + that day's expected crop water use, so it changes from one irrigation to the next and fills the root zone before the dry-down for a cutting. Fixed amount = the target depletion at every irrigation (it suits a set run time). The Summary says when to irrigate and how much (Net to apply).",
 'C62': rep('C62', ('To use another p for one field, type it in section 3 of the Field Data tab.', 'To use another p for one field, enter it in section 6 of the Questions tab.')),
 'B64': rep('B64', ('on the Questions tab (irrigation target section)', 'on the Questions tab (section 3)'), ("Changing p in the advisors' section of the Questions tab", 'Changing p in section 6 of the Questions tab')),
 'B66': rep('B66', ('you can enter a shallower initial root depth in section 3.', 'you can enter a shallower initial root depth in section 6 of the Questions tab.')),
 'B68': rep('B68', ("in the advisors' section (6) of the Questions tab", 'in section 6 of the Questions tab')),
 'B70': rep('B70', ('Leave the Irrigation-wetted area blank unless', 'Leave "Drip or microsprinkler: area wetted by irrigation" on the Questions tab blank unless')),
 'B72': "Questions tab, section 2 – \"At green-up, is the soil full of water?\": how dry the root zone is on the day the balance starts. Leave it blank if the soil is full (at field capacity), for example after a pre-irrigation or a wet winter. Otherwise, pick one method and enter your number:",
 'C74': T['C72'].value,
 'C81': rep('C81', ('Use the same zone all season if you can', 'Use the same weather zone all season if you can')),
 'B86': T['B84'].value,
 'B93': "The planned stage dates come from the Questions and Crops tabs at the beginning of the season. Use the Observations tab to replace them with what you actually see in a field, from that date onward. When you see a stage in the field – planting or green-up, 10% ground cover (spring-planted stands), effective full cover, end of season – enter the date there. It replaces the planned date (the typical date in grey on the Questions tab) from then on, and the season recalculates straight away. You can also record a soil sensor reading (to reset the balance) or a MAD change here – each applies from its date onward. Cutting dates go on the Cuttings tab.",
 'B98': rep('B98', ('(Setup tab; UC ISA model', '(Questions tab, section 1; UC ISA model'), ('if the Setup share is blank', 'if the regrowth share is 0')),
 'B107': "Two settings protect the hay: no irrigation shortly before a cutting, so the field can dry, and none after it until the bales are off (UC ANR Pub. 8293). They come from the Crops tab; your own values in section 4 of the Questions tab replace them.",
 'C108': rep('C108', ('(default 7 – set your own in Field Data row 69)', '(default 7 – set your own in section 4 of the Questions tab)')),
 'C109': rep('C109', ('(default 6 – set your own in Field Data row 70)', '(default 6 – set your own in section 4 of the Questions tab)')),
 'B120': rep('B120', ('Your last-irrigation rule (Field Data row 27, Irrigation target):', 'Your last-irrigation rule (Questions tab, section 4):'), ('(Field Data row 57, as net inches)', '(as net inches)'), ('Your own share in row 28 (10–100% of a set)', 'Your own share (10–100% of a set, section 4)'), ('enter the hours to irrigate the whole field (row 37) with the acres', 'enter the hours to irrigate the whole field (Questions tab, section 2) with the acres')),
 'B129': "Pick a field (and optionally a date range) to see four charts:",
 'C130': T['C108'].value.replace('and the end of the season (brown)', 'and cutting or harvest dates (brown)'),
 'B132': "Charts 3 and 4", 'C132': T['C110'].value,
 'B134': T['B112'].value.replace("the block's season totals", "the field's season totals"),
 'C144': rep('C144', ('(Field Data, section 1)', '(Questions tab, section 2)')),
 'B156': "Net to apply",
 'C156': "Net to apply = the depletion this morning (the depletion at the end of the latest weather day, normally yesterday) + today's expected crop water use (Ks × Kc × yesterday's ETo), so the root zone is back at field capacity at the end of the day (section 11) – the default. If \"How much water to put on each time?\" on the Questions tab is Fixed amount, Net to apply = today's target depletion (on the last irrigation before a cutting, no more than the depletion that morning). Gross = net ÷ efficiency; acre-inches = gross × acres; run time = gross ÷ application rate (both stay blank if the acres or the flow rate are not entered). The water balance does not account for water the crop takes up from shallow groundwater.",
 'B160': rep('B160', ('published UC research', 'published University of California (UC) research'), ('Check them against current UC Cooperative Extension guidance', 'Check them against current local UC Cooperative Extension guidance')),
 'C185': "The water to put on: refill to field capacity (the depletion that morning + that day's expected crop water use) or, if you chose Fixed amount, the target depletion – shown on IRRIGATE NOW, Irrigate soon and IRRIGATE – LAST BEFORE CUTTING days. When it is more than your standard irrigation, the Note column says so.",
 'C186': "Net to apply ÷ the application efficiency.",
 'C188': T['C165'].value,
 'C198': T['C170'].value,
}
if MODE == 'analysis':
    NEW['C19'] += " The Setup and Field Data tabs fill in from your answers – do not type there."
    NEW['B32'] = 'Dark green'
    NEW['C32'] = NEW['C32'].replace("Questions – answer at the beginning of the season.", "Questions – answer at the beginning of the season; your answers fill in the Setup and Field Data tabs (blue – do not type there).")
    NEW['B38'] = "•  Crops and Lookups hold the base crop, soil and irrigation data – you can change them to suit your fields. Cutting Calc, Daily Calc and Chart Data fill in automatically – do not type in them. The dropdown lists (QLists) are hidden. No tab is protected in this analysis copy, so type only in the yellow cells."
    NEW['C203'] = "Summary (Status and Net to apply) and Water Balance (Irrigation advice for this day and Net to apply), and the automatic irrigations on the Irrigation Log (Daily Calc, Net irr.). In this analysis copy, the automatic irrigations put on the amount chosen in \"How much water to put on each time?\" (Questions tab, section 3), the same amount shown as Net to apply on the Summary and the Water Balance. Ks is used in the daily water balance of every field."
d = tempfile.mkdtemp(); zipfile.ZipFile(F).extractall(d); P = lambda p: os.path.join(d, p)
def sp():
    wb = open(P('xl/workbook.xml')).read(); rels = open(P('xl/_rels/workbook.xml.rels')).read()
    rid = re.search(r'<sheet [^>]*name="Instructions"[^>]*r:id="([^"]+)"', wb).group(1)
    return P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', ''))
p = sp(); x = open(p, encoding='utf8').read()
for k, v in NEW.items(): x = set_s(x, k, v)
if MODE == 'analysis':
    st = open(P('xl/styles.xml'), encoding='utf8').read(); s0 = int(style_at(x, 'B32'))
    fills = re.search(r'<fills count="(\d+)">(.*?)</fills>', st, re.S); nf = int(fills.group(1))
    st = st.replace(fills.group(0), f'<fills count="{nf+1}">' + fills.group(2) + '<fill><patternFill patternType="solid"><fgColor rgb="FF2E7D32"/><bgColor indexed="64"/></patternFill></fill></fills>')
    xm = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', st, re.S); xfs = re.findall(r'<xf [^>]*?(?:/>|>.*?</xf>)', xm.group(2), re.S)
    nx = re.sub(r'fillId="\d+"', f'fillId="{nf}"', xfs[s0]); nx = nx if 'applyFill' in nx else nx.replace('<xf ', '<xf applyFill="1" ', 1)
    xfs.append(nx); st = st.replace(xm.group(0), f'<cellXfs count="{len(xfs)}">' + ''.join(xfs) + '</cellXfs>'); open(P('xl/styles.xml'), 'w', encoding='utf8').write(st)
    x = re.sub(r'(<c r="B32"[^>]*?)\ss="\d+"', lambda m: m.group(1) + f' s="{len(xfs)-1}"', x, 1)
open(p, 'w', encoding='utf8').write(x)
# Section 6 row after Section 5
insert_row(d, 'Instructions', 52); p = sp(); x = open(p, encoding='utf8').read()
sb, sc = style_at(x, 'B51'), style_at(x, 'C51')
x = re.sub(r'<row r="52"/>', f'<row r="52" ht="33" customHeight="1"><c r="B52" s="{sb}"/><c r="C52" s="{sc}"/></row>', x, 1)
x = set_s(x, 'B52', 'Section 6'); x = set_s(x, 'C52', "For growers and advisors (optional): measured field capacity and wilting point, your own Kc values and regrowth days, initial root depth and p. Blank = the crop library value.")
open(p, 'w', encoding='utf8').write(x)
delete_row(d, 'Instructions', 40); delete_row(d, 'Instructions', 39)
with zipfile.ZipFile(F + '.tmp', 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, fs in os.walk(d):
        for fn in fs: o.write(os.path.join(root, fn), os.path.relpath(os.path.join(root, fn), d))
os.replace(F + '.tmp', F); print(MODE, len(NEW), 'cells')
