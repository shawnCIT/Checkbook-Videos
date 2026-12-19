import sys, os, re, zipfile, tempfile, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5'); from xmlh import set_s, style_at
from rowdel import delete_row
import openpyxl
SRC, OUT, MODE = sys.argv[1:4]
W = openpyxl.load_workbook(SRC)['Instructions']
T = openpyxl.load_workbook('/home/claude/final16/Checkbook_Tree_Vine_English_FAO56-2025.xlsx')['Instructions']
tv = lambda ref: T[ref].value
NEW = {
 'B2': "You type the daily grass reference ET (ETo) and rainfall on the Weather Log tab. The sheet turns them into crop water use (ETc = Kc × ETo) and a daily soil water balance for each field, and the Summary tab says when to irrigate and how much. It is set up for field and vegetable crops in the MAGSA area, from planting to harvest. Tree and vine crops, alfalfa and the other forage crops have their own workbooks. This workbook has no macros or scripts and needs no internet connection or account – your data stays on your own computer.",
 'C17': tv('C17'),
 'C18': "On the Questions tab (the dark green tab), answer section 1 first – the season start date (required – the first day of the season you want to track). The file covers one year (366 days) from this date. Start on 01/01 for crops planted in winter, spring or summer, and on 11/01 for fall-planted crops (winter wheat, onion, garlic) so the file runs through their harvest. Several fields can share one file.",
 'C19': tv('C19'),
 'C21': "Each morning, enter yesterday's ETo and rain on the Weather Log and any irrigation on the Irrigation Log, then check the Summary tab. Record the planting, harvest and other stage dates on the Observations tab if they differ from the planned dates. If you miss a few days, just fill them in – the whole season recalculates.",
 'C32': "Questions – answer at the beginning of the season. If you change an answer during the growing season, the change applies back to planting, so use it to fix a mistake. For changes from a date onward (for example, Management Allowable Depletion (MAD) changes, sensor readings, stage dates), use the Observations tab.",
 'B38': "•  Some tabs in this workbook are hidden and protected: Setup, Field Data, Daily Calc, Chart Data, and QLists. These tabs fill in automatically and should not be overwritten. Two more tabs are hidden but not protected: Crops and Lookups. They hold the base crop, soil, and irrigation data. You can change these two tabs to suit your fields. To look at them: Review → Unprotect Workbook, then right-click any tab → Unhide (in LibreOffice: Tools → Protect Spreadsheet Structure to unlock, then Sheet → Show Sheet, select the tab → OK).",
 'B41': tv('B39'),
 'B45': "Questions tab",
 'B46': "Everything about your fields is set on the Questions tab, one column per field or planting (up to 5). Each field has a permanent ID (F01–F05); the irrigation records are matched by that ID, so you can rename a field without losing its history. Field names must be unique. The file has 5 field columns to keep it light on older computers; for more fields, use a second copy of the file.",
 'B47': "Section 1", 'C47': tv('C45'),
 'B48': "Section 2", 'C48': "Your fields: name, acres, crop, planting and expected harvest dates (blank = the typical dates in grey), soil type, starting soil water, irrigation system, wetted area for drip or microsprinklers, and flow rate.",
 'B49': "Section 3", 'C49': "Your irrigation target: root depth to manage irrigation, MAD and application efficiency (blank = the recommended value in grey).",
 'B50': "Section 4", 'C50': "Result: the Check (it must say OK), the target depletion (TAW × MAD) at full root depth at which to irrigate, the gross water to put on each time, and the hours per irrigation (needs the acres and the flow rate to convert inches to hours).",
 'B51': "Section 5", 'C51': "For growers and advisors (optional): measured field capacity and wilting point, your own Kc values, days with no irrigation before harvest, initial root depth and p. Blank = the crop library value.",
 'B53': "The crop's stage dates, Kc values, root depths, p (crop depletion threshold), days with no irrigation before harvest, and MAD fill in from the Crops tab, and the efficiency from the irrigation system (Lookups tab). To use a different value for one field, answer section 3 (root depth, MAD, efficiency) or section 5 (Kc, p and the other values) on the Questions tab; delete your answer to go back to the library value. Dates you record on the Observations tab replace the planned dates.",
 'B55': "Section 3 of the Questions tab sets your standard irrigation. TAW (Total Available Water) = available water per foot × root depth × wetted area. The standard irrigation at full root depth: net = the target depletion (TAW × MAD); gross = net ÷ application efficiency – both are shown in section 4.\nWhile the roots are growing, the target depletion is smaller (TAW for that day's root depth × MAD), so the irrigations are smaller. The Summary says when to irrigate and how much (Net to apply).",
 'B60': tv('B58'),
 'C61': "The crop's depletion tolerance: it sets where crop water stress begins (FAO RAW = TAW × p; beyond this point, Ks falls below 1). p is an agronomic parameter. RAW = Readily Available Water; TAW = Total Available Water. The Crops tab uses the FAO-56 (2025) Table 8.2 value for each crop (30% for onion, garlic, lettuce and pepper to 65% for cotton). You can change p on the Crops tab for all fields of a crop, or on the Questions tab (section 5) for one field. (FAO-56 lowers p when the crop uses more water; this workbook does not make that adjustment – it uses a fixed p.)",
 'C62': tv('C60'), 'B63': tv('B61'),
 'B67': "The Crops tab gives Kc values for a full, healthy stand. If one field differs (for example, a thin or late-planted stand), enter your own Kc values for that field in section 5 of the Questions tab.",
 'B69': tv('B67'),
 'B71': "Questions tab, section 2 – \"At planting, is the soil full of water?\": how dry the root zone is on the day the balance starts. Leave it blank if the soil is full (at field capacity), for example after a pre-irrigation or a wet winter. Otherwise, pick one method and enter your number:",
 'C73': tv('C71'), 'C80': tv('C78'), 'C83': tv('C81'), 'B85': tv('B83'),
 'B93': "The planned stage dates come from the Questions and Crops tabs at the beginning of the season. Use the Observations tab to replace them with what you actually see in a field, from that date onward. When you see a stage in the field – planting or green-up, 10% ground cover, effective full cover, beginning of senescence, harvest – enter the date there. It replaces the planned date (the typical date in grey on the Questions tab) from then on, and the season recalculates straight away. You can also record a soil sensor reading (to reset the balance) or a MAD change here – each applies from its date onward.",
 'C103': "Default: set for each crop on the Crops tab, for example 21 days for processing tomatoes and 7 for lettuce; your own value in section 5 of the Questions tab. In these days there is no irrigation: when the soil reaches the target depletion, the Summary shows HARVEST SOON – no irrigation instead of IRRIGATE NOW; on the other days it shows OK. On harvest day: HARVEST – no irrigation. Enter 0 on the Questions tab to get irrigation advice right up to harvest.",
 'B110': tv('B104'),
 'B112': "Pick a field (and optionally a date range) at the top of the page to see three charts:",
 'C113': tv('C107').replace('the end of the season (brown)', 'harvest dates (brown)'),
 'C115': "Weekly Water Demand and Water Supplied – weekly lines of ETc act and ETc with bars of net irrigation and effective rainfall.",
 'B117': "Pick a field to see its numbers day by day, newest day at the top. The top of the tab shows the field's season totals, including ETc act and ETc. Each column is explained in \"Water Balance columns\" at the end of this tab.",
 'C127': "Enter the starting soil water for each field (Questions tab, section 2).",
 'C134': tv('C128'), 'C135': tv('C129'), 'C136': tv('C130'),
 'C154': tv('C148'), 'C156': tv('C150'), 'C164': tv('C158'), 'C165': tv('C159'),
 'C168': "Net to apply ÷ the application efficiency.",
 'C170': tv('C164'),
 'C175': tv('C169'), 'C177': tv('C171'),
 'C179': W['C179'].value.replace(', as in pyfao56:', ':'),
}
NEW['B142'] = W['B142'].value.replace('published UC research', 'published University of California (UC) research').replace('Check them against current UC Cooperative Extension guidance', 'Check them against current local UC Cooperative Extension guidance').replace('stage lengths, root depths and soil water values', 'stage lengths, root depths, and soil water values')
if MODE == 'grower':
    NEW['C178'] = "Net to apply = today's target depletion (TAW for today's root depth × MAD) – your standard irrigation once the roots are at full depth."
else:
    NEW['C19'] = tv('C19') + " The Setup and Field Data tabs fill in from your answers – do not type there."
    NEW['B32'] = "Dark green"
    NEW['C32'] = NEW['C32'].replace("Questions – answer at the beginning of the season.", "Questions – answer at the beginning of the season; your answers fill in the Setup and Field Data tabs (blue – do not type there).")
    NEW['B38'] = "•  Crops and Lookups hold the base crop, soil and irrigation data – you can change them to suit your fields. Daily Calc and Chart Data fill in automatically – do not type in them. The dropdown lists (QLists) are hidden. No tab is protected in this analysis copy, so type only in the yellow cells."
    NEW['C178'] = W['C178'].value
for k, v in NEW.items(): assert v, k
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d); P = lambda p: os.path.join(d, p)
rd = lambda p: open(p, encoding='utf8').read()
def wr(p, s): open(p, 'w', encoding='utf8').write(s)
wb = rd(P('xl/workbook.xml')); rels = rd(P('xl/_rels/workbook.xml.rels'))
rid = re.search(r'<sheet [^>]*name="Instructions"[^>]*r:id="([^"]+)"', wb).group(1)
sp = P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', ''))
x = rd(sp)
for ref, t in NEW.items(): x = set_s(x, ref, t)
if MODE == 'analysis':
    st = rd(P('xl/styles.xml')); s0 = int(style_at(x, 'B32'))
    fills = re.search(r'<fills count="(\d+)">(.*?)</fills>', st, re.S); nf = int(fills.group(1))
    st = st.replace(fills.group(0), f'<fills count="{nf+1}">' + fills.group(2) + '<fill><patternFill patternType="solid"><fgColor rgb="FF2E7D32"/><bgColor indexed="64"/></patternFill></fill></fills>')
    xm = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', st, re.S); xfs = re.findall(r'<xf [^>]*?(?:/>|>.*?</xf>)', xm.group(2), re.S)
    nx = re.sub(r'fillId="\d+"', f'fillId="{nf}"', xfs[s0]); nx = nx if 'applyFill' in nx else nx.replace('<xf ', '<xf applyFill="1" ', 1)
    xfs.append(nx); st = st.replace(xm.group(0), f'<cellXfs count="{len(xfs)}">' + ''.join(xfs) + '</cellXfs>'); wr(P('xl/styles.xml'), st)
    x = re.sub(r'(<c r="B32"[^>]*?)\ss="\d+"', lambda m: m.group(1) + f' s="{len(xfs)-1}"', x, 1)
wr(sp, x)
delete_row(d, 'Instructions', 40); delete_row(d, 'Instructions', 39)
tmp = OUT + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, files in os.walk(d):
        for fn in files:
            full = os.path.join(root, fn); o.write(full, os.path.relpath(full, d))
os.replace(tmp, OUT); print(MODE, len(NEW), 'cells')
