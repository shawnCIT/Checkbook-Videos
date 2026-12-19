import sys, os, re, zipfile, tempfile, html, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5'); from xmlh import set_s, style_at, CELL
import openpyxl
SRC, OUT, MODE = sys.argv[1:4]
d = tempfile.mkdtemp(); z = zipfile.ZipFile(SRC); z.extractall(d); P = lambda p: os.path.join(d, p)
rd = lambda p: open(p, encoding='utf8').read()
def wr(p, s): open(p, 'w', encoding='utf8').write(s)
wb = rd(P('xl/workbook.xml')); rels = rd(P('xl/_rels/workbook.xml.rels'))
rid = re.search(r'<sheet [^>]*name="Instructions"[^>]*r:id="([^"]+)"', wb).group(1)
sp = P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', ''))
x = rd(sp); cur = openpyxl.load_workbook(SRC)['Instructions']
FDH = 'hidden Field Data tab' if MODE == 'grower' else 'Field Data tab'
NEW = {
 'C18': "On the Questions tab (the dark green tab), answer section 1 – the season start date (required – the first day of the season you want to track). The file covers one year (366 days) from this date. For tree and vine crops, start on 01/01: the season runs from leafout to leaf drop (citrus and olive: all year). Several blocks can share one file. Optionally, note the weather source you use.",
 'B45': "Questions tab",
 'B46': f"Everything about your blocks is set on the Questions tab, one column per block (orchard or vineyard, up to 5). Each block has a permanent ID (F01–F05); the irrigation records are matched by that ID, so you can rename a block without losing its history. Names must be unique. The file has 5 block columns to keep it light on older computers; for more blocks, use a second copy of the file. Your answers fill in the {FDH}, which holds the values in use.",
 'B47': "Section 1", 'C47': "The season: the start date (required), the weather source, the smallest rain to count and the share of the rain that soaks in (effective rainfall).",
 'B48': "Section 2", 'C48': "Your blocks: name, acres, crop, block age (leaf year), leafout and end-of-season dates (blank = the usual dates in grey), soil, starting soil water, irrigation system, wetted area for drip or microsprinklers, and flow rate.",
 'B49': "Section 3", 'C49': "Your irrigation target: root depth to manage, MAD and application efficiency (blank = the recommended value in grey), and how much water to put on each time (fixed amount or refill to field capacity).",
 'B50': "Section 4", 'C50': "Result: the Check (it must say OK), the target depletion (TAW × MAD) at which to irrigate, the gross water to put on each time, and the hours per irrigation (needs the acres and the flow rate).",
 'B51': "Section 5", 'C51': "For growers and advisors (optional): measured field capacity and wilting point, your own Kc values, ground shaded at midday, your own canopy / age adjustment, initial root depth and p. Blank = the crop library value.",
 'B53': "The crop's stage dates, Kc values, root depths, p (crop depletion threshold) and MAD fill in from the Crops tab, and the efficiency from the irrigation system (Lookups tab). To use a different value for one block, answer section 3 (root depth, MAD, efficiency) or section 5 (Kc, p and the other advisor values) on the Questions tab; delete your answer to go back to the library value. Dates you record on the Observations tab replace the planned dates. Root depths are in inches.",
 'B55': "Section 3 of the Questions tab sets your standard irrigation. TAW = available water per foot × root depth × wetted area. The standard irrigation, net = the target depletion (TAW × MAD); gross = net ÷ application efficiency – both are shown in section 4. How much water to put on each time: blank or Fixed amount = the target depletion at every irrigation (it suits a set run time); Refill to field capacity = the depletion that morning + that day's expected crop water use, so it changes from one irrigation to the next and is shown each day on the Summary (Net to apply). The Summary says when to irrigate (section 11).",
 'B71': "Questions tab, section 2 – \"At leafout, is the soil full of water?\": how dry the root zone is on the day the balance starts. Leave it blank if the soil is full (at field capacity), for example after a wet winter. Otherwise, pick one method and enter your number:",
 'B92': "Use the Observations tab to update a block from a date onward. When you see a stage in the block – leafout, effective full cover (about 70% canopy cover), start of late season, end of season (leaf drop) – enter the date there. It replaces the planned date (the usual date in grey on the Questions tab) from then on, and the season recalculates straight away. You can also record a soil sensor reading (to reset the balance) or a MAD change here (for example a planned deficit at almond hull split) – each applies from its date onward.",
 'B101': "The demos use drip. You can pick any system on the Questions tab – border / flood, sprinkler, microsprinkler or drip – and it sets the application efficiency. Drip and microsprinklers wet only part of the orchard floor: if you know the share your system wets, enter it on the Questions tab (Drip or microsprinkler: area wetted by irrigation) – a smaller wetted area gives smaller, more frequent irrigations. Check the balance with soil moisture sensors or the pressure chamber and enter sensor readings on the Observations tab to reset it.",
 'B108': "Pick a field (and optionally a date range) to see four charts:",
 'B111': "Charts 3 and 4",
 'C111': "Weekly Water Demand and Water Supplied – weekly lines of ETc act (actual crop ET) and ETc (crop ET under standard, well-watered conditions), with bars of net irrigation and effective rainfall. Weekly Water Balance – water in (net irrigation, effective rainfall) as bars above zero, water out (ETc act, deep percolation) as bars below zero, and a line for the change in soil water each week.",
 'B113': "Pick a field to see its numbers day by day, newest day at the top. The top of the tab shows the block's season totals, including ETc act and ETc. Each column is explained in \"Water Balance columns\" at the end of this tab.",
 'C123': "Enter the starting soil water for each block (Questions tab, section 2) – leave it blank if the soil is full at leafout after winter rain.",
 'C166': "The status the Summary showed that morning: the depletion that morning plus that day's expected crop water use, compared with that day's target depletion (section 11). \"(measured)\" = a soil water reading replaced the calculated value; \"(provisional)\" = rain was missing and counted as 0.",
}
if MODE == 'grower':
    NEW['B38'] = "•  Hidden and protected in this grower copy: Setup, Field Data, the crop library (Crops), the reference table (Lookups), the dropdown lists (QLists) and the calculation tabs (Daily Calc, Chart Data). They fill in automatically. To look at them: Review → Unprotect Workbook, then right-click any tab → Unhide."
    NEW['B39'] = "•  Advisors can change the dates and values in Crops and Lookups (soil and irrigation systems): unhide the tab, then Review > Unprotect Sheet. Do not change the calculation tabs or the dropdown lists."
else:
    NEW['B32'] = "Dark green"
    NEW['C32'] = "Questions – answer at the beginning of the season; your answers fill in the Setup and Field Data tabs (blue – do not type there). If you change an answer during the growing season, the change applies back to leafout, so use it to fix a mistake. For changes from a date onward (Management Allowable Depletion (MAD) changes, sensor readings, stage dates), use the Observations tab."
    NEW['B38'] = "•  The last tabs are the crop library (Crops), the reference table (Lookups) and the two calculation tabs (Daily Calc, Chart Data); the dropdown lists (QLists) are hidden. The calculation tabs fill in automatically – do not type in them."
    NEW['B39'] = "•  You can change the dates and values in Crops and Lookups (soil and irrigation systems) if you wish, but do not change the calculation tabs or the dropdown lists."
    NEW['B40'] = "•  No tab is protected in this analysis copy, so take care not to overwrite formulas – type only in the yellow cells."
SUB = [("(45% for wine grapes and pomegranate, 50% for most crops, 65% for olive)", "(40% for almond and pistachio, 50% for most crops, 65% for olive)"),
       ("To use another p for one field, type it in section 3 of the Field Data tab.", "To use another p for one block, enter it in section 5 of the Questions tab."),
       ("on the Questions tab (irrigation target section)", "on the Questions tab (section 3)"),
       ("for a young block they are multiplied by the canopy / age adjustment (Field Data row 44).", "for a young block they are multiplied by the canopy / age adjustment (see Kc values in section 3 of this tab)."),
       ("1) your own % of mature Kc (Questions tab; Field Data row 64)", "1) your own % of mature Kc (Questions tab, section 5)"),
       ("enter your own Kc values or your own adjustment for that block in section 3.", "enter your own Kc values or your own adjustment for that block in section 5 of the Questions tab."),
       ("or local UC values (see each crop's note);", "or local UC values;"),
       ("If Irrigation amount on Field Data is Refill to field capacity", "If \"How much water to put on each time?\" on the Questions tab is Refill to field capacity"),
       ("if Irrigation amount on Field Data is Refill to field capacity", "if \"How much water to put on each time?\" on the Questions tab is Refill to field capacity"),
       ("Net to apply ÷ the application efficiency on Field Data.", "Net to apply ÷ the application efficiency (Questions tab, section 3)."),
       ("the only difference is the ETo used for the refill amount (below).", "the differences are the one-day look-ahead in the trigger and the ETo used for today's expected crop water use (yesterday's ETo, below)."),
       ("(Crops tab; your own value in the Irrigation target block)", "(Crops tab; your own value in section 3 of the Questions tab)")]
log = []
for ref, t in NEW.items():
    x = set_s(x, ref, t); log.append(ref)
H = [0] * len(SUB)
def fix(t):
    for i, (o, n) in enumerate(SUB):
        if o in t: t = t.replace(o, n); H[i] += 1
    return t
x = re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)', lambda m: m.group(1) + html.escape(fix(html.unescape(m.group(2))), quote=False) + m.group(3), x)
if os.path.exists(P('xl/sharedStrings.xml')):
    ss = rd(P('xl/sharedStrings.xml')); ss2 = re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)', lambda m: m.group(1) + html.escape(fix(html.unescape(m.group(2))), quote=False) + m.group(3), ss)
    if ss2 != ss: wr(P('xl/sharedStrings.xml'), ss2)
if MODE == 'analysis':   # dark green swatch for B32
    st = rd(P('xl/styles.xml')); s0 = int(style_at(x, 'B32'))
    fills = re.search(r'<fills count="(\d+)">(.*?)</fills>', st, re.S); nf = int(fills.group(1))
    st = st.replace(fills.group(0), f'<fills count="{nf+1}">' + fills.group(2) + '<fill><patternFill patternType="solid"><fgColor rgb="FF2E7D32"/><bgColor indexed="64"/></patternFill></fill></fills>')
    xm = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', st, re.S); xfs = re.findall(r'<xf [^>]*?(?:/>|>.*?</xf>)', xm.group(2), re.S)
    nx = re.sub(r'fillId="\d+"', f'fillId="{nf}"', xfs[s0]); nx = nx if 'applyFill' in nx else nx.replace('<xf ', '<xf applyFill="1" ', 1)
    xfs.append(nx); st = st.replace(xm.group(0), f'<cellXfs count="{len(xfs)}">' + ''.join(xfs) + '</cellXfs>'); wr(P('xl/styles.xml'), st)
    x = re.sub(r'(<c r="B32"[^>]*?)\ss="\d+"', lambda m: m.group(1) + f' s="{len(xfs)-1}"', x, 1)
wr(sp, x)
tmp = OUT + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, files in os.walk(d):
        for fn in files:
            full = os.path.join(root, fn); o.write(full, os.path.relpath(full, d))
os.replace(tmp, OUT); print(MODE, 'cells', len(log), 'subs', H)
