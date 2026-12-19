# Short hints on Questions + new Help tab (Vegetable/Field grower copy)
import sys, os, re, zipfile, tempfile, html, math, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5'); from xmlh import set_s, set_f, style_at, CELL
from rowins import insert_row
import openpyxl
SRC, OUT, MODE, CROP = sys.argv[1:5]       # MODE grower|analysis, CROP veg|tree
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d); P = lambda p: os.path.join(d, p)
rd = lambda p: open(p, encoding='utf8').read()
def wr(p, s): open(p, 'w', encoding='utf8').write(s)
esc = lambda s: html.escape(s, quote=False)
def sheets():
    wb = rd(P('xl/workbook.xml')); rels = rd(P('xl/_rels/workbook.xml.rels'))
    return {html.unescape(m.group(1)): P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % m.group(2), rels).group(1).replace('/xl/', ''))
            for m in re.finditer(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb)}
SH = sheets(); W = openpyxl.load_workbook(SRC); Q = W['Questions']; QLw = W['QLists']
SOIL0 = int(re.search(r'QLists!\$F\$(\d+)', W.defined_names['QL_Soils'].attr_text).group(1)); SYS0 = int(re.search(r'QLists!\$F\$(\d+)', W.defined_names['QL_Sys'].attr_text).group(1))
lab = {str(Q.cell(r, 1).value or '').strip(): r for r in range(1, Q.max_row + 1)}
def qr(*labels):
    for l in labels:
        if l in lab: return lab[l]
    raise KeyError(labels)
# ---------------- Help tab content ----------------
FIELD = 'field' if CROP == 'veg' else 'block'
SEC = []   # (anchor, title, rows[(label, text|('f',formula))], back-to question row)
SEC.append(('season', '1.  The season', [
  ('Season start', "The first day the workbook tracks. The file covers one year (366 days) from this date. " + ("Use 01/01 for crops planted in winter, spring or summer, and 11/01 for fall-planted crops (winter wheat, onion, garlic), so the file runs through their harvest." if CROP == 'veg' else "For tree and vine crops, start on 01/01: the season runs from leafout to leaf drop (citrus and olive: all year).")),
  ('Small rain', "Very light rain only wets the leaves and the soil surface and doesn't soak in, so rain below this amount is ignored (blank = 0.10 inch). Enter 0 to count all rain."),
  ('Effective rainfall', "The share of the rain that soaks in (blank = 100%). Use less if some rain runs off your fields."),
], qr('When does the season start? (month/day/year)')))
soil_rows = [('Step 1 – Ball', "Wet a handful of soil until it feels like putty and squeeze it. If it doesn't hold together in a ball, it is sand."),
  ('Step 2 – Ribbon', "Push the soil out between your thumb and finger to make a ribbon, and note how long it gets before it breaks: no ribbon = loamy sand; weak = under 1 inch; medium = 1–2 inches; strong = over 2 inches."),
  ('Step 3 – Grit', "Rub a very wet pinch in your palm: very gritty = a sandy soil; very smooth = a silty soil; neither = loam, clay loam or clay."),
  ('HDR', 'Soil', 'How it feels  ·  available water')]
for i in range(12):
    r = SOIL0 + i; lr = 4 + i
    soil_rows.append((('f', f'QLists!B{r}'), ('f', f'IF(QLists!B{r}="","",IFERROR(VLOOKUP(QLists!B{r},QLists!$J$60:$O$140,4,FALSE),"")&"  ·  "&TEXT(Lookups!E{lr},"0.00")&" in/ft")')))
soil_rows.append(('Not sure?', f"Check the MAGSA soil map or the free UC Davis SoilWeb app. If you have measured field capacity and wilting point, enter them in section 5 of the Questions tab – they replace the soil choice."))
soil_sec = ('soil', 'Soil feel test', soil_rows, qr('What is your soil like?'))
SEC.append(('soil', '2.  Soil feel test', soil_rows, qr('What is your soil like?')))
SEC.append(('start', '3.  Starting soil water', [
  ('Blank', "Yes – the soil is full (at field capacity), for example after " + ("a pre-irrigation or a wet winter." if CROP == 'veg' else "a wet winter.")),
  ('% full', "0–100: your estimate of how full the root zone is (100 = field capacity)."),
  ('Sensor reading', "Volumetric water content (vol %) averaged over the root zone, from a soil moisture sensor."),
  ('Deficit', "The inches needed to refill each foot of soil to field capacity, for example from a neutron probe."),
], qr('At planting, is the soil full of water?', 'At leafout, is the soil full of water?', 'At green-up, is the soil full of water?')))
sys_rows = [('', f"The system sets the typical application efficiency (you can change it in section 3). Drip and microsprinklers wet only part of the {FIELD}: enter the wetted share on the Questions tab (blank = 100%)."),
            ('HDR', 'System', 'What it looks like  ·  typical efficiency')]
for i in range(10):
    r = SYS0 + i; lr = 4 + i
    sys_rows.append((('f', f'QLists!B{r}'), ('f', f'IF(QLists!B{r}="","",IFERROR(UPPER(LEFT(VLOOKUP(QLists!B{r},QLists!$J$60:$O$140,4,FALSE),1))&MID(VLOOKUP(QLists!B{r},QLists!$J$60:$O$140,4,FALSE),2,200),"")&"  ·  "&TEXT(Lookups!H{lr},"0%"))')))
SEC.append(('system', '4.  Irrigation systems', sys_rows, qr('How do you irrigate this field?', 'How do you irrigate this block?')))
if CROP == 'tree':
    SEC.append(('young', '5.  Young blocks', [
      ('Block age', "Young trees and vines use less water and have shallower roots. Pick the leaf year (leave it blank if the orchard or vineyard is mature). The list ends the year before the crop is mature; each crop's values for each leaf year (% of mature water use and root depth limit) are on the Crops tab."),
      ('Ground shaded at midday', "Optional (section 5). If you measure the shade on the ground at midday, the adjustment uses it instead of the block age: % shaded × the crop's shade multiplier (Crops tab), up to 100%."),
      ('Your own % of mature Kc', "Optional (section 5). 1–100%. Replaces the age and shade answers, for example for a block with a small canopy."),
      ('Order used', "1) your own % of mature Kc; 2) ground shaded × shade multiplier; 3) the leaf-year %; 4) 100% (mature). The root depth limit always follows the leaf year."),
    ], qr('How old is the block?')))
SEC.append(('target', 'TGT_TITLE', [
  ('Root depth', "The depth you manage irrigation for. Use less than the recommended value for a shallow soil or a hard layer."),
  ('MAD', "Management Allowed Depletion: the share of the available water the crop uses before you irrigate. Lower = wetter soil and more frequent irrigation; higher than p allows some stress."),
  ('Efficiency', "The share of the water applied that is stored in the root zone; the rest runs off, drains below the roots or evaporates."),
], qr('Root depth to manage irrigation (inches)')))
SEC.append(('amount', 'AMT_TITLE', [
  ('Fixed amount (default)', "The same net amount every time: the target depletion (TAW × MAD). " + ("While the roots are growing it is smaller, then it stays the same from full cover. " if CROP == 'veg' else "") + "It suits a set run time."),
  ('Refill to field capacity', "This morning's depletion + today's expected crop water use, so the root zone is back at field capacity at the end of the day. It changes from one irrigation to the next; the Summary shows it each day (Net to apply). Useful for drip, microsprinklers and pivots, after a delayed irrigation, or when you check the soil with moisture sensors."),
], qr('How much water to put on each time?')))
SEC.append(('results', 'RES_TITLE', [
  ('Check', "Must say OK. Otherwise it says what to fix."),
  ('Target depletion', "Irrigate when about this much water has been used: TAW × MAD" + (" at full root depth" if CROP == 'veg' else "") + ", where TAW (total available water) = available water per foot × root depth × wetted area."),
  ('Gross', "The target depletion ÷ the irrigation efficiency – the water to put on, including losses."),
  ('Hours', "The gross inches converted to hours with the acres and the flow rate."),
], qr('Check')))
adv = [('Field capacity and wilting point', "Measured values in vol %, from a lab or the field. Enter both; they replace the soil choice."),
       ('Kc values', f"Your own crop coefficients (0.05–1.30) for this {FIELD}, for example for a thin or late-planted stand.")]
if CROP == 'veg':
    adv += [('Days with no irrigation before harvest', "0–30 days. In these days the Summary shows HARVEST SOON – no irrigation instead of IRRIGATE NOW. Enter 0 to get advice right up to harvest."),
            ('Initial root depth', "The root depth at planting. Roots stay at this depth until the end of the initial stage, then grow to the root depth to manage by full cover. Not deeper than the root depth to manage.")]
if CROP == 'tree':
    adv[1] = ('Kc values', "Your own crop coefficients (0.05–1.30) for this block, for a mature canopy. For a young block, use the age, shade or % answers instead (see Young blocks).")
    adv += [('Initial root depth', "The root-zone depth at the start of the season. For trees and vines it is normally the same as the root depth to manage.")]
if 'p – crop depletion threshold (%)' in lab:
    adv += [('p – crop depletion threshold', "10–80%. Water stress begins once this share of the available water is used (FAO RAW = TAW × p). Blank = the crop library value.")]
SEC.append(('advisor', 'ADV_TITLE', adv, qr('Measured field capacity (vol %)')))
# number the sections
for i, sec in enumerate(SEC):
    t = {'TGT_TITLE': 'Your irrigation target', 'AMT_TITLE': 'Fixed amount or refill?', 'RES_TITLE': 'Results', 'ADV_TITLE': 'For growers & advisors'}.get(sec[1], sec[1].split('.  ', 1)[-1])
    SEC[i] = (sec[0], f'{i+1}.  {t}', sec[2], sec[3])
if CROP == 'alf':
    SEC = []
    SEC.append(('season', 'The season', [
      ('Season start', "The first day the workbook tracks. The file covers one year (366 days) from this date. 01/01 works for established alfalfa and also covers a spring planting."),
      ('Small rain', "Very light rain only wets the leaves and the soil surface and doesn't soak in, so rain below this amount is ignored (blank = 0.10 inch). Enter 0 to count all rain."),
      ('Effective rainfall', "The share of the rain that soaks in (blank = 100%). Use less if some rain runs off your fields."),
      ('Regrowth share', "Full cover is reached at this share of each cutting cycle (blank = 50%, the UC model). Enter 0 to use a fixed number of days from cutting to full cover instead (section 6)."),
    ], qr('When does the season start? (month/day/year)')))
    SEC.append(soil_sec)
    SEC.append(('start', 'Starting soil water', [
      ('Blank', "Yes – the soil is full (at field capacity), for example after a pre-irrigation or a wet winter."),
      ('% full', "0–100: your estimate of how full the root zone is (100 = field capacity)."),
      ('Sensor reading', "Volumetric water content (vol %) averaged over the root zone, from a soil moisture sensor."),
      ('Deficit', "The inches needed to refill each foot of soil to field capacity, for example from a neutron probe."),
    ], qr('At green-up, is the soil full of water?')))
    SEC.append(('system', 'Irrigation systems', sys_rows + [('Border / flood set time', "Optional: the hours to irrigate the whole field. With the acres and the flow rate, it gives the water per irrigation used for the last irrigation before a cutting.")], qr('How do you irrigate this field?')))
    SEC.append(('target', 'Your irrigation target', [
      ('Root depth', "The depth you manage irrigation for. Use less than the recommended value for a shallow soil or a hard layer."),
      ('MAD', "Management Allowed Depletion: the share of the available water the crop uses before you irrigate. Lower = wetter soil and more frequent irrigation; higher than p allows some stress."),
      ('Efficiency', "The share of the water applied that is stored in the root zone; the rest runs off, drains below the roots or evaporates."),
    ], qr('Root depth to manage irrigation (inches)')))
    SEC.append(('amount', 'Refill or fixed amount?', [
      ('Refill to field capacity (default)', "This morning's depletion + today's expected crop water use, so the root zone is back at field capacity at the end of the day. It changes from one irrigation to the next; the Summary shows it each day (Net to apply). For alfalfa it fills the root zone before each dry-down for a cutting, when the field can't be irrigated for a while."),
      ('Fixed amount', "The same net amount every time: the target depletion (TAW × MAD). It suits a set run time. On the last irrigation before a cutting it is no more than the depletion that morning."),
    ], qr('How much water to put on each time?')))
    SEC.append(('cuttings', 'Irrigating around cuttings', [
      ('Cutting dates', "Enter each field's cutting dates on the Cuttings tab; a date after the latest weather date is a planned cutting. The Summary uses them to plan the last irrigation before each cutting."),
      ('Last day before a cutting', "The field must dry before cutting, and hay lying on the field can't be irrigated. On the last day you can irrigate: blank = irrigate if the soil can take half a set (recommended); or irrigate only if it can take a full set; always irrigate; or never – let the field dry. You can also enter your own share of a set (10–100%)."),
      ('Dry-down days', "Days for the field to dry before cutting (blank = the typical value from the Crops tab). Last day to irrigate = next cutting − dry-down days − 1."),
      ('Hay on the field', "Days the hay lies on the field after cutting; no irrigation until the bales are off (blank = typical)."),
    ], qr('On the last day you can irrigate before a cutting:')))
    SEC.append(('results', 'Results', [
      ('Check', "Must say OK. Otherwise it says what to fix."),
      ('Target depletion', "Irrigate when about this much water has been used: TAW × MAD at full root depth, where TAW (total available water) = available water per foot × root depth × wetted area."),
      ('Gross', "The target depletion ÷ the irrigation efficiency – the water to put on, including losses."),
      ('Hours', "The gross inches converted to hours with the acres and the flow rate."),
      ('Note', "A young stand can't hold a full irrigation yet: the target is smaller until the roots reach full depth."),
    ], qr('Check')))
    SEC.append(('advisor', 'For growers & advisors', [
      ('Field capacity and wilting point', "Measured values in vol %, from a lab or the field. Enter both; they replace the soil choice."),
      ('Kc values', "Your own crop coefficients (0.05–1.30): just after cutting, at full cover and just before cutting."),
      ('Regrowth days', "Days at low Kc after cutting (0–30), days from cutting to full cover (1–60, used when the regrowth share is 0), and days before cutting that Kc starts to fall (0–30)."),
      ('Initial root depth', "The root depth at planting or green-up; not deeper than the root depth to manage. Established stands start at full depth."),
      ('p – crop depletion threshold', "10–80%. Water stress begins once this share of the available water is used (FAO RAW = TAW × p). Blank = the crop library value."),
    ], qr('Measured field capacity (vol %)')))
    SEC = [(k, f'{i+1}.  {t}', it, qrow) for i, (k, t, it, qrow) in enumerate(SEC)]
# ---------------- styles from Instructions ----------------
ix = rd(SH['Instructions'])
S = {k: style_at(ix, ref) for k, ref in (('title', 'B1'), ('head', 'B30'), ('headc', 'C30'), ('label', 'B17'), ('body', 'C17'), ('link', 'B28'))}
rows = []; names = {}; r = 1
def cell(ref, val, st, f=False):
    sa = f' s="{st}"' if st else ''
    if val is None or val == '': return f'<c r="{ref}"{sa}/>'
    if f: return f'<c r="{ref}"{sa} t="str"><f>{esc(val)}</f></c>'
    return f'<c r="{ref}"{sa} t="inlineStr"><is><t xml:space="preserve">{esc(val)}</t></is></c>'
def height(b, c):
    lb = 1 if isinstance(b, tuple) else math.ceil(len(b) / 26 or 1); lc = 1 if isinstance(c, tuple) else math.ceil(len(c) / 95 or 1)
    return max(lb, lc) * 15 + 3
rows.append(f'<row r="1" ht="30" customHeight="1">{cell("B1", "Help – more about the Questions", S["title"])}{cell("C1", "", S["title"])}</row>')
rows.append(f'<row r="2" ht="20" customHeight="1">{cell("B2", "Each part goes with a question on the Questions tab. Click ← Back to Questions to return to it.", S["body"])}</row>')
merges = ['B1:C1', 'B2:C2']; r = 4
for key, title, items, qrow in SEC:
    names[f'HC_{key}'] = f'Help!$B${r}'; names[f'QC_{key}'] = f'Questions!$A${qrow}'
    rows.append(f'<row r="{r}" ht="24" customHeight="1">{cell(f"B{r}", title, S["head"])}{cell(f"C{r}", "", S["headc"])}</row>'); r += 1
    for it in items:
        if it[0] == 'HDR':
            rows.append(f'<row r="{r}" ht="18" customHeight="1">{cell(f"B{r}", it[1], S["label"])}{cell(f"C{r}", it[2], S["label"])}</row>'); r += 1; continue
        b, c = it
        if b == '': merges.append(f'B{r}:C{r}'); bx = cell(f'B{r}', c, S['body']); cx = cell(f'C{r}', '', S['body']); ht = math.ceil(len(c) / 120) * 15 + 3
        else:
            bx = cell(f'B{r}', b[1], S['label'], True) if isinstance(b, tuple) else cell(f'B{r}', b, S['label'])
            cx = cell(f'C{r}', c[1], S['body'], True) if isinstance(c, tuple) else cell(f'C{r}', c, S['body']); ht = height(b, c)
        rows.append(f'<row r="{r}" ht="{ht}" customHeight="1">{bx}{cx}</row>'); r += 1
    rows.append(f'<row r="{r}" ht="16.5" customHeight="1">{cell(f"B{r}", f"HYPERLINK(\"#QC_{key}\",\"← Back to Questions\")", S["link"], True)}</row>'); r += 2
sheet = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
         f'<sheetPr><tabColor rgb="FF81C784"/><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:C{r}"/><sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews>'
         '<sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="1" width="2" customWidth="1"/><col min="2" max="2" width="30" customWidth="1"/><col min="3" max="3" width="95" customWidth="1"/></cols>'
         f'<sheetData>{"".join(rows)}</sheetData><mergeCells count="{len(merges)}">' + ''.join(f'<mergeCell ref="{m}"/>' for m in merges) + '</mergeCells>'
         '<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/><pageSetup orientation="portrait" fitToHeight="0"/></worksheet>')
n = 1
while os.path.exists(P(f'xl/worksheets/sheet{n}.xml')): n += 1
wr(P(f'xl/worksheets/sheet{n}.xml'), sheet)
ct = rd(P('[Content_Types].xml')); wr(P('[Content_Types].xml'), ct.replace('</Types>', f'<Override PartName="/xl/worksheets/sheet{n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'))
rels = rd(P('xl/_rels/workbook.xml.rels')); rid = 'rId' + str(max(int(i) for i in re.findall(r'Id="rId(\d+)"', rels)) + 1)
wr(P('xl/_rels/workbook.xml.rels'), rels.replace('</Relationships>', f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{n}.xml"/></Relationships>'))
wb = rd(P('xl/workbook.xml'))
tags = re.findall(r'<sheet [^>]*/>', wb); qpos = [i for i, t in enumerate(tags) if 'name="Questions"' in t][0]; pos = qpos + 1
sid = max(int(i) for i in re.findall(r'<sheet [^>]*sheetId="(\d+)"', wb)) + 1
wb = wb.replace(tags[qpos], tags[qpos] + f'<sheet name="Help" sheetId="{sid}" r:id="{rid}"/>', 1)
wb = re.sub(r'localSheetId="(\d+)"', lambda m: f'localSheetId="{int(m.group(1)) + (1 if int(m.group(1)) >= pos else 0)}"', wb)
wb = re.sub(r'activeTab="(\d+)"', lambda m: f'activeTab="{int(m.group(1)) + (1 if int(m.group(1)) >= pos else 0)}"', wb)
dn = ''.join(f'<definedName name="{k}">{v}</definedName>' for k, v in sorted(names.items()))
wb = wb.replace('<definedNames>', '<definedNames>' + dn, 1)
wr(P('xl/workbook.xml'), wb)
# ---------------- Questions: short hints ----------------
L = lambda key, text: ('L', key, text)
HINT = {
 'When does the season start? (month/day/year)': L('season', "Required. Usually 01/01" + ("; 11/01 for fall-planted crops." if CROP == 'veg' else ".") + " → More"),
 'Where do you get your daily weather (ETo and rain)?': "Optional note, e.g. MAGSA weather station Zone 1.",
 'Ignore rain smaller than (inches)': "Blank = 0.10 in. Enter 0 to count all rain.",
 'Effective rainfall: share of the rain that soaks in (%)': "Blank = 100%. Less if rain runs off.",
 'What do you call this field?': "Each field needs its own name.",
 'What do you call this block?': "Each block needs its own name.",
 'How many acres are irrigated?': "Optional. Needed for gallons, acre-feet and hours.",
 'What crop is in this field?': "Pick from the list.", 'What crop is in this block?': "Pick from the list.",
 'Planting date (month/day/year)': "Blank = the typical date (grey row below).",
 'Expected harvest date (month/day/year)': "Blank = the typical date (grey row below).",
 'What is your soil like?': L('soil', "Check the MAGSA soil map. Not sure? → Soil feel test"),
 'At planting, is the soil full of water?': L('start', "Blank = full. → Other options"),
 'At leafout, is the soil full of water?': L('start', "Blank = full. → Other options"),
 '      If not full, enter your number': L('start', "% full, sensor vol %, or deficit in/ft. → How"),
 'How do you irrigate this field?': L('system', "Sets the typical efficiency. → Irrigation systems"),
 'How do you irrigate this block?': L('system', "Sets the typical efficiency. → Irrigation systems"),
 '      Drip or microsprinkler: area wetted by irrigation (%)': "Drip and microsprinklers only. Blank = 100%.",
 'Flow rate while this field runs': "Optional. Needed for runtime and hours.",
 'Flow rate while this block runs': "Optional. Needed for runtime and hours.",
 'Flow rate unit (if a flow rate is given above)': "Blank = gpm.",
 'Root depth to manage irrigation (inches)': L('target', "Less for a shallow soil or hard layer. → More"),
 'Management Allowed Depletion (MAD), %': "Lower = wetter soil, more frequent irrigation.",
 'Irrigation application efficiency (%)': "Share of the water applied kept in the root zone.",
 'How much water to put on each time?': L('amount', "Blank = fixed amount (default). → Fixed or refill?"),
 'Check': "Must say OK; otherwise it says what to fix.",
 'Irrigate when about this much water has been used (inches)': L('results', "TAW × MAD" + (" at full root depth" if CROP == 'veg' else "") + ". → Results"),
 'Water to put on each time (inches, gross)': "The amount above ÷ irrigation efficiency.",
 'Hours per irrigation': "Needs the acres and the flow rate.",
 'Measured field capacity (vol %)': L('advisor', "Enter with the wilting point. → More"),
 'Measured wilting point (vol %)': "Must be smaller than field capacity.",
 'Days with no irrigation before harvest': L('advisor', "0 to 30 days. → More"),
 'Initial root depth (inches)': L('advisor', "Root depth at planting. → Root growth") if CROP == 'veg' else "Normally the same as the root depth to manage.",
 'How old is the block?': L('young', "Blank = mature. → Young blocks"),
 'Leafout date (month/day/year)': "Blank = the typical date (grey row below). Citrus, olive: blank.",
 'End of season – leaf drop (month/day/year)': "Blank = the typical date (grey row below).",
 'Ground shaded at midday (%) – optional': L('young', "Replaces the block age. → Young blocks"),
 'Canopy / age adjustment – your value (% of mature Kc)': L('young', "1–100%. Replaces age and shade. → Young blocks"),
 'p – crop depletion threshold (%)': L('advisor', "10–80%. Stress begins beyond this share. → More"),
 'Last irrigation date – optional (month/day/year)': "Blank = irrigate until the end of the season.",
 'Kc at leafout': "0.05 to 1.30.",
 'Alfalfa regrowth: full cover at this share of each cutting cycle (%)': L('season', "Blank = 50% (UC model). → More"),
 'Green-up date, or planting date for a new stand (month/day/year)': "Blank = the typical date (grey row below).",
 'End of season – after the last cutting (month/day/year)': "Blank = the typical date (grey row below).",
 'At green-up, is the soil full of water?': L('start', "Blank = full. → Other options"),
 'Border / flood: hours to irrigate the whole field': L('system', "Optional. For the last irrigation before a cutting. → More"),
 'On the last day you can irrigate before a cutting:': L('cuttings', "Blank = irrigate if the soil can take half a set. → Cuttings"),
 'Or: irrigate only if the soil can take at least this share of a set (%)': "Optional, 10–100. Replaces the answer above.",
 'Days for the field to dry before cutting': L('cuttings', "Blank = the typical number (grey row below). → Cuttings"),
 'Days the hay lies on the field after cutting': "No irrigation until the bales are off. Blank = typical.",
 'Note': "A young stand can't hold a full irrigation yet.",
 'Kc just after cutting': "0.05 to 1.30.", 'Kc just before cutting': "0.05 to 1.30.",
 'Regrowth: days at low Kc after cutting': L('advisor', "0 to 30 days. → More"),
 'Regrowth: days from cutting to full cover': "1 to 60 days. Used when the regrowth share is 0.",
 'Days before cutting that Kc starts to fall': "0 to 30 days.", 'Kc at end of season': "0.05 to 1.30.", 'Kc initial': "0.05 to 1.30.", 'Kc full cover (peak)': "0.05 to 1.30.", 'Kc end': "0.05 to 1.30.",
}
if CROP == 'alf':
    HINT['How much water to put on each time?'] = L('amount', "Blank = refill to field capacity (default). → Refill or fixed?")
    HINT['Initial root depth (inches)'] = L('advisor', "Not deeper than the root depth to manage. → More")
    HINT['Irrigate when about this much water has been used (inches)'] = L('results', "TAW × MAD at full root depth. → Results")
q = rd(SH['Questions']); qs = rd(P('xl/styles.xml'))
lstyle = None
done = []
# amount row: same cell styles as the efficiency row (input cells yellow)
ra, re_ = lab['How much water to put on each time?'], lab['Irrigation application efficiency (%)']
for c in 'ACDEFG':
    stc = style_at(q, f'{c}{re_}'); m = CELL(f'{c}{ra}').search(q)
    if m and stc: q = q[:m.start()] + re.sub(r'^(<c r="[A-Z]+\d+")([^>]*?)(\ss="\d+")?', lambda mm: mm.group(1) + mm.group(2) + f' s="{stc}"', m.group(0), 1) + q[m.end():]
q = re.sub(r'(<c r="B%d"[^>]*?)\ss="\d+"' % ra, lambda mm: mm.group(1) + f' s="{style_at(q, f"B{re_}")}"', q, 1)
for label, h in HINT.items():
    label = label.strip()
    if label not in lab: continue
    r = lab[label]
    if isinstance(h, tuple):
        st = style_at(q, f'B{r}')
        if lstyle is None:   # B style + blue underlined font
            fonts = re.search(r'<fonts count="(\d+)"[^>]*>(.*?)</fonts>', qs, re.S); fl = re.findall(r'<font>.*?</font>|<font/>', fonts.group(2), re.S)
            xm = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', qs, re.S); xfs = re.findall(r'<xf [^>]*?(?:/>|>.*?</xf>)', xm.group(2), re.S)
            base = xfs[int(st or 0)]; fid = int(re.search(r'fontId="(\d+)"', base).group(1)); bf = fl[fid]
            nf = re.sub(r'<color [^>]*/>', '', bf).replace('<font>', '<font><u/>', 1).replace('</font>', '<color rgb="FF0563C1"/></font>')
            qs = qs.replace(fonts.group(0), f'<fonts count="{len(fl)+1}"' + fonts.group(0)[len(f'<fonts count="{fonts.group(1)}"'):].replace('</fonts>', nf + '</fonts>'))
            nx = re.sub(r'fontId="\d+"', f'fontId="{len(fl)}"', base); nx = nx if 'applyFont' in nx else nx.replace('<xf ', '<xf applyFont="1" ', 1)
            xm = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', qs, re.S); xfs.append(nx)
            qs = qs.replace(xm.group(0), f'<cellXfs count="{len(xfs)}">' + ''.join(xfs) + '</cellXfs>'); lstyle = str(len(xfs) - 1)
        q = set_f(q, f'B{r}', f'HYPERLINK("#HC_{h[1]}","{h[2]}")', style=lstyle)
        text = h[2]
    else:
        q = set_s(q, f'B{r}', h); text = h
    # row height: one or two lines
    lines = max(math.ceil(len(label.strip()) / 44), math.ceil(len(text) / 40), 1)
    ht = 16.5 if lines == 1 else 30
    q = re.sub(r'<row r="%d"([^>]*)>' % r, lambda m: f'<row r="{r}"' + re.sub(r'\s(?:ht|customHeight)="[^"]*"', '', m.group(1)) + f' ht="{ht}" customHeight="1">', q, 1)
    done.append(r)
a2 = Q['A2'].value
if '→' not in a2: q = set_s(q, 'A2', a2 + " Blue links (→) open the Help tab.")
wr(SH['Questions'], q); wr(P('xl/styles.xml'), qs)
# ---------------- shorter dropdown choices ----------------
x = rd(SH['QLists']); old = {}
for r in list(range(SOIL0, SOIL0 + 12)) + list(range(SYS0, SYS0 + 10)):
    lbl = QLw[f'B{r}'].value
    x = set_f(x, f'C{r}', f'IF(B{r}="","",B{r})')
a1, a2 = [int(v) for v in re.findall(r'\$F\$(\d+)', W.defined_names['QL_Amt'].attr_text)]
NEWAMT = 'Fixed amount (default)'; OLDAMT = QLw[f'C{a1}'].value; OLDREF = QLw[f'C{a2}'].value
if CROP != 'alf': x = set_s(x, f'C{a1}', NEWAMT); x = set_s(x, f'C{a2}', 'Refill to field capacity')
else: OLDAMT = OLDREF = '\x00'
wr(SH['QLists'], x)
# stored answers: "Name – description" -> "Name"
nrep = 0
for root, _, fs in os.walk(d):
    for fn in fs:
        if fn.endswith('.xml') and ('worksheets' in root or fn == 'sharedStrings.xml') and 'sheet' + str(n) + '.xml' != fn:
            p = os.path.join(root, fn); s = rd(p)
            def rep(m):
                global nrep
                t = html.unescape(m.group(2)); new = None
                if t == OLDAMT: new = NEWAMT
                elif t == OLDREF: new = 'Refill to field capacity'
                elif ' – ' in t:
                    head = t.split(' – ')[0]
                    names_ok = {str(W['Lookups'].cell(rr, 1).value) for rr in range(4, 16)} | {str(W['Lookups'].cell(rr, 7).value) for rr in range(4, 14)}
                    if head in names_ok and ('ribbon' in t or 'ball' in t or 'water' in t or 'sprinkler' in t or 'drip' in t.lower() or 'furrow' in t.lower() or 'tubing' in t or 'machine' in t): new = head
                if new: nrep += 1; return m.group(1) + esc(new) + m.group(3)
                return m.group(0)
            s2 = re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)', rep, s)
            if s2 != s: wr(p, s2)
wb = rd(P('xl/workbook.xml')); wb = re.sub(r'<calcPr([^>]*)/>', lambda m: '<calcPr' + re.sub(r'\sfullCalcOnLoad="\d"', '', m.group(1)) + ' fullCalcOnLoad="1"/>', wb); wr(P('xl/workbook.xml'), wb)
tmp = OUT + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, fs in os.walk(d):
        for fn in fs: o.write(os.path.join(root, fn), os.path.relpath(os.path.join(root, fn), d))
os.replace(tmp, OUT); print('Help rows', r, '| hints', len(done), '| answers shortened', nrep, '| names', len(names))
