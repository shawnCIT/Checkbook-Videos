import sys, os, re, zipfile, tempfile, html, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5'); from xmlh import set_f, set_s, style_at, CELL, add_cell
SRC, OUT = sys.argv[1:3]; ML = 'Multilingual' in SRC
d = tempfile.mkdtemp(); z = zipfile.ZipFile(SRC); z.extractall(d); P = lambda p: os.path.join(d, p)
wbx = open(P('xl/workbook.xml'), encoding='utf8').read(); rels = open(P('xl/_rels/workbook.xml.rels'), encoding='utf8').read()
def path(n):
    rid = re.search(r'<sheet [^>]*name="%s"[^>]*r:id="([^"]+)"' % re.escape(n), wbx).group(1)
    return P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', ''))
rd = lambda p: open(p, encoding='utf8').read()
def wr(p, s): open(p, 'w', encoding='utf8').write(s)
def set_n(x, ref, v, style=None):
    m = CELL(ref).search(x); st = f' s="{style}"' if style is not None else (re.search(r'\ss="\d+"', m.group(1)).group(0) if m and re.search(r'\ss="\d+"', m.group(1)) else '')
    new = f'<c r="{ref}"{st}><v>{v}</v></c>'
    return x[:m.start()] + new + x[m.end():] if m else add_cell(x, ref, new)
def set_blank(x, ref, style):
    m = CELL(ref).search(x); new = f'<c r="{ref}" s="{style}"/>'
    return x[:m.start()] + new + x[m.end():] if m else add_cell(x, ref, new)
L = lambda n: ['', '1st', '2nd', '3rd', '4th', '5th', '6th', '7th', '8th'][n]
COLS_PCT = ['R', 'S', 'T', 'U', 'V', 'W', 'X', 'Y']; COLS_ROOT = ['Z', 'AA', 'AB', 'AC', 'AD', 'AE', 'AF', 'AG']
# ---------------- Crops
sp = path('Crops'); x = rd(sp)
h, num, txt, ui, uit = style_at(x, 'O4'), style_at(x, 'K5'), style_at(x, 'O5'), style_at(x, 'K20'), style_at(x, 'O20')
HDR = {'P': 'Young block: shade multiplier (share of mature water use = multiplier × share of ground shaded at midday, up to 100%)',
       'Q': 'Mature from (leaf year)'}
for i, c in enumerate(COLS_PCT): HDR[c] = f'{L(i+1)} leaf: % of mature water use'
for i, c in enumerate(COLS_ROOT): HDR[c] = f'{L(i+1)} leaf: root depth limit (in)'
HDR['AH'] = 'Young block: source / notes'
for c, t in HDR.items(): x = set_s(x, f'{c}4', t, style=h)
GEN = ([30, 50, 85], [18, 36, 48])
SRC_GEN = ("No crop-specific UC leaf-year table found: % of mature water use uses the general UC young-orchard values (walnut table, UCCE: 1st leaf 30%, 2nd 50%, 3rd 85%, 4th 100%) – better, type the share of ground shaded at midday on the Questions tab. "
           "Root depth limits 18 / 36 / 48 in (UC young-orchard guidance: about 0.5–3 ft in the 1st leaf, 2–4 ft in the 2nd, 3–5 ft in the 3rd). Change any value to suit your block.")
ROWS = {
 'Almond': (2, 5, [40, 55, 75, 90], [18, 36, 48], "Almond: portion of mature ETc 0.40, 0.55, 0.75, 0.90 in years 1–4 (UCCE Merced, Irrigation and Nutrient Management of Young Orchards, ch. 4); water use rose until the 4th year (Drechsler, Fulton & Kisekka 2022, Irrigation Science 40:379–395). Root depth limits 18 / 36 / 48 in from UC young-orchard guidance (2nd leaf about 2–4 ft, 3rd leaf 3–5 ft); none for the 4th leaf (the crop's maximum). Shade rule: UC 2 : 1 (20% shade = about 40% of mature use)."),
 'Pistachio': (2, 9, [10, 20, 30, 40, 52, 65, 78, 90], [18, 36, 48], "Pistachio, drip: 0.1, 0.2, 0.3, 0.4, 0.52, 0.65, 0.78, 0.90 of mature ETc in the 1st–8th leaf, 1.0 from the 9th leaf (UCCE Merced, Irrigation and Nutrient Management of Young Orchards, ch. 5; Sanden). Fanjet microsprinkler (more wetted soil): 0.40 in the 1st leaf, 0.52 in the 3rd, 0.65 in the 5th, 0.78 in the 7th, 0.90 in the 8th – type these for a microsprinkler block. UC: there is no Kc curve for young pistachio. Root depth limits 18 / 36 / 48 in: general UC young-orchard guidance (not pistachio-specific); none from the 4th leaf."),
 'Walnut': (2, 4, [30, 50, 85], [18, 36, 48], "Walnut: 30%, 50%, 85% of mature ETc in the 1st–3rd leaf, 100% from the 4th leaf (UCCE, Water and Nutrient Management in Non-Bearing Walnuts; Fulton). Shade table (same source): 20% shade = 41%, 40% = 67%, 60% = 92%, 70% = 100% (about 2 × shade). Root depth limits 18 / 36 / 48 in from UC young-orchard guidance."),
 'Olive': (2, 4, *GEN, "Olive: UC uses canopy cover instead of age – Kr = 2 × cover fraction below about 50–60% cover (UCCE Merced young-orchard handbook, ch. 6; UC Drought Management). Type the share of ground shaded at midday on the Questions tab. " + SRC_GEN),
 'Citrus (oranges)': (2, 4, *GEN, "Citrus: young-tree Kc is a fraction of mature Kc set by age and canopy cover (UCCE Merced young-orchard handbook, ch. 7) – type the share of ground shaded at midday on the Questions tab. " + SRC_GEN),
}
GRAPE = "Grapes: Kc = 0.017 × % shaded area (Williams & Ayars 2005, UC Kearney lysimeter), so the shade multiplier is 1.7 ÷ the crop's peak Kc (column D; it updates if you change Kc). Type the share of ground shaded at midday on the Questions tab – better than the leaf year for young vines. "
PEACH = "Stone fruit: UC Kearney lysimeter peach planting reached about 30% canopy cover by the end of the 2nd year and 50% in the 3rd (Johnson, UC Fruit Report); young-tree water use by tree volume: Johnson, Irrigating Young Trees. Type the share of ground shaded at midday on the Questions tab. "
names = {}
for r in range(5, 29):
    m = CELL(f'A{r}').search(x)
    if m: names[r] = re.sub('<[^>]+>', '', m.group(0))
import openpyxl
cr = openpyxl.load_workbook(SRC)['Crops']
for r in range(5, 29):
    nm = cr.cell(r, 1).value; grp = cr.cell(r, 2).value
    if r >= 20 or not nm:
        for c in ['P', 'Q'] + COLS_PCT + COLS_ROOT: x = set_blank(x, f'{c}{r}', ui)
        x = set_blank(x, f'AH{r}', uit); continue
    if nm in ROWS: mult, mat, pct, roots, note = ROWS[nm]
    elif nm.startswith('Grape'): mult, mat, pct, roots, note = None, 4, *GEN, GRAPE + SRC_GEN
    elif nm in ('Peach', 'Nectarine', 'Plum', 'Prune', 'Apricot', 'Cherry'): mult, mat, pct, roots, note = 2, 4, *GEN, PEACH + SRC_GEN
    else: mult, mat, pct, roots, note = 2, 4, *GEN, SRC_GEN
    x = set_f(x, f'P{r}', f'ROUND(1.7/MAX(0.1,N(D{r})),2)', style=num) if mult is None else set_n(x, f'P{r}', mult, style=num)
    x = set_n(x, f'Q{r}', mat, style=num)
    for i, c in enumerate(COLS_PCT): x = set_n(x, f'{c}{r}', pct[i], style=num) if i < len(pct) else set_blank(x, f'{c}{r}', num)
    for i, c in enumerate(COLS_ROOT): x = set_n(x, f'{c}{r}', roots[i], style=num) if i < len(roots) else set_blank(x, f'{c}{r}', num)
    x = set_s(x, f'AH{r}', note, style=txt)
x = x.replace('<col min="16" max="16379" width="8.7109375" style="81"/>',
              '<col min="16" max="16" width="14" style="81" customWidth="1"/><col min="17" max="17" width="10" style="81" customWidth="1"/><col min="18" max="33" width="9.5" style="81" customWidth="1"/><col min="34" max="34" width="90" style="81" customWidth="1"/><col min="35" max="16379" width="8.7109375" style="81"/>')
wr(sp, x)
# ---------------- QLists: new age list rows 2001-2009, count row 2011
sp = path('QLists'); x = rd(sp)
ES = ['Maduro (bloque adulto)', '1.ª hoja (plantado este año)'] + [f'{i}.ª hoja' for i in range(2, 9)]
PA = ['ਪੂਰਾ ਵੱਡਾ (ਬਾਲਗ ਬਲਾਕ)', 'ਪਹਿਲਾ ਸਾਲ (ਇਸ ਸਾਲ ਲਾਇਆ)', 'ਦੂਜਾ ਸਾਲ', 'ਤੀਜਾ ਸਾਲ', 'ਚੌਥਾ ਸਾਲ', 'ਪੰਜਵਾਂ ਸਾਲ', 'ਛੇਵਾਂ ਸਾਲ', 'ਸੱਤਵਾਂ ਸਾਲ', 'ਅੱਠਵਾਂ ਸਾਲ']
EN = ['Mature (full-size block)', '1st leaf (planted this year)'] + [f'{L(i)} leaf' for i in range(2, 9)]
KEY = ['(blank)'] + [f'{L(i)} leaf' for i in range(1, 9)]
for i in range(9):
    r = 2001 + i
    x = set_s(x, f'B{r}', KEY[i]); x = set_s(x, f'C{r}', EN[i])
    if ML:
        x = set_s(x, f'D{r}', ES[i]); x = set_s(x, f'E{r}', PA[i])
        x = set_f(x, f'F{r}', f'IF(INDEX(C{r}:E{r},1,$H$1)="",C{r},INDEX(C{r}:E{r},1,$H$1))')
    else: x = set_f(x, f'F{r}', f'C{r}')
x = set_s(x, 'A2011', 'ageListLen')
for c in 'CDEFG':
    x = set_f(x, f'{c}2011', f"IF('Field Data'!{c}$8=\"\",4,IFERROR(IF(ISNUMBER(INDEX(Crops!$Q$5:$Q$28,MATCH('Field Data'!{c}$8,Crops!$A$5:$A$28,0))),MAX(1,MIN(9,INDEX(Crops!$Q$5:$Q$28,MATCH('Field Data'!{c}$8,Crops!$A$5:$A$28,0)))),4),4))")
n0 = x.count('$59:$')
x = re.sub(r'\$([A-Z])\$59:\$\1\$62', r'$\1$2001:$\1$2009', x)
assert n0 and '$59:$' not in x.split('agePos')[1][:3000] if 'agePos' in x else True
wr(sp, x)
wbx = wbx.replace('<definedName name="QL_Age">QLists!$F$59:$F$62</definedName>', '<definedName name="QL_Age">QLists!$F$2001:$F$2009</definedName>')
wr(P('xl/workbook.xml'), wbx)
# ---------------- Questions dropdown
sp = path('Questions'); x = rd(sp)
m = re.search(r'(<dataValidation [^>]*sqref="C(\d+):G\2"[^>]*>)<formula1>QL_Age</formula1>', x); agerow = m.group(2)
x = x.replace(m.group(0), m.group(1) + '<formula1>OFFSET(QLists!$F$2001,0,0,QLists!C$2011,1)</formula1>')
wr(sp, x)
# ---------------- Field Data rows 62, 105, 106, 107
sp = path('Field Data'); x = rd(sp)
for c in 'CDEFG':
    k = f'MATCH({c}$8,Crops!$A$5:$A$28,0)'; n = f'IFERROR(MATCH({c}62,QLists!$B$2002:$B$2009,0),0)'
    mat = f'INDEX(Crops!$Q$5:$Q$28,{k})'
    young = f'AND({n}>0,OR(NOT(ISNUMBER({mat})),{n}<{mat}))'
    pct = f'INDEX(Crops!$R$5:$Y$28,{k},{n})'; root = f'INDEX(Crops!$Z$5:$AG$28,{k},{n})'
    mult = f'IFERROR(IF(ISNUMBER(INDEX(Crops!$P$5:$P$28,{k})),INDEX(Crops!$P$5:$P$28,{k}),2),2)'
    x = set_f(x, f'{c}62', f'IF(QLists!{c}215=0,IF(Questions!{c}{agerow}="","",Questions!{c}{agerow}),CHOOSE(QLists!{c}215,"","1st leaf","2nd leaf","3rd leaf","4th leaf","5th leaf","6th leaf","7th leaf","8th leaf"))')
    x = set_f(x, f'{c}105', f'IF({c}$6="","",IF(ISNUMBER({c}64),MAX(0.01,MIN(1,{c}64)),IF(ISNUMBER({c}63),MAX(0.01,MIN(1,{mult}*{c}63)),IF(IFERROR({young},FALSE),IFERROR(IF(ISNUMBER({pct}),MAX(0.01,MIN(1,{pct}/100)),1),1),1))))')
    x = set_f(x, f'{c}106', f'IF(IFERROR({young},FALSE),IFERROR(IF(ISNUMBER({root}),{root},""),""),"")')
    x = set_f(x, f'{c}107', f'IF({c}$6="","",IF(ISNUMBER({c}64),"Your value (row 64)",IF(ISNUMBER({c}63),"Ground shaded: "&TEXT({mult},"0.0#")&" × "&TEXT({c}63,"0%")&", up to 100%",IF(IFERROR({young},FALSE),{c}62&": "&TEXT({c}105,"0%")&" of mature water use (Crops tab)","Mature block"))))')
wr(sp, x)
# ---------------- texts
TX = [
 ("Young trees and vines use less water. Blank = 4th leaf or older (mature).", "Young trees and vines use less water and have shallower roots. Blank = mature. The list ends the year before the crop is mature; the values for each leaf year are on the Crops tab."),
 ("Los árboles y vides jóvenes usan menos agua. En blanco = 4.ª hoja o más (maduro).", "Los árboles y vides jóvenes usan menos agua y tienen raíces menos profundas. En blanco = maduro. La lista termina el año antes de que el cultivo sea maduro; los valores de cada año están en la pestaña Crops."),
 ("ਛੋਟੇ ਰੁੱਖ ਅਤੇ ਵੇਲਾਂ ਘੱਟ ਪਾਣੀ ਵਰਤਦੇ ਹਨ। ਖਾਲੀ = ਚੌਥਾ ਸਾਲ ਜਾਂ ਵੱਧ (ਪੂਰਾ ਵੱਡਾ)।", "ਛੋਟੇ ਰੁੱਖ ਅਤੇ ਵੇਲਾਂ ਘੱਟ ਪਾਣੀ ਵਰਤਦੇ ਹਨ ਅਤੇ ਉਨ੍ਹਾਂ ਦੀਆਂ ਜੜ੍ਹਾਂ ਘੱਟ ਡੂੰਘੀਆਂ ਹੁੰਦੀਆਂ ਹਨ। ਖਾਲੀ = ਪੂਰਾ ਵੱਡਾ। ਸੂਚੀ ਫ਼ਸਲ ਦੇ ਪੂਰਾ ਵੱਡਾ ਹੋਣ ਤੋਂ ਇੱਕ ਸਾਲ ਪਹਿਲਾਂ ਖ਼ਤਮ ਹੁੰਦੀ ਹੈ; ਹਰ ਸਾਲ ਦੇ ਮੁੱਲ Crops ਟੈਬ 'ਤੇ ਹਨ।"),
 ("Young blocks: the maximum root depth is limited by the leaf year (UC: 1st leaf 18 in, 2nd leaf 36 in, 3rd leaf 48 in). Mature block: no limit – the crop's maximum root depth.",
  "Young blocks: the maximum root depth is limited by the leaf year (Crops tab, columns Z–AG; library defaults 18, 36 and 48 in for the 1st–3rd leaf). Mature block or a blank limit: the crop's maximum root depth."),
 ("Pick 1st, 2nd or 3rd leaf for a young orchard or vineyard. Blank = 4th leaf or older (mature). Sets the canopy / age adjustment (UC: 1st leaf 30%, 2nd 50%, 3rd 85% of mature Kc) and the root depth limit (row 46).",
  "Pick the leaf year for a young orchard or vineyard (the list ends the year before the crop is mature – Crops tab, column Q). Blank = mature. Sets the canopy / age adjustment (Crops tab, columns R–Y: % of mature water use) and the root depth limit (row 46)."),
 ("Young blocks: pick the leaf year on the Field Data tab (row 62) – the maximum root depth is limited to 18 in in the 1st leaf, 36 in in the 2nd leaf and 48 in in the 3rd leaf (UC Cooperative Extension: roots about 0.5–3 ft deep in the 1st leaf, 2–4 ft in the 2nd and 3–5 ft in the 3rd). From the 4th leaf the crop's maximum root depth is used.",
  "Young blocks: pick the leaf year on the Questions tab – the maximum root depth is limited by the leaf year (Crops tab, columns Z–AG; library defaults 18 in in the 1st leaf, 36 in in the 2nd and 48 in in the 3rd – UC Cooperative Extension: roots about 0.5–3 ft deep in the 1st leaf, 2–4 ft in the 2nd and 3–5 ft in the 3rd). Once the block is mature (Crops tab, column Q), or where the limit is blank, the crop's maximum root depth is used."),
 ("For a young block, pick its leaf year (Field Data row 62) or type the % of ground shaded at midday (row 63): the sheet multiplies Kc by the canopy / age adjustment.",
  "For a young block, pick its leaf year on the Questions tab or type the % of ground shaded at midday: the sheet multiplies Kc by the canopy / age adjustment. Each crop has its own leaf-year values on the Crops tab (columns P–AH: shade multiplier, leaf year when mature, % of mature water use and root depth limit for each leaf year, and sources) – UC values where they exist (almond, walnut, pistachio), otherwise general UC young-orchard values. Change them to suit your crop and farm."),
 ("For a young block, pick its leaf year on the Questions tab: Kc is multiplied by the canopy / age adjustment (UC: 1st leaf 30%, 2nd 50%, 3rd 85%, 4th leaf and older 100%) and the root depth is limited (18, 36 and 48 in).",
  "For a young block, pick its leaf year on the Questions tab: Kc is multiplied by the crop's % of mature water use for that leaf year and the root depth is limited (columns P–AH to the right: shade multiplier, leaf year when mature, % of mature water use and root depth limit for the 1st–8th leaf, and sources). Change them to suit your crop and farm; your own crops (yellow rows) need them too."),
 ("Values are for a MATURE block (4th leaf or older)", "Values are for a MATURE block"),
 ("the root depth is limited (UC: 1st leaf 18 in, 2nd leaf 36 in, 3rd leaf 48 in)", "the root depth is limited (young-block columns P–AH)"),
 ("If you measure the shade on the ground at midday, the canopy adjustment uses it instead of the block age.", "If you measure the shade on the ground at midday, the canopy adjustment uses it instead of the block age (shade × the crop's shade multiplier on the Crops tab, up to 100%)."),
]
HIT = [0] * len(TX)
def fix(t):
    for i, (o, nw) in enumerate(TX):
        if o in t: t = t.replace(o, nw); HIT[i] += 1
    return t
for nm in os.listdir(P('xl/worksheets')):
    if not nm.endswith('.xml'): continue
    p = P('xl/worksheets/' + nm); s = rd(p)
    s2 = re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)', lambda m: m.group(1) + html.escape(fix(html.unescape(m.group(2))), quote=False) + m.group(3), s)
    if s2 != s: wr(p, s2)
if os.path.exists(P('xl/sharedStrings.xml')):
    s = rd(P('xl/sharedStrings.xml')); wr(P('xl/sharedStrings.xml'), re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)', lambda m: m.group(1) + html.escape(fix(html.unescape(m.group(2))), quote=False) + m.group(3), s))
tmp = OUT + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
    for it in z.infolist(): o.write(P(it.filename), it.filename)
os.replace(tmp, OUT); print(os.path.basename(SRC), 'agerow', agerow, 'texts', HIT)
