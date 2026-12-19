"""fix_refs.py IN.xlsx OUT.xlsx – reword messages and labels that send farmers to the Setup / Field Data tabs: answers now live on the Questions tab.
Only shown text changes (labels and output pieces of formulas); comparison values are never touched."""
import sys, re, os, zipfile, tempfile, html
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from flit import replace_outputs
R = [
 ("This field is not set up yet – complete it on the Field Data tab. Field check: ", "This field is not set up yet – complete it on the Questions tab. Check: "),
 ("No weather data yet – enter the calendar start date on the Setup tab, then the daily ETo and rain on the Weather Log tab.", "No weather data yet – enter the season start date on the Questions tab, then the daily ETo and rain on the Weather Log tab."),
 (" – check the dates on the Weather Log and the Setup calendar start date.", " – check the dates on the Weather Log and the season start date on the Questions tab."),
 ("Complete this field on the Field Data tab (Field check)", "Complete this field on the Questions tab (see its Check)"),
 ("Enter the field flow rate on the Field Data tab to log hours", "Enter the flow rate on the Questions tab to log hours"),
 ("Enter the acres on the Field Data tab to log this unit", "Enter the acres on the Questions tab to log this unit"),
 ("acres (see Field Data)", "acres (see the Questions tab)"),
 ("Field Data tab: ", "Questions tab: "),
 ("(one year from the calendar start date on Setup)", "(one year from the season start date on the Questions tab)"),
 ("Harvest / end of season is before the calendar start date on Setup", "Harvest / end of season is before the season start date on the Questions tab"),
 ("Enter the calendar start date on the Setup tab", "Enter the season start date on the Questions tab"),
 ('type it in Field Data section 3, "Days with no irrigation before harvest" (row 61).', 'type it on the Questions tab (advisors\' section, "Days with no irrigation before harvest").'),
 ('your last-irrigation rule (Field Data row 27) says irrigate: by default, the soil can take at least half of one irrigation (Field Data row 57)',
  'your last-irrigation rule (Questions tab, section 4) says irrigate: by default, the soil can take at least half of one irrigation'),
 ('type it in Field Data section 3, "Days for the field to dry" (row 69).', 'type it on the Questions tab, section 4 ("Days for the field to dry before cutting").'),
 ('type it in Field Data section 3, "Hay on field" (row 70).', 'type it on the Questions tab, section 4 ("Days the hay lies on the field after cutting").'),
 ("The Field Data tab needs attention – see the Field check for that field.", "This field needs attention – see its Check on the Questions tab."),
 ("New file? Start with the Instructions, then Setup and Field Data", "New file? Start with the Instructions, then the Questions tab"),
]
SRC, OUT = sys.argv[1:3]
d = tempfile.mkdtemp(); zipfile.ZipFile(SRC).extractall(d)
P = lambda p: os.path.join(d, p)
def esc(s): return s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
def fix_text(t):
    for a, b in R: t = t.replace(a, b)
    return t
used = set()
def fix_formula(f):
    def repl(t):
        n = fix_text(t)
        if n == t: return None
        used.update(a for a, _ in R if a in t)
        return '"' + n.replace('"', '""') + '"'
    return replace_outputs(f, repl)[0]
if os.path.exists(P('xl/sharedStrings.xml')):
    s = open(P('xl/sharedStrings.xml'), encoding='utf8').read()
    for a, b in R:
        if esc(a) in s: used.add(a); s = s.replace(esc(a), esc(b))
        if esc(a).replace('"', '&quot;') in s: used.add(a); s = s.replace(esc(a).replace('"', '&quot;'), esc(b).replace('"', '&quot;'))
    open(P('xl/sharedStrings.xml'), 'w', encoding='utf8').write(s)
for f in os.listdir(P('xl/worksheets')):
    if not f.endswith('.xml'): continue
    p = P('xl/worksheets/' + f); s = open(p, encoding='utf8').read()
    s2 = re.sub(r'(<f\b[^>]*>)([^<]*)(</f>)', lambda m: m.group(1) + esc(fix_formula(html.unescape(m.group(2)))) + m.group(3), s)
    s2 = re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)', lambda m: m.group(1) + esc(fix_text(html.unescape(m.group(2)))) + m.group(3), s2)
    if s2 != s: open(p, 'w', encoding='utf8').write(s2)
if os.path.exists(OUT): os.remove(OUT)
with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as z:
    for nm in sorted((os.path.relpath(os.path.join(a, f), d) for a, _, fs in os.walk(d) for f in fs), key=lambda x: (x != '[Content_Types].xml', x)):
        z.write(P(nm), nm)
print('reworded', len(used), 'of', len(R), 'phrases:', OUT)
