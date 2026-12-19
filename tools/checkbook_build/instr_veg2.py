import sys, os, re, zipfile, tempfile, warnings; warnings.filterwarnings('ignore')
sys.path.insert(0, '/home/claude/m5'); from xmlh import set_s
import openpyxl
F, MODE = sys.argv[1:3]
W = openpyxl.load_workbook(F)['Instructions']
T = openpyxl.load_workbook('/home/claude/final16/Checkbook_Tree_Vine_English_FAO56-2025.xlsx')['Instructions']
TA = openpyxl.load_workbook('/home/claude/final16/Checkbook_Analysis_Auto-Irrigation_Tree_Vine_FAO56-2025.xlsx')['Instructions']
NEW = {
 'C47': "Your irrigation target: root depth to manage irrigation, MAD and application efficiency (blank = the recommended value in grey), and how much water to put on each time (fixed amount or refill to field capacity).",
 'B53': W['B53'].value.split('\n')[0] + "\nHow much water to put on each time: blank or Fixed amount = the target depletion at every irrigation (it suits a set run time); while the roots are growing, the target depletion is smaller (TAW for that day's root depth × MAD), so the irrigations are smaller. Refill to field capacity = the depletion that morning + that day's expected crop water use, so it changes from one irrigation to the next. The Summary says when to irrigate and how much (Net to apply).",
 'B110': "Pick a field (and optionally a date range) at the top of the page to see four charts:",
 'B113': "Charts 3 and 4", 'C113': T['C109'].value,
 'C136': "Net to apply = today's target depletion (TAW for today's root depth × MAD): it grows with the roots from the end of the initial stage to full cover and stays the same from then to harvest. If \"How much water to put on each time?\" on the Questions tab is Refill to field capacity, Net to apply = the depletion this morning + today's expected crop water use (Ks × Kc × yesterday's ETo), so the root zone is back at field capacity at the end of the day (section 11). Gross = net ÷ efficiency; acre-inches = gross × acres; run time = gross ÷ application rate (both stay blank if the acres or the flow rate are not entered). The water balance does not account for water the crop takes up from shallow groundwater.",
 'C165': T['C161'].value,
 'C176': TA['C172'].value,
}
if MODE == 'analysis':
    NEW['C178'] = "Summary (Status and Net to apply) and Water Balance (Irrigation advice for this day and Net to apply), and the automatic irrigations on the Irrigation Log (Daily Calc, Net irr.). In this analysis copy, the automatic irrigations put on the amount chosen in \"How much water to put on each time?\" (Questions tab, section 3), the same amount shown as Net to apply on the Summary and the Water Balance. Ks is used in the daily water balance of every field."
assert W['B113'].value == 'Chart 3' and W['C165'].value and 'Net to apply' in str(W['B165'].value)
d = tempfile.mkdtemp(); zipfile.ZipFile(F).extractall(d); P = lambda p: os.path.join(d, p)
wb = open(P('xl/workbook.xml')).read(); rels = open(P('xl/_rels/workbook.xml.rels')).read()
rid = re.search(r'<sheet [^>]*name="Instructions"[^>]*r:id="([^"]+)"', wb).group(1)
sp = P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', ''))
x = open(sp, encoding='utf8').read()
for k, v in NEW.items(): x = set_s(x, k, v)
open(sp, 'w', encoding='utf8').write(x)
with zipfile.ZipFile(F + '.tmp', 'w', zipfile.ZIP_DEFLATED) as o:
    for root, _, fs in os.walk(d):
        for fn in fs: o.write(os.path.join(root, fn), os.path.relpath(os.path.join(root, fn), d))
os.replace(F + '.tmp', F); print(MODE, len(NEW))
