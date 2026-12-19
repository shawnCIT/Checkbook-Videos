import openpyxl, json, subprocess, datetime as dt, warnings; warnings.filterwarnings('ignore')
import harness as h
src = '/home/claude/final/Checkbook_Vegetable_Field_English_FAO56-2025.xlsx'; out = '/home/claude/tests2/units.xlsx'
wb = openpyxl.load_workbook(src); q = wb['Questions']; L = wb['Irrigation Log']
q['C13'] = 40; q['C24'] = 900; q['C25'] = None; q['D12'] = 'Second'; q['D14'] = 'Processing tomato'; q['D19'] = h.qtext('veg', 'soil', 'Loam'); q['D22'] = h.qtext('veg', 'sys', 'Furrow'); q['D13'] = 25; q['D24'] = 2.5; q['D25'] = 'cfs'
for r in range(5, 305):
    for c in (1, 2, 3, 4, 5, 9): L.cell(r, c).value = None
D = dt.datetime
rows = [(D(2021,5,10),'F01 – Processing tomato',1.0,'Gross inches',None),
        (D(2021,5,20),'F01 – Processing tomato',10,'Hours run',None),
        (D(2021,6,1),'F01 – Processing tomato',1000000,'Gallons',None),
        (D(2021,6,10),'F01 – Processing tomato',150000,'Cubic feet',None),
        (D(2021,6,20),'F01 – Processing tomato',50,'Acre-inches',None),
        (D(2021,7,1),'F01 – Processing tomato',4,'Acre-feet',None),
        (D(2021,7,1),'F01 – Processing tomato',0.5,None,None),                    # same day, blank unit
        (D(2021,7,10),'F01 – Processing tomato',1.0,'Gross inches','Furrow'),     # system override
        (D(2021,3,20),'F01 – Processing tomato',2.0,'Pre-irrigation',None),
        (D(2021,9,1),'F01 – Processing tomato',1.0,'Gross inches',None),         # after harvest
        (D(2021,3,25),'F01 – Processing tomato',1.0,'Gross inches',None),        # before planting, not pre-irrigation
        (D(2021,5,15),'Processing tomato',1.0,'Gross inches',None),              # field typed by name
        (D(2021,6,5),'F02 – Second',10,'Hours run',None),                         # cfs
        (D(2021,6,15),'F02 – Second',2,'Acre-feet',None)]
for i, (d, f, a, u, s) in enumerate(rows):
    r = 5 + i; L.cell(r, 1).value = d; L.cell(r, 2).value = f; L.cell(r, 3).value = a; L.cell(r, 4).value = u; L.cell(r, 9).value = s
wb.save(out)
j = json.loads(subprocess.run(['python3', h.RECALC, out, '900'], capture_output=True, text=True).stdout)
print('recalc', j['status'], j['total_errors'])
v = openpyxl.load_workbook(out, data_only=True); L = v['Irrigation Log']; fd = v['Field Data']; dc = v['Daily Calc']; sm = v['Summary']
rate1 = 900 * 60 / (27154 * 40); rate2 = 2.5 * 448.831 * 60 / (27154 * 25)
eff1 = fd['C104'].value; effF = h.SYST['Furrow']['eff']
exp_g = [1.0, 10 * rate1, 1e6 / (27154 * 40), 150000 * 7.48052 / (27154 * 40), 50 / 40, 4 * 12 / 40, 0.5, 1.0, 2.0, 1.0, 1.0, 1.0, 10 * rate2, 2 * 12 / 25]
print('rates', rate1, fd['C82'].value, '|', rate2, fd['D82'].value)
bad = 0
for i, e in enumerate(exp_g):
    r = 5 + i; g = L.cell(r, 7).value; n = L.cell(r, 14).value; chk = L.cell(r, 8).value
    en = None if rows[i][3] == 'Pre-irrigation' else e * (h.SYST[rows[i][4]]['eff'] if rows[i][4] else (eff1 if i < 12 else fd['D104'].value))
    ok = h.close(g, e) and (h.close(n, en) if en is not None else n in (None, ''))
    bad += not ok
    print(f'{rows[i][0].date()} {rows[i][3] or "(blank)":13s} gross {g!s:22.22} exp {e:.6f} net {n!s:22.22} exp {en!s:10.8} check: {chk}  {"OK" if ok else "<-- MISMATCH"}')
# Daily Calc net irrigation by date (F01 col O, F02 col AG)
for (d, colO, fid) in ((D(2021,7,1), 15, 'F01'), (D(2021,3,20), 15, 'F01'), (D(2021,3,25), 15, 'F01'), (D(2021,9,1), 15, 'F01'), (D(2021,6,5), 15+18, 'F02')):
    r = [r for r in range(5, 371) if dc.cell(r, 1).value == d][0]
    print('Daily Calc', fid, d.date(), 'net irr =', dc.cell(r, colO).value, '| status', dc.cell(r, colO - 4).value)
hdr = [r for r in range(20, 45) if str(sm.cell(r, 1).value or '').startswith('Season to date')][0]
for k, (acres, X) in enumerate(((40, 'C'), (25, 'D'))):
    r = hdr + 2 + k; gross = sm.cell(r, 3).value; af = sm.cell(r, 4).value
    print('Summary', sm.cell(r, 1).value, 'gross', gross, 'acre-ft', af, 'expected', gross * acres / 12 if gross else None)
for r in (10, 11):
    print('Summary today:', [sm.cell(r, c).value for c in range(1, 8)])
print('Questions hours per irrigation', v['Questions']['C39'].value, 'expected', v['Questions']['C38'].value / rate1, '|', v['Questions']['D39'].value, v['Questions']['D38'].value / rate2)
print('bad', bad)
