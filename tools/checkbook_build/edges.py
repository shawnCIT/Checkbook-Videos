import sys, json, datetime as dt, openpyxl, harness as h
D = dt.datetime
def clear_obs(wb):
    o = wb['Observations']
    for r in range(5, 55):
        for c in (1, 2, 3, 4, 5): o.cell(r, c).value = None
def obs(rows):
    def f(wb):
        clear_obs(wb); o = wb['Observations']
        for i, (d, fld, kind, val) in enumerate(rows):
            r = 5 + i; o.cell(r, 1).value = d; o.cell(r, 2).value = fld; o.cell(r, 3).value = kind; o.cell(r, 4).value = val
    return f
def wx(mod):
    def w(d):
        e, r = h.demo_weather(d)
        return mod(d, e, r)
    return w
T = dict(crop='Processing tomato', soil='Loam', sys='Furrow')
SC = {
 'E_leap': ('veg', D(2028,1,1), [dict(T, name='Tomato refill', amt='refill'), dict(name='Cotton', crop='Cotton', soil='Clay', sys='Drip (surface)'), dict(name='Carrots', crop='Carrots', soil='Sand', sys='Microsprinkler')], None, clear_obs),
 'E_gap': ('veg', D(2021,1,1), [dict(T, name='Tomato'), dict(name='Corn', crop='Corn (grain)', soil='Silt loam', sys='Border / flood')],
           wx(lambda d, e, r: (None if d == D(2021,6,10) else e, r)), clear_obs),
 'E_gap2': ('veg', D(2021,1,1), [dict(T, name='Tomato'), dict(name='Corn', crop='Corn (grain)', soil='Silt loam', sys='Border / flood')],
           wx(lambda d, e, r: (None if d == D(2021,6,10) or d > D(2021,7,20) else e, None if d > D(2021,7,20) else r)), clear_obs),
 'E_storm': ('veg', D(2021,1,1), [dict(T, name='Tomato refill', amt='refill'), dict(T, name='Tomato target')],
           wx(lambda d, e, r: (e, {D(2021,6,20): 1.5, D(2021,7,15): 3.0, D(2021,6,27): 0.6}.get(d, r))), clear_obs),
 'E_obs': ('veg', D(2021,1,1), [dict(T, name='Tomato obs', _obs=True, _meas={D(2021,6,15): 15.0}, _madchg=[(D(2021,7,1), 0.5)]), dict(T, name='Tomato plain')], None,
           obs([(D(2021,6,15), 'F01 – Tomato obs', 'Soil water measurement – sensor (vol %)', 15),
                (D(2021,7,1), 'F01 – Tomato obs', 'Target MAD change from this date (%)', 50),
                (D(2021,6,1), 'F01 – Tomato obs', 'Effective full cover date (start of mid-season)', None)])),
 'E_late': ('veg', D(2021,1,1), [dict(T, name='Tomato'), dict(name='Corn', crop='Corn (grain)', soil='Loam', sys='Furrow'), dict(name='Cotton', crop='Cotton', soil='Loam', sys='Furrow'),
             dict(name='Pepper', crop='Pepper (bell)', soil='Sandy loam', sys='Drip (surface)'), dict(T, name='Tomato refill', amt='refill')],
           wx(lambda d, e, r: (e, r) if d <= D(2021,7,20) else (None, None)), clear_obs),
 'E_alf_late': ('alf', D(2021,1,1), [dict(name='Alf', crop='Alfalfa, established (hay)', soil='Loam', sys='Border / flood'), dict(name='Alf refill', crop='Alfalfa, established (hay)', soil='Clay loam', sys='Furrow', amt='refill')],
           wx(lambda d, e, r: (e, r) if d <= D(2021,6,18) else (None, None)), clear_obs),
 'E_tree_late': ('tree', D(2021,1,1), [dict(name='Almond', crop='Almond', soil='Loam', sys='Microsprinkler'), dict(name='Walnut refill', crop='Walnut', soil='Loam', sys='Drip (surface)', amt='refill')],
           wx(lambda d, e, r: (e, r) if d <= D(2021,8,3) else (None, None)), clear_obs),
}
name = sys.argv[1]; fam, start, fields, weather, extra = SC[name]
out = f'/home/claude/tests2/{name}.xlsx'
j = h.build(fam, out, start, fields, weather=weather, extra=extra)
P, S = h.check(out, fam, fields, start)
# Summary status vs the morning rule
wb = openpyxl.load_workbook(out, data_only=True); sm = wb['Summary']; dc = wb['Daily Calc']
latest = sm['C2'].value; st = []
lay = h.layout(fam); BL = 21 if lay == 'alf' else 18; END = 12 if lay == 'alf' else 11
rowof = {dc.cell(r, 1).value: r for r in range(5, 371)}
hdr = [r for r in range(40, 80) if sm.cell(r, 17).value == 'Status'][0]
for i in range(len(fields)):
    stat = sm.cell(hdr + 1 + i, 17).value; net = sm.cell(hdr + 1 + i, 18).value
    if isinstance(latest, dt.datetime) and latest + dt.timedelta(days=1) in rowof and latest in rowof:
        ry, rt = rowof[latest], rowof[latest + dt.timedelta(days=1)]
        md = dc.cell(ry, 6 + i * BL + END).value; tt = dc.cell(rt, 6 + i * BL + 4).value
        win = dc.cell(rt, 6 + i * BL + (20 if lay == 'alf' else 17)).value
        exp = None
        if isinstance(md, (int, float)) and isinstance(tt, (int, float)) and win in (None, ''):
            H_, I_, kc_ = dc.cell(rt, 6 + i * BL + 2).value, dc.cell(rt, 6 + i * BL + 3).value, dc.cell(rt, 6 + i * BL).value
            ey = dc.cell(ry, 2).value if isinstance(dc.cell(ry, 2).value, (int, float)) else 0
            ks_ = 1 if md <= I_ else max(0, min(1, (H_ - md) / max(0.0001, H_ - I_)))
            e_ = ks_ * (kc_ or 0) * ey
            exp = 'IRRIGATE NOW' if (md >= tt or md + e_ > tt) else ('Irrigate soon' if md + 2 * e_ > tt else 'other')
        ok = exp is None or (exp == 'other' and stat not in ('IRRIGATE NOW', 'Irrigate soon')) or (exp != 'other' and stat == exp)
        st.append((fields[i]['name'], stat, net, round(md, 3) if isinstance(md, float) else md, round(tt, 3) if isinstance(tt, float) else tt, win, 'OK' if ok else 'MISMATCH'))
        if not ok: P.append(f'Summary status {fields[i]["name"]}: {stat} expected {exp}')
json.dump(dict(name=name, recalc=j.get('status'), errors=j.get('total_errors'), problems=P, totals=S.get('totals'), latest=str(latest), status=st), open(f'/home/claude/tests2/{name}.json', 'w'), default=str, indent=1)
print(name, j.get('status'), j.get('total_errors'), len(P))
