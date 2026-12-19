import sys, json, datetime as dt, openpyxl, harness as h
D = dt.datetime
T = dict(crop='Processing tomato', soil='Loam', sys='Furrow')
SC = {
 'X_veg1': ('veg', [dict(T, name='MAD 0', mad=0), dict(T, name='MAD 100', mad=100), dict(T, name='Eff 0', eff=0), dict(T, name='Root 0', root=0),
                    dict(T, name='Text', acres='forty', flow=-5, mad=150, kci='abc', rooti=100)]),
 'X_veg2': ('veg', [dict(name='No soil', crop='Processing tomato', sys='Furrow'), dict(name='No system', crop='Processing tomato', soil='Loam'),
                    dict(name='No crop', soil='Loam', sys='Furrow'), dict(crop='Processing tomato', soil='Loam', sys='Furrow'),
                    dict(name='Sand 1in', crop='Processing tomato', soil='Sand', sys='Drip (surface)', root=1, wet=5, eff=100)]),
 'X_tree': ('tree', [dict(name='Canopy 0', crop='Almond', soil='Loam', sys='Microsprinkler', canopy=0), dict(name='Shade 100', crop='Walnut', soil='Loam', sys='Furrow', shade=100),
                     dict(name='Harvest<plant', crop='Peach', soil='Loam', sys='Furrow', plant=D(2021,6,1), harvest=D(2021,3,1)), dict(name='Kc 0', crop='Olive', soil='Clay', sys='Furrow', kci=0, kcm=0, kce=0),
                     dict(name='MAD 5', crop='Prune', soil='Sand', sys='Drip (surface)', mad=5, amt='refill')]),
 'X_alf': ('alf', [dict(name='p 0', crop='Alfalfa, established (hay)', soil='Loam', sys='Border / flood', p=0), dict(name='Eff 1', crop='Alfalfa, established (hay)', soil='Loam', sys='Furrow', eff=1),
                    dict(name='Root 200', crop='Alfalfa, established (hay)', soil='Clay', sys='Furrow', root=200, amt='refill')]),
}
name = sys.argv[1]; fam, fields = SC[name]
out = f'/home/claude/tests2/{name}.xlsx'
def extra(wb):
    o = wb['Observations']
    for r in range(5, 55):
        for c in range(1, 6): o.cell(r, c).value = None
j = h.build(fam, out, D(2021,1,1), fields, extra=extra)
P, S = h.check(out, fam, fields, D(2021,1,1), skip_model=True)
v = openpyxl.load_workbook(out, data_only=True); q = v['Questions']; fd = v['Field Data']; sm = v['Summary']
chk = [r for r in range(30, 60) if q.cell(r, 1).value == "Check"][0]
info = []
for i, f in enumerate(fields):
    X = 'CDEFG'[i]
    info.append(dict(field=f.get('name'), questions_check=q[f'{X}{chk}'].value, field_check=fd[f'{X}18'].value, summary_status=sm.cell(10 + i, 3).value, summary_note=sm.cell(10 + i, 11).value,
                     season=(sm.cell([r for r in range(20, 45) if str(sm.cell(r, 1).value or '').startswith('Season to date')][0] + 2 + i, 2).value)))
json.dump(dict(name=name, recalc=j.get('status'), errors=j.get('total_errors'), error_summary=j.get('error_summary'), problems=P, info=info), open(f'/home/claude/tests2/{name}.json', 'w'), default=str, indent=1)
print(name, j.get('status'), j.get('total_errors'), P)
