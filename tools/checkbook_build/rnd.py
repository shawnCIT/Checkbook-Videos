import sys, json, random, datetime as dt, harness as h
D = dt.datetime
fam, seed = sys.argv[1], int(sys.argv[2]); R = random.Random(seed)
crops = [b for b, c in h.QL[fam]['crop']]; soils = list(h.SOILS); systs = list(h.SYST)
fields = []
for i in range(5):
    c = R.choice(crops); f = dict(name=f'R{seed}-{i+1}', crop=c, soil=R.choice(soils), sys=R.choice(systs))
    if R.random() < .5: f['mad'] = R.randint(20, 80)
    if R.random() < .4: f['root'] = R.randint(6, 72)
    if R.random() < .4: f['eff'] = R.randint(50, 100)
    if R.random() < .5: f['amt'] = 'refill'
    if R.random() < .3 and fam != 'alf': f['p'] = R.randint(20, 70)
    if R.random() < .3 and fam not in ('alf',): f.update(kci=round(R.uniform(.2, .8), 2), kcm=round(R.uniform(.9, 1.25), 2), kce=round(R.uniform(.3, 1.0), 2))
    if R.random() < .3: f['wet'] = R.randint(20, 100)
    if R.random() < .3 and fam == 'tree': f['canopy'] = R.randint(20, 100)
    if R.random() < .3: f['rooti'] = R.randint(3, 24)
    if R.random() < .25 and fam in ('veg', 'sil'):
        p0 = D(2021, R.randint(2, 6), R.randint(1, 28)); f['plant'] = p0; f['harvest'] = p0 + dt.timedelta(days=R.randint(80, 160))
    fields.append(f)
start = D(2021, 9, 1) if fam == 'win' else D(2021, 1, 1)
out = f'/home/claude/tests2/R_{fam}_{seed}.xlsx'
def extra(wb):
    o = wb['Observations']
    for r in range(5, 55):
        for c in range(1, 6): o.cell(r, c).value = None
j = h.build(fam, out, start, fields, extra=extra)
P, S = h.check(out, fam, fields, start)
json.dump(dict(name=f'R_{fam}_{seed}', fields=fields, recalc=j.get('status'), errors=j.get('total_errors'), problems=P, totals=S.get('totals')), open(f'/home/claude/tests2/R_{fam}_{seed}.json', 'w'), default=str, indent=1)
print(f'R_{fam}_{seed}', j.get('status'), j.get('total_errors'), len(P))
