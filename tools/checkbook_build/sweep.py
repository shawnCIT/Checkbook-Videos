import sys, json, datetime as dt, harness as h
D = dt.datetime
SO = list(h.SOILS); SY = list(h.SYST)
def F(crops, opts=None, k0=0):
    out = []
    for i, c in enumerate(crops):
        f = dict(name=f'T{i+1} {c[:20]}', crop=c, soil=SO[(k0 + i) % 12], sys=SY[(k0 + i) % 8])
        if opts and i in opts: f.update(opts[i])
        out.append(f)
    return out
SC = {
 'veg_A': ('veg', D(2021,1,1), F(['Corn (grain)','Cotton','Bean (dry, blackeye)','Processing tomato','Pepper (bell)'], {1: dict(amt='refill')}, 0)),
 'veg_B': ('veg', D(2021,1,1), F(['Cantaloupe','Carrots','Lettuce (head)','Broccoli','Processing tomato'], {4: dict(amt='refill', mad=60, root=24, eff=80, wet=50)}, 5)),
 'veg_C': ('veg', D(2021,9,1), F(['Wheat (winter, grain)','Garlic (fall planted)','Onion (dry)','Lettuce (head)','Broccoli'], {2: dict(amt='refill')}, 2)),
 'sil':   ('sil', D(2021,1,1), F(['Corn silage, single crop (spring planted)','Corn silage, double crop (after winter forage)','Sorghum for silage','Corn silage, single crop (spring planted)','Sorghum for silage'], {3: dict(amt='refill', p=40, rooti=12), 4: dict(kci=0.3, kcm=1.1, kce=0.6, dry=0)}, 3)),
 'win':   ('win', D(2021,9,1), F(['Winter small-grain forage (soft dough)']*3, {1: dict(amt='refill'), 2: dict(fc=30, wp=14, mad=40)}, 7)),
 'tree_A':('tree', D(2021,1,1), F(['Almond','Pistachio','Walnut','Grape, wine','Grape, raisin'], {0: dict(age='1st leaf'), 1: dict(amt='refill')}, 1)),
 'tree_B':('tree', D(2021,1,1), F(['Grape, table','Peach','Nectarine','Plum','Prune'], {2: dict(shade=30), 3: dict(canopy=70, amt='refill')}, 6)),
 'tree_C':('tree', D(2021,1,1), F(['Apricot','Cherry','Olive','Pomegranate','Citrus (oranges)'], {0: dict(age='3rd leaf'), 4: dict(amt='refill', root=30)}, 9)),
 'alf':   ('alf', D(2021,1,1), F(['Alfalfa, established (hay)','Alfalfa, season-average Kc (UC)','Alfalfa, first year (spring planted)','Alfalfa, first production year (fall planted)','Alfalfa, established (hay)'], {4: dict(amt='refill')}, 4)),
}
name = sys.argv[1]; fam, start, fields = SC[name]
out = f'/home/claude/tests2/{name}.xlsx'
j = h.build(fam, out, start, fields)
P, S = h.check(out, fam, fields, start)
json.dump(dict(name=name, recalc=j.get('status'), errors=j.get('total_errors'), problems=P, totals=S.get('totals')), open(f'/home/claude/tests2/{name}.json', 'w'), default=str, indent=1)
print(name, j.get('status'), j.get('total_errors'), len(P))
