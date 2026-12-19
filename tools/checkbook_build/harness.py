"""Test harness for the Checkbooks.
build(): copy a workbook, set Questions answers / Weather / logs, recalc (LibreOffice).
check(): error scan + independent day-by-day model (crop-data + soil + system JSON) + closure + totals.
"""
import json, os, re, shutil, subprocess, datetime as dt, warnings, math, random
warnings.filterwarnings('ignore')
import openpyxl
from openpyxl.utils import get_column_letter as gl

RECALC = '/root/.claude/skills/synced/252e82da-7fb5-47d2-ba85-5be0b3b8621d_f7f363da-fda2-4175-b100-38c64b455d50/xlsx/scripts/recalc.py'
M5 = '/home/claude/m5'
CROPS = {c['crop']: c for c in json.load(open(f'{M5}/crops_california.json'))['crops']}
SOILS = {s['texture']: s for s in json.load(open(f'{M5}/soil_textures.json'))['textures']}
SYST = {s['system']: s for s in json.load(open(f'{M5}/irrigation_systems.json'))['systems']}
QL = json.load(open(f'{M5}/qlists.json'))
FAM = {'veg': 'Vegetable_Field', 'sil': 'Corn_Sorghum_silage', 'win': 'Winter_forage', 'tree': 'Tree_Vine', 'alf': 'Alfalfa'}
QROW = {  # Questions rows per layout
    'annual': dict(name=12, acres=13, crop=14, plant=15, harvest=17, soil=19, startq=20, sys=22, wet=23, flow=24, unit=25, root=28, mad=30, eff=32, amt=36, last=37,
                   fc=46, wp=47, kci=48, kcm=49, kce=50, dry=51, rooti=52, p=53),
    'tree': dict(name=12, acres=13, crop=14, age=15, plant=16, harvest=18, soil=20, startq=21, sys=23, wet=24, flow=25, unit=26, root=29, mad=31, eff=33, amt=35, last=38,
                 fc=48, wp=49, kci=50, kcm=51, kce=52, shade=53, canopy=54, rooti=55, p=56),
    'alf': dict(name=13, acres=14, crop=15, plant=16, harvest=18, soil=20, startq=21, sys=23, wet=24, flow=25, unit=26, root=30, mad=32, eff=34, amt=38, last=39,
                fc=57, wp=58, rooti=65, p=66),
}
def layout(fam): return 'tree' if fam == 'tree' else ('alf' if fam == 'alf' else 'annual')
def auto_path(fam, d='/home/claude/final18'): return f'{d}/Checkbook_Analysis_Auto-Irrigation_{FAM[fam]}_FAO56-2025.xlsx'

# demo weather (2021) by month/day
_w = openpyxl.load_workbook('/home/claude/mout/Checkbook_Analysis_Auto-Irrigation_Vegetable_Field_FAO56-2025.xlsx', data_only=True)['Weather Log']
DEMO = {}
for r in range(5, 370):
    d = _w.cell(r, 1).value
    if isinstance(d, dt.datetime): DEMO[(d.month, d.day)] = (_w.cell(r, 2).value, _w.cell(r, 3).value)
def demo_weather(d):
    return DEMO.get((d.month, d.day)) or DEMO[(2, 28)]

def qtext(fam, kind, name):
    for b, c in QL[fam][kind]:
        if b == name: return c
    raise KeyError((fam, kind, name))

def build(fam, out, start, fields, weather=None, extra=None, src=None):
    """fields: list of dicts (key -> value; crop/soil/sys given by library name)."""
    wb = openpyxl.load_workbook(src or auto_path(fam))
    q = wb['Questions']; R = QROW[layout(fam)]
    q['C5'] = start
    for i in range(5):
        col = 'CDEFG'[i]
        for k, row in R.items(): q[f'{col}{row}'] = None
        if i >= len(fields): continue
        f = fields[i]
        for k, v in f.items():
            if k.startswith('_'): continue
            if k in ('crop', 'soil', 'sys'): v = qtext(fam, k, v)
            if k == 'age': v = {'1st leaf': '1st leaf (planted this year)'}.get(v, v)
            if k == 'amt': v = 'Refill the root zone to field capacity' if v == 'refill' else None
            q[f'{col}{R[k]}'] = v
    w = wb['Weather Log']
    for r in range(5, 371):
        d = start + dt.timedelta(days=r - 5)
        e, rain = (weather or demo_weather)(d)
        w.cell(r, 2).value = e; w.cell(r, 3).value = rain
    if extra: extra(wb)
    wb.save(out)
    j = json.loads(subprocess.run(['python3', RECALC, out, '900'], capture_output=True, text=True).stdout)
    return j

def num(v): return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None
def close(a, b, tol=1e-6):
    if a is None or b is None: return a is None and b is None
    return abs(a - b) <= tol * max(1, abs(a), abs(b))

def next_date(mmdd, after):
    m, d = map(int, mmdd.split('-'))
    y = after.year
    try: x = dt.datetime(y, m, d)
    except ValueError: x = dt.datetime(y, m, 28)
    if x < after: x = x.replace(year=y + 1)
    return x

def check(path, fam, fields, start, expect_auto=True, quiet=False, skip_model=False):
    """Returns list of problems (strings) and a summary dict."""
    P = []; S = {}
    wb = openpyxl.load_workbook(path, data_only=True)
    # 1. error cells anywhere
    for ws in wb.worksheets:
        bad = []
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and (v.startswith('#') and v.rstrip('!?/0').upper() in ('#N/A', '#VALUE', '#REF', '#DIV', '#NAME', '#NUM', '#NULL') or v.startswith('Err:')):
                    if ws.title == 'Chart Data' and v == '#N/A': continue
                    bad.append(c.coordinate)
        if bad: P.append(f'{ws.title}: {len(bad)} error cells e.g. {bad[:5]}')
    if skip_model: return P, S
    lay = layout(fam); ALF = lay == 'alf'; TREE = lay == 'tree'
    BL = 21 if ALF else 18; END = 12 if ALF else 11; DPo = 11 if ALF else 10
    dc = wb['Daily Calc']; fd = wb['Field Data']; sm = wb['Summary']
    rows = list(range(5, 371))
    A = [dc.cell(r, 1).value for r in rows]
    Bv = [num(dc.cell(r, 2).value) for r in rows]; Cv = [num(dc.cell(r, 3).value) for r in rows]; Dv = [num(dc.cell(r, 4).value) for r in rows]
    setup = wb['Setup']; rmin = num(setup['B9'].value); reff = num(setup['B10'].value)
    latest = dc['C1'].value
    # effective rain
    for i in range(len(rows)):
        if Cv[i] is None: continue
        exp = 0 if Cv[i] < rmin else Cv[i] * reff
        if not close(exp, Dv[i]): P.append(f'eff rain {A[i].date()} {Dv[i]} vs {exp}'); break
    # rows in Field Data (from Daily Calc formulas of the source layout)
    FR = dict(annual=dict(P=84, EI=85, M=86, L=87, E=88, kci=97, kcm=98, kce=99, dry=100, ri=70, rm=102, p=103, eff=104, mad=73, aw=68, wet=72, bstart=74, fc=66, wp=67),
              tree=dict(P=87, M=88, L=89, E=90, kci=98, kcm=99, kce=100, ri=73, rm=102, p=103, eff=104, mad=76, aw=71, wet=75, bstart=77, fc=69, wp=70, fac=105),
              alf=dict(P=93, M=94, E=96, ri=79, rm=114, p=115, eff=116, mad=82, aw=77, wet=81, bstart=83, fc=75, wp=76))[lay]
    q = openpyxl.load_workbook(path, data_only=True)['QLists']
    tot = {}
    for i, f in enumerate(fields):
        X = 'CDEFG'[i]; tag = f'F0{i+1} {f.get("crop")}'
        if fd[f'{X}18'].value != 'OK':
            P.append(f'{tag}: field check says {fd[f"{X}18"].value!r}'); continue
        g = lambda k: fd[f'{X}{FR[k]}'].value
        crop = CROPS[f['crop']]; soil = SOILS[f['soil']]; sysm = SYST[f['sys']]
        # --- parameters vs library / answers
        exp = {}
        exp['fc'] = f.get('fc', soil['fc']) if not ('fc' in f and 'wp' not in f) else soil['fc']
        exp['wp'] = f.get('wp', soil['pwp']) if ('fc' in f and 'wp' in f) else soil['pwp']
        if 'fc' in f and 'wp' in f: exp['fc'], exp['wp'] = f['fc'], f['wp']
        exp['eff'] = f['eff'] / 100 if 'eff' in f else sysm['eff']
        exp['p'] = f['p'] / 100 if 'p' in f else crop['p']
        exp['mad'] = f['mad'] / 100 if 'mad' in f else (crop['mad'] if crop['mad'] is not None else crop['p'])
        lim = {'1st leaf': 18, '2nd leaf': 36, '3rd leaf': 48}.get(f.get('age')) if lay == 'tree' else None
        exp['rm'] = (f['root'] if 'root' in f else min(crop['root_max_in'], lim or 999)) / 12
        if lay == 'tree':
            exp['fac'] = (max(0.01, min(1, f['canopy'] / 100)) if 'canopy' in f else max(0.01, min(1, 2 * f['shade'] / 100)) if 'shade' in f
                          else {'1st leaf': 0.3, '2nd leaf': 0.5, '3rd leaf': 0.85}.get(f.get('age'), 1))
        exp['wet'] = f['wet'] / 100 if 'wet' in f else 1
        if not ALF:
            exp['kci'] = f.get('kci', crop['kc_ini']); exp['kcm'] = f.get('kcm', crop['kc_mid']); exp['kce'] = f.get('kce', crop['kc_end'])
        if lay == 'annual': exp['dry'] = f.get('dry', crop['dry_days'] or 0)
        for k, v in exp.items():
            got = num(g(k))
            if k == 'dry' and got is None: got = 0
            if not close(got, v): P.append(f'{tag}: {k} = {g(k)} expected {v}')
        ri_exp = (f['rooti'] if 'rooti' in f else crop['root_ini_in']) / 12
        if not close(num(g('ri')), min(ri_exp, exp['rm'])):
            P.append(f'{tag}: initial root {g("ri")} expected {ri_exp}')
        # stage dates (planned, no observations)
        st = dt.datetime(start.year, start.month, start.day)
        if 'plant' in f: pl = f['plant']
        else: pl = next_date(crop['start'], st)
        if not close((g('P') - pl).days, 0): P.append(f'{tag}: planting {g("P")} expected {pl}')
        if 'harvest' in f and not close((g('E') - f['harvest']).days, 0): P.append(f'{tag}: harvest {g("E")} expected {f["harvest"]}')
        if 'plant' not in f and 'harvest' not in f and not f.get('_obs'):
            seq = [pl]; keys = (['EI', 'M', 'L', 'E'] if lay == 'annual' else (['M', 'L', 'E'] if lay == 'tree' else ['M', 'E']))
            src = {'EI': 'end_ini', 'M': 'mid', 'L': 'late', 'E': 'end'}
            for k in keys:
                if crop[src[k]] is None: continue
                seq.append(next_date(crop[src[k]], seq[-1]))
                if not close((g(k) - seq[-1]).days, 0): P.append(f'{tag}: {k} date {g(k)} expected {seq[-1]}')
        # --- independent daily model
        Pd, Ed, Md = g('P'), g('E'), g('M')
        EI = g('EI') if lay == 'annual' else None; Ld = g('L') if lay != 'alf' else None
        fac = num(g('fac')) if lay == 'tree' else 1
        aw = max(0, (num(g('fc')) - num(g('wp'))) / 100 * 12); wet = num(g('wet'))
        ri, rm, p, mad = num(g('ri')), num(g('rm')), num(g('p')), num(g('mad'))
        kci, kcm, kce = (num(g('kci')), num(g('kcm')), num(g('kce'))) if not ALF else (None, None, None)
        effv = num(g('eff')); dry = num(g('dry')) or 0 if lay == 'annual' else 0
        rf_row = None; li_row = None
        if expect_auto:
            o = openpyxl.load_workbook(path)['Daily Calc']['O100'].value
            rf_row = int(re.search(r"N\(QLists!\$C\$(\d+)\)=1", o).group(1)); li_row = int(re.search(r"ISNUMBER\(QLists!\$C\$(\d+)\)", o).group(1))
        refill = expect_auto and num(q[f'{X}{rf_row}'].value) == 1
        lastd = q[f'{X}{li_row}'].value if expect_auto else None
        col = lambda off: 6 + i * BL + off
        prevQ = prevG = None; first = None; s = dict(n=0, irr=0, eta=0, dp=0, rain=0, add=0); gap = False; lastQ = None
        mism = {}
        def bad(k, d, a, b):
            mism.setdefault(k, []).append((d.date(), a, b))
        for j, r in enumerate(rows):
            d = A[j]
            if not isinstance(d, dt.datetime): continue
            cell = lambda off: dc.cell(r, col(off)).value
            # Kc
            if not ALF:
                if d < Pd or d > Ed: kc = 0
                elif lay == 'annual':
                    kc = kci if d <= EI else (kci + (d - EI).days / max(1, (Md - EI).days) * (kcm - kci) if d < Md else (kcm if d <= Ld else kcm + (d - Ld).days / max(1, (Ed - Ld).days) * (kce - kcm)))
                else:
                    kc = kci if d <= Pd else (kci + (d - Pd).days / max(1, (Md - Pd).days) * (kcm - kci) if d < Md else (kcm if d <= Ld else kcm + (d - Ld).days / max(1, (Ed - Ld).days) * (kce - kcm)))
                kc = fac * max(0, kc)
                if not close(kc, num(cell(0))): bad('Kc', d, cell(0), kc)
            else:
                kc = num(cell(0))
            S0 = EI if lay == 'annual' else Pd
            G = ri if d <= S0 else (rm if d >= Md else ri + (rm - ri) * (d - S0).days / max(1, (Md - S0).days))
            if not close(G, num(cell(1))): bad('root', d, cell(1), G)
            madd = mad
            for (cd_, cv_) in sorted(f.get('_madchg', [])):
                if d >= cd_: madd = cv_
            H = aw * G * wet; I = H * p; J = H * madd
            for k, off, v in (('TAW', 2, H), ('RAW', 3, I), ('target', 4, J)):
                if not close(v, num(cell(off))): bad(k, d, cell(off), v)
            K = cell(5)
            inseason = d >= g('bstart') and d <= Ed and (latest and d <= latest)
            if not inseason:
                if K not in (None, ''): bad('status', d, K, '')
                prevQ = None; continue
            if Bv[j] is None or gap:
                gap = True
                if K != 'ETO GAP': bad('status', d, K, 'ETO GAP')
                prevQ = None; continue
            Lx = min(H, num(g('bstart')) and 0 or 0) if prevQ is None else min(H, max(0, prevQ))
            if prevQ is None:
                Lx = min(H, num(fd[f'{X}{(81 if lay=="annual" else (84 if lay=="tree" else 90))}'].value) or 0); first = Lx
            L = num(cell(6))
            if not close(Lx, L): bad('carried', d, L, Lx)
            L = Lx
            Ks = 1 if L <= I else max(0, min(1, (H - L) / max(0.0001, H - I)))
            if not close(Ks, num(cell(7))): bad('Ks', d, cell(7), Ks)
            N = Ks * kc * Bv[j]
            if not close(N, num(cell(8))): bad('ETc act', d, cell(8), N)
            O = num(cell(9)) or 0
            if expect_auto and not ALF:
                no = d < Pd or d >= Ed or (isinstance(lastd, dt.datetime) and d > lastd) or (lay == 'annual' and dry > 0 and d >= Ed - dt.timedelta(days=dry))
                prevs = [Bv[k] for k in range(j) if isinstance(Bv[k], (int, float))]
                e7 = prevs[-1] if prevs else (Bv[j] if j == 0 and isinstance(Bv[j], (int, float)) else 0)
                Ox = 0 if (no or J <= 0) else ((L + Ks * kc * e7) if refill else J) if (L >= J or L + Ks * kc * e7 > J) else 0
                if not close(Ox, O): bad('net irrigation', d, O, Ox)
                O = Ox
            rain = Dv[j] or 0
            DP = max(0, rain + O - N - L); Q = min(H, max(0, L - rain - O + N))
            meas = cell(END + 3)
            mv = f.get('_meas', {}).get(d)
            if mv is not None:
                mx = min(H, max(0, (num(g('fc')) - mv) / 100 * G * 12 * wet))
                if not close(mx, num(meas)): bad('measured depletion', d, meas, mx)
            elif meas not in (None, ''): bad('measured depletion', d, meas, None)
            if meas not in (None, ''): Q = num(meas)
            if not close(DP, num(cell(DPo))): bad('deep perc', d, cell(DPo), DP)
            if not close(Q, num(cell(END))): bad('end depletion', d, cell(END), Q)
            # season sums from the sheet
            s['n'] += (num(cell(9)) or 0) > 0; s['irr'] += num(cell(9)) or 0; s['eta'] += num(cell(8)) or 0; s['dp'] += num(cell(DPo)) or 0; s['rain'] += rain
            if L - rain - O + N > H + 1e-9 and meas in (None, ''): bad('above TAW', d, L - rain - O + N, H)
            if meas not in (None, ''): s['add'] += num(meas) - min(H, max(0, L - rain - O + N))
            prevQ = num(cell(END)); lastQ = prevQ
        for k, v in mism.items():
            P.append(f'{tag}: {k} differs on {len(v)} days, e.g. {v[:2]}')
        # closure: first + ETa - rain - irr + DP = last (no measurements, no root-zone additions in these tests)
        if first is not None:
            cl = first + s['eta'] - s['rain'] - s['irr'] + s['dp'] + s['add'] - lastQ
            if abs(cl) > 1e-6: P.append(f'{tag}: season water balance does not close by {cl:.6f} in')
        # Summary season-to-date block
        hdr = [r for r in range(20, 45) if str(sm.cell(r, 1).value or '').startswith('Season to date')]
        if hdr:
            r = hdr[0] + 2 + i
            gross = s['irr'] / effv if effv else 0
            for c, v, nm in ((2, s['n'], 'irrigations'), (3, gross, 'gross'), (5, s['rain'], 'eff rain'), (6, s['eta'], 'ETc act')):
                got = num(sm.cell(r, c).value)
                if got is None and v == 0: continue
                if not close(got, v, 1e-6): P.append(f'{tag}: Summary {nm} {got} vs Daily Calc {v}')
        tot[tag] = (s['n'], round(s['irr'] / effv, 2) if effv else None, round(s['eta'], 2), round(s['dp'], 2))
    S['totals'] = tot
    return P, S
