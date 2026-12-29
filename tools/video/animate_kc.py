"""Animations for the related video "Kc and crop water use", one version per crop group, each with its own crop
and its own Kc curve, taken day by day from the group's demo workbook (Daily Calc: ETo and Kc).

  tree     Almond
  veg      Processing tomato
  forage   Corn silage, single crop (spring planted)
  alfalfa  Alfalfa, established (hay)

Scenes (one silent MP4 each, ending on a still hold so a scene can be trimmed to its voice):
  02 eto_to_etc        reference grass (ETo) vs. a young and a full crop; ETc = ETo x Kc
  03 kc_curve          the season's Kc curve drawn day by day, the crop growing with it, stage dates marked;
                       veg: then UC Kc curves for four planting dates (Hanson and May 2006, fig. 5);
                       tree: a note to check the Kc with the farm advisor;
                       alfalfa: Kc after a cut, at the peak and before the next cut, and the UC constant Kc (0.95)
  04 two_days          two days of the demo season: ETo x Kc, the day's water use, and the week around it
  05 in_the_checkbook  the Crops tab row (Kc values, stage dates), where real dates are recorded, ETo x Kc daily

Usage: python3 tools/video/animate_kc.py [group ...] [--scenes 02,03] [--frames veg:03:12,...] [--numbers]
Output: animations/x3_kc_<group>_<scene>_<name>.mp4
"""
import math, subprocess, sys, pathlib, datetime as dt
_ARGS = sys.argv[:]; sys.argv = [sys.argv[0]]
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))
import cairocffi as cairo
from animate_daily_balance import rgb, text, leaf, INK, GREY, BLUE, WATER, SOIL, GREEN, RED, LEAF, LEAF2, STEM
from animate_one_inch import canvas, title, rrect, boxed, ramp, alpha_in, ease, W, H, FPS, OUT
sys.argv = _ARGS
ROOT = pathlib.Path(__file__).resolve().parents[2]
ORANGE, GRASS, BARK = '#e07b00', '#7cb342', '#795548'

D = lambda s: dt.date.fromisoformat(s)
CROPS = {
    'veg': dict(name='Processing tomato', icon='tomato', start='2021-03-25', end='2021-08-25',
                stages=[('2021-04-01', 'Planting'), ('2021-04-29', 'End of initial stage'), ('2021-06-06', 'Full cover'),
                        ('2021-07-18', 'Late season'), ('2021-08-15', 'Harvest')],
                days=[('2021-04-15', 'April 15'), ('2021-07-01', 'July 1')],
                row=['Processing tomato', '0.15', '1.10', '0.85', 'Apr 1 · Apr 29 · Jun 6 · Jul 18 · Aug 15'],
                record='Observations tab: record the real stage dates'),
    'tree': dict(name='Almond', icon='almond', start='2021-02-15', end='2021-12-10',
                 stages=[('2021-03-01', 'Leafout'), ('2021-06-01', 'Mid-season'), ('2021-08-15', 'Late season'),
                         ('2021-11-30', 'Leaf drop')],
                 days=[('2021-04-15', 'April 15'), ('2021-07-15', 'July 15')],
                 row=['Almond', '0.40', '1.10', '0.45', 'Mar 1 · Jun 1 · Aug 15 · Nov 30'],
                 record='Observations tab: record the real stage dates'),
    'forage': dict(name='Corn silage (spring planted)', icon='corn', start='2021-03-25', end='2021-09-05',
                   stages=[('2021-04-01', 'Planting'), ('2021-05-10', 'End of initial stage'), ('2021-06-15', 'Full cover'),
                           ('2021-08-01', 'Late season'), ('2021-08-25', 'Harvest')],
                   days=[('2021-04-20', 'April 20'), ('2021-07-15', 'July 15')],
                   row=['Corn silage, spring planted', '0.16', '1.18', '1.02', 'Apr 1 · May 10 · Jun 15 · Aug 1 · Aug 25'],
                   record='Observations tab: record the real stage dates'),
    'alfalfa': dict(name='Alfalfa (established)', icon='alfalfa', start='2021-01-01', end='2021-12-05',
                    stages=[('2021-01-01', 'Green-up'), ('2021-03-03', 'Full cover')],
                    days=[('2021-07-08', 'July 8, just after cutting'), ('2021-07-21', 'July 21, full cover')],
                    row=['Alfalfa, established', '0.50', '1.20', '1.15', 'cut every ~28 days; Kc 0.5 just after cutting'],
                    record='Cuttings tab: record each real cut date'),
}

_series = {}
def series(g):
    """[(date, ETo, Kc)] for the demo field, from the group's demo workbook (cached values)."""
    if g not in _series:
        import openpyxl, warnings; warnings.filterwarnings('ignore')
        wb = openpyxl.load_workbook(ROOT / 'workbooks' / g / 'base' / f'{g}_one_field_demo.xlsx', data_only=True, read_only=True)
        ws = wb['Daily Calc']; rows = list(ws.iter_rows(min_row=4, values_only=True))
        kc = [i for i, h in enumerate(rows[0]) if str(h).endswith(' Kc')][0]
        _series[g] = [(r[0].date(), float(r[1] or 0), float(r[kc] or 0)) for r in rows[1:] if isinstance(r[0], dt.datetime)]
    return _series[g]

def numbers(g):
    """The two example days: ETo, Kc, ETc, and ETc summed over the week centred on the day."""
    s = series(g); out = []
    for d, label in CROPS[g]['days']:
        i = [k for k, r in enumerate(s) if r[0] == D(d)][0]
        e, k = s[i][1], s[i][2]
        wk = sum(r[1] * r[2] for r in s[i - 3:i + 4])
        out.append(dict(date=d, label=label, eto=e, kc=k, etc=e * k, week=wk))
    return out

# ------------------------------------------------------------------ crop drawings (size 0.15..1)
def grass(cr, x0, x1, y, a=1.0):
    cr.set_source_rgba(*rgb(SOIL, a)); cr.rectangle(x0, y, x1 - x0, 40); cr.fill()
    cr.set_source_rgba(*rgb(GRASS, a)); cr.set_line_width(4)
    for i in range(int((x1 - x0) / 9)):
        x = x0 + 5 + i * 9; h = 34 + 10 * math.sin(i * 1.7)
        cr.move_to(x, y); cr.line_to(x + 4 * math.sin(i), y - h); cr.stroke()

def tomato(cr, x, y, s, a=1.0):
    r = 26 + 74 * s
    for (dx, dy, k) in ((-0.55, -0.45, 0.6), (0.55, -0.45, 0.6), (0, -0.75, 0.7), (-0.25, -0.25, 0.55), (0.3, -0.2, 0.55)):
        cr.set_source_rgba(*rgb(LEAF if k > 0.6 else LEAF2, a)); cr.arc(x + dx * r, y + dy * r, k * r, 0, 2 * math.pi); cr.fill()
    if s > 0.7:
        for (dx, dy) in ((-0.5, -0.35), (0.45, -0.5), (0.1, -0.25), (-0.15, -0.7)):
            cr.set_source_rgba(*rgb('#e53935', a * min(1, (s - 0.7) / 0.2))); cr.arc(x + dx * r, y + dy * r, 0.13 * r, 0, 2 * math.pi); cr.fill()

def almond(cr, x, y, s, a=1.0):
    cr.set_source_rgba(*rgb(BARK, a)); cr.rectangle(x - 9, y - 120, 18, 120); cr.fill()
    cr.set_line_width(8); cr.move_to(x, y - 95); cr.line_to(x - 45, y - 150); cr.move_to(x, y - 105); cr.line_to(x + 40, y - 160); cr.stroke()
    if s > 0.2:
        r = 40 + 75 * s
        for (dx, dy, k) in ((0, -180, 1.0), (-0.6, -150, 0.75), (0.6, -150, 0.75)):
            cr.set_source_rgba(*rgb(LEAF if k == 1.0 else LEAF2, a * min(1, (s - 0.2) / 0.25)))
            cr.arc(x + dx * r, y + dy - (r - 40) * 0.3, k * r, 0, 2 * math.pi); cr.fill()

def corn(cr, x, y, s, a=1.0):
    h = 20 + 210 * s
    cr.set_source_rgba(*rgb(STEM, a)); cr.set_line_width(7); cr.move_to(x, y); cr.line_to(x, y - h); cr.stroke()
    n = max(2, int(2 + 6 * s))
    for i in range(n):
        yy = y - 12 - i * (h - 20) / n; L = (30 + 70 * s) * (1 - 0.35 * i / n)
        cr.save(); cr.translate(x, yy); cr.rotate((-0.35 if i % 2 else math.pi + 0.35))
        cr.move_to(0, 0); cr.curve_to(L * 0.4, -L * 0.18, L * 0.8, -L * 0.05, L, L * 0.12)
        cr.curve_to(L * 0.75, L * 0.05, L * 0.4, L * 0.04, 0, 0); cr.set_source_rgba(*rgb(LEAF if i % 2 else LEAF2, a)); cr.fill(); cr.restore()
    if s > 0.85:
        cr.set_source_rgba(*rgb('#c8a24a', a)); cr.set_line_width(4)
        for k in (-1, 0, 1): cr.move_to(x, y - h); cr.line_to(x + 14 * k, y - h - 30); cr.stroke()

def alfalfa(cr, x, y, s, a=1.0):
    h = 12 + 120 * s
    for i in range(11):
        xx = x - 85 + i * 17; hh = h * (0.85 + 0.15 * math.sin(i * 2.1))
        cr.set_source_rgba(*rgb(STEM, a)); cr.set_line_width(3); cr.move_to(xx, y); cr.line_to(xx, y - hh); cr.stroke()
        for j in range(max(1, int(4 * s) + 1)):
            yy = y - 8 - j * hh / (int(4 * s) + 1.5)
            for side in (-1, 1):
                cr.set_source_rgba(*rgb(LEAF if side > 0 else LEAF2, a)); cr.arc(xx + side * 6, yy, 5, 0, 2 * math.pi); cr.fill()
        if s > 0.95:
            cr.set_source_rgba(*rgb('#8e6bbf', a)); cr.arc(xx, y - hh - 4, 5, 0, 2 * math.pi); cr.fill()

ICON = {'tomato': tomato, 'almond': almond, 'corn': corn, 'alfalfa': alfalfa}
def crop(cr, g, x, y, s, a=1.0):
    cr.set_source_rgba(*rgb(SOIL, a)); cr.rectangle(x - 110, y, 220, 26); cr.fill()
    ICON[CROPS[g]['icon']](cr, x, y, max(0.12, min(1.0, s)), a)

def size_of(g, kc):
    s = series(g); lo = min(r[2] for r in s if r[2] > 0); hi = max(r[2] for r in s)
    return 0.15 + 0.85 * (kc - lo) / (hi - lo) if hi > lo else 1.0

# ------------------------------------------------------------------ scene 02: from ETo to the crop
def scene02(g, t):
    s, cr = canvas(); title(cr, 'From ETo to your crop')
    a1 = alpha_in(t, 0.5)
    grass(cr, 150, 650, 560, a1)
    text(cr, 400, 650, 'Reference grass', 40, INK, True, 'middle', a1)
    text(cr, 400, 700, 'uses ETo', 40, BLUE, True, 'middle', a1)
    a2 = alpha_in(t, 5.0); a3 = alpha_in(t, 9.0)
    crop(cr, g, 1000, 560, 0.18, a2)
    text(cr, 1000, 650, 'Young crop', 40, INK, True, 'middle', a2)
    text(cr, 1000, 700, 'uses less', 40, GREY, True, 'middle', a2)
    crop(cr, g, 1500, 560, 1.0, a3)
    text(cr, 1500, 650, 'Full crop', 40, INK, True, 'middle', a3)
    text(cr, 1500, 700, 'can use more', 40, GREY, True, 'middle', a3)
    text(cr, W / 2, 800, f"{CROPS[g]['name']}", 36, GREY, False, 'middle', a2)
    boxed(cr, 360, 880, 1200, 110, 'Crop water use (ETc)  =  ETo  ×  Kc', 56, '#ffffff', BLUE, alpha_in(t, 14.0))
    return s

# ------------------------------------------------------------------ scene 03: the Kc curve
def scene03(g, t):
    c = CROPS[g]; s, cr = canvas(); title(cr, f"Kc through the season: {c['name'].lower() if g != 'tree' else 'almond'}")
    d0, d1 = D(c['start']), D(c['end']); span = (d1 - d0).days
    X0, X1, Y0, Y1 = 220, 1700, 950, 560          # chart box: Kc 0 at Y0, 1.3 at Y1
    xd = lambda d: X0 + (X1 - X0) * (d - d0).days / span
    yk = lambda k: Y0 - (Y0 - Y1) * k / 1.3
    pts = [(xd(r[0]), yk(r[2]), r) for r in series(g) if d0 <= r[0] <= d1]
    # axes
    cr.set_source_rgba(*rgb(INK)); cr.set_line_width(3)
    cr.move_to(X0, Y1 - 20); cr.line_to(X0, Y0); cr.line_to(X1, Y0); cr.stroke()
    for k in (0.5, 1.0):
        cr.set_source_rgba(*rgb(GREY, 0.4)); cr.set_line_width(1.5); cr.set_dash([6, 8]); cr.move_to(X0, yk(k)); cr.line_to(X1, yk(k)); cr.stroke(); cr.set_dash([])
        text(cr, X0 - 16, yk(k) + 12, f'{k:.1f}', 32, GREY, False, 'end')
    text(cr, X0 - 16, Y0 + 12, '0', 32, GREY, False, 'end')
    text(cr, X0 - 40, Y1 + 10, 'Kc', 38, INK, True, 'end')
    m = d0.replace(day=1)
    while m <= d1:
        if m >= d0: text(cr, xd(m), Y0 + 42, m.strftime('%b'), 30, GREY, False, 'middle')
        m = (m.replace(day=28) + dt.timedelta(days=4)).replace(day=1)
    # stage lines
    for k, (d, lab) in enumerate(c['stages']):
        x = xd(D(d)); a = alpha_in(t, 1.0 + 0.3 * k)
        cr.set_source_rgba(*rgb(GREY, 0.5 * a)); cr.set_line_width(2); cr.set_dash([4, 6]); cr.move_to(x, Y0); cr.line_to(x, Y1 - 10); cr.stroke(); cr.set_dash([])
        text(cr, x + (60 if x < X0 + 10 else 0), Y1 - 24 - 34 * (k % 2), lab, 26, INK, True, 'middle', a)
    # cuttings (alfalfa): the days Kc drops back
    cuts = [p for p0, p in zip(pts, pts[1:]) if p0[2][2] - p[2][2] > 0.4 and p[2][2] > 0]
    live = [i for i, p in enumerate(pts) if p[2][2] > 0]          # days with a crop
    # the curve, drawn day by day
    f = ramp(t, 3.0, 23.0)
    n = max(live[0] + 1, min(live[-1] + 1, live[0] + 1 + int((live[-1] - live[0]) * f)))
    cr.set_source_rgba(*rgb(GREEN)); cr.set_line_width(7); cr.set_line_join(cairo.LINE_JOIN_ROUND)
    first = True
    for x, y, r in pts[:n]:
        if r[2] <= 0: first = True; continue
        (cr.move_to if first else cr.line_to)(x, y); first = False
    cr.stroke()
    for x, y, r in cuts:
        if x <= pts[n - 1][0]:
            text(cr, x, Y0 - 16, 'cut', 24, ORANGE, True, 'middle')
    # the dot for today, the crop above the chart, and the day's Kc
    x, y, r = pts[n - 1]
    if r[2] > 0:
        cr.set_source_rgba(*rgb(GREEN)); cr.arc(x, y, 13, 0, 2 * math.pi); cr.fill()
        cr.set_source_rgb(1, 1, 1); cr.arc(x, y, 5, 0, 2 * math.pi); cr.fill()
    cx = max(480, min(1600, x))
    crop(cr, g, cx, 420, size_of(g, r[2]) if r[2] > 0 else 0.12)
    cr.set_source_rgba(*rgb(INK)); rrect(cr, 60, 150, 300, 70, 12); cr.fill()
    text(cr, 210, 198, r[0].strftime('%b %d'), 38, '#ffffff', True, 'middle')
    text(cr, 210, 262, f'Kc {r[2]:.2f}' if r[2] > 0 else 'no crop', 40, GREEN, True, 'middle')
    if g == 'tree':
        boxed(cr, 390, 150, 1080, 110, 'Typical values. Ask your farm advisor for your orchard\'s Kc.', 34, INK, '#fff3c4', alpha_in(t, 18.0))
        text(cr, 920, 300, 'The weather can move the stages earlier or later.', 32, GREY, False, 'middle', alpha_in(t, 26.0))
    if g == 'alfalfa':
        alf_cycle(cr, t, pts, cuts, xd, yk, X0, X1, pts[n - 1][0])
    if g == 'veg' and t >= PHASE2:
        s = veg_planting(t)
    return s

# ------------------------------------------------------------------ alfalfa: one cutting cycle and the UC constant Kc
def alf_cycle(cr, t, pts, cuts, xd, yk, X0, X1, xnow):
    c = min(cuts, key=lambda p: abs((p[2][0] - D('2021-07-08')).days))          # the cut nearest early July
    i = [k for k, p in enumerate(pts) if p[2][0] == c[2][0]][0]
    nxt = [p for p in cuts if p[2][0] > c[2][0]][0]; j = [k for k, p in enumerate(pts) if p[2][0] == nxt[2][0]][0]
    seg = pts[i:j]; hi = max(p[2][2] for p in seg); flat = [p for p in seg if p[2][2] >= hi - 1e-6]
    top = flat[len(flat) // 2]; before = pts[j - 1]
    for (x, y, r), lab, t0, dx, dy, anc in ((c, 'right after cut', 13.0, 0, 70, 'middle'), (top, 'peak', 17.0, -24, -36, 'end'),
                                            (before, 'just before cut', 20.0, 22, -44, 'start')):
        if x > xnow: continue                      # wait until the curve has been drawn that far
        a = alpha_in(t, t0)
        cr.set_source_rgba(*rgb(ORANGE, a)); cr.arc(x, y, 12, 0, 2 * math.pi); cr.fill()
        text(cr, x + dx, y + dy, f'{r[2]:.2f} {lab}', 28, ORANGE, True, anc, a)
    a = alpha_in(t, 28.0); y = yk(0.95)
    cr.set_source_rgba(*rgb(BLUE, a)); cr.set_line_width(5); cr.set_dash([18, 10]); cr.move_to(X0, y); cr.line_to(X1, y); cr.stroke(); cr.set_dash([])
    boxed(cr, 420, 150, 1080, 100, 'UC constant Kc: about 0.95 for the whole season', 40, '#ffffff', BLUE, a)

# ------------------------------------------------------------------ processing tomato: the planting date moves the curve
PHASE2 = 26.0
UC_CURVES = [   # planting date, (day of year: start, middle of the rise, end), steepness – read from Hanson and May (2006), fig. 5
    ('March 1', 70, 127, 200, 9.0, '#d9534f'), ('April 2', 100, 146, 228, 7.0, '#26a269'),
    ('May 1', 125, 168, 250, 6.5, '#1f77d0'), ('May 25', 145, 184, 275, 6.0, '#f0a500')]
def uc_kc(d, mid, k): return 0.13 + 0.96 / (1 + math.exp(-(d - mid) / k))

def veg_planting(t):
    s, cr = canvas(); title(cr, 'Kc depends on the planting date')
    tt = t - PHASE2
    X0, X1, Y0, Y1 = 220, 1700, 950, 470
    d0, d1 = 32, 305                      # Feb 1 .. Nov 1 (day of year)
    xd = lambda d: X0 + (X1 - X0) * (d - d0) / (d1 - d0)
    yk = lambda k: Y0 - (Y0 - Y1) * k / 1.3
    cr.set_source_rgba(*rgb(INK)); cr.set_line_width(3)
    cr.move_to(X0, Y1 - 20); cr.line_to(X0, Y0); cr.line_to(X1, Y0); cr.stroke()
    for k in (0.5, 1.0):
        cr.set_source_rgba(*rgb(GREY, 0.4)); cr.set_line_width(1.5); cr.set_dash([6, 8]); cr.move_to(X0, yk(k)); cr.line_to(X1, yk(k)); cr.stroke(); cr.set_dash([])
        text(cr, X0 - 16, yk(k) + 12, f'{k:.1f}', 32, GREY, False, 'end')
    text(cr, X0 - 16, Y0 + 12, '0', 32, GREY, False, 'end'); text(cr, X0 - 40, Y1 + 10, 'Kc', 38, INK, True, 'end')
    for m in range(2, 11):
        d = dt.date(2021, m, 1).timetuple().tm_yday
        text(cr, xd(d), Y0 + 42, dt.date(2021, m, 1).strftime('%b'), 30, GREY, False, 'middle')
    # planting and harvest windows
    a = alpha_in(tt, 0.3)
    for (da, db, lab, col, y) in ((25, 155, 'Planting: late January to early June', LEAF, 170),
                                  (175, 290, 'Harvest: late June into October', '#e53935', 250)):
        cr.set_source_rgba(*rgb(col, 0.25 * a)); rrect(cr, max(X0, xd(da)), y, xd(db) - max(X0, xd(da)), 60, 14); cr.fill()
        text(cr, (max(X0, xd(da)) + xd(db)) / 2, y + 42, lab, 32, INK, True, 'middle', a)
    # the four curves, one after another
    for n, (lab, ds, mid, de, k, col) in enumerate(UC_CURVES):
        f = ramp(tt, 3.0 + 3.2 * n, 5.8 + 3.2 * n)
        if f <= 0: continue
        dend = ds + (de - ds) * f
        cr.set_source_rgba(*rgb(col)); cr.set_line_width(6); cr.set_line_join(cairo.LINE_JOIN_ROUND)
        d = ds; cr.move_to(xd(d), yk(uc_kc(d, mid, k)))
        while d < dend: d = min(dend, d + 1); cr.line_to(xd(d), yk(uc_kc(d, mid, k)))
        cr.stroke()
        a = alpha_in(tt, 3.0 + 3.2 * n)
        cr.set_source_rgba(*rgb(col, a)); cr.arc(xd(ds), yk(uc_kc(ds, mid, k)), 10, 0, 2 * math.pi); cr.fill()
        lx, ly = 1260, 730 + 52 * n
        cr.set_source_rgba(*rgb(col, a)); cr.rectangle(lx, ly - 22, 46, 10); cr.fill()
        text(cr, lx + 62, ly - 8, f'Planted {lab}', 32, INK, True, 'start', a)
    text(cr, X1, 1045, 'Kc curves after Hanson and May (2006), UC Davis, California Agriculture 60(2), fig. 5', 24, GREY, False, 'end', alpha_in(tt, 3.0))
    return s

# ------------------------------------------------------------------ scene 04: two days
def glass(cr, x, y, w, h, fill, a=1.0):
    cr.set_source_rgba(*rgb(WATER, 0.85 * a)); cr.rectangle(x, y + h * (1 - fill), w, h * fill); cr.fill()
    cr.set_source_rgba(*rgb(GREY, a)); cr.set_line_width(5)
    cr.move_to(x, y); cr.line_to(x, y + h); cr.line_to(x + w, y + h); cr.line_to(x + w, y); cr.stroke()

def scene04(g, t):
    s, cr = canvas(); title(cr, 'Two days, two Kc values')
    ex = numbers(g)
    top = max(e['etc'] for e in ex) * 1.15
    for i, e in enumerate(ex):
        x0 = 120 + i * 860; t0 = 1.0 + i * 9.0; a = alpha_in(t, t0)
        cr.set_source_rgba(*rgb('#f7f9fa', a)); rrect(cr, x0, 150, 820, 760, 22); cr.fill()
        text(cr, x0 + 410, 215, e['label'], 40, INK, True, 'middle', a)
        crop(cr, g, x0 + 220, 560, size_of(g, e['kc']), a)
        text(cr, x0 + 220, 640, f"ETo {e['eto']:.2f} in", 38, BLUE, True, 'middle', a)
        text(cr, x0 + 220, 690, f"Kc {e['kc']:.2f}", 38, GREEN, True, 'middle', alpha_in(t, t0 + 1.5))
        fill = (e['etc'] / top) * ramp(t, t0 + 3.0, t0 + 6.0)
        glass(cr, x0 + 520, 300, 180, 400, fill, a)
        text(cr, x0 + 610, 750, f"{e['etc']:.2f} inch", 44, INK, True, 'middle', alpha_in(t, t0 + 5.5))
        text(cr, x0 + 610, 795, 'that day', 32, GREY, False, 'middle', alpha_in(t, t0 + 5.5))
        text(cr, x0 + 410, 870, f"{e['eto']:.2f} × {e['kc']:.2f} = {e['etc']:.2f}", 36, GREY, True, 'middle', alpha_in(t, t0 + 4.0))
    b = alpha_in(t, 21.0)
    w0, w1 = ex[0]['week'], ex[1]['week']
    boxed(cr, 260, 950, 1400, 90, f'In one week: about {w0:.1f} inch vs. about {w1:.1f} inches', 44, '#ffffff', BLUE, b)
    return s

# ------------------------------------------------------------------ scene 05: in the checkbook
def scene05(g, t):
    c = CROPS[g]; s, cr = canvas(); title(cr, 'The checkbook does this for you')
    text(cr, W / 2, 190, 'Crops tab: typical values for your crop', 38, GREY, False, 'middle', alpha_in(t, 0.3))
    cols = [('Crop', 470), ('Kc initial', 230), ('Kc full cover', 260), ('Kc end', 200), ('Stage dates', 640)]
    x0 = (W - sum(w for _, w in cols)) / 2; y0 = 240
    x = x0
    for i, ((h, w), v) in enumerate(zip(cols, c['row'])):
        cr.set_source_rgba(*rgb('#1f4e79')); cr.rectangle(x, y0, w, 80); cr.fill()
        text(cr, x + w / 2, y0 + 52, h, 30, '#ffffff', True, 'middle')
        on = 1 <= i <= 3 and 3.0 <= t < 9.0
        cr.set_source_rgba(*rgb('#fff3c4' if on else '#ffffff')); cr.rectangle(x, y0 + 80, w, 90); cr.fill()
        cr.set_source_rgba(*rgb('#90a4ae')); cr.set_line_width(2); cr.rectangle(x, y0, w, 170); cr.stroke()
        text(cr, x + w / 2, y0 + 140, v, 30 if i in (0, 4) else 40, INK, True, 'middle')
        x += w
    text(cr, W / 2, 500, 'Typical values: check them with your farm advisor.', 38, INK, True, 'middle', alpha_in(t, 7.0))
    boxed(cr, 360, 570, 1200, 90, c['record'], 40, INK, '#fff3c4', alpha_in(t, 11.0))
    text(cr, W / 2, 720, '… and the Kc curve follows your field.', 36, GREY, False, 'middle', alpha_in(t, 12.5))
    boxed(cr, 360, 820, 1200, 110, 'Every day:  ETo  ×  Kc  =  crop water use', 50, '#ffffff', BLUE, alpha_in(t, 16.0))
    return s

SCENES = {'02': ('eto_to_etc', scene02, 30.0), '03': ('kc_curve', scene03, 30.0),
          '04': ('two_days', scene04, 38.0), '05': ('in_the_checkbook', scene05, 34.0)}

LENGTH = {('veg', '03'): 52.0, ('tree', '03'): 40.0, ('alfalfa', '03'): 50.0}   # scene 3 holds longer for the extra text

def render(g, key):
    name, fn, length = SCENES[key]; length = LENGTH.get((g, key), length)
    out = OUT / f'x3_kc_{g}_{key}_{name}.mp4'; tmp = out.with_name(out.stem + '.part.mp4'); OUT.mkdir(exist_ok=True)
    n = int(round(length * FPS))
    p = subprocess.Popen(['ffmpeg', '-y', '-loglevel', 'error', '-f', 'rawvideo', '-pix_fmt', 'bgra', '-s', f'{W}x{H}',
                          '-r', str(FPS), '-i', '-', '-c:v', 'libx264', '-crf', '18', '-preset', 'veryfast',
                          '-pix_fmt', 'yuv420p', '-movflags', '+faststart', str(tmp)], stdin=subprocess.PIPE)
    for i in range(n): p.stdin.write(bytes(fn(g, i / FPS).get_data()))
    p.stdin.close()
    if p.wait() == 0: tmp.rename(out); print(f'{out.name}  {length:.0f} s')

if __name__ == '__main__':
    args = sys.argv[1:]
    if '--numbers' in args:
        for g in CROPS:
            for e in numbers(g): print(g, e)
    elif '--frames' in args:
        for item in args[args.index('--frames') + 1].split(','):
            g, k, tt = item.split(':'); f = f'/tmp/kc_{g}_{k}_{float(tt):.1f}.png'
            SCENES[k][1](g, float(tt)).write_to_png(f); print(f)
    else:
        groups = [a for a in args if a in CROPS] or list(CROPS)
        keys = args[args.index('--scenes') + 1].split(',') if '--scenes' in args else list(SCENES)
        for g in groups:
            for k in keys: render(g, k)
