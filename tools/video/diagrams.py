"""Draw the episode 1 diagrams (cues 2 and 3) as SVG and 1920x1080 PNG.

Usage: python3 tools/video/diagrams.py [en]
All words are in TEXT below, so a Spanish or Punjabi version only needs a new dictionary.
Output: diagrams/ep1_soil_bank_account, ep1_daily_balance (no p lines) and ep2_mad_and_p (with the
two possible stress lines), each as <name>_<lang>.svg/.png
"""
import sys, pathlib, subprocess, html

TEXT = {
    'en': {
        't1': 'The soil is a water bank account',
        'deposits': 'Deposits', 'rain': '+ Rain', 'irr': '+ Irrigation',
        'withdrawal': 'Withdrawal', 'use': '− Crop water use', 'use2': '(ETo × Kc)',
        'full': 'Full', 'full2': 'field capacity', 'empty': 'Empty', 'empty2': 'wilting point',
        'mad': 'Irrigation point (MAD)', 'mad2': '→ IRRIGATE NOW', 'stress': 'Crop stress begins',
        'p_upper': 'p less than MAD:', 'p_upper2': 'the crop is stressed before you irrigate',
        'p_lower': 'p greater than MAD:', 'p_lower2': 'you irrigate before stress begins',
        'avail': 'Water the crop uses', 'avail2': 'before you irrigate', 'reserve': 'Water kept', 'reserve2': 'in reserve',
        'p_note': 'p can be less than or greater than MAD,', 'p_note2': 'depending on your irrigation decisions.',
        'water': 'Water left in', 'water2': 'the root zone',
        'cap1': 'The checkbook keeps this balance every day and tells you when to irrigate and how much.',
        't2': 'Day by day: the balance falls, irrigation refills it',
        'yaxis': 'Water left in the root zone', 'days': 'Days', 'day': 'Day',
        'uses': 'Each day the crop', 'uses2': 'uses some water',
        'refill': 'Irrigation', 'refill2': 'refills the soil', 'rainev': 'Rain',
        'irrmark': 'Irrigation',
    },
}
FONT = "Arial, 'Liberation Sans', 'DejaVu Sans', sans-serif"
INK, GREY, BLUE, WATER, SOIL, GREEN, ORANGE, RED = '#1f2a33', '#5f6b75', '#2f6fb3', '#7fb2e5', '#e3cfa9', '#2e7d32', '#e07b00', '#c62828'

def t(x, y, s, size=40, fill=INK, anchor='start', weight='normal'):
    return f'<text x="{x}" y="{y}" font-family="{FONT}" font-size="{size}" fill="{fill}" text-anchor="{anchor}" font-weight="{weight}">{html.escape(s)}</text>'

def arrow(x1, y1, x2, y2, color, w=10, curve=None):
    path = f'M{x1},{y1} Q{curve[0]},{curve[1]} {x2},{y2}' if curve else f'M{x1},{y1} L{x2},{y2}'
    mid = color.strip('#')
    return (f'<defs><marker id="h{mid}" markerWidth="5" markerHeight="5" refX="2.5" refY="2.5" orient="auto">'
            f'<path d="M0,0 L5,2.5 L0,5 z" fill="{color}"/></marker></defs>'
            f'<path d="{path}" stroke="{color}" stroke-width="{w}" fill="none" stroke-linecap="round" marker-end="url(#h{mid})"/>')

def svg(body):
    return f'<svg xmlns="http://www.w3.org/2000/svg" width="1920" height="1080" viewBox="0 0 1920 1080"><rect width="1920" height="1080" fill="#ffffff"/>{body}</svg>'

def plant(cx, ground):
    s = [f'<path d="M{cx},{ground} C{cx-4},{ground-60} {cx+6},{ground-100} {cx},{ground-140}" stroke="{GREEN}" stroke-width="10" fill="none" stroke-linecap="round"/>']
    for dx, dy, rot in ((-38, -70, -35), (40, -95, 35), (-30, -125, -30), (30, -145, 25)):
        s.append(f'<ellipse cx="{cx+dx}" cy="{ground+dy}" rx="40" ry="16" fill="#43a047" transform="rotate({rot} {cx+dx} {ground+dy})"/>')
    for dx, dy in ((-90, 210), (-40, 290), (10, 330), (60, 280), (100, 200)):   # roots
        s.append(f'<path d="M{cx},{ground} Q{cx+dx*0.4},{ground+dy*0.5} {cx+dx},{ground+dy}" stroke="#8d6e4a" stroke-width="5" fill="none" stroke-linecap="round"/>')
    return ''.join(s)

def diagram1(T, show_p=False):
    x0, x1, top, bot = 700, 1220, 330, 910
    H = bot - top; mad = top + 0.45 * H; p_hi = top + 0.27 * H; p_lo = top + 0.63 * H
    b = [t(960, 100, T['t1'], 64, INK, 'middle', 'bold')]
    b.append(f'<rect x="{x0}" y="{top}" width="{x1-x0}" height="{H}" rx="18" fill="{SOIL}" stroke="#8d6e4a" stroke-width="6"/>')
    # the water left reaches exactly the irrigation point: the brown part above it is the water used (MAD)
    b.append(f'<path d="M{x0+3},{mad} L{x1-3},{mad} L{x1-3},{top+18} Q{x1-3},{top+3} {x1-18},{top+3} L{x0+18},{top+3} Q{x0+3},{top+3} {x0+3},{top+18} Z" fill="{WATER}"/>')
    b.append(f'<rect x="{x0-20}" y="{top-14}" width="{x1-x0+40}" height="16" rx="6" fill="#7cb342"/>')
    b.append(plant(960, top - 6))
    b.append(t(x0 - 55, (top + mad) / 2 + 2, T['avail'], 36, BLUE, 'end', 'bold') + t(x0 - 55, (top + mad) / 2 + 46, T['avail2'], 36, BLUE, 'end', 'bold'))
    b.append(t(960, 790, T['reserve'], 42, '#6d4c2f', 'middle', 'bold') + t(960, 842, T['reserve2'], 42, '#6d4c2f', 'middle', 'bold'))
    for y, a, c in ((top, T['full'], T['full2']), (bot, T['empty'], T['empty2'])):     # left scale
        b.append(f'<line x1="{x0-40}" y1="{y}" x2="{x0}" y2="{y}" stroke="{INK}" stroke-width="4"/>')
        b.append(t(x0 - 55, y - 4, a, 44, INK, 'end', 'bold') + t(x0 - 55, y + 42, c, 36, GREY, 'end'))
    for y in ((p_hi, p_lo) if show_p else ()):                                          # two possible stress points
        b.append(f'<line x1="{x0-20}" y1="{y}" x2="{x1+40}" y2="{y}" stroke="{ORANGE}" stroke-width="5" stroke-dasharray="10 10"/>')
    b.append(f'<line x1="{x0-20}" y1="{mad}" x2="{x1+40}" y2="{mad}" stroke="{RED}" stroke-width="7"/>')
    if show_p: b.append(t(x1 + 60, p_hi - 34, T['p_upper'], 36, ORANGE, 'start', 'bold') + t(x1 + 60, p_hi + 6, T['p_upper2'], 32, ORANGE))
    b.append(t(x1 + 60, mad - 38, T['mad'], 44, RED, 'start', 'bold') + t(x1 + 60, mad + 10, T['mad2'], 40, RED, 'start', 'bold'))
    if show_p: b.append(t(x1 + 60, p_lo - 34, T['p_lower'], 36, ORANGE, 'start', 'bold') + t(x1 + 60, p_lo + 6, T['p_lower2'], 32, ORANGE))
    if show_p: b.append(t(x1 + 60, 815, T['p_note'], 32, INK, 'start', 'bold') + t(x1 + 60, 855, T['p_note2'], 32, INK, 'start', 'bold'))
    b.append(t(260, 175, T['deposits'], 52, GREEN, 'start', 'bold') + t(260, 232, T['rain'], 42, INK) + t(260, 282, T['irr'], 42, INK))
    b.append(arrow(520, 230, 745, 302, GREEN, 12, curve=(680, 205)))
    b.append(t(1440, 175, T['withdrawal'], 52, ORANGE, 'start', 'bold') + t(1440, 232, T['use'], 42, INK) + t(1440, 282, T['use2'], 42, GREY))
    b.append(arrow(1010, 200, 1410, 215, ORANGE, 12, curve=(1210, 140)))
    b.append(t(960, 1045, T['cap1'], 36, GREY, 'middle'))
    return svg(''.join(b))

def diagram2(T, show_p=False):
    X0, X1, Y0, Y1 = 230, 1290, 250, 860          # chart box: Y0 = full, Y1 = empty
    days = 21; dx = (X1 - X0) / days; use = 8.5
    mad_lvl, p_hi_lvl, p_lo_lvl = 55, 73, 37        # water left (%): same lines as the cue 2 diagram
    y = lambda lvl: Y1 - (Y1 - Y0) * lvl / 100
    pts, irr_days, rain_day, lvl = [(X0, y(100))], [], 15, 100.0
    for d in range(days):
        xs = X0 + d * dx
        if d == rain_day: lvl = min(100, lvl + 18); pts.append((xs, y(lvl)))
        if lvl - use < mad_lvl:                      # morning check: today would cross the irrigation point
            irr_days.append(d); lvl = 100; pts.append((xs, y(lvl)))
        lvl -= use * (0.75 if d == rain_day else 1); pts.append((xs + dx, y(lvl)))
    b = [t(960, 100, T['t2'], 60, INK, 'middle', 'bold')]
    b.append(t(X0, Y0 - 88, T['yaxis'], 38, GREY))
    line = ' '.join(f'{px:.1f},{py:.1f}' for px, py in pts)
    b.append(f'<rect x="{X0}" y="{y(mad_lvl)}" width="{X1-X0}" height="{Y1-y(mad_lvl)}" fill="{SOIL}"/>')       # reserve
    b.append(f'<clipPath id="above"><rect x="{X0}" y="{Y0-5}" width="{X1-X0}" height="{y(mad_lvl)-Y0+5}"/></clipPath>')
    b.append(f'<polygon points="{X0},{Y1} {line} {X1},{Y1}" fill="{WATER}" clip-path="url(#above)"/>')
    b.append(t(X0 + 0.62 * (X1 - X0), y(15), T['reserve'] + ' ' + T['reserve2'], 40, '#6d4c2f', 'middle', 'bold'))
    b.append(f'<polyline points="{line}" fill="none" stroke="{BLUE}" stroke-width="8" stroke-linejoin="round"/>')
    b.append(f'<line x1="{X0}" y1="{Y0}" x2="{X0}" y2="{Y1}" stroke="{INK}" stroke-width="4"/><line x1="{X0}" y1="{Y1}" x2="{X1}" y2="{Y1}" stroke="{INK}" stroke-width="4"/>')
    b.append(f'<line x1="{X0}" y1="{Y0}" x2="{X1}" y2="{Y0}" stroke="{GREY}" stroke-width="2" stroke-dasharray="6 8"/>')
    b.append(t(X0 - 20, Y0 + 14, T['full'], 40, INK, 'end', 'bold') + t(X0 - 20, Y1 + 14, T['empty'], 40, INK, 'end', 'bold'))
    for lvl_ in ((p_hi_lvl, p_lo_lvl) if show_p else ()):
        b.append(f'<line x1="{X0}" y1="{y(lvl_)}" x2="{X1+20}" y2="{y(lvl_)}" stroke="{ORANGE}" stroke-width="5" stroke-dasharray="10 10"/>')
    b.append(f'<line x1="{X0}" y1="{y(mad_lvl)}" x2="{X1+20}" y2="{y(mad_lvl)}" stroke="{RED}" stroke-width="7"/>')
    lx = X1 + 40                                     # labels: last line level with its own line, as in cue 2
    if show_p: b.append(t(lx, y(p_hi_lvl) - 34, T['p_upper'], 34, ORANGE, 'start', 'bold') + t(lx, y(p_hi_lvl) + 6, T['p_upper2'], 30, ORANGE))
    b.append(t(lx, y(mad_lvl) - 38, T['mad'], 40, RED, 'start', 'bold') + t(lx, y(mad_lvl) + 10, T['mad2'], 36, RED, 'start', 'bold'))
    if show_p: b.append(t(lx, y(p_lo_lvl) - 34, T['p_lower'], 34, ORANGE, 'start', 'bold') + t(lx, y(p_lo_lvl) + 6, T['p_lower2'], 30, ORANGE))
    for d in range(days + 1):
        xs = X0 + d * dx; b.append(f'<line x1="{xs:.1f}" y1="{Y1}" x2="{xs:.1f}" y2="{Y1+12}" stroke="{INK}" stroke-width="3"/>')
        if d in (1, 7, 14, 21): b.append(t(xs - dx / 2, Y1 + 56, f"{T['day']} {d}", 32, GREY, 'middle'))
    b.append(t(X1, Y1 + 100, T['days'], 34, GREY, 'end'))
    for d in irr_days:                               # green circles, as on the Charts tab
        xs = X0 + d * dx; b.append(f'<circle cx="{xs:.1f}" cy="{Y1-26}" r="16" fill="{GREEN}"/>')
    b.append(t(X1 - 10, Y1 - 60, T['irrmark'], 30, GREEN, 'end'))
    xr = X0 + rain_day * dx; ytop = min(py for px, py in pts if abs(px - xr) < 1)
    b.append(t(xr, ytop - 110, T['rainev'], 36, BLUE, 'middle', 'bold'))
    b.append(arrow(xr, ytop - 95, xr, ytop - 22, BLUE, 6))
    xi = X0 + irr_days[0] * dx
    b.append(t(xi + 14, Y0 - 22, T['refill'] + ' ' + T['refill2'], 36, GREEN, 'start', 'bold'))
    seg = X0 + 2.5 * dx
    b.append(t(X0 + 20, y(30), T['uses'], 34, INK) + t(X0 + 20, y(30) + 42, T['uses2'], 34, INK))
    b.append(arrow(seg, y(30) - 40, seg, y(100 - 2.5 * use) + 18, INK, 5))
    return svg(''.join(b))

if __name__ == '__main__':
    lang = sys.argv[1] if len(sys.argv) > 1 else 'en'
    out = pathlib.Path(__file__).resolve().parents[2] / 'diagrams'; out.mkdir(exist_ok=True)
    jobs = (('ep1_soil_bank_account', diagram1, False), ('ep1_daily_balance', diagram2, False),
            ('ep2_mad_and_p', diagram1, True))           # p and MAD are explained later, in episode 2
    for name, fn, show_p in jobs:
        p = out / f'{name}_{lang}.svg'; p.write_text(fn(TEXT[lang], show_p), encoding='utf8')
        subprocess.run(['rsvg-convert', '-w', '1920', '-h', '1080', '-o', str(p.with_suffix('.png')), str(p)], check=True)
        print('wrote', p.relative_to(out.parent), 'and .png')
