"""Animated version of the 'Day by day' diagram (episode 1, scene 3), for farmers.

Left: a soil column under a crop. Each day the crop uses water (the blue part goes down, small drops
rise from the leaves); when the water reaches the irrigation point, irrigation refills the soil;
once, rain fills it part way. Right: the same balance drawn as a line, day by day, in step with the
column, so the chart in the workbook is linked to what happens in the soil.

Same water model and colors as ep1_daily_balance in diagrams.py. Silent (the voice is added in
Vids). Output: 1920x1080, 30 fps, H.264.

Used in episode 1, scene 3 (all four groups), in place of the still diagram.

Usage: python3 tools/video/animate_daily_balance.py [out.mp4] [--frames t1,t2,...]  (--frames: PNG stills)
"""
import math, subprocess, sys, pathlib, random
import cairocffi as cairo

W, H, FPS = 1920, 1080, 30
INK, GREY, BLUE, WATER, SOIL, GREEN, RED = '#1f2a33', '#5f6b75', '#2f6fb3', '#7fb2e5', '#e3cfa9', '#2e7d32', '#c62828'
DRY, SKY, LEAF, LEAF2, STEM, ROOT = '#f4ecdc', '#eef6fc', '#43a047', '#2e7d32', '#3b7a2a', '#8d6e4a'
FONT = 'Liberation Sans'
T = {'title': 'Day by day: the crop uses water, irrigation refills the soil', 'day': 'Day',
     'full': 'Full', 'empty': 'Empty', 'mad': 'Irrigation point (MAD)', 'now': 'IRRIGATE NOW',
     'irr': 'Irrigation', 'rain': 'Rain', 'use': 'The crop uses water', 'can_use': 'Water the crop uses',
     'reserve': 'Water kept in reserve', 'days': 'Days'}

# ---- water model (same as diagrams.py diagram2) -----------------------------------------------------------
DAYS, USE, MAD, RAIN_DAY, RAIN_ADD = 21, 8.5, 55, 15, 18
T_INTRO, T_DAY, T_EVENT, T_END = 1.2, 0.8, 0.9, 3.0
segs, t, lvl = [], T_INTRO, 100.0       # (kind, t0, t1, day, lvl0, lvl1)
for d in range(DAYS):
    if d == RAIN_DAY:
        segs.append(('rain', t, t + T_EVENT, d, lvl, min(100, lvl + RAIN_ADD))); t += T_EVENT; lvl = min(100, lvl + RAIN_ADD)
    if lvl - USE < MAD:
        segs.append(('irr', t, t + T_EVENT, d, lvl, 100.0)); t += T_EVENT; lvl = 100.0
    u = USE * (0.75 if d == RAIN_DAY else 1)
    segs.append(('use', t, t + T_DAY, d, lvl, lvl - u)); t += T_DAY; lvl -= u
DURATION = t + T_END

def ease(x): return x * x * (3 - 2 * x)

def state(tt):
    """Water level, day position (0..21), current segment and its progress, at time tt."""
    if tt < T_INTRO: return 100.0, 0.0, None, 0.0
    for s in segs:
        if s[1] <= tt < s[2]:
            f = (tt - s[1]) / (s[2] - s[1])
            g = ease(f) if s[0] != 'use' else f
            return s[4] + (s[5] - s[4]) * g, s[3] + (f if s[0] == 'use' else 0), s, f
    return segs[-1][5], float(DAYS), None, 1.0

# ---- layout ------------------------------------------------------------------------------------------------
Y0, Y1 = 330, 900                       # Full and Empty, same height in the column and the chart
CX0, CX1 = 170, 560                     # soil column
GX0, GX1 = 800, 1500                    # chart
ylev = lambda l: Y1 - (Y1 - Y0) * l / 100
YMAD = ylev(MAD)

def rgb(c, a=1.0):
    c = c.lstrip('#'); return tuple(int(c[i:i + 2], 16) / 255 for i in (0, 2, 4)) + (a,)

def text(cr, x, y, s, size, color=INK, bold=False, anchor='start', alpha=1.0):
    cr.select_font_face(FONT, cairo.FONT_SLANT_NORMAL, cairo.FONT_WEIGHT_BOLD if bold else cairo.FONT_WEIGHT_NORMAL)
    cr.set_font_size(size); xb, yb, w, h, xa, ya = cr.text_extents(s)
    dx = {'start': 0, 'middle': -xa / 2, 'end': -xa}[anchor]
    cr.set_source_rgba(*rgb(color, alpha)); cr.move_to(x + dx, y); cr.show_text(s)

def drop(cr, x, y, r, color, alpha=1.0):
    cr.set_source_rgba(*rgb(color, alpha))
    cr.move_to(x, y - 2.2 * r)
    cr.curve_to(x + r * 0.2, y - 1.4 * r, x + r, y - 0.9 * r, x + r, y)
    cr.arc(x, y, r, 0, math.pi)
    cr.curve_to(x - r, y - 0.9 * r, x - r * 0.2, y - 1.4 * r, x, y - 2.2 * r); cr.fill()

def leaf(cr, x, y, ang, L, color):
    cr.save(); cr.translate(x, y); cr.rotate(ang)
    cr.move_to(0, 0); cr.curve_to(L * 0.3, -L * 0.28, L * 0.75, -L * 0.25, L, 0)
    cr.curve_to(L * 0.75, L * 0.25, L * 0.3, L * 0.28, 0, 0)
    cr.set_source_rgba(*rgb(color)); cr.fill(); cr.restore()

ROOTS = [((365, Y0), (330, 470), (300, 640)), ((365, Y0), (400, 480), (430, 650)), ((365, Y0), (365, 520), (370, 700)),
         ((365, Y0), (310, 420), (250, 520)), ((365, Y0), (420, 410), (480, 510))]
random.seed(4)
SPARK = [(random.uniform(-110, 110), random.uniform(0, 1), random.uniform(0.6, 1.0)) for _ in range(9)]
FALL = [(random.uniform(CX0 + 110, CX1 - 20), random.uniform(0, 1)) for _ in range(24)]

def frame(tt):
    lvl, dpos, seg, f = state(tt)
    s = cairo.ImageSurface(cairo.FORMAT_RGB24, W, H); cr = cairo.Context(s)
    cr.set_source_rgb(1, 1, 1); cr.paint()
    text(cr, W / 2, 92, T['title'], 56, INK, True, 'middle')

    # --- sky, sun, crop
    cr.set_source_rgba(*rgb(SKY)); cr.rectangle(CX0 - 40, 140, CX1 - CX0 + 80, Y0 - 140); cr.fill()
    kind = seg[0] if seg else None
    sun_a = 0.25 if kind == 'rain' else 1.0
    cr.set_source_rgba(*rgb('#f9a825', sun_a)); cr.arc(CX0 + 40, 190, 34, 0, 2 * math.pi); cr.fill()
    for k in range(8):
        a = k * math.pi / 4 + tt * 0.4
        cr.set_line_width(5); cr.set_source_rgba(*rgb('#f9a825', sun_a))
        cr.move_to(CX0 + 40 + 44 * math.cos(a), 190 + 44 * math.sin(a))
        cr.line_to(CX0 + 40 + 58 * math.cos(a), 190 + 58 * math.sin(a)); cr.stroke()
    px = 365
    cr.set_source_rgba(*rgb(STEM)); cr.set_line_width(9); cr.move_to(px, Y0); cr.curve_to(px - 6, 270, px + 6, 230, px, 185); cr.stroke()
    for (yy, side, L) in ((285, -1, 70), (262, 1, 76), (232, -1, 66), (210, 1, 60), (190, -1, 44)):
        leaf(cr, px, yy, (math.pi + 0.45) if side < 0 else -0.45, L, LEAF if yy % 2 else LEAF2)
    # crop water use: small drops rising from the leaves while the crop is using water
    if kind == 'use' or kind is None and tt >= T_INTRO:
        for (ox, ph, sp) in SPARK:
            q = (tt * sp + ph) % 1.0
            drop(cr, px + ox * (0.6 + 0.4 * q), 250 - 110 * q, 7, BLUE, 0.75 * (1 - q))
    # rain cloud and drops
    if kind == 'rain':
        a = min(1, f * 4, (1 - f) * 4)
        cr.set_source_rgba(*rgb('#90a4ae', a))
        for (cx, cy, r) in ((300, 170, 38), (350, 150, 48), (410, 168, 40), (360, 182, 36)):
            cr.arc(cx, cy, r, 0, 2 * math.pi); cr.fill()
        for (x, ph) in FALL[:16]:
            q = (tt * 2.2 + ph) % 1.0
            drop(cr, 260 + (x - CX0) * 0.5, 205 + q * (Y0 - 215), 6, BLUE, a)
        text(cr, 470, 160, T['rain'], 40, BLUE, True, 'start', a)
    # irrigation water falling on the soil
    if kind == 'irr':
        a = min(1, f * 5, (1 - f) * 5)
        for (x, ph) in FALL:
            q = (tt * 2.6 + ph) % 1.0
            drop(cr, x, 150 + q * (Y0 - 160), 7, BLUE, a * 0.9)

    # --- soil column: dry soil, water the crop uses, reserve
    cr.save(); r = 18
    cr.new_sub_path(); cr.arc(CX1 - r, Y0 + r, r, -math.pi / 2, 0); cr.arc(CX1 - r, Y1 - r, r, 0, math.pi / 2)
    cr.arc(CX0 + r, Y1 - r, r, math.pi / 2, math.pi); cr.arc(CX0 + r, Y0 + r, r, math.pi, 1.5 * math.pi); cr.close_path()
    cr.clip_preserve(); cr.set_source_rgba(*rgb(DRY)); cr.fill()
    yl = ylev(lvl)
    cr.set_source_rgba(*rgb(WATER)); cr.rectangle(CX0, yl, CX1 - CX0, YMAD - yl); cr.fill()
    cr.set_source_rgba(*rgb(SOIL)); cr.rectangle(CX0, YMAD, CX1 - CX0, Y1 - YMAD); cr.fill()
    cr.set_source_rgba(*rgb(BLUE)); cr.set_line_width(6); cr.move_to(CX0, yl); cr.line_to(CX1, yl); cr.stroke()
    cr.set_source_rgba(*rgb(ROOT)); cr.set_line_width(5)
    for (a, b, c) in ROOTS:
        cr.move_to(*a); cr.curve_to(*b, *b, *c); cr.stroke()
    cr.restore()
    cr.set_source_rgba(*rgb('#8d6e4a')); cr.set_line_width(6)
    cr.new_sub_path(); cr.arc(CX1 - r, Y0 + r, r, -math.pi / 2, 0); cr.arc(CX1 - r, Y1 - r, r, 0, math.pi / 2)
    cr.arc(CX0 + r, Y1 - r, r, math.pi / 2, math.pi); cr.arc(CX0 + r, Y0 + r, r, math.pi, 1.5 * math.pi); cr.close_path(); cr.stroke()
    cr.set_source_rgba(*rgb(GREEN)); cr.rectangle(CX0 - 20, Y0 - 8, CX1 - CX0 + 40, 12); cr.fill()
    text(cr, (CX0 + CX1) / 2, Y1 - 110, 'Water kept', 32, '#6d4c2f', True, 'middle')
    text(cr, (CX0 + CX1) / 2, Y1 - 70, 'in reserve', 32, '#6d4c2f', True, 'middle')
    if YMAD - yl > 70:
        cr.set_source_rgba(1, 1, 1, 0.55); cr.rectangle(CX0 + 40, (yl + YMAD) / 2 - 22, CX1 - CX0 - 80, 44); cr.fill()
        text(cr, (CX0 + CX1) / 2, (yl + YMAD) / 2 + 10, T['can_use'], 28, '#174a7c', True, 'middle')

    # --- labels between column and chart
    text(cr, GX0 - 22, Y0 + 14, T['full'], 40, INK, True, 'end')
    text(cr, GX0 - 22, Y1 + 14, T['empty'], 40, INK, True, 'end')
    # --- chart
    cr.set_source_rgba(*rgb(SOIL)); cr.rectangle(GX0, YMAD, GX1 - GX0, Y1 - YMAD); cr.fill()
    cr.set_source_rgba(*rgb(GREY, 0.7)); cr.set_line_width(2); cr.set_dash([8, 8])
    cr.move_to(GX0, Y0); cr.line_to(GX1, Y0); cr.stroke(); cr.set_dash([])
    dx = (GX1 - GX0) / DAYS
    pts = [(GX0, ylev(100))]
    for sg in segs:
        if sg[1] > tt: break
        f2 = min(1.0, (tt - sg[1]) / (sg[2] - sg[1])); x0 = GX0 + sg[3] * dx
        if sg[0] == 'use':
            pts.append((x0 + dx * f2, ylev(sg[4] + (sg[5] - sg[4]) * f2)))
        else:
            pts.append((x0, ylev(sg[4] + (sg[5] - sg[4]) * ease(f2))))
    cr.move_to(*pts[0])
    for p in pts[1:]: cr.line_to(*p)
    cr.line_to(pts[-1][0], YMAD); cr.line_to(GX0, YMAD); cr.close_path()
    cr.set_source_rgba(*rgb(WATER)); cr.fill()
    cr.move_to(*pts[0])
    for p in pts[1:]: cr.line_to(*p)
    cr.set_source_rgba(*rgb(BLUE)); cr.set_line_width(8); cr.set_line_join(cairo.LINE_JOIN_ROUND); cr.stroke()
    cr.set_source_rgba(*rgb(RED)); cr.rectangle(GX0, YMAD - 4, GX1 - GX0 + 20, 8); cr.fill()
    cr.set_source_rgba(*rgb(INK)); cr.set_line_width(4)
    cr.move_to(GX0, Y0 - 10); cr.line_to(GX0, Y1); cr.line_to(GX1, Y1); cr.stroke()
    for d in range(DAYS + 1):
        cr.move_to(GX0 + d * dx, Y1); cr.line_to(GX0 + d * dx, Y1 + 12); cr.stroke()
    for d, lab in ((0, 'Day 1'), (6, 'Day 7'), (13, 'Day 14'), (20, 'Day 21')):
        text(cr, GX0 + (d + 0.5) * dx, Y1 + 50, lab, 30, GREY, False, 'middle')
    # green dots for irrigations so far; rain arrow
    for sg in segs:
        if sg[0] == 'irr' and tt >= sg[1]:
            cr.set_source_rgba(*rgb(GREEN)); cr.arc(GX0 + sg[3] * dx, Y1 - 30, 13, 0, 2 * math.pi); cr.fill()
        if sg[0] == 'rain' and tt >= sg[1]:
            xr = GX0 + sg[3] * dx
            text(cr, xr, ylev(sg[5]) - 95, T['rain'], 32, BLUE, True, 'middle')
            cr.set_source_rgba(*rgb(BLUE)); cr.set_line_width(5); cr.move_to(xr, ylev(sg[5]) - 80); cr.line_to(xr, ylev(sg[5]) - 30); cr.stroke()
            cr.move_to(xr - 12, ylev(sg[5]) - 34); cr.line_to(xr + 12, ylev(sg[5]) - 34); cr.line_to(xr, ylev(sg[5]) - 14); cr.close_path(); cr.fill()
    # pen: the dot for today, and a faint line linking it to the water level in the column
    pxn, pyn = pts[-1]
    cr.set_source_rgba(*rgb(BLUE, 0.35)); cr.set_line_width(3); cr.set_dash([10, 10])
    cr.move_to(CX1 + 8, yl); cr.line_to(pxn - 14, pyn); cr.stroke(); cr.set_dash([])
    cr.set_source_rgba(*rgb(BLUE)); cr.arc(pxn, pyn, 12, 0, 2 * math.pi); cr.fill()
    cr.set_source_rgb(1, 1, 1); cr.arc(pxn, pyn, 5, 0, 2 * math.pi); cr.fill()
    # MAD label; IRRIGATE NOW lights up on an irrigation morning
    text(cr, GX1 + 40, YMAD - 8, 'Irrigation point', 38, RED, True)
    text(cr, GX1 + 40, YMAD + 36, '(MAD)', 38, RED, True)
    if kind == 'irr':
        a = min(1, f * 5, (1 - f) * 4)
        cr.set_source_rgba(*rgb(RED, a)); cr.rectangle(GX1 + 30, YMAD + 62, 330, 62); cr.fill()
        text(cr, GX1 + 195, YMAD + 106, T['now'], 36, '#ffffff', True, 'middle', a)
    # day counter
    day_no = min(DAYS, int(dpos) + 1) if tt >= T_INTRO else 1
    cr.set_source_rgba(*rgb(INK)); cr.rectangle(GX0 + 10, 160, 200, 74); cr.fill()
    text(cr, GX0 + 110, 212, f"{T['day']} {day_no}", 44, '#ffffff', True, 'middle')
    if kind == 'irr':
        text(cr, GX0 + 240, 212, T['irr'], 44, GREEN, True, 'start', min(1, f * 5, (1 - f) * 4))
    elif kind == 'rain':
        text(cr, GX0 + 240, 212, T['rain'], 44, BLUE, True, 'start', min(1, f * 5, (1 - f) * 4))
    elif kind == 'use':
        text(cr, GX0 + 240, 212, T['use'], 40, GREY, False, 'start', 0.9)
    return s

def main(argv):
    out = pathlib.Path(argv[0]) if argv and not argv[0].startswith('--') else \
        pathlib.Path(__file__).resolve().parents[2] / 'animations' / 'ep1_daily_balance_en.mp4'
    if '--frames' in argv:
        for k, tt in enumerate(float(x) for x in argv[argv.index('--frames') + 1].split(',')):
            frame(tt).write_to_png(f'/tmp/anim_{k}_{tt:.1f}.png'); print(f'/tmp/anim_{k}_{tt:.1f}.png')
        return
    tmp = out.with_name(out.stem + '.part.mp4')
    n = int(round(DURATION * FPS))
    p = subprocess.Popen(['ffmpeg', '-y', '-loglevel', 'error', '-f', 'rawvideo', '-pix_fmt', 'bgra', '-s', f'{W}x{H}',
                          '-r', str(FPS), '-i', '-', '-c:v', 'libx264', '-crf', '18', '-preset', 'veryfast',
                          '-pix_fmt', 'yuv420p', '-movflags', '+faststart', str(tmp)], stdin=subprocess.PIPE)
    for i in range(n):
        p.stdin.write(bytes(frame(i / FPS).get_data()))
    p.stdin.close()
    if p.wait() == 0:
        tmp.rename(out); print(f'{out}  {DURATION:.1f} s, {n} frames')

if __name__ == '__main__':
    main(sys.argv[1:])
