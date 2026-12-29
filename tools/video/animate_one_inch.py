"""Animations for the companion video "What does 1 inch of water mean?" (all four crop groups).

Six scenes, one MP4 each, silent (the voice is added in Vids). Each ends on a still hold, so a scene
can be trimmed to its voiceover.
  02 one inch is a depth       field as a flat pan; water stands 1 inch deep; small and large field
  03 how much water            1 acre = 1 acre-inch = 27,154 gallons (tanker trucks); 40 acres
  04 depth is calculated       depth cannot be measured: depth = volume / acres
  05 finding the volume        meter (after - before) or flow rate x run time; then to acre-inches and inches
  06 how fast                  application rate: 1,000 gpm on 40 acres = about 0.06 in/hr, 1 inch in about 18 hours;
                               then the formula: inches per hour = gpm / (450 x acres)
  07 in the checkbook          Gross to apply, Acre-inches, Run time on the Summary row

Numbers: 1 acre-inch = 43,560 ft2 x 1/12 ft x 7.4805 gal/ft3 = 27,154 gal; 1 inch/hour on 1 acre =
27,154 / 60 = 452.6 gpm; 1,000 gpm / (452.6 x 40) = 0.0552 in/hr; 1 inch takes 18.1 hours
(with the rounded 450: 1,000 / 18,000 = 0.0556 in/hr, 18.0 hours; both about 0.06 in/hr).
1,000 gpm x 60 x 18 hours = 1,080,000 gallons.

Usage: python3 tools/video/animate_one_inch.py [scene ...] [--frames 02:3.5,04:10]
Output: animations/x1_one_inch_<scene>.mp4
"""
import math, subprocess, sys, pathlib, random
sys.argv_saved = sys.argv; sys.argv = [sys.argv[0]]
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))
import cairocffi as cairo
from animate_daily_balance import rgb, text, drop, leaf, INK, GREY, BLUE, WATER, SOIL, GREEN, RED, LEAF, LEAF2, STEM
sys.argv = sys.argv_saved

W, H, FPS = 1920, 1080, 30
OUT = pathlib.Path(__file__).resolve().parents[2] / 'animations'
SKY, DARKSOIL, ORANGE = '#eef6fc', '#c9a97a', '#e07b00'

def ease(x): x = max(0.0, min(1.0, x)); return x * x * (3 - 2 * x)
def ramp(t, t0, t1): return ease((t - t0) / (t1 - t0)) if t1 > t0 else float(t >= t1)
def alpha_in(t, t0, d=0.5): return max(0.0, min(1.0, (t - t0) / d))

def canvas():
    s = cairo.ImageSurface(cairo.FORMAT_RGB24, W, H); cr = cairo.Context(s)
    cr.set_source_rgb(1, 1, 1); cr.paint(); return s, cr

def title(cr, s): text(cr, W / 2, 92, s, 56, INK, True, 'middle')

def rrect(cr, x, y, w, h, r):
    cr.new_sub_path(); cr.arc(x + w - r, y + r, r, -math.pi / 2, 0); cr.arc(x + w - r, y + h - r, r, 0, math.pi / 2)
    cr.arc(x + r, y + h - r, r, math.pi / 2, math.pi); cr.arc(x + r, y + r, r, math.pi, 1.5 * math.pi); cr.close_path()

def plant(cr, x, ybase, k=1.0):
    cr.set_source_rgba(*rgb(STEM)); cr.set_line_width(5 * k); cr.move_to(x, ybase); cr.line_to(x, ybase - 60 * k); cr.stroke()
    for (dy, side, L) in ((18, -1, 34), (32, 1, 36), (48, -1, 28), (58, 1, 22)):
        leaf(cr, x, ybase - dy * k, (math.pi + 0.5) if side < 0 else -0.5, L * k, LEAF if side < 0 else LEAF2)

def caption(cr, y, s, size=46, color=INK, a=1.0, bold=True):
    text(cr, W / 2, y, s, size, color, bold, 'middle', a)

def boxed(cr, x, y, w, h, s, size, fg, bg, a=1.0, anchor='middle'):
    cr.set_source_rgba(*rgb(bg, a)); rrect(cr, x, y, w, h, 14); cr.fill()
    text(cr, x + w / 2 if anchor == 'middle' else x + 30, y + h / 2 + size * 0.36, s, size, fg, True, anchor, a)

# ---------------------------------------------------------------- scene 02: one inch is a depth
def field_pan(cr, x0, x1, ysurf, depth_px, n_plants, k=1.0, wall=70, water_a=1.0):
    """Side view of a field: soil, crop rows, and water standing depth_px above the surface."""
    cr.set_source_rgba(*rgb(SOIL)); cr.rectangle(x0, ysurf, x1 - x0, 120 * k); cr.fill()
    cr.set_source_rgba(*rgb(DARKSOIL)); cr.set_line_width(4); cr.move_to(x0, ysurf); cr.line_to(x1, ysurf); cr.stroke()
    for i in range(n_plants):
        plant(cr, x0 + (i + 0.5) * (x1 - x0) / n_plants, ysurf, k)
    if depth_px > 0.5:
        cr.set_source_rgba(*rgb(WATER, 0.75 * water_a)); cr.rectangle(x0, ysurf - depth_px, x1 - x0, depth_px); cr.fill()
        cr.set_source_rgba(*rgb(BLUE, water_a)); cr.set_line_width(4); cr.move_to(x0, ysurf - depth_px); cr.line_to(x1, ysurf - depth_px); cr.stroke()
    # pan walls
    cr.set_source_rgba(*rgb(GREY)); cr.set_line_width(6)
    cr.move_to(x0, ysurf - wall); cr.line_to(x0, ysurf + 120 * k); cr.move_to(x1, ysurf - wall); cr.line_to(x1, ysurf + 120 * k); cr.stroke()

def ruler(cr, x, ysurf, inch_px, a=1.0, label=True):
    cr.set_source_rgba(1, 1, 1, a); cr.rectangle(x - 26, ysurf - 1.6 * inch_px, 52, 1.6 * inch_px + 6); cr.fill()
    cr.set_source_rgba(*rgb('#f9a825', a)); cr.rectangle(x - 22, ysurf - 1.5 * inch_px, 44, 1.5 * inch_px); cr.fill()
    cr.set_source_rgba(*rgb(INK, a)); cr.set_line_width(3)
    for q in range(0, 13):
        yy = ysurf - q * inch_px / 8; L = 22 if q % 8 == 0 else (14 if q % 4 == 0 else 8)
        cr.move_to(x - 22, yy); cr.line_to(x - 22 + L, yy); cr.stroke()
    if label:
        text(cr, x + 40, ysurf - inch_px + 14, '1 inch', 40, INK, True, 'start', a)

def scene02(t):
    s, cr = canvas(); title(cr, 'One inch of water is a depth')
    # big field as a flat pan; water rises to 1 inch (drawn 1 inch = 90 px)
    ys, inch = 600, 48
    d = inch * ramp(t, 1.5, 6.0)
    sx0, sx1 = 140, 1780
    shrink = ramp(t, 11.0, 13.0)
    if shrink < 1:
        a = 1 - shrink
        field_pan(cr, sx0, sx1, ys, d, 14, 1.0, water_a=1)
        ruler(cr, 1700, ys, inch, a=min(1, alpha_in(t, 2.0)), label=False)
        if t > 6.0: text(cr, 1660, ys - inch * 1.9, '1 inch', 44, INK, True, 'end', alpha_in(t, 6.0) * a)
        cr.set_source_rgba(1, 1, 1, shrink); cr.paint()
        closeup(cr, 960, 330, 175, ramp(t, 1.5, 6.0), alpha_in(t, 1.0) * a)
        caption(cr, 790, 'Picture your field as a flat pan', 46, INK, alpha_in(t, 0.5) * a)
        caption(cr, 870, '1 inch of water = water 1 inch deep over the whole field', 46, BLUE, alpha_in(t, 6.5) * a)
    if shrink > 0:
        a = shrink
        # small field and large field, both 1 inch deep
        field_pan(cr, 160, 560, ys, inch, 3, 1.0, water_a=a)
        field_pan(cr, 760, 1760, ys, inch, 9, 1.0, water_a=a)
        ruler(cr, 520, ys, inch, a, label=False); ruler(cr, 1720, ys, inch, a, label=False)
        cr.set_source_rgba(1, 1, 1, 1 - a); cr.rectangle(0, 300, W, 450); cr.fill()
        text(cr, 360, 420, 'Small field', 44, INK, True, 'middle', a)
        text(cr, 1260, 420, 'Large field', 44, INK, True, 'middle', a)
        text(cr, 360, 760, '1 inch deep', 40, BLUE, True, 'middle', a)
        text(cr, 1260, 760, '1 inch deep', 40, BLUE, True, 'middle', a)
        caption(cr, 880, 'Same depth on any field: 1 inch is a depth, not an amount', 46, INK, alpha_in(t, 14.0))
    return s
LEN = {'02': 25.0}

def closeup(cr, cx, cy, r, fill, a):
    """A round close-up of the ruler at the field's surface: water rising to the 1 inch mark."""
    if a <= 0: return
    cr.save(); cr.arc(cx, cy, r, 0, 2 * math.pi); cr.clip()
    cr.set_source_rgba(*rgb(SKY, a)); cr.paint()
    ysurf, inch = cy + 0.55 * r, 0.9 * r
    cr.set_source_rgba(*rgb(SOIL, a)); cr.rectangle(cx - r, ysurf, 2 * r, r); cr.fill()
    cr.set_source_rgba(*rgb(WATER, 0.8 * a)); cr.rectangle(cx - r, ysurf - inch * fill, 2 * r, inch * fill); cr.fill()
    cr.set_source_rgba(*rgb(BLUE, a)); cr.set_line_width(4); cr.move_to(cx - r, ysurf - inch * fill); cr.line_to(cx + r, ysurf - inch * fill); cr.stroke()
    cr.set_source_rgba(*rgb('#f9a825', a)); cr.rectangle(cx - 40, ysurf - 1.25 * inch, 70, 1.25 * inch); cr.fill()
    cr.set_source_rgba(*rgb(INK, a)); cr.set_line_width(3)
    for q in range(0, 11):
        yy = ysurf - q * inch / 8; L = 40 if q % 8 == 0 else (26 if q % 4 == 0 else 14)
        cr.move_to(cx - 40, yy); cr.line_to(cx - 40 + L, yy); cr.stroke()
    text(cr, cx + 45, ysurf - inch + 12, '1 inch', 40, INK, True, 'start', a)
    text(cr, cx + 45, ysurf + 12, '0', 34, INK, True, 'start', a)
    cr.restore()
    cr.set_source_rgba(*rgb(GREY, a)); cr.set_line_width(5); cr.arc(cx, cy, r, 0, 2 * math.pi); cr.stroke()
    cr.set_line_width(3); cr.move_to(cx + r * 0.7, cy + r * 0.72); cr.line_to(1690, 560); cr.stroke()

# ---------------------------------------------------------------- scene 03: how much water
def truck(cr, x, y, fill, a=1.0, k=1.0):
    """A water truck, 5,000 gallons; fill 0..1."""
    cr.save(); cr.translate(x, y); cr.scale(k, k)
    cr.set_source_rgba(*rgb('#cfd8dc', a)); rrect(cr, 0, 0, 230, 90, 40); cr.fill()
    if fill > 0:
        cr.save(); rrect(cr, 0, 0, 230, 90, 40); cr.clip()
        cr.set_source_rgba(*rgb(WATER, a)); cr.rectangle(0, 90 * (1 - fill), 230, 90 * fill); cr.fill(); cr.restore()
    cr.set_source_rgba(*rgb('#607d8b', a)); cr.set_line_width(5); rrect(cr, 0, 0, 230, 90, 40); cr.stroke()
    cr.set_source_rgba(*rgb('#455a64', a)); rrect(cr, 240, 15, 70, 75, 10); cr.fill()
    cr.set_source_rgba(*rgb('#b3e5fc', a)); cr.rectangle(255, 25, 40, 25); cr.fill()
    cr.set_source_rgba(*rgb('#455a64', a)); cr.rectangle(-5, 88, 320, 14); cr.fill()
    for wx in (40, 120, 270):
        cr.set_source_rgba(*rgb(INK, a)); cr.arc(wx, 112, 20, 0, 2 * math.pi); cr.fill()
        cr.set_source_rgba(*rgb('#9e9e9e', a)); cr.arc(wx, 112, 8, 0, 2 * math.pi); cr.fill()
    cr.restore()

def scene03(t):
    s, cr = canvas(); title(cr, 'How much water is 1 inch?')
    grow = ramp(t, 15.0, 17.0)
    # top view of fields: one acre, then forty
    if grow < 1:
        a = 1 - grow
        x, y, w = 160, 230, 470
        cr.set_source_rgba(*rgb('#a5d6a7', a)); cr.rectangle(x, y, w, w); cr.fill()
        for i in range(9):
            cr.set_source_rgba(*rgb(LEAF2, 0.6 * a)); cr.set_line_width(5); cr.move_to(x + 25 + i * 52, y + 15); cr.line_to(x + 25 + i * 52, y + w - 15); cr.stroke()
        f = ramp(t, 1.5, 4.0)
        cr.set_source_rgba(*rgb(WATER, 0.65 * f * a)); cr.rectangle(x, y, w, w); cr.fill()
        cr.set_source_rgba(*rgb(INK, a)); cr.set_line_width(4); cr.rectangle(x, y, w, w); cr.stroke()
        text(cr, x + w / 2, y + w + 55, '1 acre', 46, INK, True, 'middle', a)
        text(cr, x + w / 2, y + w + 100, '(a little smaller than a football field)', 30, GREY, False, 'middle', a)
        text(cr, x + w / 2, y + w / 2 + 16, '1 inch deep', 44, '#0d47a1', True, 'middle', a * f)
        # equals: 1 acre-inch, gallons counter, trucks
        a2 = alpha_in(t, 4.5) * a
        text(cr, 720, 300, '1 inch on 1 acre = 1 acre-inch', 50, INK, True, 'start', a2)
        g = 27154 * ramp(t, 5.5, 12.0)
        text(cr, 720, 380, f'= about {g:,.0f} gallons' if g < 27154 else '= about 27,000 gallons', 50, BLUE, True, 'start', alpha_in(t, 5.5) * a)
        for i in range(6):
            fi = max(0.0, min(1.0, g / 5000 - i))
            if g / 5000 > i or i == 0:
                truck(cr, 720 + (i % 3) * 360, 470 + (i // 3) * 190, fi, alpha_in(t, 5.5 + i * 1.0) * a, 1.0)
        text(cr, 720, 880, 'Each truck holds 5,000 gallons: 1 acre-inch fills about 5½ trucks', 34, GREY, False, 'start', alpha_in(t, 12.0) * a)
    if grow > 0:
        a = grow
        x0, y0, cw = 160, 210, 72
        for i in range(40):
            cx, cy = x0 + (i % 8) * (cw + 6), y0 + (i // 8) * (cw + 6)
            ai = a * alpha_in(t, 17.0 + i * 0.05, 0.3)
            cr.set_source_rgba(*rgb('#a5d6a7', ai)); cr.rectangle(cx, cy, cw, cw); cr.fill()
            cr.set_source_rgba(*rgb(WATER, 0.7 * ai)); cr.rectangle(cx, cy, cw, cw); cr.fill()
            cr.set_source_rgba(*rgb(INK, 0.5 * ai)); cr.set_line_width(2); cr.rectangle(cx, cy, cw, cw); cr.stroke()
        text(cr, x0 + 4 * (cw + 6), y0 + 5 * (cw + 6) + 50, '40 acres, 1 inch deep', 44, INK, True, 'middle', a)
        text(cr, 900, 330, '40 acres × 1 inch', 52, INK, True, 'start', alpha_in(t, 18.5))
        text(cr, 900, 410, '= 40 acre-inches', 52, INK, True, 'start', alpha_in(t, 19.5))
        g = 1086160 * ramp(t, 20.5, 24.0)
        text(cr, 900, 520, f'= about {g:,.0f} gallons' if g < 1086160 else '= about 1.1 million gallons', 52, BLUE, True, 'start', alpha_in(t, 20.5))
    return s
LEN['03'] = 28.0

# ---------------------------------------------------------------- scene 06: how fast it goes on
def clock(cr, x, y, r, hours):
    cr.set_source_rgb(1, 1, 1); cr.arc(x, y, r, 0, 2 * math.pi); cr.fill()
    cr.set_source_rgba(*rgb(INK)); cr.set_line_width(6); cr.arc(x, y, r, 0, 2 * math.pi); cr.stroke()
    for k in range(12):
        a = k * math.pi / 6; cr.set_line_width(4)
        cr.move_to(x + 0.82 * r * math.sin(a), y - 0.82 * r * math.cos(a)); cr.line_to(x + 0.93 * r * math.sin(a), y - 0.93 * r * math.cos(a)); cr.stroke()
    ah = hours / 12 * 2 * math.pi; am = hours * 2 * math.pi
    cr.set_line_width(9); cr.move_to(x, y); cr.line_to(x + 0.5 * r * math.sin(ah), y - 0.5 * r * math.cos(ah)); cr.stroke()
    cr.set_line_width(5); cr.move_to(x, y); cr.line_to(x + 0.78 * r * math.sin(am), y - 0.78 * r * math.cos(am)); cr.stroke()
    cr.arc(x, y, 9, 0, 2 * math.pi); cr.fill()

def scene06(t):
    s, cr = canvas(); title(cr, 'How fast the water goes on')
    # definition, then rule of thumb, then the example
    text(cr, W / 2, 190, 'Application rate = how many inches per hour your system puts on', 44, INK, True, 'middle', alpha_in(t, 0.5))
    swap = alpha_in(t, 26.0)              # the rule of thumb turns into the formula
    boxed(cr, 210, 240, 1500, 80, 'Rule of thumb: about 450 gallons per minute = 1 inch per hour on 1 acre',
          38, '#ffffff', GREEN, alpha_in(t, 4.0) * (1 - swap))
    boxed(cr, 260, 240, 1400, 80, 'Your rate:   inches per hour  =  gpm  ÷  (450 × acres)', 44, '#ffffff', GREEN, swap)
    a = alpha_in(t, 9.5)
    text(cr, W / 2, 400, 'Example: 1,000 gallons per minute on 40 acres', 44, INK, True, 'middle', a * (1 - swap))
    text(cr, W / 2, 400, '1,000 ÷ (450 × 40)  =  1,000 ÷ 18,000  =  about 0.06 inch per hour', 44, '#0d47a1', True, 'middle',
         alpha_in(t, 29.0))
    # pump and pipe
    run = ramp(t, 12.5, 22.0); hours = 18.1 * run; depth = 0.0552 * hours
    px, py = 150, 600
    cr.set_source_rgba(*rgb('#546e7a', a)); rrect(cr, px, py, 150, 110, 16); cr.fill()
    text(cr, px + 75, py + 68, 'Pump', 32, '#ffffff', True, 'middle', a)
    cr.set_source_rgba(*rgb('#78909c', a)); cr.rectangle(px + 150, py + 40, 110, 30); cr.fill()
    text(cr, px + 75, py + 160, '1,000 gpm', 34, INK, True, 'middle', a)
    if 0 < run < 1:
        for k in range(4):
            q = (t * 1.5 + k / 4) % 1
            drop(cr, px + 160 + q * 90, py + 58, 8, BLUE, 0.9)
    # field side view (exaggerated depth: 1 inch = 180 px)
    ys, inch = 820, 170
    fx0, fx1 = 420, 1350
    field_pan(cr, fx0, fx1, ys, depth * inch, 0, 1.0, wall=inch + 30, water_a=a)
    ruler(cr, fx1 + 60, ys, inch, a, label=False)
    text(cr, fx1 + 30, ys - inch * 1.65, '1 inch', 36, INK, True, 'start', a)
    text(cr, (fx0 + fx1) / 2, ys + 105, '40 acres', 36, '#6d4c2f', True, 'middle', a)
    # clock and counters
    clock(cr, 1690, 600, 110, hours)
    text(cr, 1690, 770, f'{hours:4.1f} hours', 44, INK, True, 'middle', a)
    text(cr, 1690, 830, f'{depth:4.2f} inch', 44, BLUE, True, 'middle', a)
    boxed(cr, 310, 970, 1300, 80, 'About 0.06 inch per hour, so 1 inch takes about 18 hours', 40, '#ffffff', BLUE, alpha_in(t, 22.5))
    return s
LEN['06'] = 48.0

# ---------------------------------------------------------------- scene 07: in the checkbook
def scene07(t):
    s, cr = canvas(); title(cr, 'The checkbook does this math for you')
    text(cr, W / 2, 200, 'Summary tab, the row for a field (example: 40 acres, 1,000 gallons per minute)', 34, GREY, False, 'middle', alpha_in(t, 0.3))
    cols = [('Field', 260), ('Gross to apply (in)', 400), ('Acre-inches', 340), ('Run time (hr)', 340)]
    vals = ['Field 1', '1.00', '40.0', '18.1']
    notes = [[], ['the depth', 'to put on'], ['1.00 inch', '× 40 acres'], ['40 acre-inches', 'at 1,000 gpm']]
    x0, y0 = (W - sum(w for _, w in cols)) / 2, 300
    hl = [None, (2.0, 8.5), (8.5, 14.0), (14.0, 99)]
    x = x0
    for i, ((h, w), v, n) in enumerate(zip(cols, vals, notes)):
        on = hl[i] is not None and hl[i][0] <= t
        cur = hl[i] is not None and hl[i][0] <= t < hl[i][1]
        cr.set_source_rgba(*rgb('#1f4e79')); cr.rectangle(x, y0, w, 110); cr.fill()
        text(cr, x + w / 2, y0 + 68, h, 34, '#ffffff', True, 'middle')
        cr.set_source_rgba(*rgb('#fff3c4' if cur else '#ffffff')); cr.rectangle(x, y0 + 110, w, 110); cr.fill()
        cr.set_source_rgba(*rgb('#90a4ae')); cr.set_line_width(2); cr.rectangle(x, y0, w, 220); cr.stroke()
        text(cr, x + w / 2, y0 + 182, v, 48, INK, True, 'middle', 1.0 if (i == 0 or on) else 0.25)
        for j, line in enumerate(n):
            text(cr, x + w / 2, y0 + 285 + j * 42, line, 32, BLUE if cur else GREY, True, 'middle', alpha_in(t, hl[i][0]))
        if cur:
            cr.set_source_rgba(*rgb(ORANGE)); cr.set_line_width(7); cr.rectangle(x + 4, y0 + 114, w - 8, 102); cr.stroke()
        x += w
    text(cr, W / 2, 790, 'The acres and the flow rate come from your Questions tab.', 40, INK, True, 'middle', alpha_in(t, 16.0))
    text(cr, W / 2, 860, 'You only check the numbers and run the system.', 40, INK, False, 'middle', alpha_in(t, 17.0))
    return s
LEN['07'] = 22.0


# ---------------------------------------------------------------- scene 04: depth is calculated, not measured
def scene04(t):
    s, cr = canvas(); title(cr, 'The depth is calculated, not measured')
    # left: water on the field soaks in; nothing left to put a ruler on
    ys, inch = 560, 60
    x0, x1 = 120, 900
    soak = ramp(t, 2.0, 7.0)
    cr.set_source_rgba(*rgb(SOIL)); cr.rectangle(x0, ys, x1 - x0, 300); cr.fill()
    cr.set_source_rgba(*rgb(WATER, 0.45 * soak)); cr.rectangle(x0, ys, x1 - x0, 240 * soak); cr.fill()
    text(cr, (x0 + x1) / 2, ys + 140, 'wet soil', 36, '#174a7c', True, 'middle', alpha_in(t, 5.0))
    if soak < 1:
        cr.set_source_rgba(*rgb(WATER, 0.8)); cr.rectangle(x0, ys - inch * (1 - soak), x1 - x0, inch * (1 - soak)); cr.fill()
    cr.set_source_rgba(*rgb(DARKSOIL)); cr.set_line_width(4); cr.move_to(x0, ys); cr.line_to(x1, ys); cr.stroke()
    for i in range(7): plant(cr, x0 + (i + 0.5) * (x1 - x0) / 7, ys)
    ruler(cr, x1 - 70, ys, inch * 1.4, 1.0, label=False)
    q = alpha_in(t, 6.0)
    text(cr, x1 - 140, ys - 120, '?', 110, RED, True, 'middle', q)
    text(cr, (x0 + x1) / 2, ys + 360, 'Once the water soaks in,', 40, INK, True, 'middle', q)
    text(cr, (x0 + x1) / 2, ys + 410, 'there is nothing to put a ruler on', 40, INK, True, 'middle', q)
    # right: the formula
    a = alpha_in(t, 9.0)
    cr.set_source_rgba(*rgb('#f5f9ff', a)); rrect(cr, 1000, 250, 820, 520, 24); cr.fill()
    cr.set_source_rgba(*rgb(BLUE, a)); cr.set_line_width(4); rrect(cr, 1000, 250, 820, 520, 24); cr.stroke()
    text(cr, 1410, 330, 'Calculate it from two things:', 40, INK, True, 'middle', a)
    text(cr, 1060, 420, '1.  the volume of water you put on', 38, BLUE, True, 'start', alpha_in(t, 10.5))
    text(cr, 1060, 480, '2.  the acres of the field', 38, '#6d4c2f', True, 'start', alpha_in(t, 12.0))
    b = alpha_in(t, 14.0)
    boxed(cr, 1040, 540, 740, 100, 'Depth  =  Volume  ÷  Acres', 50, '#ffffff', BLUE, b)
    text(cr, 1410, 700, 'inches  =  acre-inches  ÷  acres', 36, GREY, True, 'middle', alpha_in(t, 15.5))
    return s
LEN['04'] = 22.0

# ---------------------------------------------------------------- scene 05: finding the volume
def meter(cr, x, y, value, label, a=1.0):
    cr.set_source_rgba(*rgb('#37474f', a)); rrect(cr, x, y, 360, 90, 12); cr.fill()
    text(cr, x + 180, y + 62, f'{value:,.0f}', 50, '#ffffff', True, 'middle', a)
    text(cr, x + 380, y + 60, label, 34, INK, True, 'start', a)

def scene05(t):
    t = t / 1.15                      # paced for a voice of about 45 seconds
    s, cr = canvas(); title(cr, 'Two ways to find the volume')
    # way 1: water meter
    a1 = alpha_in(t, 0.8)
    cr.set_source_rgba(*rgb('#f7f9fa', a1)); rrect(cr, 60, 160, 880, 450, 22); cr.fill()
    text(cr, 100, 225, '1.  Read the water meter', 44, INK, True, 'start', a1)
    before, after = 12_500_000, 13_586_000
    v = before + (after - before) * ramp(t, 3.0, 6.0)
    text(cr, 100, 310, 'Before', 34, GREY, True, 'start', a1)
    meter(cr, 260, 255, before, 'gallons', a1)
    text(cr, 100, 425, 'After', 34, GREY, True, 'start', alpha_in(t, 2.5))
    meter(cr, 260, 370, v, 'gallons', alpha_in(t, 2.5))
    boxed(cr, 100, 500, 800, 80, f'After − Before = 1,086,000 gallons', 38, '#ffffff', BLUE, alpha_in(t, 6.5))
    # way 2: flow rate x run time
    a2 = alpha_in(t, 8.0)
    cr.set_source_rgba(*rgb('#f7f9fa', a2)); rrect(cr, 980, 160, 880, 450, 22); cr.fill()
    text(cr, 1020, 225, '2.  Flow rate × run time', 44, INK, True, 'start', a2)
    cr.set_source_rgba(*rgb('#546e7a', a2)); rrect(cr, 1030, 270, 170, 110, 16); cr.fill()
    text(cr, 1115, 337, 'Pump', 34, '#ffffff', True, 'middle', a2)
    text(cr, 1115, 425, '1,000 gallons', 32, INK, True, 'middle', a2)
    text(cr, 1115, 462, 'per minute', 32, INK, True, 'middle', a2)
    text(cr, 1285, 375, '×', 70, INK, True, 'middle', a2)
    if a2 > 0:
        cr.push_group(); clock(cr, 1450, 350, 85, 18 * ramp(t, 9.0, 13.0)); cr.pop_group_to_source(); cr.paint_with_alpha(a2)
    text(cr, 1450, 475, f'{18 * ramp(t, 9.0, 13.0):.0f} hours', 38, INK, True, 'middle', a2)
    boxed(cr, 1020, 500, 800, 80, '1,000 × 60 minutes × 18 hours = 1,080,000 gallons', 32, '#ffffff', BLUE, alpha_in(t, 13.5))
    # from volume to depth
    c = alpha_in(t, 17.0)
    text(cr, W / 2, 680, 'Either way: about 1.1 million gallons', 42, INK, True, 'middle', c)
    boxed(cr, 160, 720, 780, 90, '1,086,000 gallons ÷ 27,154 = 40 acre-inches', 36, '#ffffff', '#1f4e79', alpha_in(t, 19.0))
    text(cr, 960, 778, '→', 60, INK, True, 'middle', alpha_in(t, 22.0))
    boxed(cr, 1000, 720, 760, 90, '40 acre-inches ÷ 40 acres = 1.0 inch', 36, '#ffffff', GREEN, alpha_in(t, 22.0))
    boxed(cr, 160, 880, 1600, 110, 'In the Irrigation Log, type the gallons or the hours run: the checkbook works out the inches',
          34, INK, '#fff3c4', alpha_in(t, 26.0))
    return s
LEN['05'] = 50.0

SCENES = {'02': ('one_inch_is_a_depth', scene02), '03': ('how_much_water', scene03),
          '04': ('depth_is_calculated', scene04), '05': ('finding_the_volume', scene05),
          '06': ('how_fast_it_goes_on', scene06), '07': ('in_the_checkbook', scene07)}

def render(key):
    name, fn = SCENES[key]
    out = OUT / f'x1_one_inch_{key}_{name}.mp4'; tmp = out.with_name(out.stem + '.part.mp4'); OUT.mkdir(exist_ok=True)
    n = int(round(LEN[key] * FPS))
    p = subprocess.Popen(['ffmpeg', '-y', '-loglevel', 'error', '-f', 'rawvideo', '-pix_fmt', 'bgra', '-s', f'{W}x{H}',
                          '-r', str(FPS), '-i', '-', '-c:v', 'libx264', '-crf', '18', '-preset', 'veryfast',
                          '-pix_fmt', 'yuv420p', '-movflags', '+faststart', str(tmp)], stdin=subprocess.PIPE)
    for i in range(n): p.stdin.write(bytes(fn(i / FPS).get_data()))
    p.stdin.close()
    if p.wait() == 0: tmp.rename(out); print(f'{out.name}  {LEN[key]:.0f} s')

if __name__ == '__main__':
    args = sys.argv[1:]
    if '--frames' in args:
        for item in args[args.index('--frames') + 1].split(','):
            k, tt = item.split(':'); f = f'/tmp/x1_{k}_{float(tt):.1f}.png'
            SCENES[k][1](float(tt)).write_to_png(f); print(f)
    else:
        for k in (args or SCENES): render(k)
