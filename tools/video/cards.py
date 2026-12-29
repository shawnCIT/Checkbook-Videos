"""Draw the title cards (one per group and episode) and end cards (one per group) as SVG + 1920x1080 PNG.

Usage: python3 tools/video/cards.py
Output: cards/<group>_<NN>_title.png and cards/<group>_end.png (plus .svg to edit).
Words are in the lists below. The logo (cards/logo_fresno_state_cit.png) sits on a small white panel in the
bottom-left corner of each title card; replace that file with a larger version for a sharper logo.
"""
import pathlib, subprocess, html, base64

GROUPS = {   # group: (name on the card, main color, darker color)
    'tree':    ('Tree and Vine Crops',       '#8d5a2b', '#5d3a1a'),
    'veg':     ('Field and Vegetable Crops', '#2e7d32', '#1b4d1f'),
    'forage':  ('Annual Forage Crops',       '#a77b0a', '#6e5106'),
    'alfalfa': ('Alfalfa',                   '#00695c', '#003d36'),
}
EXTRAS = [('x1', 'What does 1 inch of water mean?'), ('x3', 'Kc and crop water use')]   # companion videos built here: cards/<group>_x1_title.png
COMPANIONS = ['What does 1 inch of water mean?', 'Choosing your irrigation efficiency', 'What ETo is, and where to get it',
              'Kc and crop water use', 'How much water your soil holds', 'MAD and crop stress', 'Effective rain',
              'Checking the checkbook with soil moisture sensors']   # listed on the end cards, made or planned
EPISODES = ['Introduction', 'Setting up', 'The daily routine', 'During the season', 'End of season and results']
FONT = "Arial, 'Liberation Sans', 'DejaVu Sans', sans-serif"
OUT = pathlib.Path(__file__).resolve().parents[2] / 'cards'
LOGO = OUT / 'logo_fresno_state_cit.png'
LOGO_W, LOGO_H = 260, 56          # pixel size of the logo file

def logo_band():
    """Logo in the bottom-left corner, on a small white panel so the red and navy stay readable."""
    w = 392; h = round(w * LOGO_H / LOGO_W); pad = 18; x0, y0 = 60, 1080 - 60 - h - 2 * pad
    data = base64.b64encode(LOGO.read_bytes()).decode()
    return (f'<rect x="{x0}" y="{y0}" width="{w + 2 * pad}" height="{h + 2 * pad}" rx="12" fill="#ffffff"/>'
            f'<image x="{x0 + pad}" y="{y0 + pad}" width="{w}" height="{h}" href="data:image/png;base64,{data}"/>')

def t(x, y, s, size, weight='normal', fill='#ffffff', anchor='middle', opacity=1):
    return (f'<text x="{x}" y="{y}" font-family="{FONT}" font-size="{size}" font-weight="{weight}" fill="{fill}" '
            f'text-anchor="{anchor}" opacity="{opacity}">{html.escape(s)}</text>')

def frame(c1, c2, inner):
    return (f'<svg xmlns="http://www.w3.org/2000/svg" width="1920" height="1080" viewBox="0 0 1920 1080">'
            f'<defs><linearGradient id="g" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="{c1}"/><stop offset="1" stop-color="{c2}"/></linearGradient></defs>'
            f'<rect width="1920" height="1080" fill="url(#g)"/>{inner}</svg>')

def save(name, svg):
    p = OUT / f'{name}.svg'; p.write_text(svg, encoding='utf8')
    subprocess.run(['rsvg-convert', '-w', '1920', '-h', '1080', '-o', str(p.with_suffix('.png')), str(p)], check=True)

OUT.mkdir(exist_ok=True)
for g, (name, c1, c2) in GROUPS.items():
    for i, ep in enumerate(EPISODES, 1):
        inner = (t(960, 300, 'IRRIGATION CHECKBOOK', 54, 'bold', opacity=0.85) +
                 f'<line x1="760" y1="350" x2="1160" y2="350" stroke="#ffffff" stroke-width="4" opacity="0.6"/>' +
                 t(960, 490, name, 104, 'bold') +
                 t(960, 620, f'Video {i} of 5', 52, opacity=0.85) +
                 t(960, 705, ep, 72, 'bold') + logo_band())
        save(f'{g}_{i:02d}_title', frame(c1, c2, inner))
    for key, ep in EXTRAS:
        inner = (t(960, 300, 'IRRIGATION CHECKBOOK', 54, 'bold', opacity=0.85) +
                 f'<line x1="760" y1="350" x2="1160" y2="350" stroke="#ffffff" stroke-width="4" opacity="0.6"/>' +
                 t(960, 490, name, 104, 'bold') +
                 t(960, 650, ep, 72, 'bold') + logo_band())
        save(f'{g}_{key}_title', frame(c1, c2, inner))
    items = ''.join(t(170, 470 + k * 70, f'{k + 1}.  {e}', 46, anchor='start') for k, e in enumerate(EPISODES))
    others = ''.join(t(1000, 462 + k * 56, f'•  {e}', 32, anchor='start') for k, e in enumerate(COMPANIONS))
    inner = (t(960, 170, 'IRRIGATION CHECKBOOK', 54, 'bold', opacity=0.85) +
             t(960, 275, name, 84, 'bold') +
             t(170, 395, 'The videos in this series:', 38, anchor='start', opacity=0.8) + items +
             t(1000, 395, 'Other related videos:', 38, anchor='start', opacity=0.8) + others +
             f'<line x1="940" y1="370" x2="940" y2="900" stroke="#ffffff" stroke-width="2" opacity="0.35"/>' +
             t(960, 1030, 'Narration: AI voice (Google)', 28, opacity=0.7))
    save(f'{g}_end', frame(c1, c2, inner))
# Shared cards for a related video made once for all four series (no series name): cards/shared_<key>_title.png, _end.png
SHARED = ('#1f4e79', '#0f2c47')
for key, ep in EXTRAS[:1]:
    inner = (t(960, 330, 'IRRIGATION CHECKBOOK', 54, 'bold', opacity=0.85) +
             f'<line x1="760" y1="380" x2="1160" y2="380" stroke="#ffffff" stroke-width="4" opacity="0.6"/>' +
             t(960, 540, ep, 92, 'bold') + logo_band())
    save(f'shared_{key}_title', frame(*SHARED, inner))
    others = ['Choosing your irrigation efficiency']   # as on the finished x1 video
    inner = (t(960, 300, 'IRRIGATION CHECKBOOK', 54, 'bold', opacity=0.85) +
             t(960, 420, 'Thank you for watching', 84, 'bold') +
             t(960, 560, 'Other related video:' if len(others) == 1 else 'Other related videos:', 40, opacity=0.8) +
             ''.join(t(960, 630 + k * 66, c, 52) for k, c in enumerate(others)) +
             t(960, 760 + 66 * max(0, len(others) - 1), 'The Irrigation Checkbook video series: Tree and vine crops · Field and vegetable crops ·', 34, opacity=0.8) +
             t(960, 810 + 66 * max(0, len(others) - 1), 'Annual forage crops · Alfalfa', 34, opacity=0.8) +
             t(960, 1000, 'Narration: AI voice (Google)', 30, opacity=0.7) + logo_band())
    save(f'shared_{key}_end', frame(*SHARED, inner))
print('wrote', len(list(OUT.glob('*.png'))), 'cards in', OUT)
