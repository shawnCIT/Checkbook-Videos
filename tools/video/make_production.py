"""Make the production folders the student works from: production/<group>/<episode>/

Each folder holds everything for one video, in scene order:
  00_START_HERE.md                      checklist: one block per scene (what to show, what to record, voice file)
  workbooks/                            only the workbooks this episode records from
  scene_NN_<title>.txt                  voice text to paste into Google Vids (pronunciation fixes applied)
  scene_NN_<title>.png / .mp4           picture or animation to use in the video (title card, diagram, animation, end card)
  reference_screens/scene_NN_<title>_SCREEN.png
                                        reference only: what the Excel screen should look like (never in the video;
                                        every .png and .mp4 in the main folder does go in the video)

Built from masters/<episode>.md, .values.json and .screens.json (what to record in each Excel scene).
The reference pictures are drawn by LibreOffice from the demo workbooks, so they look a little different
from Excel. Drawing them is slow; use --no-screens to rebuild only the text.

Usage: python3 tools/video/make_production.py [episode ...] [--group veg] [--no-screens]
"""
import json, re, sys, shutil, subprocess, pathlib, tempfile, hashlib
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))
from make_scripts import ROOT, EPISODE, load_scenes, for_voice, slug, seconds
from PIL import Image, ImageDraw, ImageFont

RENDER = pathlib.Path(__file__).resolve().parent / 'render.py'
CACHE = pathlib.Path(tempfile.gettempdir()) / 'checkbook_screens'
FONT = '/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf'
BOLD = '/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf'

def sheets_of(xlsx):
    import zipfile, html
    wb = zipfile.ZipFile(xlsx).read('xl/workbook.xml').decode('utf8')
    return [html.unescape(n) for n in re.findall(r'<sheet [^>]*name="([^"]+)"', wb)]

_books = {}
def values_of(xlsx):
    if xlsx not in _books:
        import openpyxl, warnings; warnings.filterwarnings('ignore')
        _books[xlsx] = openpyxl.load_workbook(xlsx, data_only=True)
    return _books[xlsx]

def area(xlsx, shot, v):
    """Turn a shot into (cell range, rows to hide). A shot gives either range, or cols plus one of:
    find (regex on the text in column col, default A), date (month/day/year in column A) or last (last
    filled row). before/after: rows to show around the row found. For date and last, the header rows
    1-4 stay on top and the rows in between are hidden."""
    if 'range' in shot: return shot['range'], ''
    import datetime as dt
    ws = values_of(xlsx)[shot['sheet']]; c1, c2 = shot['cols'].split(':')
    col = openpyxl_col(shot.get('col', 'A')); b, a = shot.get('before', 1), shot.get('after', 12)
    if 'find' in shot:
        pat = re.compile(shot['find'].format(**v))
        r = next(r for r in range(1, ws.max_row + 1) if pat.search(str(ws.cell(r, col).value or '')))
        return f'{c1}{max(1, r - b)}:{c2}{r + a}', ''
    if 'date' in shot:
        d = dt.datetime.strptime(shot['date'].format(**v), '%m/%d/%Y').date()
        r = next(r for r in range(5, ws.max_row + 1)
                 if isinstance(ws.cell(r, 1).value, dt.datetime) and ws.cell(r, 1).value.date() == d)
    else:
        r = max(r for r in range(5, ws.max_row + 1) if ws.cell(r, 1).value not in (None, ''))
    return f'{c1}1:{c2}{r + a}', (f'5-{r - b - 1}' if r - b - 1 >= 5 else '')

def openpyxl_col(letters):
    n = 0
    for ch in letters: n = n * 26 + ord(ch) - 64
    return n

def render(xlsx, sheet, rng, hide=''):
    CACHE.mkdir(exist_ok=True)
    key = hashlib.md5(f'{xlsx.stat().st_mtime}{xlsx}{sheet}{rng}{hide}'.encode()).hexdigest()[:16]
    out = CACHE / f'{key}.png'
    if not out.exists():
        subprocess.run(['python3', str(RENDER), str(xlsx), sheet, rng, str(out)] + ([hide] if hide else []),
                       check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return Image.open(out)

def reference(num, title, shots, dest):
    """Lay out the shots on one 1920x1080 picture with a 'reference only' header."""
    W, H, top, pad = 1920, 1080, 120, 30
    im = Image.new('RGB', (W, H), '#e9ecef'); d = ImageDraw.Draw(im)
    d.rectangle([0, 0, W, top - 20], fill='#37474f')
    d.text((40, 22), f'Scene {num:02d} – {title}', font=ImageFont.truetype(BOLD, 40), fill='white')
    d.text((40, 70), 'REFERENCE ONLY: record this screen live in Excel. Do not put this picture in the video.',
           font=ImageFont.truetype(FONT, 24), fill='#ffcc80')
    n = len(shots); cw = (W - pad * (n + 1)) // n; ch = H - top - pad - 50
    for i, (label, pic) in enumerate(shots):
        s = min(cw / pic.width, ch / pic.height, 1.6)
        p = pic.resize((int(pic.width * s), int(pic.height * s)), Image.LANCZOS)
        x = pad + i * (cw + pad) + (cw - p.width) // 2
        d.text((x, top), f'{i + 1}. {label}' if n > 1 else label, font=ImageFont.truetype(BOLD, 30), fill='#263238')
        im.paste(p, (x, top + 45)); d.rectangle([x - 1, top + 44, x + p.width, top + 45 + p.height], outline='#90a4ae')
    im.save(dest)

def main(args):
    do_screens = '--no-screens' not in args
    groups = [args[args.index('--group') + 1]] if '--group' in args else None
    eps = [a for a in args if re.fullmatch(r'(\d\d|x\d)_\w+', a)]
    for m in sorted((ROOT / 'masters').glob('*.md')):
        if not m.with_suffix('.values.json').exists() or (eps and m.stem not in eps): continue
        sf = m.with_suffix('.screens.json')
        spec = json.loads(sf.read_text(encoding='utf8')) if sf.exists() else {'files': {}, 'scenes': {}}
        ep_no, ep_title = EPISODE[m.stem]
        for group, v, scenes in load_scenes(m):
            if groups and group not in groups: continue
            p = 'alf' if group == 'alfalfa' else group
            series = v.get('series_title', group)
            out = ROOT / 'production' / group / m.stem
            keep = ({f.name: f.read_bytes() for f in list(out.glob('*_SCREEN.png')) + list(out.glob('reference_screens/*_SCREEN.png'))}
                    if out.exists() and not do_screens else {})
            if out.exists(): shutil.rmtree(out)
            (out / 'workbooks').mkdir(parents=True)
            ref_dir = out / 'reference_screens'; ref_dir.mkdir()
            for name, data in keep.items(): (ref_dir / name).write_bytes(data)
            files = {k: f.format(g=group, p=p, **{kk: vv for kk, vv in v.items() if isinstance(vv, str)})
                     for k, f in spec['files'].items()}
            files = {k: f for k, f in files.items() if (ROOT / f).exists()}
            for f in set(files.values()): shutil.copy2(ROOT / f, out / 'workbooks')
            total = sum(seconds(s[3]) for s in scenes) + 5
            md = [(f'# {series} – Episode {ep_no}: {ep_title}' if isinstance(ep_no, int) else f'# {series} – {ep_no} video: {ep_title}'), '',
                  f'Everything for this video is in this folder, in scene order. Generated from `masters/{m.name}`;',
                  'do not edit files here: ask for changes in the master. Step by step: `HOW_TO_MAKE_A_VIDEO.md`',
                  'at the top of the repository.', '',
                  f'**Vid name:** `{group}_{m.stem}_v1` · **Voice:** Lomi · **Scenes:** {len(scenes) + 1} · **Length:** about {total // 60} min {total % 60:02d} s', '',
                  '**For every scene:** add one scene in Vids → put in the picture or your Excel clip → paste the text of',
                  'the scene\'s `.txt` file into the voiceover → Lomi → generate. Tick the box when the scene is done.', '',
                  ('**Workbooks** (in `workbooks/`): ' + ', '.join(f'`{pathlib.Path(f).name}`' for f in dict.fromkeys(files.values())) +
                   '. Record from copies, so the originals stay clean.' if files else
                   '**Workbooks:** none. Every scene is a picture or an animation; nothing to record in Excel.'), '']
            for i, (pt, title, screen, narr) in enumerate(scenes, 1):
                base = f'scene_{i:02d}_{slug(title)}'
                (out / f'{base}.txt').write_text(for_voice(narr) + '\n', encoding='utf8')
                if pt: md += ['', f'## {pt}', '']
                md += [f'### [ ] Scene {i:02d} – {title}  (about {seconds(narr)} s)', '']
                dm = re.search(r'`((?:diagrams|animations)/[^`]+\.(?:png|mp4))`', screen)
                pic = (ROOT / 'cards' / f'{group}_{m.stem[:2]}_title.png' if title.lower() == 'title card'
                       else ROOT / dm.group(1) if dm else None)
                if pic:
                    shutil.copy2(pic, out / f'{base}{pic.suffix}')
                    what = 'the animation (video, no sound)' if pic.suffix == '.mp4' else 'the picture'
                    md += [f'- **Show:** {what} `{base}{pic.suffix}`', f'- **On screen:** {screen}' if dm else None]
                else:
                    sc = spec['scenes'].get(title)
                    md += ['- **Record in Excel** (one clip, name it `' + f'{group}_{ep_no:02d}_scene_{i:02d}.mp4`)']
                    if sc:
                        wbf = pathlib.Path(files[sc['open']]).name
                        ref = ROOT / files[sc.get('ref', sc['open'])]
                        have = sheets_of(ref)
                        shots = [s for s in sc['shots'] if s['sheet'] in have]
                        md += [f'  - **Open:** `{wbf}`', f'  - **Start on:** {sc["start"]}',
                               f'  - **Do:** {screen}', f'  - **End on:** {sc["end"]}',
                               f'  - **Tabs you will show:** ' + ', '.join(s['sheet'] for s in shots),
                               f'  - **Looks like:** `reference_screens/{base}_SCREEN.png` (reference only, not for the video)' + (f' (drawn from `{ref.name}`, the result of this step)' if ref.name != wbf else '')]
                        if do_screens:
                            reference(i, title, [(s.get('label', s['sheet']), render(ref, s['sheet'], *area(ref, s, v)))
                                                 for s in shots], ref_dir / f'{base}_SCREEN.png')
                    else:
                        md += [f'  - **Do:** {screen}']
                md += [f'- **Voice:** `{base}.txt`', '', '  > ' + for_voice(narr), '']
            n = len(scenes) + 1; base = f'scene_{n:02d}_end_card'
            shutil.copy2(ROOT / 'cards' / f'{group}_end.png', out / f'{base}.png')
            md += ['', f'### [ ] Scene {n:02d} – End card  (5 s)', '', f'- **Show:** the picture `{base}.png`',
                   '- **Voice:** none', '', '## When all boxes are ticked', '',
                   'Watch the whole vid once against this list, share it with the project lead for comments,',
                   f'then download it as MP4: `{group}_{m.stem}_v1.mp4`.', '']
            (out / '00_START_HERE.md').write_text('\n'.join(x for x in md if x is not None), encoding='utf8')
            print(f'{group:8s} {m.stem}: {n} scenes -> {out.relative_to(ROOT)}')

if __name__ == '__main__':
    main(sys.argv[1:])
