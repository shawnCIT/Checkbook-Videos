"""Make everything the student works from, out of the masters.

For each master (masters/<episode>.md + .values.json) and each crop group it writes:
  scripts/<group>/<episode>.md          the readable script: scenes with title, screen action and narration
  tts/<group>/<episode>/scene_NN_<title>.txt
                                        the voice text of each scene, ready to paste into Google Vids
                                        (masters/pronunciation.json applied; the scene title is in the
                                        file name only, so the voice does not read it)
  storyboards/<group>/<episode>.md      the scene list to build the video from in Vids

Master cue headings look like:  ## Cue 6 – [Scene title] what to do on screen
A cue whose narration is empty for a group is dropped, and the scenes are renumbered.

Usage: python3 tools/video/make_scripts.py              (all masters)
       python3 tools/video/make_scripts.py 03_daily_routine
"""
import json, re, sys, pathlib

ROOT = pathlib.Path(__file__).resolve().parents[2]
PRON = json.loads((ROOT / 'masters' / 'pronunciation.json').read_text(encoding='utf8'))
SAY = sorted(PRON.get('say', {}).items(), key=lambda kv: -len(kv[0]))
EPISODE = {'01_introduction': (1, 'Introduction'), '02_setup': (2, 'Setting up'),
           '03_daily_routine': (3, 'The daily routine'), '04_season': (4, 'During the season'),
           '05_season_end': (5, 'End of season and results')}
WORKBOOKS = {   # what the student opens for the Excel scenes ({p} = file prefix: alf for alfalfa)
    '01_introduction': ['`workbooks/{g}/base/{g}_one_field_demo.xlsx`',
                        'for the Summary scene `workbooks/{g}/03_daily_routine/{p}_2_weather_entered.xlsx` (a morning in mid-season)'],
    '02_setup': ['`workbooks/{g}/02_setup/{p}_2_setup_start.xlsx` (record from this one)',
                 '`{p}_2_setup_done.xlsx` (the finished result, to check)'],
    '03_daily_routine': ['`workbooks/{g}/03_daily_routine/{p}_1_before.xlsx` (record from this one)',
                         'spares at later steps: `{p}_2_weather_entered`, `{p}_3_irrigation_logged`, `{p}_4_next_morning`'],
    '04_season': ['`workbooks/{g}/04_season/`: the "before" file of each demo to record from, the "after" file to check'],
    '05_season_end': ['`workbooks/{g}/05_season_end/{p}_5_season_end.xlsx`'],
}
WPM = 150    # speaking rate used for the length estimate

def for_voice(text):
    for written, said in SAY:                         # whole words only, longest first
        text = re.sub(r'(?<![\w-])' + re.escape(written) + r'(?![\w-])', said, text)
    if PRON.get('lowercase_all_caps', True):          # IRRIGATE NOW -> irrigate now
        keep = set(PRON.get('keep_caps', []))
        text = re.sub(r'\b[A-Z]{2,}\b', lambda m: m.group(0) if m.group(0) in keep else m.group(0).lower(), text)
        text = re.sub(r'(^|[.!?]\s+)([a-z])', lambda m: m.group(1) + m.group(2).upper(), text)
    return text

def slug(s):
    return re.sub(r'[^a-z0-9]+', '_', s.lower().replace("'", '')).strip('_')[:48]

def seconds(text):
    return max(5, int(round(len(text.split()) / WPM * 60 / 5.0)) * 5)

def what_to_show(group, ep, title, screen):
    if title.lower() == 'title card':
        return f'Picture `cards/{group}_{ep[:2]}_title.png`'
    m = re.search(r'`(diagrams/[^`]+\.png)`', screen)
    if m:
        return f'Picture `{m.group(1)}`'
    return 'Record in Excel: ' + screen.strip().replace('|', '/')

def load_scenes(m):
    """Yield (group, values, scenes) for one master; scenes = [(part heading or None, title, screen, narration)]."""
    vf = m.with_suffix('.values.json')
    text, values = m.read_text(encoding='utf8'), json.loads(vf.read_text(encoding='utf8'))
    body = text.split('\n## ', 1)[1] if '\n## ' in text else text
    for group, v in values.items():
        def fill(mo):
            key = mo.group(1)
            if key not in v:
                raise KeyError(f'{m.name}: slot {{{key}}} has no value for {group}')
            return v[key]
        out = re.sub(r'\{(\w+)\}', fill, '## ' + body)
        out = re.sub(r'[ \t]+\n', '\n', re.sub(r'  +', ' ', out))
        scenes, part = [], None
        for sec in re.split(r'(?m)^(?=#+ )', out):
            h1, _, narr = sec.partition('\n')
            cm = re.match(r'#+ Cue \d+ – \[([^\]]*)\]\s*(.*)', h1)
            if not cm:
                if h1.startswith('#'): part = h1.lstrip('# ').strip()
                continue
            narr = ' '.join(narr.split())
            if narr:
                scenes.append((part, cm.group(1).strip(), cm.group(2).strip(), narr)); part = None
        yield group, v, scenes

def main(args):
  masters = sorted(m for m in (ROOT / 'masters').glob('*.md') if m.with_suffix('.values.json').exists())
  if args:
    masters = [m for m in masters if m.stem in args]
  for m in masters:
    ep_no, ep_title = EPISODE.get(m.stem, (0, m.stem))
    for group, v, scenes in load_scenes(m):
        series = v.get('series_title', v.get('title', group))
        prefix = 'alf' if group == 'alfalfa' else group
        # 1. readable script
        lines = [f'# Episode {ep_no} – {ep_title} – {series}', '',
                 f'Generated from masters/{m.name}. Edit the master or the values file, not this file.', '']
        for i, (pt, title, screen, narr) in enumerate(scenes, 1):
            if pt: lines += [f'## {pt}', '']
            lines += [f'### Scene {i:02d} – {title}', f'*On screen:* {screen}', '', narr, '']
        dest = ROOT / 'scripts' / group / m.name
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_text('\n'.join(lines), encoding='utf8')
        # 2. voice text, one file per scene
        tdir = ROOT / 'tts' / group / m.stem
        tdir.mkdir(parents=True, exist_ok=True)
        for old in list(tdir.glob('cue_*.txt')) + list(tdir.glob('scene_*.txt')): old.unlink()
        names = []
        for i, (pt, title, screen, narr) in enumerate(scenes, 1):
            name = f'scene_{i:02d}_{slug(title)}.txt'; names.append(name)
            (tdir / name).write_text(for_voice(narr) + '\n', encoding='utf8')
        # 3. storyboard
        total = sum(seconds(s[3]) for s in scenes) + 5
        sb = [f'# Storyboard – Episode {ep_no}: {ep_title} – {series}', '',
              f'Generated from masters/{m.name}. Build the video in Google Vids with one scene per row, in this order.',
              'In each scene: put in what the Show column says, paste the text of the voice file into the scene\'s',
              f'voiceover, choose the voice Lomi, and generate. Name the vid `{group}_{m.stem}_v1`.', '',
              '**Workbooks for the Excel scenes:** ' + '; '.join(w.format(g=group, p=prefix) for w in WORKBOOKS.get(m.stem, [])),
              '', f'**Scenes:** {len(scenes) + 1} · **Length:** about {total // 60} min {total % 60:02d} s', '',
              '| Scene | Title | Show | Voice text file | About |', '|---|---|---|---|---|']
        for i, ((pt, title, screen, narr), name) in enumerate(zip(scenes, names), 1):
            sb.append(f'| {i:02d} | {title} | {what_to_show(group, m.stem, title, screen)} | `{name}` | {seconds(narr)} s |')
        sb.append(f'| {len(scenes) + 1:02d} | End card | Picture `cards/{group}_end.png` | none (no voice) | 5 s |')
        sb += ['', f'Voice text files are in `tts/{group}/{m.stem}/`.', '',
               '## Voice text of each scene', '',
               'The same text as the voice files: read it while you record, but paste it from the file.', '']
        for i, (pt, title, screen, narr) in enumerate(scenes, 1):
            sb += [f'**Scene {i:02d} – {title}**', '', '> ' + for_voice(narr), '']
        sdest = ROOT / 'storyboards' / group / m.name
        sdest.parent.mkdir(parents=True, exist_ok=True)
        sdest.write_text('\n'.join(sb), encoding='utf8')
        print(f'{group:8s} {m.stem}: {len(scenes)} scenes + end card, about {total // 60}:{total % 60:02d}')

if __name__ == '__main__':
    main(sys.argv[1:])
