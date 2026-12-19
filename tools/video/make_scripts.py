"""Fill each master script's {slots} with group values and write scripts/<group>/<episode>.md.

Usage: python3 tools/video/make_scripts.py            (all masters)
       python3 tools/video/make_scripts.py 03_daily_routine
"""
import json, re, sys, pathlib

ROOT = pathlib.Path(__file__).resolve().parents[2]
masters = sorted((ROOT / 'masters').glob('*.md'))
if len(sys.argv) > 1:
    masters = [m for m in masters if m.stem in sys.argv[1:]]
for m in masters:
    vf = m.with_suffix('.values.json')
    if not vf.exists():
        print('no values file for', m.name); continue
    text, values = m.read_text(encoding='utf8'), json.loads(vf.read_text(encoding='utf8'))
    body = text.split('\n## ', 1)[1] if '\n## ' in text else text
    for group, v in values.items():
        def fill(mo):
            key = mo.group(1)
            if key not in v:
                raise KeyError(f'{m.name}: slot {{{key}}} has no value for {group}')
            return v[key]
        out = re.sub(r'\{(\w+)\}', fill, '## ' + body)
        out = re.sub(r'[ \t]+\n', '\n', re.sub(r'  +', ' ', out))      # tidy gaps left by empty slots
        # drop cues whose narration is empty, then renumber the cues in order
        parts = re.split(r'(?m)^(?=#+ )', out); kept = []
        for sec in parts:
            h1, _, narr = sec.partition('\n')
            if re.match(r'#+ Cue \d+', h1) and not narr.strip():
                continue
            kept.append(sec)
        out = ''.join(kept)
        def renum(mo):
            global_n[0] += 1; return f'{mo.group(1)} Cue {global_n[0]}'
        global_n = [0]
        out = re.sub(r'(?m)^(#+) Cue \d+', renum, out)
        head = f"# {m.stem.replace('_', ' ', 1).replace('_', ' ').title()} – {v.get('title', group)}\n\n" \
               f"Generated from masters/{m.name}. Edit the master or the values file, not this file.\n\n"
        dest = ROOT / 'scripts' / group / m.name
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_text(head + out, encoding='utf8')
        print('wrote', dest.relative_to(ROOT))
