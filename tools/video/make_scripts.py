"""Fill each master script's {slots} with group values and write scripts/<group>/<episode>.md.

Also writes the voice-ready text for the AI narrator: tts/<group>/<episode>/cue_NN.txt, one file
per cue (narration only), with masters/pronunciation.json applied.

Usage: python3 tools/video/make_scripts.py            (all masters)
       python3 tools/video/make_scripts.py 03_daily_routine
"""
import json, re, sys, pathlib

ROOT = pathlib.Path(__file__).resolve().parents[2]
PRON = json.loads((ROOT / 'masters' / 'pronunciation.json').read_text(encoding='utf8'))
SAY = sorted(PRON.get('say', {}).items(), key=lambda kv: -len(kv[0]))

def for_voice(text):
    for written, said in SAY:                         # whole words only, longest first
        text = re.sub(r'(?<![\w-])' + re.escape(written) + r'(?![\w-])', said, text)
    if PRON.get('lowercase_all_caps', True):          # IRRIGATE NOW -> irrigate now
        keep = set(PRON.get('keep_caps', []))
        text = re.sub(r'\b[A-Z]{2,}\b', lambda m: m.group(0) if m.group(0) in keep else m.group(0).lower(), text)
        text = re.sub(r'(^|[.!?]\s+)([a-z])', lambda m: m.group(1) + m.group(2).upper(), text)
    return text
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
        tdir = ROOT / 'tts' / group / m.stem                # voice-ready text, one file per cue
        if tdir.exists():
            for old in tdir.glob('cue_*.txt'): old.unlink()
        tdir.mkdir(parents=True, exist_ok=True)
        for cm in re.finditer(r'(?ms)^#+ Cue (\d+) – [^\n]*\n(.*?)(?=^#+ |\Z)', out):
            narr = ' '.join(cm.group(2).split())
            if narr: (tdir / f'cue_{int(cm.group(1)):02d}.txt').write_text(for_voice(narr) + '\n', encoding='utf8')
        print('wrote', dest.relative_to(ROOT), 'and', tdir.relative_to(ROOT))
