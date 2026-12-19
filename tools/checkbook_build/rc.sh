#!/bin/sh
R=/root/.claude/skills/synced/252e82da-7fb5-47d2-ba85-5be0b3b8621d_f7f363da-fda2-4175-b100-38c64b455d50/xlsx/scripts/recalc.py
python3 $R "$1" 900 > "$1.rc.json" 2>&1
python3 - "$1" <<'PY'
import json,sys
d=json.load(open(sys.argv[1]+'.rc.json')); print(sys.argv[1].split('/')[-1], d.get('status'), d.get('total_errors'), {k:v['count'] for k,v in d.get('error_summary',{}).items()}, d.get('error'))
PY
