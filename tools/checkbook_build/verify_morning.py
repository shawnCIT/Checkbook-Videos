"""Re-derive each day from the sheet's own inputs (ETo, rain, Kc, TAW, RAW, target, windows) and check
Ks, net irrigation (auto copies), ETc act and the carried depletion against the workbook values."""
import sys, os, re, warnings, datetime as dt; warnings.filterwarnings('ignore')
import openpyxl
from openpyxl.utils import get_column_letter as gl
def num(v): return v if isinstance(v, (int, float)) else None
for path in sys.argv[1:]:
    name = os.path.basename(path); ALF = 'Alfalfa' in name; TREE = 'Tree' in name; AUTO = 'Auto-Irrigation' in name
    BL = 21 if ALF else 18; END = 12 if ALF else 11; WIN = 20 if ALF else 17
    wb = openpyxl.load_workbook(path, data_only=True); dc = wb['Daily Calc']; fd = wb['Field Data']; ql = wb['QLists']
    wf = openpyxl.load_workbook(path)['Daily Calc']
    m = re.search(r"'Field Data'!\$C\$(\d+)\*MAX\(0,G100-G99\)\*'Field Data'!\$C\$(\d+)", wf['L100'].value); SD, WET = map(int, m.groups())
    start, endr = (93, 96) if ALF else ((87, 90) if TREE else (84, 88))
    if AUTO:
        o = wf['O100'].value
        rf_row = int(re.search(r"N\(QLists!\$C\$(\d+)\)=1", o).group(1)); li_row = int(re.search(r"ISNUMBER\(QLists!\$C\$(\d+)\)", o).group(1))
    dates = [dc.cell(r, 1).value for r in range(5, 371)]
    B = [num(dc.cell(r, 2).value) for r in range(5, 371)]; Dr = [num(dc.cell(r, 4).value) or 0 for r in range(5, 371)]
    bad = 0; checked = 0; tot = {}
    for f in range(5):
        col = lambda off: 6 + f * BL + off
        X = 'CDEFG'[f]
        if fd[f'{X}18'].value != 'OK': continue
        sdv, wetv = num(fd[f'{X}{SD}'].value) or 0, num(fd[f'{X}{WET}'].value) or 0
        refill = AUTO and num(ql[f'{X}{rf_row}'].value) == 1
        lastd = ql[f'{X}{li_row}'].value if AUTO else None
        s_irr = s_et = 0; n_irr = 0; prevQ = prevG = None
        for i, r in enumerate(range(5, 371)):
            g = lambda off: dc.cell(r, col(off)).value
            K = g(5)
            if K in (None, ''): prevQ = None; continue
            L, H, I, J, M, Kc, O, N_, Q, G, W = g(6), g(2), g(3), g(4), g(7), g(0), g(9), g(8), g(END), g(1), g(WIN)
            # carried depletion
            if prevQ is not None:
                Lx = min(H, max(0, prevQ + sdv * max(0, G - prevG) * wetv))
                if abs(Lx - L) > 1e-9: bad += 1; print('  L', name[:30], f, dates[i].date(), L, Lx) if bad < 6 else None
            # Ks from the depletion this morning
            Ksx = 1 if L <= I else max(0, min(1, (H - L) / max(0.0001, H - I)))
            if abs(Ksx - M) > 1e-9: bad += 1; print('  Ks', name[:30], f, dates[i].date(), M, Ksx) if bad < 6 else None
            if AUTO and not ALF:
                d = dates[i]; no = d < fd[f'{X}{start}'].value or d >= fd[f'{X}{endr}'].value or (isinstance(lastd, dt.datetime) and d > lastd) or W == 'DRY-DOWN'
                prevs = [B[k] for k in range(i) if isinstance(B[k], (int, float))]
                e7 = prevs[-1] if prevs else (B[i] if isinstance(B[i], (int, float)) and i == 0 else 0)
                Ox = 0 if (no or not isinstance(J, (int, float)) or J <= 0) else ((L + Ksx * Kc * e7) if refill else J) if (L >= J or L + Ksx * Kc * e7 > J) else 0
                if abs(Ox - O) > 1e-9: bad += 1; print('  O', name[:30], f, d.date(), O, Ox) if bad < 6 else None
            Nx = M * Kc * B[i]
            if abs(Nx - N_) > 1e-9: bad += 1
            # end of day and deep percolation, FAO-56 (2025) eq. 8.15 as in pyfao56
            DP = dc.cell(r, col(11 if ALF else 10)).value; meas = dc.cell(r, col(END + 3)).value
            Qx = min(H, max(0, L - Dr[i] - (O or 0) + N_)) if meas in (None, '') else meas
            DPx = max(0, Dr[i] + (O or 0) - N_ - L)
            if abs(Qx - Q) > 1e-9 or abs(DPx - DP) > 1e-9: bad += 1; print('  Q/DP', name[:30], f, dates[i].date(), Q, Qx, DP, DPx) if bad < 6 else None
            s_dp = locals().get('s_dp', 0) + DPx
            n_irr += (O or 0) > 0; s_irr += O or 0; s_et += N_; checked += 1
            prevQ, prevG = Q, G
        tot[f'F0{f+1}'] = (n_irr, round(s_irr, 2), round(s_et, 2))
    print(f'{name}: {checked} field-days checked, {bad} mismatches; per field (irrigations, net in, ETc act in): {tot}')
