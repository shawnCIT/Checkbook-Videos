"""Insert one empty row into a sheet of an .xlsx (raw XML) and shift every reference to rows at or below it."""
import re, os, html
from rowdel import REF
def _nr(r, row): return r + 1 if r >= row else r
def shift_formula(f, cur_sheet, target, row):
    parts = re.split(r'("(?:[^"]|"")*")', f); out = []
    for k, p in enumerate(parts):
        if k % 2: out.append(p); continue
        def rep(m):
            pref = m.group(1); sheet = (pref[:-1].strip("'").replace("''", "'") if pref else cur_sheet)
            if sheet != target: return m.group(0)
            r1 = int(m.group(5))
            if not m.group(9): return f'{pref or ""}{m.group(2)}{m.group(3)}{m.group(4)}{_nr(r1,row)}'
            r2 = int(m.group(9))
            return f'{pref or ""}{m.group(2)}{m.group(3)}{m.group(4)}{_nr(r1,row)}:{m.group(6)}{m.group(7)}{m.group(8)}{_nr(r2,row)}'
        out.append(REF.sub(rep, p))
    return ''.join(out)
def shift_sqref(s, row):
    res = []
    for tok in s.split():
        m = re.fullmatch(r'([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?', tok)
        if not m: res.append(tok); continue
        r1 = int(m.group(2)); r2 = int(m.group(4) or m.group(2))
        res.append(f'{m.group(1)}{_nr(r1,row)}' if not m.group(3) else f'{m.group(1)}{_nr(r1,row)}:{m.group(3)}{_nr(r2,row)}')
    return ' '.join(res)
def insert_row(d, sheet_name, row):
    P = lambda p: os.path.join(d, p)
    wb = open(P('xl/workbook.xml'), encoding='utf8').read(); rels = open(P('xl/_rels/workbook.xml.rels'), encoding='utf8').read()
    names = {html.unescape(m.group(1)): P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % m.group(2), rels).group(1).replace('/xl/', ''))
             for m in re.finditer(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb)}
    fx = lambda t, cur: html.escape(shift_formula(html.unescape(t), cur, sheet_name, row), quote=False)
    for nm, p in names.items():
        x = open(p, encoding='utf8').read(); x0 = x
        x = re.sub(r'(<f[^>]*>)([^<]*)(</f>)', lambda m: m.group(1) + fx(m.group(2), nm) + m.group(3), x)
        x = re.sub(r'(<formula[12]?>)([^<]*)(</formula[12]?>)', lambda m: m.group(1) + fx(m.group(2), nm) + m.group(3), x)
        x = re.sub(r'(<xm:f>)([^<]*)(</xm:f>)', lambda m: m.group(1) + fx(m.group(2), nm) + m.group(3), x)
        if nm == sheet_name:
            # renumber rows and cells from the bottom (string replace is order-free here because we rebuild per match)
            x = re.sub(r'<row r="(\d+)"', lambda m: f'<row r="{_nr(int(m.group(1)),row)}"', x)
            x = re.sub(r'<c r="([A-Z]+)(\d+)"', lambda m: f'<c r="{m.group(1)}{_nr(int(m.group(2)),row)}"', x)
            x = re.sub(r'(<f [^>]*ref=")([^"]+)(")', lambda m: m.group(1) + shift_sqref(m.group(2), row) + m.group(3), x)
            for attr in ('sqref', 'ref'):
                x = re.sub(r'(<(?:mergeCell|conditionalFormatting|dataValidation|hyperlink|selection|dimension)\b[^>]*\b%s=")([^"]+)(")' % attr, lambda m: m.group(1) + shift_sqref(m.group(2), row) + m.group(3), x)
            x = re.sub(r'(<xm:sqref>)([^<]+)(</xm:sqref>)', lambda m: m.group(1) + shift_sqref(m.group(2), row) + m.group(3), x)
            x = re.sub(r'(activeCell=")([A-Z]+)(\d+)(")', lambda m: m.group(1) + m.group(2) + str(_nr(int(m.group(3)), row)) + m.group(4), x)
            # empty row element so the new row exists
            m = re.search(r'<row r="%d"' % (row + 1), x)
            if m: x = x[:m.start()] + f'<row r="{row}"/>' + x[m.start():]
        if x != x0: open(p, 'w', encoding='utf8').write(x)
    wb2 = re.sub(r'(<definedName[^>]*>)([^<]*)(</definedName>)', lambda m: m.group(1) + html.escape(shift_formula(html.unescape(m.group(2)), None, sheet_name, row), quote=False) + m.group(3), wb)
    if wb2 != wb: open(P('xl/workbook.xml'), 'w', encoding='utf8').write(wb2)
    if os.path.exists(P('xl/calcChain.xml')):
        os.remove(P('xl/calcChain.xml'))
        ct = open(P('[Content_Types].xml'), encoding='utf8').read(); open(P('[Content_Types].xml'), 'w', encoding='utf8').write(re.sub(r'<Override[^>]*calcChain[^>]*/>', '', ct))
        rl = open(P('xl/_rels/workbook.xml.rels'), encoding='utf8').read(); open(P('xl/_rels/workbook.xml.rels'), 'w', encoding='utf8').write(re.sub(r'<Relationship[^>]*calcChain[^>]*/>', '', rl))
