"""Delete one row from a sheet of an .xlsx (raw XML) and shift every reference to it."""
import re, os, html
REF = re.compile(r"(?<![A-Za-z0-9_\.\"'])((?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_\.]*)!)?(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?(?![A-Za-z0-9_\(])")
class RefErr(Exception): pass
def shift_formula(f, cur_sheet, target, row):
    out = []; i = 0
    parts = re.split(r'("(?:[^"]|"")*")', f)  # keep string literals intact
    for k, p in enumerate(parts):
        if k % 2: out.append(p); continue
        def rep(m):
            pref = m.group(1)
            sheet = (pref[:-1].strip("'").replace("''", "'") if pref else cur_sheet)
            if sheet != target: return m.group(0)
            r1 = int(m.group(5)); r2 = int(m.group(9)) if m.group(9) else None
            if r2 is None:
                if r1 == row: raise RefErr(f)
                r1 = r1 - 1 if r1 > row else r1
                return f'{pref or ""}{m.group(2)}{m.group(3)}{m.group(4)}{r1}'
            if r1 == row and r2 == row: raise RefErr(f)
            n1 = r1 - 1 if r1 > row else r1; n2 = r2 - 1 if r2 > row else r2
            return f'{pref or ""}{m.group(2)}{m.group(3)}{m.group(4)}{n1}:{m.group(6)}{m.group(7)}{m.group(8)}{n2}'
        out.append(REF.sub(rep, p))
    return ''.join(out)
def shift_sqref(s, row):
    res = []
    for tok in s.split():
        m = re.fullmatch(r'([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?', tok)
        if not m: res.append(tok); continue
        a, r1, b, r2 = m.group(1), int(m.group(2)), m.group(3), int(m.group(4) or m.group(2))
        if r1 == row and r2 == row: continue
        n1 = r1 - 1 if r1 > row else r1; n2 = r2 - 1 if r2 > row else r2
        res.append(f'{a}{n1}' if not m.group(3) else f'{a}{n1}:{b}{n2}')
    return ' '.join(res)
def delete_row(d, sheet_name, row):
    P = lambda p: os.path.join(d, p)
    wb = open(P('xl/workbook.xml'), encoding='utf8').read(); rels = open(P('xl/_rels/workbook.xml.rels'), encoding='utf8').read()
    names = {}
    for m in re.finditer(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb):
        names[html.unescape(m.group(1))] = P('xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % m.group(2), rels).group(1).replace('/xl/', ''))
    def fx(text, cur):  # formula text in XML (escaped)
        return html.escape(shift_formula(html.unescape(text), cur, sheet_name, row), quote=False)
    for nm, p in names.items():
        x = open(p, encoding='utf8').read(); x0 = x
        x = re.sub(r'(<f[^>]*>)([^<]*)(</f>)', lambda m: m.group(1) + fx(m.group(2), nm) + m.group(3), x)
        x = re.sub(r'(<formula[12]?>)([^<]*)(</formula[12]?>)', lambda m: m.group(1) + fx(m.group(2), nm) + m.group(3), x)
        x = re.sub(r'(<xm:f>)([^<]*)(</xm:f>)', lambda m: m.group(1) + fx(m.group(2), nm) + m.group(3), x)
        if nm == sheet_name:
            x = re.sub(r'<row r="%d"[^>]*?(?:/>|>.*?</row>)' % row, '', x, count=1, flags=re.S)
            def rowrep(m):
                r = int(m.group(1)); return m.group(0) if r < row else m.group(0).replace(f'r="{r}"', f'r="{r-1}"', 1)
            x = re.sub(r'<row r="(\d+)"', rowrep, x)
            def cellrep(m):
                r = int(m.group(2)); return m.group(0) if r < row else f'<c r="{m.group(1)}{r-1}"'
            x = re.sub(r'<c r="([A-Z]+)(\d+)"', cellrep, x)
            x = re.sub(r'(<f [^>]*ref=")([^"]+)(")', lambda m: m.group(1) + shift_sqref(m.group(2), row) + m.group(3), x)
            for attr in ('sqref', 'ref'):
                x = re.sub(r'(<(?:mergeCell|conditionalFormatting|dataValidation|hyperlink|selection|dimension)\b[^>]*\b%s=")([^"]+)(")' % attr, lambda m: m.group(1) + shift_sqref(m.group(2), row) + m.group(3), x)
            x = re.sub(r'(<xm:sqref>)([^<]+)(</xm:sqref>)', lambda m: m.group(1) + shift_sqref(m.group(2), row) + m.group(3), x)
            x = re.sub(r'(activeCell=")([A-Z]+)(\d+)(")', lambda m: m.group(1) + m.group(2) + str(int(m.group(3)) - (1 if int(m.group(3)) > row else 0)) + m.group(4), x)
            x = re.sub(r'<mergeCell ref=""/>', '', x)
            x = re.sub(r'<mergeCells count="\d+">', lambda m: f'<mergeCells count="{x.count("<mergeCell ")}">', x)
        if x != x0: open(p, 'w', encoding='utf8').write(x)
    # defined names
    wb2 = re.sub(r'(<definedName[^>]*>)([^<]*)(</definedName>)', lambda m: m.group(1) + html.escape(shift_formula(html.unescape(m.group(2)), None, sheet_name, row), quote=False) + m.group(3), wb)
    if wb2 != wb: open(P('xl/workbook.xml'), 'w', encoding='utf8').write(wb2)
    if os.path.exists(P('xl/calcChain.xml')):
        os.remove(P('xl/calcChain.xml'))
        ct = open(P('[Content_Types].xml'), encoding='utf8').read(); ct = re.sub(r'<Override[^>]*calcChain[^>]*/>', '', ct); open(P('[Content_Types].xml'), 'w', encoding='utf8').write(ct)
        rl = open(P('xl/_rels/workbook.xml.rels'), encoding='utf8').read(); rl = re.sub(r'<Relationship[^>]*calcChain[^>]*/>', '', rl); open(P('xl/_rels/workbook.xml.rels'), 'w', encoding='utf8').write(rl)
