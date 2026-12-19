import re, sys, zipfile
from lxml import etree
bad = 0
for f in sys.argv[1:]:
    z = zipfile.ZipFile(f)
    for n in z.namelist():
        if not (n.startswith('xl/worksheets/sheet') or n in ('xl/styles.xml', 'xl/workbook.xml')): continue
        s = z.read(n).decode('utf8'); etree.fromstring(s.encode())
        for tag, child in (('dataValidations', '<dataValidation '), ('x14:dataValidations', '<x14:dataValidation '), ('mergeCells', '<mergeCell '), ('cellXfs', '<xf '), ('dxfs', '<dxf>'), ('fonts', '<font>'), ('fills', '<fill>'), ('borders', '<border>')):
            for m in re.finditer(r'<%s\b([^>]*)>([\s\S]*?)</%s>' % (tag, tag), s):
                c = re.search(r'count="(\d+)"', m.group(1)); k = m.group(2).count(child)
                if k == 0 or (c and int(c.group(1)) != k): print(f, n, tag, c and c.group(1), k); bad += 1
        for m in re.finditer(r'errorTitle="([^"]*)"', s):
            if len(m.group(1)) > 32: print(f, n, 'long errorTitle'); bad += 1
        rows = [int(x) for x in re.findall(r'<row r="(\d+)"', s)]
        if rows != sorted(rows) or len(rows) != len(set(rows)): print(f, n, 'row order'); bad += 1
print('structure problems:', bad)

# orphaned shared formulas (Excel "Removed Records: Shared formula")
import glob as _g, zipfile as _z, re as _re
for _f in sys.argv[1:]:
    _zz = _z.ZipFile(_f); _bad = 0
    for _n in _zz.namelist():
        if _n.startswith('xl/worksheets/sheet') and _n.endswith('.xml'):
            _x = _zz.read(_n).decode()
            _m = set(_re.findall(r'<f t="shared"[^>]*?si="(\d+)"[^>]*?ref="', _x)) | set(_re.findall(r'<f t="shared"[^>]*?ref="[^"]+"[^>]*?si="(\d+)"', _x))
            _bad += sum(1 for _k in _re.findall(r'<f t="shared" si="(\d+)"\s*/>', _x) if _k not in _m)
    print('orphaned shared formulas', _f.split('/')[-1][:50], _bad)
