import sys, zipfile, os
for f in sys.argv[1:]:
    zin = zipfile.ZipFile(f); tmp = f + '.tmp'
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zo:
        for it in zin.infolist():
            b = zin.read(it.filename)
            if it.filename == 'xl/workbook.xml':
                s = b.decode('utf8'); tag = '<workbookProtection lockStructure="1"/>'
                assert s.count(tag) == 1 and s.count('<bookViews>') == 1
                s = s.replace(tag, '').replace('<bookViews>', tag + '<bookViews>'); b = s.encode('utf8')
            zo.writestr(it, b)
    os.replace(tmp, f); print('fixed', os.path.basename(f))
