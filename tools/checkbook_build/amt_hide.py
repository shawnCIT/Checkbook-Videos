import sys, re, os, zipfile, tempfile, html
SRC, OUT = sys.argv[1:3]; N = os.path.basename(SRC)
AUTO = 'Auto-Irrigation' in N
OPT_EN = 'Fixed amount – the target depletion each time (TAW × MAD) (recommended)'
HELP_EN = ("Blank = fixed amount (recommended): the same net depth every irrigation – the target depletion (TAW × MAD); in annual crops it grows with the roots. "
           "It suits a set run time. Or refill the root zone to field capacity each time: this morning's depletion + today's expected crop water use.")
TX = [
 ('Target amount – put back what the crop used (recommended)', OPT_EN),
 ('Cantidad meta – reponer lo que usó el cultivo (recomendado)', 'Cantidad fija – el agotamiento meta cada vez (TAW × MAD) (recomendado)'),
 ('ਟੀਚਾ ਮਾਤਰਾ – ਫ਼ਸਲ ਨੇ ਜੋ ਵਰਤਿਆ ਉਹ ਵਾਪਸ ਪਾਓ (ਸਿਫ਼ਾਰਸ਼ੀ)', 'ਪੱਕੀ ਮਾਤਰਾ – ਹਰ ਵਾਰ ਟੀਚਾ ਕਮੀ (TAW × MAD) (ਸਿਫ਼ਾਰਸ਼ੀ)'),
 ('Blank = the target amount (recommended): put back what the crop used down to your MAD. Or refill the root zone to field capacity each time.', HELP_EN),
 ('En blanco = la cantidad meta (recomendado): reponer lo que usó el cultivo hasta su MAD. O llenar la zona de raíces hasta capacidad de campo cada vez.',
  'En blanco = cantidad fija (recomendado): la misma lámina neta en cada riego – el agotamiento meta (TAW × MAD); en cultivos anuales crece con las raíces. '
  'Sirve para un tiempo de riego fijo. O llenar la zona de raíces hasta capacidad de campo cada vez: el agotamiento de la mañana + el uso de agua esperado del cultivo para hoy.'),
 ('ਖਾਲੀ = ਟੀਚਾ ਮਾਤਰਾ (ਸਿਫ਼ਾਰਸ਼ੀ): ਫ਼ਸਲ ਨੇ ਤੁਹਾਡੇ MAD ਤੱਕ ਜੋ ਵਰਤਿਆ ਉਹ ਵਾਪਸ ਪਾਓ। ਜਾਂ ਹਰ ਵਾਰ ਜੜ੍ਹ ਖੇਤਰ ਨੂੰ ਖੇਤ ਸਮਰੱਥਾ ਤੱਕ ਭਰੋ।',
  'ਖਾਲੀ = ਪੱਕੀ ਮਾਤਰਾ (ਸਿਫ਼ਾਰਸ਼ੀ): ਹਰ ਸਿੰਚਾਈ ਵਿੱਚ ਉਹੀ ਸ਼ੁੱਧ ਡੂੰਘਾਈ – ਟੀਚਾ ਕਮੀ (TAW × MAD); ਸਾਲਾਨਾ ਫ਼ਸਲਾਂ ਵਿੱਚ ਇਹ ਜੜ੍ਹਾਂ ਨਾਲ ਵਧਦੀ ਹੈ। '
  'ਇਹ ਪੱਕੇ ਚੱਲਣ ਸਮੇਂ ਲਈ ਠੀਕ ਹੈ। ਜਾਂ ਹਰ ਵਾਰ ਜੜ੍ਹ ਖੇਤਰ ਨੂੰ ਖੇਤ ਸਮਰੱਥਾ ਤੱਕ ਭਰੋ: ਸਵੇਰ ਦੀ ਕਮੀ + ਅੱਜ ਦੀ ਅੰਦਾਜ਼ਨ ਫ਼ਸਲ ਪਾਣੀ ਵਰਤੋਂ।'),
 ('Target amount – put back the target depletion (TAW × MAD)', 'Fixed amount – the target depletion each time (TAW × MAD)'),
]
if not AUTO:
    TX.append(('The calculation tabs fill in automatically – do not type in them.',
               'In this grower copy these tabs are hidden and protected; they fill in automatically. To look at them: Review → Unprotect Workbook, then right-click any tab → Unhide.'))
HIT = [0] * len(TX); REST = []
def fix(t):
    for i, (o, n) in enumerate(TX):
        if o in t: t = t.replace(o, n); HIT[i] += 1
    t2 = re.sub(r'\btarget amount\b', 'fixed amount', re.sub(r'\bTarget amount\b', 'Fixed amount', t))
    if t2 != t: REST.append(t[:90])
    return t2
d = tempfile.mkdtemp(); z = zipfile.ZipFile(SRC); z.extractall(d)
P = lambda p: os.path.join(d, p)
for nm in z.namelist():
    if not (nm == 'xl/sharedStrings.xml' or nm.startswith('xl/worksheets/sheet')): continue
    s = open(P(nm), encoding='utf8').read()
    s2 = re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)', lambda m: m.group(1) + html.escape(fix(html.unescape(m.group(2))), quote=False) + m.group(3), s)
    if s2 != s: open(P(nm), 'w', encoding='utf8').write(s2)
hidden = []
if not AUTO:
    wb = open(P('xl/workbook.xml'), encoding='utf8').read(); rels = open(P('xl/_rels/workbook.xml.rels'), encoding='utf8').read()
    HIDE = ['Setup', 'Field Data', 'Daily Calc', 'Chart Data', 'Crops', 'Lookups', 'Cutting Calc']
    names = re.findall(r'<sheet [^>]*name="([^"]+)"', wb)
    for nmh in HIDE + ['QLists']:
        if nmh not in names: continue
        m = re.search(r'<sheet [^>]*name="%s"[^>]*/>' % re.escape(nmh), wb)
        tag = m.group(0)
        if nmh != 'QLists' and 'state=' not in tag:
            wb = wb.replace(tag, tag.replace('<sheet ', '<sheet state="hidden" ', 1)); hidden.append(nmh)
        rid = re.search(r'r:id="([^"]+)"', tag).group(1)
        sp = 'xl/' + re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1).replace('/xl/', '')
        x = open(P(sp), encoding='utf8').read()
        if '<sheetProtection' not in x:
            prot = '<sheetProtection sheet="1" objects="1" scenarios="1"/>'
            if '<sheetCalcPr' in x: x = re.sub(r'(<sheetCalcPr[^>]*/>)', r'\1' + prot, x, 1)
            else: x = x.replace('</sheetData>', '</sheetData>' + prot, 1) if '</sheetData>' in x else x.replace('<sheetData/>', '<sheetData/>' + prot, 1)
            assert prot in x, sp
            open(P(sp), 'w', encoding='utf8').write(x)
    if '<workbookProtection' not in wb:
        wb = re.sub(r'(<workbookPr[^>]*/>)', r'\1<workbookProtection lockStructure="1"/>', wb, 1)
        assert '<workbookProtection' in wb
    # active tab must be visible
    vis = [i for i, t in enumerate(re.findall(r'<sheet [^>]*/>', wb)) if 'state=' not in t]
    m = re.search(r'activeTab="(\d+)"', wb)
    if m and int(m.group(1)) not in vis: wb = wb.replace(m.group(0), f'activeTab="{vis[0]}"')
    wb = re.sub(r'firstSheet="\d+"', f'firstSheet="{vis[0]}"', wb)
    open(P('xl/workbook.xml'), 'w', encoding='utf8').write(wb)
if os.path.exists(OUT): os.remove(OUT)
with zipfile.ZipFile(OUT, 'w', zipfile.ZIP_DEFLATED) as o:
    for nm in z.namelist(): o.write(P(nm), nm)
print(N[:58], 'hits', HIT, 'generic', len(REST), REST[:3], 'hidden', hidden)
