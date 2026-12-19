import sys, os, re, zipfile, html
SRC = sys.argv[1]
TX = [("Depletion has reached the Target depletion (TAW × Target MAD) – irrigate today.", "The soil will pass the Target depletion (TAW × Target MAD) today – irrigate today."),
 ("El agotamiento llegó al agotamiento meta (TAW × meta MAD) – riegue hoy.", "El suelo pasará hoy el agotamiento meta (TAW × meta MAD) – riegue hoy."),
 ("ਪਾਣੀ ਦੀ ਕਮੀ ਟੀਚਾ ਕਮੀ (TAW × ਟੀਚਾ MAD) ਤੱਕ ਪਹੁੰਚ ਗਈ – ਅੱਜ ਪਾਣੀ ਲਾਓ।", "ਮਿੱਟੀ ਅੱਜ ਟੀਚਾ ਕਮੀ (TAW × ਟੀਚਾ MAD) ਤੋਂ ਪਾਰ ਜਾਵੇਗੀ – ਅੱਜ ਪਾਣੀ ਲਾਓ।"),
 ("Depletion has reached 80% of the Target depletion – plan an irrigation.", "The soil will reach the Target depletion in about two days – plan an irrigation."),
 ("El agotamiento llegó al 80% del agotamiento meta – planee un riego.", "El suelo llegará al agotamiento meta en unos dos días – planee un riego."),
 ("ਪਾਣੀ ਦੀ ਕਮੀ ਟੀਚਾ ਕਮੀ ਦੇ 80% ਤੱਕ ਪਹੁੰਚ ਗਈ – ਪਾਣੀ ਦੀ ਤਿਆਰੀ ਕਰੋ।", "ਮਿੱਟੀ ਲਗਭਗ ਦੋ ਦਿਨਾਂ ਵਿੱਚ ਟੀਚਾ ਕਮੀ ਤੱਕ ਪਹੁੰਚ ਜਾਵੇਗੀ – ਪਾਣੀ ਦੀ ਤਿਆਰੀ ਕਰੋ।")]
H = [0] * len(TX)
def fix(t):
    for i, (o, n) in enumerate(TX):
        if o in t: t = t.replace(o, n); H[i] += 1
    return t
z = zipfile.ZipFile(SRC); tmp = SRC + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zo:
    for it in z.infolist():
        b = z.read(it.filename)
        if it.filename == 'xl/sharedStrings.xml' or it.filename.startswith('xl/worksheets/sheet'):
            s = b.decode('utf8')
            s = re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)', lambda m: m.group(1) + html.escape(fix(html.unescape(m.group(2))), quote=False) + m.group(3), s)
            s = re.sub(r'(<f[^>]*>)([^<]*)(</f>)', lambda m: m.group(1) + html.escape(fix(html.unescape(m.group(2))), quote=False) + m.group(3) if any(o in html.unescape(m.group(2)) for o, _ in TX) else m.group(0), s)
            b = s.encode('utf8')
        zo.writestr(it, b)
os.replace(tmp, SRC); print(os.path.basename(SRC)[10:45], H)
