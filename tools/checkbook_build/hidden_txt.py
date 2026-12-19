import sys,os,re,zipfile,tempfile,html
SRC,OUT=sys.argv[1:3]
TX=[('The Setup and Field Data tabs fill in from your answers – do not type there.','The Setup and Field Data tabs (hidden calculation sheets) fill in from your answers – there is nothing to type there.'),
('The Setup and Field Data tabs fill in from your answers – you do not type there.','The Setup and Field Data tabs (hidden calculation sheets) fill in from your answers – you do not type there.'),
('Las pestañas Setup y Field Data se llenan con sus respuestas – no escriba ahí.','Las pestañas Setup y Field Data (hojas de cálculo ocultas) se llenan con sus respuestas – no hay que escribir ahí.'),
('Setup ਅਤੇ Field Data ਟੈਬਾਂ ਤੁਹਾਡੇ ਜਵਾਬਾਂ ਨਾਲ ਆਪੇ ਭਰ ਜਾਂਦੀਆਂ ਹਨ – ਉੱਥੇ ਨਾ ਲਿਖੋ।','Setup ਅਤੇ Field Data ਟੈਬਾਂ (ਲੁਕੀਆਂ ਹਿਸਾਬ ਸ਼ੀਟਾਂ) ਤੁਹਾਡੇ ਜਵਾਬਾਂ ਨਾਲ ਆਪੇ ਭਰ ਜਾਂਦੀਆਂ ਹਨ – ਉੱਥੇ ਕੁਝ ਨਹੀਂ ਲਿਖਣਾ।'),
('Setup and Field Data – tabs you set up once at the beginning of the season.','Setup and Field Data – filled in from the Questions tab at the beginning of the season (hidden and protected in the grower copy; the names below show what they hold).')]
H=[0]*len(TX)
def fix(t):
    for i,(o,n) in enumerate(TX):
        if o in t: t=t.replace(o,n); H[i]+=1
    return t
d=tempfile.mkdtemp(); z=zipfile.ZipFile(SRC); z.extractall(d)
for nm in z.namelist():
    if nm=='xl/sharedStrings.xml' or nm.startswith('xl/worksheets/sheet'):
        p=os.path.join(d,nm); s=open(p,encoding='utf8').read()
        s2=re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)',lambda m:m.group(1)+html.escape(fix(html.unescape(m.group(2))),quote=False)+m.group(3),s)
        if s2!=s: open(p,'w',encoding='utf8').write(s2)
tmp=OUT+'.tmp'
with zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as o:
    for nm in z.namelist(): o.write(os.path.join(d,nm),nm)
os.replace(tmp,OUT); print(os.path.basename(SRC)[:45],H)
