import json, sys, warnings, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
sys.path.insert(0,'.')
from phrases import TR
import texts, guide
OLDPH=set(); [OLDPH.update(json.load(open(f'ph_{f}.json'))) for f in ('silage','winter','alfalfa')]
NEWQ={'hStartV','hStartT','titleT','secFieldsT','qNameT','hNameT','qCropT','qAcresT','qPlantT','hPlantT','uPlantT','qHarvT','uHarvT','qAge','hAge','qFullT','hFullT','qWetT','hWetT','qFlowT','qAmt','hAmt','rToday','hToday','hNetT','aKc1T','aKc3T','aShade','hShade','aCanopy','hCanopy','mAge','mAmt'}
wb=openpyxl.Workbook(); F='Arial'
H=PatternFill('solid',fgColor='1F4E78'); Y=PatternFill('solid',fgColor='FFF2CC'); G=PatternFill('solid',fgColor='F2F2F2')
thin=Side(style='thin',color='BFBFBF'); B=Border(left=thin,right=thin,top=thin,bottom=thin)
def sheet(ws, headers, widths, rows, note_cols=()):
    for i,(h,w) in enumerate(zip(headers,widths),1):
        c=ws.cell(1,i,h); c.font=Font(name=F,bold=True,color='FFFFFF'); c.fill=H; c.alignment=Alignment(wrap_text=True,vertical='center'); c.border=B
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width=w
    for r,row in enumerate(rows,2):
        for i,v in enumerate(row,1):
            c=ws.cell(r,i,v); c.font=Font(name=F,size=10); c.alignment=Alignment(wrap_text=True,vertical='top'); c.border=B
            if i in note_cols: c.fill=Y
    ws.freeze_panes='B2'; ws.auto_filter.ref=ws.dimensions
# --- how to
ws=wb.active; ws.title='How to review'
L=[('Translation review – Irrigation Checkbooks (Multilingual versions of all five masters)',True),
('Files: Checkbook_Tree_Vine, Checkbook_Vegetable_Field, Checkbook_Corn_Sorghum_silage, Checkbook_Winter_forage and Checkbook_Alfalfa, Multilingual versions. The farmer picks English, Español or ਪੰਜਾਬੀ at the top of the Questions tab.',False),
('Column "New" marks text added for the Tree & Vine and Vegetable & Field Checkbooks – reviewers who already went through the forage file can start with those rows.',False),
('What to do: read the Spanish or Punjabi column and type corrections or comments in the yellow column for your language. Leave it blank if the text is fine. Please do not edit the English column.',False),
('Tabs in this file: Phrases (labels, statuses and messages on the farmer tabs) · Questions tab (questions and help) · Lists (soil, irrigation system, crop and answer choices) · Guide (the farmer instructions tab).',False),
('Sentence pieces: rows marked "piece" are parts of a sentence that the workbook joins with numbers and dates (for example a Data note). Keep any space at the start or end. Punjabi word order is fixed by the pieces, so some Punjabi notes read in a short, telegraphic way – please say if a sentence is unclear when joined.',False),
('Examples of joined sentences, as the workbook shows them:',True),
('EN: Dry-down for the cutting on 05/05 – no irrigation until the bales are off (about 05/11)',False),
('ES: Secado antes del corte del 05/05 – sin riego hasta: sacar las pacas (cerca del 05/11)',False),
('PA: ਖੇਤ ਸੁਕਾਉਣਾ – ਅਗਲੀ ਕਟਾਈ ਮਿਤੀ 05/05 – ਪਾਣੀ ਨਹੀਂ ਜਦ ਤੱਕ: ਗੱਠਾਂ ਚੁੱਕੀਆਂ ਜਾਣ (ਲਗਭਗ 05/11)',False),
('EN: Harvest on 10/24 – no irrigation in the last 10 days before harvest, so the field is dry for the harvest equipment.',False),
('ES: Cosecha el 10/24 – sin riego en los últimos 10 días antes de la cosecha, para que el campo esté seco para la maquinaria.',False),
('PA: ਵਾਢੀ ਮਿਤੀ 10/24 – ਆਖਰੀ 10 ਦਿਨ ਵਾਢੀ ਤੋਂ ਪਹਿਲਾਂ ਪਾਣੀ ਨਹੀਂ, ਤਾਂ ਜੋ ਮਸ਼ੀਨਾਂ ਲਈ ਖੇਤ ਸੁੱਕਾ ਰਹੇ।',False),
('EN: The soil needs 7.1 in, more than your 3.6-in standard irrigation – apply more if you can (a longer set); otherwise the next irrigation comes sooner.',False),
('ES: El suelo necesita 7.1 pulg, más que su riego normal de 3.6 pulg – aplique más si puede (un riego más largo); si no, el próximo riego llega antes.',False),
('PA: ਮਿੱਟੀ ਨੂੰ 7.1 ਇੰਚ ਚਾਹੀਦਾ ਹੈ, ਤੁਹਾਡੇ ਆਮ ਪਾਣੀ 3.6 ਇੰਚ ਤੋਂ ਵੱਧ – ਹੋ ਸਕੇ ਤਾਂ ਵੱਧ ਪਾਣੀ ਲਾਓ (ਲੰਮਾ ਸਮਾਂ); ਨਹੀਂ ਤਾਂ ਅਗਲਾ ਪਾਣੀ ਜਲਦੀ ਆਵੇਗਾ।',False),
('Terms kept in English on purpose: ETo, ETc, ETc act, Kc, Ks, MAD, TAW, RAW, OK, gpm, cfs, the tab names, and the word skip (typed on the Cuttings tab). Dates are month/day/year in every language.',False),
('Punjabi is written in Gurmukhi. Glossary used: ਸਿੰਚਾਈ / ਪਾਣੀ ਲਾਓ (irrigation / irrigate), ਖੇਤ (field), ਮਿੱਟੀ (soil), ਮੀਂਹ (rain), ਫ਼ਸਲ (crop), ਵਾਢੀ (harvest), ਕਟਾਈ (cutting), ਬਿਜਾਈ (planting), ਫੁਟਾਰਾ (green-up), ਰੌਣੀ (pre-irrigation), ਗੱਠਾਂ (bales), ਅਲਫਾਲਫਾ (ਲੂਸਣ), ਮੱਕੀ, ਚਰ੍ਹੀ.',False),
('Questions about a term? Note it in the yellow column; one consistent word across all tabs matters more than the perfect word.',False)]
ws.column_dimensions['A'].width=120
for i,(t,b) in enumerate(L,1):
    c=ws.cell(i,1,t); c.font=Font(name=F,size=14 if i==1 else 11,bold=b); c.alignment=Alignment(wrap_text=True,vertical='top')
# --- phrases
loc={}
for f,tag in (('tree','Tree & vine'),('veg','Vegetable & field'),('silage','Silage'),('winter','Winter forage'),('alfalfa','Alfalfa')):
    for k,w in json.load(open(f'ph_{f}.json')).items():
        d=loc.setdefault(k,{'where':w,'wb':[]}); d['wb'].append(tag)
def piece(t): return 'piece' if (t[:1] in ' ;,.)–-' or t[-1:] in ' (:' or (t[:1].islower() and not t.startswith(('gpm','cfs')))) else ''
order=sorted(loc, key=lambda k:(loc[k]['where'].split('!')[0], loc[k]['where'], k.lower()))
rows=[]
for i,k in enumerate(order,1):
    es,pa=TR.get(k,('',''))
    rows.append((i, loc[k]['where'], ', '.join(loc[k]['wb']), piece(k), 'new' if k not in OLDPH else '', k, es, pa, None, None))
ws=wb.create_sheet('Phrases')
sheet(ws,['#','Where it appears','Workbooks','Piece?','New','English','Español','ਪੰਜਾਬੀ','Spanish reviewer – corrections / notes','Punjabi reviewer – corrections / notes'],[6,30,22,8,7,55,55,55,35,35],rows,note_cols=(9,10))
# --- questions
ws=wb.create_sheet('Questions tab')
rows=[(k,'new' if k in NEWQ else '')+tuple(v) + (None,None) for k,v in texts.T.items()]
sheet(ws,['Key','New','English','Español','ਪੰਜਾਬੀ','Spanish reviewer – notes','Punjabi reviewer – notes'],[12,7,55,55,55,35,35],rows,note_cols=(6,7))
# --- lists
ws=wb.create_sheet('Lists'); rows=[]
for k,v in texts.SOIL.items(): rows.append(('Soil', k, v[0], v[1], v[2], v[3], v[4], None, None))
for k,v in texts.SYS.items(): rows.append(('Irrigation system', k, v[0], v[1], v[2], v[3], v[4], None, None))
for k,v in texts.CROP.items(): rows.append(('Crop', k, v[0], v[1], '', '', '', None, None))
for d in texts.START: rows.append(('Is the soil full?', d['text'][0], d['text'][1], d['text'][2], '', '', '', None, None))
for d in texts.LAST: rows.append(('Last irrigation before a cutting (alfalfa)', d['text'][0], d['text'][1], d['text'][2], '', '', '', None, None))
for d in texts.AGE: rows.append(('Age of the block (tree & vine)', d['text'][0], d['text'][1], d['text'][2], '', '', '', None, None))
for d in texts.AMT: rows.append(('Water to put on each time (tree & vine)', d['text'][0], d['text'][1], d['text'][2], '', '', '', None, None))
sheet(ws,['List','English','Español','ਪੰਜਾਬੀ','Description – English','Description – Español','Description – ਪੰਜਾਬੀ','Spanish reviewer – notes','Punjabi reviewer – notes'],[22,34,34,34,45,45,45,30,30],rows,note_cols=(8,9))
# --- guide
ws=wb.create_sheet('Guide'); rows=[]; seen=set()
GALL={'alf':guide.GUIDE(True),'tree':guide.GUIDE(False,'tree'),'ann':guide.GUIDE(False)}
for fam in ('alf','tree','ann'):
    for kind,(en,es,pa) in GALL[fam]:
        if kind=='gap' or en in seen: continue
        where=[n for n,f in (('Alfalfa','alf'),('Tree & vine','tree'),('Veg/field, silage, winter forage','ann')) if en in [x[1][0] for x in GALL[f]]]
        seen.add(en); rows.append(('All' if len(where)==3 else ', '.join(where), kind, en, es, pa, None, None))
sheet(ws,['Workbooks','Kind','English','Español','ਪੰਜਾਬੀ','Spanish reviewer – notes','Punjabi reviewer – notes'],[18,8,55,55,55,35,35],rows,note_cols=(6,7))
wb.save('out/Translation_review_Checkbooks.xlsx'); print('phrases',len(order))
