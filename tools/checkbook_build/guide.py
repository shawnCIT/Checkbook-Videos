# -*- coding: utf-8 -*-
"""Farmer guides (Spanish and Punjabi tabs). Each item: (kind, (English, Spanish, Punjabi)).
kind: title, head, body, key (bold line), gap. Drafts for review by native speakers."""
TAB_NAMES = ['Instructions', 'Instrucciones', 'ਹਦਾਇਤਾਂ']


def GUIDE(alf, fam=None):
    tree = fam == 'tree'
    G = []
    def a(kind, en='', es='', pa=''): G.append((kind, (en, es, pa)))
    a('title', 'Irrigation Checkbook – guide for the farmer',
      'Libreta de Riego – guía para el agricultor',
      'ਸਿੰਚਾਈ ਹਿਸਾਬ ਕਿਤਾਬ – ਕਿਸਾਨ ਲਈ ਹਦਾਇਤਾਂ')
    a('gap')
    a('body', 'This workbook keeps a daily water balance for each field and tells you when to irrigate and how much water to apply.',
      'Este libro lleva un balance diario de agua para cada campo y le dice cuándo regar y cuánta agua aplicar.',
      'ਇਹ ਫਾਈਲ ਹਰ ਖੇਤ ਦੇ ਪਾਣੀ ਦਾ ਰੋਜ਼ਾਨਾ ਹਿਸਾਬ ਰੱਖਦੀ ਹੈ ਅਤੇ ਦੱਸਦੀ ਹੈ ਕਿ ਪਾਣੀ ਕਦੋਂ ਲਾਉਣਾ ਹੈ ਅਤੇ ਕਿੰਨਾ ਲਾਉਣਾ ਹੈ।')
    a('body', 'Type only in the yellow cells. Write all dates as month/day/year, for example 4/15/2026 = April 15, 2026.',
      'Escriba solo en las celdas amarillas. Escriba todas las fechas como mes/día/año; por ejemplo, 4/15/2026 = 15 de abril de 2026.',
      'ਸਿਰਫ਼ ਪੀਲੇ ਖਾਨਿਆਂ ਵਿੱਚ ਲਿਖੋ। ਸਾਰੀਆਂ ਤਾਰੀਖ਼ਾਂ ਮਹੀਨਾ/ਦਿਨ/ਸਾਲ ਵਿੱਚ ਲਿਖੋ, ਜਿਵੇਂ 4/15/2026 = 15 ਅਪ੍ਰੈਲ 2026।')
    a('body', 'The language is chosen at the top of the Questions tab. The tab names stay in English, so the table below gives their meaning.',
      'El idioma se escoge arriba en la pestaña Questions. Los nombres de las pestañas quedan en inglés; la tabla de abajo dice qué significan.',
      'ਭਾਸ਼ਾ Questions ਟੈਬ ਦੇ ਉੱਪਰ ਚੁਣੀ ਜਾਂਦੀ ਹੈ। ਟੈਬਾਂ ਦੇ ਨਾਂ ਅੰਗਰੇਜ਼ੀ ਵਿੱਚ ਰਹਿੰਦੇ ਹਨ; ਹੇਠਾਂ ਵਾਲੀ ਸੂਚੀ ਉਨ੍ਹਾਂ ਦੇ ਅਰਥ ਦੱਸਦੀ ਹੈ।')
    a('gap')
    a('head', 'Once at the start of the season', 'Una vez al inicio de la temporada', 'ਸੀਜ਼ਨ ਦੇ ਸ਼ੁਰੂ ਵਿੱਚ ਇੱਕ ਵਾਰ')
    a('body', '1. Questions tab: choose your language, type the season start date, then answer the questions for each field (one column per field). Each field\'s Check must say OK.',
      '1. Pestaña Questions: escoja su idioma, escriba la fecha de inicio de la temporada y conteste las preguntas de cada campo (una columna por campo). La Revisión de cada campo debe decir OK.',
      '1. Questions ਟੈਬ: ਆਪਣੀ ਭਾਸ਼ਾ ਚੁਣੋ, ਸੀਜ਼ਨ ਸ਼ੁਰੂ ਦੀ ਤਾਰੀਖ਼ ਲਿਖੋ, ਫਿਰ ਹਰ ਖੇਤ ਦੇ ਸਵਾਲਾਂ ਦੇ ਜਵਾਬ ਦਿਓ (ਹਰ ਖੇਤ ਲਈ ਇੱਕ ਕਾਲਮ)। ਹਰ ਖੇਤ ਦੀ ਜਾਂਚ ਵਿੱਚ OK ਲਿਖਿਆ ਆਉਣਾ ਚਾਹੀਦਾ ਹੈ।')
    if alf:
        a('body', '2. Cuttings tab: type the planned date of the first spring cutting for each field. The next cuttings are estimated for you.',
          '2. Pestaña Cuttings: escriba la fecha planeada del primer corte de primavera de cada campo. Los siguientes cortes se calculan solos.',
          '2. Cuttings ਟੈਬ: ਹਰ ਖੇਤ ਦੀ ਬਸੰਤ ਦੀ ਪਹਿਲੀ ਕਟਾਈ ਦੀ ਯੋਜਨਾ ਤਾਰੀਖ਼ ਲਿਖੋ। ਅਗਲੀਆਂ ਕਟਾਈਆਂ ਆਪੇ ਅੰਦਾਜ਼ੇ ਨਾਲ ਆਉਂਦੀਆਂ ਹਨ।')
    a('gap')
    a('head', 'Every morning (about 5 minutes)', 'Cada mañana (unos 5 minutos)', 'ਹਰ ਸਵੇਰ (ਲਗਭਗ 5 ਮਿੰਟ)')
    a('body', "1. Weather Log: type yesterday's ETo and rain in inches (from CIMIS, your water district or your own station). Leave a day blank until you have the numbers – never type 0 for a missing day.",
      '1. Weather Log: escriba la ETo y la lluvia de ayer en pulgadas (de CIMIS, de su distrito de agua o de su propia estación). Deje un día en blanco hasta tener los números – nunca escriba 0 para un día que falta.',
      '1. Weather Log: ਕੱਲ੍ਹ ਦਾ ETo ਅਤੇ ਮੀਂਹ ਇੰਚਾਂ ਵਿੱਚ ਲਿਖੋ (CIMIS, ਪਾਣੀ ਜ਼ਿਲ੍ਹੇ ਜਾਂ ਆਪਣੇ ਸਟੇਸ਼ਨ ਤੋਂ)। ਅੰਕ ਮਿਲਣ ਤੱਕ ਦਿਨ ਖਾਲੀ ਛੱਡੋ – ਰਹਿ ਗਏ ਦਿਨ ਲਈ ਕਦੇ 0 ਨਾ ਲਿਖੋ।')
    a('body', '2. Irrigation Log: if you irrigated, add one row – date, field, amount and unit (inches, hours, gallons, acre-inches…).',
      '2. Irrigation Log: si regó, agregue una fila – fecha, campo, cantidad y unidad (pulgadas, horas, galones, acre-pulgadas…).',
      '2. Irrigation Log: ਜੇ ਪਾਣੀ ਲਾਇਆ, ਤਾਂ ਇੱਕ ਲਾਈਨ ਜੋੜੋ – ਤਾਰੀਖ਼, ਖੇਤ, ਮਾਤਰਾ ਅਤੇ ਇਕਾਈ (ਇੰਚ, ਘੰਟੇ, ਗੈਲਨ, ਏਕੜ-ਇੰਚ…)।')
    if alf:
        a('body', '3. Cuttings: when you cut a field, type the date in Cut on. To end the season, type the English word skip in Planned date.',
          '3. Cuttings: cuando corte un campo, escriba la fecha en "Cortado el". Para terminar la temporada, escriba la palabra en inglés skip en "Fecha planeada".',
          '3. Cuttings: ਖੇਤ ਕੱਟਣ ਵੇਲੇ "ਕੱਟਿਆ" ਵਿੱਚ ਤਾਰੀਖ਼ ਲਿਖੋ। ਸੀਜ਼ਨ ਖ਼ਤਮ ਕਰਨ ਲਈ "ਯੋਜਨਾ ਤਾਰੀਖ਼" ਵਿੱਚ ਅੰਗਰੇਜ਼ੀ ਸ਼ਬਦ skip ਲਿਖੋ।')
    elif tree:
        a('body', '3. Observations: record the real leafout date and the end of the season (leaf drop) when you see them.',
          '3. Observations: anote la fecha real de brotación y el fin de la temporada (caída de hojas) cuando los vea.',
          '3. Observations: ਜਦੋਂ ਦੇਖੋ ਤਾਂ ਫੁਟਾਰੇ ਅਤੇ ਸੀਜ਼ਨ ਦੇ ਅੰਤ (ਪੱਤੇ ਝੜਨ) ਦੀ ਅਸਲ ਤਾਰੀਖ਼ ਲਿਖੋ।')
    else:
        a('body', '3. Observations: when you plant or harvest, record the real date.',
          '3. Observations: cuando siembre o coseche, anote la fecha real.',
          '3. Observations: ਬਿਜਾਈ ਜਾਂ ਵਾਢੀ ਵੇਲੇ ਅਸਲ ਤਾਰੀਖ਼ ਲਿਖੋ।')
    a('body', '4. Summary: read the Status of each field and the note beside it.',
      '4. Summary: lea el Estado de cada campo y la nota de al lado.',
      '4. Summary: ਹਰ ਖੇਤ ਦੀ ਹਾਲਤ ਅਤੇ ਨਾਲ ਲਿਖਿਆ ਨੋਟ ਪੜ੍ਹੋ।')
    a('gap')
    a('head', 'What the Status means', 'Qué significa el Estado', 'ਹਾਲਤ ਦਾ ਮਤਲਬ')
    a('key', 'IRRIGATE NOW (red) – the soil has reached your target: irrigate today.',
      'REGAR AHORA (rojo) – el suelo llegó a su meta: riegue hoy.',
      'ਹੁਣੇ ਪਾਣੀ ਲਾਓ (ਲਾਲ) – ਮਿੱਟੀ ਤੁਹਾਡੇ ਟੀਚੇ ਤੱਕ ਪਹੁੰਚ ਗਈ: ਅੱਜ ਪਾਣੀ ਲਾਓ।')
    a('key', 'Irrigate soon (yellow) – plan an irrigation in the next days.',
      'Regar pronto (amarillo) – planee un riego en los próximos días.',
      'ਜਲਦੀ ਪਾਣੀ ਲਾਓ (ਪੀਲਾ) – ਅਗਲੇ ਦਿਨਾਂ ਵਿੱਚ ਪਾਣੀ ਦੀ ਤਿਆਰੀ ਕਰੋ।')
    a('key', 'OK (green) – no irrigation needed today.',
      'OK (verde) – no hace falta regar hoy.',
      'OK (ਹਰਾ) – ਅੱਜ ਪਾਣੀ ਦੀ ਲੋੜ ਨਹੀਂ।')
    if alf:
        a('key', 'HOLD – DRY-DOWN / HOLD – HAY ON FIELD – do not irrigate before or after a cutting.',
          'ESPERAR – SECADO / ESPERAR – HENO EN EL CAMPO – no riegue antes ni después de un corte.',
          'ਰੁਕੋ – ਖੇਤ ਸੁਕਾਉਣਾ / ਰੁਕੋ – ਖੇਤ ਵਿੱਚ ਚਾਰਾ ਪਿਆ ਹੈ – ਕਟਾਈ ਤੋਂ ਪਹਿਲਾਂ ਜਾਂ ਬਾਅਦ ਪਾਣੀ ਨਾ ਲਾਓ।')
        a('key', 'HOLD – CONFIRM CUTTING – type the Cut on date on the Cuttings tab.',
          'ESPERAR – CONFIRMAR CORTE – escriba la fecha en "Cortado el" en la pestaña Cuttings.',
          'ਰੁਕੋ – ਕਟਾਈ ਦੀ ਤਾਰੀਖ਼ ਲਿਖੋ – Cuttings ਟੈਬ ਵਿੱਚ "ਕੱਟਿਆ" ਤਾਰੀਖ਼ ਲਿਖੋ।')
    elif tree:
        a('key', 'END OF SEASON – the season of this block has ended (leaf drop).',
          'FIN DE TEMPORADA – terminó la temporada de este bloque (caída de hojas).',
          'ਸੀਜ਼ਨ ਦਾ ਅੰਤ – ਇਸ ਬਲਾਕ ਦਾ ਸੀਜ਼ਨ ਖ਼ਤਮ ਹੋ ਗਿਆ (ਪੱਤੇ ਝੜਨਾ)।')
    else:
        a('key', 'HARVEST SOON – no irrigation – the last days before harvest are kept dry.',
          'COSECHA CERCA – sin riego – los últimos días antes de la cosecha se dejan secos.',
          'ਵਾਢੀ ਨੇੜੇ – ਪਾਣੀ ਨਾ ਲਾਓ – ਵਾਢੀ ਤੋਂ ਪਹਿਲਾਂ ਆਖਰੀ ਦਿਨ ਖੇਤ ਸੁੱਕਾ ਰੱਖਿਆ ਜਾਂਦਾ ਹੈ।')
    a('key', 'WEATHER DATA MISSING – fill in the missing ETo on the Weather Log.',
      'FALTAN DATOS DEL CLIMA – llene la ETo que falta en Weather Log.',
      'ਮੌਸਮ ਡਾਟਾ ਅਧੂਰਾ – Weather Log ਵਿੱਚ ਰਹਿ ਗਿਆ ETo ਭਰੋ।')
    a('key', 'CHECK FIELD DATA – see the field\'s Check on the Questions tab.',
      'REVISAR DATOS DEL CAMPO – vea la Revisión del campo en la pestaña Questions.',
      'ਖੇਤ ਦੀ ਜਾਣਕਾਰੀ ਜਾਂਚੋ – Questions ਟੈਬ ਵਿੱਚ ਖੇਤ ਦੀ ਜਾਂਚ ਦੇਖੋ।')
    a('body', 'A red cell anywhere means something to fix; the Check column next to it says what.',
      'Una celda roja en cualquier lugar significa algo que corregir; la columna Revisión de al lado dice qué.',
      'ਕਿਤੇ ਵੀ ਲਾਲ ਖਾਨਾ = ਕੁਝ ਠੀਕ ਕਰਨਾ ਹੈ; ਨਾਲ ਵਾਲਾ ਜਾਂਚ ਕਾਲਮ ਦੱਸਦਾ ਹੈ ਕੀ।')
    a('gap')
    a('head', 'The tabs you use', 'Las pestañas que usa', 'ਜੋ ਟੈਬਾਂ ਤੁਸੀਂ ਵਰਤਦੇ ਹੋ')
    tabs = [('Questions', 'Preguntas – preparar la temporada y los campos', 'ਸਵਾਲ – ਸੀਜ਼ਨ ਅਤੇ ਖੇਤ ਤਿਆਰ ਕਰੋ'),
            ('Summary', 'Resumen – qué hacer hoy en cada campo', 'ਸਾਰ – ਅੱਜ ਹਰ ਖੇਤ ਵਿੱਚ ਕੀ ਕਰਨਾ ਹੈ'),
            ('Weather Log', 'Registro del clima – ETo y lluvia diarias', 'ਮੌਸਮ ਰਿਕਾਰਡ – ਰੋਜ਼ਾਨਾ ETo ਅਤੇ ਮੀਂਹ'),
            ('Irrigation Log', 'Registro de riegos – un renglón por riego', 'ਸਿੰਚਾਈ ਰਿਕਾਰਡ – ਹਰ ਪਾਣੀ ਲਈ ਇੱਕ ਲਾਈਨ'),
            ('Observations', 'Observaciones – etapas del cultivo, cambios de meta, sensor', 'ਖੇਤ ਦੇ ਨੋਟ – ਫ਼ਸਲ ਦੀਆਂ ਅਵਸਥਾਵਾਂ, ਟੀਚੇ ਦੇ ਬਦਲਾਅ, ਸੈਂਸਰ')]
    if alf: tabs.append(('Cuttings', 'Cortes – fechas de corte de la alfalfa', 'ਕਟਾਈਆਂ – ਅਲਫਾਲਫਾ ਦੀ ਕਟਾਈ ਦੀਆਂ ਤਾਰੀਖ਼ਾਂ'))
    tabs.append(('Charts', 'Gráficas – la temporada de un campo', 'ਚਾਰਟ – ਇੱਕ ਖੇਤ ਦਾ ਸੀਜ਼ਨ'))
    for en, es, pa in tabs:
        a('key', en, f'{en} = {es}', f'{en} = {pa}')
    a('body', 'The other tabs (Setup, Field Data, Crops, Daily Calc, Water Balance…) are for advisors and stay in English. You do not need to type there.',
      'Las otras pestañas (Setup, Field Data, Crops, Daily Calc, Water Balance…) son para asesores y quedan en inglés. No necesita escribir ahí.',
      'ਬਾਕੀ ਟੈਬਾਂ (Setup, Field Data, Crops, Daily Calc, Water Balance…) ਸਲਾਹਕਾਰਾਂ ਲਈ ਹਨ ਅਤੇ ਅੰਗਰੇਜ਼ੀ ਵਿੱਚ ਰਹਿੰਦੀਆਂ ਹਨ। ਉੱਥੇ ਲਿਖਣ ਦੀ ਲੋੜ ਨਹੀਂ।')
    a('gap')
    a('head', 'Words that stay in English', 'Palabras que quedan en inglés', 'ਸ਼ਬਦ ਜੋ ਅੰਗਰੇਜ਼ੀ ਵਿੱਚ ਰਹਿੰਦੇ ਹਨ')
    a('body', 'ETo = daily water use of a reference grass (from CIMIS). ETc = crop water use. Kc = crop coefficient. MAD = how much of the soil water the crop may use before you irrigate. OK = all good.',
      'ETo = uso diario de agua de un pasto de referencia (de CIMIS). ETc = uso de agua del cultivo. Kc = coeficiente del cultivo. MAD = cuánta agua del suelo puede usar el cultivo antes de regar. OK = todo bien.',
      'ETo = ਘਾਹ ਦੀ ਰੋਜ਼ਾਨਾ ਪਾਣੀ ਵਰਤੋਂ (CIMIS ਤੋਂ)। ETc = ਫ਼ਸਲ ਦੀ ਪਾਣੀ ਵਰਤੋਂ। Kc = ਫ਼ਸਲ ਗੁਣਾਂਕ। MAD = ਪਾਣੀ ਲਾਉਣ ਤੋਂ ਪਹਿਲਾਂ ਫ਼ਸਲ ਮਿੱਟੀ ਦਾ ਕਿੰਨਾ ਪਾਣੀ ਵਰਤ ਸਕਦੀ ਹੈ। OK = ਸਭ ਠੀਕ।')
    if alf:
        a('body', 'skip = type this English word on the Cuttings tab to end the season (no more cuttings).',
          'skip = escriba esta palabra en inglés en la pestaña Cuttings para terminar la temporada (no más cortes).',
          'skip = ਸੀਜ਼ਨ ਖ਼ਤਮ ਕਰਨ ਲਈ (ਹੋਰ ਕਟਾਈ ਨਹੀਂ) Cuttings ਟੈਬ ਵਿੱਚ ਇਹ ਅੰਗਰੇਜ਼ੀ ਸ਼ਬਦ ਲਿਖੋ।')
    a('gap')
    a('body', 'Translations are drafts reviewed by local farm advisors. If a word is unclear, tell your advisor.',
      'Las traducciones fueron revisadas por asesores agrícolas locales. Si una palabra no es clara, avise a su asesor.',
      'ਅਨੁਵਾਦ ਸਥਾਨਕ ਖੇਤੀ ਸਲਾਹਕਾਰਾਂ ਨੇ ਜਾਂਚੇ ਹਨ। ਜੇ ਕੋਈ ਸ਼ਬਦ ਸਮਝ ਨਾ ਆਵੇ ਤਾਂ ਆਪਣੇ ਸਲਾਹਕਾਰ ਨੂੰ ਦੱਸੋ।')
    return G
