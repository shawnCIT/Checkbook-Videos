import sys, os, re, zipfile, html
SRC = sys.argv[1]
RX = [
 (r"the roots start at 6 in at planting and deepen to the maximum( \([^)]*\))? by full cover\.", r"the roots stay at 6 in through the initial stage and deepen to the maximum\1 by full cover."),
 (r"The root zone deepens in a straight line from the initial root depth at planting \(6 in\) to the maximum at full cover( \([^)]*\))? – a linear-in-time approach, one of those described for FAO-56; FAO-56 \(2025\) gives no fixed rule for root growth\.",
  r"The root zone stays at the initial root depth (6 in) through the initial stage, then deepens in a straight line to the maximum at full cover\1 – the FAO-56 approach of root growth in proportion to the crop coefficient (Kc rises in a straight line over the development stage, so the roots do too). FAO-56 also describes growth in proportion to time; measured rooting depth increases close to linearly for many crops (UC cool-season vegetables, Hartz, Cahn & Smith; wheat), with a slow start for maize and soybean (Wright & Archontoulis 2018)."),
 (r"from planting to full cover and stays the same from then to harvest", "from the end of the initial stage to full cover and stays the same from then to harvest"),
 (r"Annual: an initial stage, and the roots grow from the initial depth to the maximum at full cover\.", "Annual: an initial stage (the roots stay at the initial depth), then the roots grow to the maximum at full cover."),
 (r"Root depth at planting \(typically 6 in\)\.$", "Root depth at planting (typically 6 in); it stays there through the initial stage."),
 (r"the root zone deepens from the initial root depth at planting to the maximum at full cover\.", "the root zone stays at the initial root depth through the initial stage, then deepens to the maximum at full cover."),
 (r"Root zone: linear from planting to full cover;", "Root zone: initial depth through the initial stage, then linear to full cover (FAO-56, in proportion to Kc);"),
]
H = [0] * len(RX)
def fix(t):
    for i, (o, n) in enumerate(RX):
        t2, k = re.subn(o, n, t)
        if k: H[i] += k; t = t2
    return t
z = zipfile.ZipFile(SRC); tmp = SRC + '.tmp'
with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zo:
    for it in z.infolist():
        b = z.read(it.filename)
        if it.filename.startswith('xl/worksheets/sheet') or it.filename == 'xl/sharedStrings.xml':
            b = re.sub(r'(<t(?: [^>]*)?>)([^<]*)(</t>)', lambda m: m.group(1) + html.escape(fix(html.unescape(m.group(2))), quote=False) + m.group(3), b.decode('utf8')).encode('utf8')
        zo.writestr(it, b)
os.replace(tmp, SRC); print(os.path.basename(SRC)[10:45], H)
