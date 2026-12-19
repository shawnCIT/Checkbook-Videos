from PIL import ImageFont
import openpyxl, warnings; warnings.filterwarnings('ignore')
F = {}
def font(b, pt):
    k = (b, pt)
    if k not in F: F[k] = ImageFont.truetype('/usr/share/fonts/truetype/liberation/LiberationSans-%s.ttf' % ('Bold' if b else 'Regular'), round(pt * 96 / 72))
    return F[k]
def colpx(w): return int(w * 7 + 5)
def lines(text, b, pt, px):
    f = font(b, pt); n = 0
    for para in str(text).split('\n'):
        words = para.split(' '); cur = ''; n += 1
        for w in words:
            t = (cur + ' ' + w) if cur else w
            if f.getlength(t) <= px or not cur: cur = t
            else: n += 1; cur = w
    return n
