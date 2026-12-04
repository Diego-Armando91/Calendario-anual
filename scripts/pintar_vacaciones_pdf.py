"""Pinta vacaciones (de lunes a viernes) en un PDF 'Consulta Calendario' de Inditex, con el mismo estilo que usa Inditex:
celda entera en verde y el número del día en gris claro encima.
  python pintar_vacaciones_pdf.py entrada.pdf salida.pdf 2027-03-29:2027-04-02 2027-05-24:2027-05-28 ..."""
import sys, re, io, datetime as dt, pdfplumber
from pypdf import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
IN, OUT = sys.argv[1], sys.argv[2]; Y = 2027
DIAS = set()
for rg in sys.argv[3:]:
    a, b = (dt.date.fromisoformat(x) for x in rg.split(':'))
    d = a
    while d <= b:
        if d.weekday() < 5: DIAS.add(d)
        d += dt.timedelta(1)
MES = ['ENERO','FEBRERO','MARZO','ABRIL','MAYO','JUNIO','JULIO','AGOSTO','SEPTIEMBRE','OCTUBRE','NOVIEMBRE','DICIEMBRE']
pdf = pdfplumber.open(IN); pg = pdf.pages[0]; H = float(pg.height)
words = pg.extract_words(extra_attrs=['size'])
heads = []
for w in words:
    t = re.sub(r'(.)\1', r'\1', w['text'].upper()) if len(w['text']) % 2 == 0 else w['text'].upper()   # el título sale duplicado (EENNEERROO)
    if t in MES and w['size'] > 8: heads.append((MES.index(t) + 1, w))
COLW, TOPOFF, HCELL = 24.79, 3.01, 15.75
pos = {}
for m, h in heads:
    xc_h = h['x0'] + 20; bx0, bx1 = (36, 210) if xc_h < 210 else ((210, 385) if xc_h < 385 else (385, 570)); by0 = h['top'] + 30; by1 = by0 + 140
    days = [w for w in words if bx0 <= w['x0'] <= bx1 and by0 <= w['top'] <= by1 and w['text'].isdigit() and 6 < w['size'] < 7]
    rows = sorted({round(w['top']) for w in days})
    for w in days:
        n = int(w['text']); ri = rows.index(round(w['top']))
        if (ri == 0 and n > 20) or (ri >= 4 and n < 15): continue
        try: d = dt.date(Y, m, n)
        except ValueError: continue
        col = round((w['x0'] - bx0) / COLW - 0.3)
        pos[d] = (bx0 + col * COLW, w)
falta = [d for d in DIAS if d not in pos]; assert not falta, falta
buf = io.BytesIO(); c = canvas.Canvas(buf, pagesize=(float(pg.width), H))
for d in sorted(DIAS):
    x0, w = pos[d]; top = w['top'] - TOPOFF
    c.setFillColorRGB(0.57, 0.82, 0.31); c.setStrokeColorRGB(0.57, 0.82, 0.31)
    c.rect(x0, H - top - HCELL, COLW, HCELL, stroke=0, fill=1)
    c.setFillColorRGB(0.92157, 0.92549, 0.93333); c.setFont('Helvetica', w['size'])
    c.drawCentredString((w['x0'] + w['x1']) / 2, H - w['bottom'] + 1.2, w['text'])
c.save(); buf.seek(0)
base = PdfReader(IN); ov = PdfReader(buf); out = PdfWriter()
p = base.pages[0]; p.merge_page(ov.pages[0]); out.add_page(p)
for q in base.pages[1:]: out.add_page(q)
with open(OUT, 'wb') as f: out.write(f)
print('ok', OUT, len(DIAS), 'días pintados')
