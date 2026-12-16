"""Aplica cambios de turno a un PDF 'Consulta Calendario' de Inditex (año del PDF) y recalcula las horas del mes y del año.
  python cambios_inditex.py entrada.pdf salida.pdf cambios.json
cambios.json: {"2026-11-30": ["00:00-08:00", "23:00-07:00"], "2026-12-01": [], ...}   ([] = libre)"""
import sys, re, io, json, datetime as dt, collections, pdfplumber
from pypdf import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
RECONTAR = '--recontar' in sys.argv
if RECONTAR: sys.argv.remove('--recontar')   # horas de cada mes = suma de todas sus franjas (no la diferencia sobre la cabecera)
AMARILLO = '--amarillo' in sys.argv
if AMARILLO: sys.argv.remove('--amarillo')   # marca en amarillo lo que se incorpora (falta en el PDF) y lista lo quitado
IN, OUT, CJ = sys.argv[1:4]
MES = ['ENERO','FEBRERO','MARZO','ABRIL','MAYO','JUNIO','JULIO','AGOSTO','SEPTIEMBRE','OCTUBRE','NOVIEMBRE','DICIEMBRE']
pg = pdfplumber.open(IN).pages[0]; H = float(pg.height)
words = pg.extract_words(extra_attrs=['size', 'non_stroking_color'])
Y = int(next(w['text'] for w in words if re.fullmatch(r'20\d\d', w['text'])))
def mes_de(t):
    t = t.upper()
    if t not in MES and len(t) % 2 == 0 and t[::2] == t[1::2]: t = t[::2]
    return t
heads = [w for w in words if mes_de(w['text']) in MES and w['size'] > 8]
LINE0, LH = 5.24, 6.75      # primera franja de horario: 5,24 pt por debajo del número; cada franja 6,75 pt
cell = {}                   # fecha -> (x0, ancho, palabra del número)
hdr = {}                    # mes -> palabra con las horas del mes
for h in heads:
    m = MES.index(mes_de(h['text'])) + 1
    xc_h = h['x0'] + 20; bx0, bx1 = (36, 210) if xc_h < 210 else ((210, 385) if xc_h < 385 else (385, 570))
    colw = 24.9 if bx0 == 385 else 24.79
    hw = [w for w in words if abs(w['top'] - h['top']) < 3 and w['x0'] > h['x1'] and w['x0'] < h['x1'] + 40 and re.fullmatch(r'[\d.]+', w['text'])]
    if hw: hdr[m] = hw[0]
    by0 = h['top'] + 30; by1 = by0 + 140
    days = [w for w in words if bx0 <= w['x0'] <= bx1 and by0 <= w['top'] <= by1 and w['text'].isdigit() and 6 < w['size'] < 7]
    rows = sorted({round(w['top']) for w in days})
    for w in days:
        n = int(w['text']); ri = rows.index(round(w['top']))
        if (ri == 0 and n > 20) or (ri >= 4 and n < 15): continue
        try: d = dt.date(Y, m, n)
        except ValueError: continue
        xc = (w['x0'] + w['x1']) / 2
        cell[d] = (xc - colw / 2, colw, w)
def turnos(d):
    x0, cw, w = cell[d]; t = [v for v in words if x0 - 1 <= v['x0'] and v['x1'] <= x0 + cw + 1 and w['top'] + 4 <= v['top'] <= w['top'] + 20 and re.fullmatch(r'\d\d:\d\d', v['text'])]
    lines = collections.defaultdict(list)
    for v in t: lines[round(v['top'])].append(v)
    return [f"{sorted(l, key=lambda v: v['x0'])[0]['text']}-{sorted(l, key=lambda v: v['x0'])[-1]['text']}" for k, l in sorted(lines.items())]
def horas(s):
    a, b = s.split('-'); ha = int(a[:2]) * 60 + int(a[3:]); hb = int(b[:2]) * 60 + int(b[3:])
    dur = ((hb - ha) % 1440 or 1440)
    if dur == 495: dur = 480      # 06:45-15:00 / 07:45-16:00: los 15 min de descanso no cuentan (8 h, como Inditex)
    return dur / 60
ANT = {d: turnos(d) for d in cell}
CAM = {dt.date.fromisoformat(k): v for k, v in json.load(open(CJ)).items()}
def clave(x):
    a, b = x.split('-'); ha = int(a[:2])
    return ('M', int(b[:2]) in (15, 16)) if 5 <= ha <= 9 else x      # 06:45-15:00, 07:00-15:00, 07:45-16:00, 08:00-16:00 = mañana
def igual(a, b): return len(a) == len(b) and all(clave(x) == clave(y) for x, y in zip(a, b))
YA = sorted(d for d, l in CAM.items() if igual(ANT[d], l))       # el PDF ya tiene el turno solicitado
if AMARILLO: CAM = {d: l for d, l in CAM.items() if d not in YA}
NUE = {d: CAM.get(d, ANT[d]) for d in cell}
def tot_mes(T, m): return sum(horas(s) for d, l in T.items() if d.month == m for s in l)
fmt = lambda x: (f'{x:.2f}'.rstrip('0').rstrip('.'))
buf = io.BytesIO(); c = canvas.Canvas(buf, pagesize=(float(pg.width), H))
for d, l in sorted(CAM.items()):
    x0, cw, w = cell[d]; top = w['top'] + LINE0
    c.setFillColorRGB(1, 1, 1); c.rect(x0 - 0.15, H - top - 2 * LH - 0.4, cw + 0.3, 2 * LH + 0.4, stroke=0, fill=1)
    for i, s in enumerate(l):
        t = top + i * LH
        if AMARILLO: c.setFillColorRGB(1, 0.92, 0.23)
        else: c.setFillColorRGB(0.89804, 0.94118, 0.95294)
        c.rect(x0, H - t - LH, cw, LH, stroke=0, fill=1)
        c.setFillColorRGB(0, 0, 0); c.setFont('Helvetica', 3.45)
        c.drawCentredString(x0 + cw / 2, H - t - 2.29 - 2.75, s.replace('-', ' - '))
    if AMARILLO and not l and ANT[d]:      # turno quitado: recuadro amarillo discontinuo
        c.setStrokeColorRGB(0.95, 0.75, 0.0); c.setLineWidth(0.8); c.setDash(1.5, 1)
        c.rect(x0 + 0.6, H - top - LH * len(ANT[d]) + 0.4, cw - 1.2, LH * len(ANT[d]) - 0.8, stroke=1, fill=0); c.setDash()
if AMARILLO:   # leyenda abajo a la izquierda
    y = H - 822; c.setFont('Helvetica', 7)
    c.setFillColorRGB(1, 0.92, 0.23); c.rect(40, y, 16, 7, stroke=0, fill=1)
    c.setFillColorRGB(0.25, 0.25, 0.25); c.drawString(60, y + 1.2, 'Turno incorporado: cambio solicitado que falta en el calendario actual')
    c.setStrokeColorRGB(0.95, 0.75, 0.0); c.setLineWidth(0.8); c.setDash(1.5, 1); c.rect(40, y - 11, 16, 7, stroke=1, fill=0); c.setDash()
    c.drawString(60, y - 9.8, 'Turno planificado que se quita por el cambio (queda libre)')
# horas del mes y del año
def texto(wd, txt, size):
    col = wd['non_stroking_color']; col = col if isinstance(col, (list, tuple)) and len(col) == 3 else (0.4, 0.4, 0.4)
    c.setFillColorRGB(1, 1, 1); c.rect(wd['x0'] - 0.5, H - wd['bottom'] - 0.5, wd['x1'] - wd['x0'] + 8, wd['bottom'] - wd['top'] + 1, stroke=0, fill=1)
    c.setFillColorRGB(*col); c.setFont('Helvetica', size); c.drawString(wd['x0'], H - wd['bottom'] + size * 0.21, txt)
# las horas de Inditex no salen de sumar las franjas (descuentan pausas/festivos), así que se aplica solo la diferencia de los días cambiados
num = lambda wd: float(wd['text'])
delta = {m: sum(horas(x) for d in CAM if d.month == m for x in NUE[d]) - sum(horas(x) for d in CAM if d.month == m for x in ANT[d]) for m in range(1, 13)}
NUEVO = {m: num(hdr[m]) + delta[m] for m in hdr}
if RECONTAR:
    NUEVO = {m: tot_mes(NUE, m) for m in hdr}
    for m in hdr:
        if fmt(NUEVO[m]) != hdr[m]['text']: texto(hdr[m], fmt(NUEVO[m]), hdr[m]['size'])
else:
    for m in {d.month for d in CAM}:
        if delta[m]: texto(hdr[m], fmt(NUEVO[m]), hdr[m]['size'])
ia = [i for i, w in enumerate(words) if w['text'] == 'Anuales:'][0]; wa = words[ia + 1]
anual = sum(NUEVO.values()) if RECONTAR else num(wa) + sum(delta.values())
if fmt(anual) != wa['text']: texto(wa, fmt(anual), wa['size'])
c.showPage(); c.save(); buf.seek(0)
base = PdfReader(IN); ov = PdfReader(buf); out = PdfWriter(); p = base.pages[0]; p.merge_page(ov.pages[0]); out.add_page(p)
with open(OUT, 'wb') as f: out.write(f)
print('ya estaban en el PDF:', [str(d) for d in YA])
for d in sorted(CAM): print(d, d.strftime('%a'), ANT[d], '->', CAM[d])
print('horas anuales:', wa['text'], '->', fmt(anual)); print({MES[m-1]: (hdr[m]['text'], fmt(NUEVO[m]), delta[m]) for m in sorted({d.month for d in CAM})})
