"""Lee una persona de la hoja 'XPD' (formato semanal: un bloque de 7 columnas por persona, una fila por semana) y la pone
en un Excel 'Propuesta anual' (copia de BASE) para sacar su calendario con calendario_persona.py.
El XPD no marca vacaciones ni festivos: se toman de BASE en los días que el XPD deja en blanco.
  python xpd_a_excel.py ../data/Calendario_2027_XPD.xlsx ../data/CALENDARIO2027V1.3_1_PA.xlsx ../data/Chema_2027_XPD_PA.xlsx CHEMA"""
import sys, datetime as dt, openpyxl, collections
from openpyxl.styles import PatternFill
XPD, BASE, OUT, QUIEN = sys.argv[1:5]; Y = 2027; s = dt.date(Y, 1, 1); b0 = dt.date(1899, 12, 30)
ws = openpyxl.load_workbook(XPD)['XPD']
c0 = [c for c in range(1, ws.max_column + 1) if str(ws.cell(1, c).value).strip().upper() == QUIEN][0]
X = {}
for r in range(4, ws.max_row + 1):
    a = ws.cell(r, 1).value
    if not isinstance(a, (int, float)): continue
    for k in range(7):
        d = b0 + dt.timedelta(int(a) + k)
        if d.year == Y: X[d] = str(ws.cell(r, c0 + k).value or '').strip().upper()
wb = openpyxl.load_workbook(BASE); pa = wb['Propuesta anual']
row = [r for r in range(1, 40) if str(pa.cell(r, 1).value).strip().upper() == QUIEN][0]
NOF = PatternFill(fill_type=None); conf = []; cnt = collections.Counter(); difs = []
for i in range(365):
    d = s + dt.timedelta(i); c = pa.cell(row, 4 + i); old = str(c.value or '').strip().upper(); x = X.get(d, '')
    if x:
        w = d.weekday()
        v = {'M': {5: 'MS', 6: 'MD'}.get(w, 'M'), 'T': {5: 'TS', 6: 'TD'}.get(w, 'T'), 'N': {4: 'NV', 5: 'NS'}.get(w, 'N'), 'CM': 'C'}.get(x, x)
        if QUIEN == 'JUANMA' and x == 'M' and w < 5: v = 'C'
        if old in ('V', 'A'): conf.append(str(d))
        c.value = v; c.fill = NOF
    else:
        if old not in ('V', 'A'): c.value = None   # libre (vacaciones y acumulación de BASE se mantienen) (los festivos en rojo de BASE se mantienen)
    base_cls = {'MS': 'M', 'MD': 'M', 'TS': 'T', 'TD': 'T', 'NV': 'N', 'NS': 'N', 'C': 'CM'}.get(old, old)
    if (x or '-') != (base_cls if base_cls not in ('V', 'A', '') else '-'): difs.append((d, x or '-', old or '-'))
    cnt[str(c.value or '')] += 1
wb.save(OUT)
print('ok', OUT, dict(cnt), 'vacaciones de BASE que el XPD trabaja:', conf)
print('días distintos de BASE:', len(difs)); [print('  ', d, d.strftime('%a'), 'XPD', a, '· base', b) for d, a, b in difs]
