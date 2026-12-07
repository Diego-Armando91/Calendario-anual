"""Pasa el calendario transcrito de la foto (data/calendario_2027_diego_foto.txt) a un Excel 'Propuesta anual' para
calendario_persona.py, y comprueba las horas de cada mes con las que pone la foto.
  python foto_a_excel.py ../data/calendario_2027_diego_foto.txt ../data/CALENDARIO2027V1.3_1_PA.xlsx ../data/Diego_2027_foto_PA.xlsx"""
import sys, re, datetime as dt, openpyxl
from openpyxl.styles import PatternFill
TXT, BASE, OUT = sys.argv[1:4]; Y = 2027; s = dt.date(Y, 1, 1)
cod = {}
for line in open(TXT, encoding='utf-8'):
    line = line.split('#')[0].strip()
    if not line: continue
    m, rest = line.split(':', 1); m = int(m)
    for part in rest.split('|'):
        c, days = part.split(None, 1)
        for rg in days.replace(' ', '').split(','):
            a, b = (rg.split('-') + [rg])[:2]
            for d in range(int(a), int(b) + 1): cod[dt.date(Y, m, d)] = c
H = {'M': 8, 'MS': 8, 'MD': 8, 'MC': 6, 'N': 8, 'D0': 7}
FOTO = {1: 136, 2: 143, 3: 136, 4: 136, 5: 111, 6: 102, 7: 151, 8: 174, 9: 136, 10: 149, 11: 152, 12: 136}
tot = 0
for m in range(1, 13):
    h = sum(H.get(c, 0) for d, c in cod.items() if d.month == m); tot += h
    print(m, h, 'foto', FOTO[m], 'OK' if h == FOTO[m] else '<<< NO CUADRA')
print('anual', tot, '(foto: 1662)')
wb = openpyxl.load_workbook(BASE); ws = wb['Propuesta anual']
row = [r for r in range(1, 40) if str(ws.cell(r, 1).value).strip().upper() == 'DIEGO ARMANDO'][0]
RED = PatternFill('solid', fgColor='FFFF0000'); NOF = PatternFill(fill_type=None)
for i in range(365):
    d = s + dt.timedelta(i); c = cod.get(d, ''); cell = ws.cell(row, 4 + i); cell.fill = NOF
    if c == 'F': cell.value = None; cell.fill = RED
    elif c == 'V': cell.value = 'V'
    elif c == 'D0': cell.value = 'N'                      # noche de 00:00 a 07:00 = domingo noche / noche especial (7 h)
    elif c == 'N': cell.value = {4: 'NV', 5: 'NS'}.get(d.weekday(), 'N')
    else: cell.value = c or None
wb.save(OUT); print('ok', OUT)
