"""Rehace las hojas de cuentas a partir de lo que pone CALENDARIO (sin tocar ninguna tarea) y añade el mapa solo del PC.
  python cuentas_tareas.py ENTRADA.xlsx SALIDA.xlsx
Cuenta igual que antes: días con cada tarea (los días que la persona trabaja en ese ciclo; si la tarea lleva sufijo de día,
solo esos días). Horas PC de la tarde: 5 h los días que Juanma lleva el PC de la mañana y 8 h el resto.
Hojas: Anual por persona, Cuentas turnos, Rotación mañana-noche, Rotación mañana-tarde (como antes), Cuentas por ciclos,
Cuentas por mes y MAPA PRODUCT CARE (copia del MAPA DE CICLOS solo con el product care).
"""
import sys, os, collections, copy
SRC, OUT = sys.argv[1], sys.argv[2]
HERE = os.path.dirname(os.path.abspath(__file__))
_m = open(os.path.join(HERE, 'mapa_y_repeticiones.py'), encoding='utf-8').read()
_m = _m[:_m.index('# ---------- 2. MAPA DE CICLOS')]
exec(compile(_m, 'mapa_y_repeticiones.py', 'exec'))
from openpyxl.utils import get_column_letter

# ---------- cuentas en días
cnt_g = collections.defaultdict(collections.Counter)      # (turno, persona) -> tarea -> días
cic_g = collections.defaultdict(collections.Counter)      # (turno, persona) -> tarea -> ciclos
mes_a = collections.defaultdict(collections.Counter)      # (persona, mes) -> tarea -> días
jpc = collections.defaultdict(set)                         # semana -> días con PC de Juanma
UNIDAD = []                                               # (w, G, p, ci, tarea, días)
for x in CELDAS:
    trab = dias_trab(x['w'], x['G'], x['p'], x['ci'])
    for t, ds in partes(x['txt']):
        d = (ds & trab) if ds else trab
        UNIDAD.append((x['w'], x['G'], x['p'], x['ci'], t, d))
        if t == 'PRODUCT CARE' and x['p'] == 'JUANMA': jpc[x['w']] |= d
pc_horas = collections.Counter()
for w, G, p, ci, t, d in UNIDAD:
    cnt_g[(G, p)][t] += len(d); cic_g[(G, p)][t] += 1
    for k in d: mes_a[(p, (SEM[w][1] + dt.timedelta(k)).month)][t] += 1
    if G == 'TARDE' and t == 'PRODUCT CARE': pc_horas[p] += sum(5 if k in jpc[w] else 8 for k in d)
cnt_a = collections.defaultdict(collections.Counter)
for (G, p), c in cnt_g.items(): cnt_a[p].update(c)

# ---------- mismas hojas que el generador (código de rotacion_tareas.py)
_r = open(os.path.join(HERE, 'rotacion_tareas.py'), encoding='utf-8').read()
_r = _r[_r.index('# ---------- hojas de cuentas'):_r.index("ws = wb.create_sheet('Criterios')")]
_r = _r.replace("'Anual por persona', 'Criterios')", "'Anual por persona')")
exec(compile(_r, 'rotacion_tareas.py (cuentas)', 'exec'))

# ---------- más cuentas: ciclos con cada tarea
ORD = ['ESTHER', 'CHEMA', 'BEA', 'DIEGO ARMANDO', 'JUANMA', 'DAVID P', 'ARMANDO', 'JUANMA V', 'RUBEN S', 'LORENA',
       'MICHEL', 'ALFREDO', 'IRENE', 'DENIA', 'SOFIA']
for n in ('Cuentas por ciclos', 'Cuentas por mes', 'MAPA PRODUCT CARE'):
    if n in wb.sheetnames: del wb[n]
ws = wb.create_sheet('Cuentas por ciclos'); ancho(ws); r = 1
ws.cell(r, 1, 'Ciclos con cada tarea (un ciclo = lunes a miércoles o jueves y viernes; mismo recuento que el MAPA DE CICLOS)').font = Font(bold=True, size=15); r += 2
cic_a = collections.defaultdict(collections.Counter)
for (G, p), c in cic_g.items(): cic_a[p].update(c)
r = tabla(ws, r, 'Total anual', [(nice(p), cic_a[p]) for p in ORD if p in cic_a])
for G in ('MAÑANA', 'TARDE', 'NOCHE'):
    gente = sorted({p for (g, p) in cic_g if g == G}, key=lambda p: -sum(cic_g[(G, p)].values()))
    r = tabla(ws, r, G.capitalize(), [(nice(p), cic_g[(G, p)]) for p in gente])

MESES_N = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic']
ws = wb.create_sheet('Cuentas por mes'); ws.column_dimensions['A'].width = 22; r = 1
ws.cell(r, 1, 'Días con cada tarea, mes a mes (todas las semanas, cualquier turno)').font = Font(bold=True, size=15); r += 2
for t in COLS:
    ws.cell(r, 1, t.capitalize() if t != 'PRODUCT CARE' else 'Product care').font = TIT; r += 1
    for i, h in enumerate(['Operario'] + MESES_N + ['Total'], 1):
        c = ws.cell(r, i, h); c.fill = HDR; c.font = HF; c.alignment = Alignment(horizontal='center'); c.border = BOX
    for p in ORD:
        r += 1; ws.cell(r, 1, nice(p)).border = BOX
        for m in range(1, 13):
            c = ws.cell(r, 1 + m, mes_a[(p, m)][t] or None); c.border = BOX; c.alignment = Alignment(horizontal='center')
        c = ws.cell(r, 14, f'=SUM(B{r}:M{r})'); c.border = BOX; c.font = Font(bold=True); c.alignment = Alignment(horizontal='center')
    r += 3
for i in range(2, 15): ws.column_dimensions[get_column_letter(i)].width = 7

# ---------- mapa solo del product care (copia del MAPA DE CICLOS)
src = wb['MAPA DE CICLOS']
pcm = wb.copy_worksheet(src); pcm.title = 'MAPA PRODUCT CARE'
wb.move_sheet(pcm, offset=wb.sheetnames.index('MAPA DE CICLOS') + 1 - wb.sheetnames.index('MAPA PRODUCT CARE'))
filas_p = {pcm.cell(r, 1).value: r for r in range(3, 18) if pcm.cell(r, 1).value}
quitadas = 0
for r in filas_p.values():
    for c in range(2, pcm.max_column + 1):
        v = pcm.cell(r, c).value
        if isinstance(v, str) and not v.startswith('=') and 'PRODUCT CARE' not in v.upper():
            pcm.cell(r, c).value = None; quitadas += 1
pcm.cell(1, 1).value = 'Solo product care'
print('mapa PC: casillas sin PC vaciadas', quitadas, '(se deja el color del turno de esa semana)')

wb.save(OUT)
print('ok', OUT)
for p in ORD:
    c = cnt_a[p]; print(f'{nice(p):18} ' + ' '.join(f'{t[:8]} {c[t]:3d}' for t in COLS) + f' | total {sum(c.values())}')
