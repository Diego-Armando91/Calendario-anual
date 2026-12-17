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


# ---------- coberturas: quién cubre cada día las tareas básicas que nadie lleva
# Cada día laborable, en cada turno, tienen que hacerse carga, varios y encajado. Si nadie las lleva ese día, las cubre:
#   encajado -> quien lleva el PC (lo absorbe); si no hay, quien está sin tarea, encajado 2 o RFID;
#   carga / varios -> quien está sin tarea, encajado 2, RFID y, si no queda nadie, el PC.
# En la tarde, la tarea de Juanma central cuenta mientras está (3 h); al irse, la que deja la cubre la tarde igual.
BASICAS = ['CARGA', 'VARIOS', 'ENCAJADO']
LLEVA = collections.defaultdict(lambda: collections.defaultdict(list))   # (w, G, d) -> persona -> [tareas]
for w, G, p, ci, t, d in UNIDAD:
    for k in d: LLEVA[(w, G, k)][p].append(t)
DET = []      # filas del detalle
CUB = collections.defaultdict(collections.Counter)    # persona -> clave -> días
DIAS_ROL = collections.defaultdict(collections.Counter)
def cubrir(w, G, k, faltan, presentes, motivo):
    usados = collections.Counter()
    sin = [p for p in presentes if not LLEVA[(w, G, k)].get(p)]
    def de(t): return [p for p in presentes if t in LLEVA[(w, G, k)].get(p, [])]
    for t in faltan:
        orden = (de('PRODUCT CARE') + sin + de('ENCAJADO 2') + de('RFID')) if t == 'ENCAJADO' else \
                (sin + de('ENCAJADO 2') + de('RFID') + de('PRODUCT CARE'))
        libres = [p for p in orden if usados[p] == 0] or [p for p in orden if 'PRODUCT CARE' in LLEVA[(w, G, k)].get(p, [])]
        if libres:
            p = libres[0]; usados[p] += 1
            rol = ('PRODUCT CARE' if 'PRODUCT CARE' in LLEVA[(w, G, k)].get(p, []) else
                   (LLEVA[(w, G, k)].get(p) or ['SIN TAREA'])[0])
        else:
            p = None; rol = '—'
        DET.append((SEM[w][1] + dt.timedelta(k), G, t, motivo, nice(p) if p else 'nadie (sin cubrir)', rol))
        if p: CUB[p][(rol, t)] += 1
for w in range(len(SEM)):
    gs = grupos_semana(w)
    for G in ('MAÑANA', 'TARDE', 'NOCHE'):
        for k in range(5):
            pres = [p for p, ds in gs.get(G, {}).items() if k in ds]
            if not pres: continue
            for p in pres:
                for t in LLEVA[(w, G, k)].get(p, ['SIN TAREA']): DIAS_ROL[p][t] += 1
            tiene = {t for p in pres for t in LLEVA[(w, G, k)].get(p, [])}
            juanma = set()
            if G == 'TARDE' and k in juanma_cm(w):
                juanma = set(LLEVA[(w, 'MAÑANA', k)].get('JUANMA', [])) - {'PRODUCT CARE'}
            faltan = [t for t in BASICAS if t not in tiene and t not in juanma]
            cubrir(w, G, k, faltan, pres, 'nadie la lleva')
            al_irse = [t for t in BASICAS if t not in tiene and t in juanma]
            cubrir(w, G, k, al_irse, pres, 'la deja Juanma al irse')
for n in ('Coberturas', 'Coberturas detalle'):
    if n in wb.sheetnames: del wb[n]
ws = wb.create_sheet('Coberturas'); r = 1
ws.cell(r, 1, 'Días que cada persona cubre una tarea básica (carga, varios o encajado) que nadie lleva ese día en su turno').font = Font(bold=True, size=15); r += 1
ws.cell(r, 1, 'Encajado lo absorbe quien lleva el PC; carga y varios los cubre quien está sin tarea, encajado 2 o RFID (el PC solo si no queda nadie). '
        'En la tarde, la tarea de Juanma central cuenta mientras está; al irse, la cubre la tarde igual. Detalle día a día en «Coberturas detalle».').alignment = Alignment(wrap_text=True)
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=16); ws.row_dimensions[r].height = 30; r += 2
ROLES = [('PRODUCT CARE', 'PC'), ('ENCAJADO 2', 'Encajado 2'), ('RFID', 'RFID'), ('SIN TAREA', 'Sin tarea')]
cab = ['Operario']
for rol, nom in ROLES:
    cab += [f'Días con {nom}', f'{nom} cubre encajado', f'{nom} cubre carga', f'{nom} cubre varios']
cab = [c.replace('Días con Sin tarea', 'Días sin tarea') for c in cab]
cab += ['Total días cubriendo', '% de sus días']
for i, h in enumerate(cab, 1):
    c = ws.cell(r, i, h); c.fill = HDR; c.font = HF; c.alignment = Alignment(horizontal='center', wrap_text=True); c.border = BOX
ws.row_dimensions[r].height = 45; r0 = r
for p in ORD:
    r += 1; ws.cell(r, 1, nice(p)).border = BOX; col = 2
    for rol, nom in ROLES:
        vals = [DIAS_ROL[p][rol]] + [CUB[p][(rol, t)] for t in ('ENCAJADO', 'CARGA', 'VARIOS')]
        for v in vals:
            c = ws.cell(r, col, v or None); c.border = BOX; c.alignment = Alignment(horizontal='center'); col += 1
    tot = sum(CUB[p].values()); c = ws.cell(r, col, tot); c.font = Font(bold=True); c.border = BOX; c.alignment = Alignment(horizontal='center')
    td = sum(DIAS_ROL[p].values())
    c = ws.cell(r, col + 1, tot / td if td else 0); c.number_format = '0%'; c.border = BOX; c.alignment = Alignment(horizontal='center')
r += 1; ws.cell(r, 1, 'Total').font = Font(bold=True)
for cc in range(2, len(cab)):
    L_ = get_column_letter(cc); c = ws.cell(r, cc, f'=SUM({L_}{r0 + 1}:{L_}{r - 1})'); c.font = Font(bold=True); c.alignment = Alignment(horizontal='center')
sin = sum(1 for x in DET if x[4].startswith('nadie'))
r += 2; ws.cell(r, 1, f'Tareas-día sin nadie que las cubra: {sin}').font = Font(bold=True)
ws.column_dimensions['A'].width = 18
for cc in range(2, len(cab) + 1): ws.column_dimensions[get_column_letter(cc)].width = 10
ws.freeze_panes = ws.cell(r0 + 1, 2)
wd = wb.create_sheet('Coberturas detalle')
wd.append(['Fecha', 'Día', 'Turno', 'Tarea que falta', 'Por qué', 'La cubre', 'Su tarea ese día'])
DN = ['lunes', 'martes', 'miércoles', 'jueves', 'viernes']
for f, G, t, mot, quien_, rol in sorted(DET, key=lambda x: (x[0], x[1])):
    wd.append([f.strftime('%d/%m/%Y'), DN[f.weekday()], G.capitalize(), t.lower(), mot, quien_, rol.lower()])
for c in wd[1]: c.fill = HDR; c.font = HF
for col_, w_ in zip('ABCDEFG', (12, 11, 10, 14, 22, 20, 16)): wd.column_dimensions[col_].width = w_
wd.freeze_panes = 'A2'; wd.auto_filter.ref = wd.dimensions
print('coberturas:', len(DET), 'tareas-día cubiertas por otro |', sin, 'sin nadie')
wb.save(OUT)
print('ok', OUT)
for p in ORD:
    c = cnt_a[p]; print(f'{nice(p):18} ' + ' '.join(f'{t[:8]} {c[t]:3d}' for t in COLS) + f' | total {sum(c.values())}')
