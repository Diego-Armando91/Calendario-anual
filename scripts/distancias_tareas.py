"""Distancia en ciclos entre una vez y la siguiente que cada persona hace varios, carga y encajado, y revisión de los
tramos de 3 semanas que fallan (solo varios/carga/encajado, sin semanas sin trabajar en medio).

Los ciclos se cuentan solo en las semanas que la persona trabaja y donde aparece en el calendario.
«Ciclos sin la tarea» = ciclos trabajados entre una vez y la siguiente. Con 5 o menos la regla de las 3 semanas se
cumple siempre; con 6 se escapa 1 ciclo, con 7 se escapan 2, y con 8 o más es un problema de verdad.
Fines de semana (mañana y tarde): si va solo cuenta como varios; si van dos, varios y carga.
  python distancias_tareas.py ROTACION.xlsx salida.xlsx [presencia|finde|nada]
presencia (por defecto): el finde vale según cuántos lo trabajan; finde: vale la tarea escrita en la columna K;
nada: los findes no compensan."""
import sys, collections
SRC, OUT = sys.argv[1:3]
MODO_F = sys.argv[3] if len(sys.argv) > 3 else 'presencia'     # (antes de base_calendario, que pisa sys.argv)
from comparar_excels_tareas import base_calendario, leer_tareas, MESES
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

g = base_calendario('../data/Calendario_2027_tareas_A_finde.xlsx')
SEM, nice, CIC = g['SEM'], g['nice'], g['CICLOS']
a = leer_tareas(SRC, g, MODO_F == 'finde')
finde_t = {(q, w): ts[2] for (w, G, q), ts in a.items() if len(ts) > 2 and ts[2]}
VCE = ['VARIOS', 'CARGA', 'ENCAJADO']
ORDEN = ['JUANMA', 'CHEMA', 'ESTHER', 'BEA', 'DIEGO ARMANDO', 'DAVID P', 'DENIA', 'LORENA',
         'MICHEL', 'ALFREDO', 'IRENE', 'SOFIA', 'ARMANDO', 'RUBEN S', 'JUANMA V']
LIMITE = 5


def fch(d): return f'{d.day} {MESES[d.month - 1]}'
def lunes(w): return SEM[w][1]
def sem_txt(w): return f'S{lunes(w).isocalendar()[1]} ({fch(lunes(w))})'
def cic_txt(w, ci): return f'{sem_txt(w)} ciclo {ci + 1}'


# tareas y ciclos trabajados de cada persona
tarea = {}                                   # (q, w, ci) -> tarea
for (w, G, q), ts in a.items():
    for ci in (0, 1):
        if ts[ci]: tarea[(q, w, ci)] = ts[ci]
sem_trab = collections.defaultdict(set)
for (q, w, ci) in tarea: sem_trab[q].add(w)
ciclos = collections.defaultdict(list)       # q -> [(w, ci)] trabajados, en orden
for q, ws in sem_trab.items():
    for w in sorted(ws):
        dias = set()
        for G, ge in g['grupos_semana'](w).items():
            if q in ge: dias |= ge[q]
        for ci, d in enumerate(CIC):
            if dias & set(d) or (q, w, ci) in tarea: ciclos[q].append((w, ci))
# fines de semana (mañana y tarde): con cuántos va
finde = {}                                   # (q, w) -> nº de personas del turno ese finde
for w in range(len(SEM)):
    for G, fs in g['finde_semana'](w).items():
        for q in fs:
            finde[(q, w)] = max(sum(1 for x in fs if d in fs[x]) for d in (5, 6))


def findes_entre(q, t, w0, w1):
    """findes trabajados entre la semana w0 (su finde va después) y la anterior a w1 que valen para la tarea t"""
    res = []
    for w in range(w0, w1):
        n = finde.get((q, w))
        if not n or MODO_F == 'nada': continue
        if MODO_F == 'finde' and finde_t.get((q, w)) != t: continue
        if MODO_F == 'finde' or t == 'VARIOS' or (t == 'CARGA' and n >= 2):
            s = lunes(w)
            res.append(f"{fch(s.replace(day=s.day) + __import__('datetime').timedelta(days=5))} ({'solo' if n == 1 else 'con ' + str(n - 1)})")
    return res


def hueco(q, t, pos):
    """ciclos trabajados sin la tarea t alrededor de la posición pos de la lista de ciclos de q"""
    cs = ciclos[q]
    prev = next((i for i in range(pos, -1, -1) if tarea.get((q, *cs[i])) == t), None)
    nxt = next((i for i in range(pos, len(cs)) if tarea.get((q, *cs[i])) == t), None)
    i0 = prev if prev is not None else -1
    i1 = nxt if nxt is not None else len(cs)
    entre = cs[i0 + 1:i1]
    pcs = sum(1 for c in entre if tarea.get((q, *c)) == 'PRODUCT CARE')
    w0 = cs[prev][0] if prev is not None else (cs[0][0] if cs else 0)
    w1 = cs[nxt][0] if nxt is not None else (cs[-1][0] + 1 if cs else 0)
    return (cs[prev] if prev is not None else None, cs[nxt] if nxt is not None else None, len(entre), pcs,
            findes_entre(q, t, w0, w1))


def veredicto(n, fds):
    if n <= LIMITE: return 'cumple por ciclos (semanas cortas)', 0
    if fds: return 'lo compensa el finde', 1
    if n - LIMITE <= 2: return f'se escapa {n - LIMITE} ciclo' + ('s' if n - LIMITE > 1 else ''), 2
    return 'problema', 3


# 1) tramos de 3 semanas que fallan (varios/carga/encajado, sin semanas sin trabajar en medio)
filas = []
for q in ORDEN:
    ws_ = sorted(sem_trab[q])
    for i in range(len(ws_) - 2):
        ws = ws_[i:i + 3]
        if ws[-1] - ws[0] > 2: continue
        hechas = {tarea.get((q, w, ci)) for w in ws for ci in (0, 1)}
        falta = [t for t in VCE if t not in hechas]
        if not falta: continue
        pos = next(j for j, c in enumerate(ciclos[q]) if c[0] == ws[0])
        peor = (-1, '')
        detalle = []
        for t in falta:
            pv, nx, n, pcs, fds = hueco(q, t, pos)
            v, nivel = veredicto(n, fds)
            if nivel > peor[0]: peor = (nivel, v)
            detalle.append([t.lower(), cic_txt(*pv) if pv else '—', cic_txt(*nx) if nx else '—', n, pcs,
                            max(0, n - LIMITE), ', '.join(fds) if fds else '', v])
        tramo = f'{fch(lunes(ws[0]))} – {fch(lunes(ws[-1]) + __import__("datetime").timedelta(days=6))}'
        tareas = ' · '.join('/'.join((tarea.get((q, w, ci)) or '—').lower() for ci in (0, 1)) for w in ws)
        for j, d in enumerate(detalle):
            filas.append([nice(q) if j == 0 else '', tramo if j == 0 else '', tareas if j == 0 else ''] + d
                         + [peor[1] if j == 0 else ''])

# 2) distancias de cada tarea
dist = {t: [] for t in VCE}
for t in VCE:
    for q in ORDEN:
        cs = ciclos[q]; ult = None
        for i, c in enumerate(cs):
            if tarea.get((q, *c)) != t: continue
            if ult is None:
                dist[t].append([nice(q), cic_txt(*c), '', '', '', '']); ult = i; continue
            n = i - ult - 1; fds = findes_entre(q, t, cs[ult][0], c[0])
            pcs = sum(1 for x in cs[ult + 1:i] if tarea.get((q, *x)) == 'PRODUCT CARE')
            v = veredicto(n, fds)[0]
            dist[t].append([nice(q), cic_txt(*c), n, pcs, ', '.join(fds), 'cumple' if n <= LIMITE else v])
            ult = i

# Excel
wb = openpyxl.Workbook()
H = Font(bold=True, color='FFFFFF'); HF = PatternFill('solid', fgColor='2E5597')
COL = {'cumple': 'E2EFDA', 'cumple por ciclos (semanas cortas)': 'E2EFDA', 'lo compensa el finde': 'DDEBF7', 'problema': 'F8CBAD'}
thin = Side(style='thin', color='BFBFBF'); B = Border(left=thin, right=thin, top=thin, bottom=thin)


def hoja(ws, cab, datos, anchos, col_v):
    ws.append(cab)
    for c in ws[1]: c.font = H; c.fill = HF; c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    for f in datos: ws.append(f)
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for c in row: c.border = B; c.alignment = Alignment(vertical='center', wrap_text=True)
        v = row[col_v - 1].value
        if v: row[col_v - 1].fill = PatternFill('solid', fgColor=COL.get(v, 'FFF2CC'))
    for i, w_ in enumerate(anchos): ws.column_dimensions[get_column_letter(i + 1)].width = w_
    ws.freeze_panes = 'A2'; ws.auto_filter.ref = ws.dimensions


res = collections.Counter(f[-1] for f in filas if f[-1])
ws = wb.active; ws.title = 'Resumen'
ws.append(['Tramos de 3 semanas que fallan (solo varios, carga o encajado; sin semanas sin trabajar en medio)'])
ws['A1'].font = Font(bold=True, size=13, color='1F3864')
ws.append([]); ws.append(['Tramos revisados', sum(res.values())])
for k in ('cumple por ciclos (semanas cortas)', 'lo compensa el finde', 'se escapa 1 ciclo', 'se escapa 2 ciclos', 'problema'):
    ws.append([f'   {k}', res.get(k, 0)])
ws.append([])
ws.append(['Cómo se cuenta'])
for t in ['«Ciclos sin la tarea»: ciclos trabajados entre una vez y la siguiente que la hace (solo semanas que trabaja).',
          'Con 5 o menos siempre cumple la regla de las 3 semanas; 6 = se escapa 1 ciclo; 7 = 2 ciclos; 8 o más = problema.',
          'Finde: si va solo cuenta como varios; si van dos, como varios y carga. Si hay uno en medio, lo compensa.',
          '«De ellos PC»: cuántos de esos ciclos son de product care (explican parte del hueco).',
          'El veredicto del tramo es el peor de las tareas que le faltan.',
          '«Cumple por ciclos»: en esas 3 semanas trabaja menos de 6 ciclos, y entre una vez y otra no pasan más de 5.']:
    ws.append([t])
ws.column_dimensions['A'].width = 100; ws.column_dimensions['B'].width = 10

ws2 = wb.create_sheet('Tramos revisados')
hoja(ws2, ['Persona', 'Tramo', 'Tareas semana a semana (ciclo 1/ciclo 2)', 'Le falta', 'Última vez antes',
           'Siguiente vez', 'Ciclos sin la tarea', 'De ellos PC', 'Ciclos de más', 'Findes en medio que valen',
           'Esta tarea', 'Veredicto del tramo'],
     filas, [15, 15, 52, 10, 24, 24, 10, 8, 8, 22, 18, 18], 12)
for r in range(2, ws2.max_row + 1):
    v = ws2.cell(r, 11).value
    if v: ws2.cell(r, 11).fill = PatternFill('solid', fgColor=COL.get(v, 'FFF2CC'))
for t in VCE:
    w3 = wb.create_sheet(f'Distancias {t.lower()}')
    hoja(w3, ['Persona', 'La hace en', 'Ciclos sin hacerla antes', 'De ellos PC', 'Findes en medio que valen', 'Veredicto'],
         dist[t], [15, 26, 12, 9, 30, 18], 6)
wb.save(OUT)
print(res, 'filas', len(filas))
