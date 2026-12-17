"""Mapa de ciclos del product care: en qué semana y ciclo lo lleva cada persona y cuántos ciclos pasan entre uno y otro
(contando todos los ciclos del calendario: las semanas de vacaciones cuentan).
  python mapa_pc.py ROTACION.xlsx salida.xlsx"""
import sys, collections, datetime as dt
SRC, OUT = sys.argv[1:3]
from comparar_excels_tareas import base_calendario, leer_tareas, MESES
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

g = base_calendario('../data/Calendario_2027_tareas_A_finde.xlsx')
SEM, nice, CIC = g['SEM'], g['nice'], g['CICLOS']
a = leer_tareas(SRC, g, False)
PC = 'PRODUCT CARE'
ORDEN = ['JUANMA', 'CHEMA', 'ESTHER', 'BEA', 'DIEGO ARMANDO', 'DAVID P', 'DENIA', 'LORENA',
         'MICHEL', 'ALFREDO', 'IRENE', 'SOFIA', 'ARMANDO', 'RUBEN S', 'JUANMA V']
LETRA = {'MAÑANA': 'M', 'TARDE': 'T', 'NOCHE': 'N'}
COLOR = {'MAÑANA': 'C6E0B4', 'TARDE': 'D9C3E9', 'NOCHE': 'F8CBAD'}


def fch(d): return f'{d.day} {MESES[d.month - 1]}'


# presencia y PC
grupo_sem = {}                       # (q, w) -> grupo
dias = collections.defaultdict(set)  # (q, w) -> días que trabaja entre semana
for w in range(len(SEM)):
    for G, ge in g['grupos_semana'](w).items():
        for q, ds in ge.items(): grupo_sem[(q, w)] = G; dias[(q, w)] |= ds
pc = {}                              # (q, w) -> (grupo, [ciclos con PC], días)
for (w, G, q), ts in a.items():
    cs = [ci for ci in (0, 1) if ts[ci] == PC]
    if cs:
        d = sum(len(dias[(q, w)] & set(CIC[ci])) for ci in cs)
        pc[(q, w)] = (G, cs, d)

wb = openpyxl.Workbook()
H = Font(bold=True, color='FFFFFF'); HF = PatternFill('solid', fgColor='2E5597')
thin = Side(style='thin', color='BFBFBF'); B = Border(left=thin, right=thin, top=thin, bottom=thin)
GRIS = PatternFill('solid', fgColor='EDEDED')
C = Alignment(horizontal='center', vertical='center', wrap_text=True)

# 1) mapa: personas x semanas
ws = wb.active; ws.title = 'Mapa PC'
ws.append(['Persona', 'Semanas PC', 'Días PC', 'Mín. ciclos entre PC', 'Máx. ciclos entre PC']
          + [f'S{l.isocalendar()[1]}\n{fch(l)}' for _, l in SEM])
for c in ws[1]: c.font = H; c.fill = HF; c.alignment = C
dist_rows = []
for q in ORDEN:
    # ciclos trabajados en orden, para medir la distancia
    cs = [(w, ci) for w in range(len(SEM)) for ci in (0, 1)]      # todos los ciclos: las vacaciones cuentan
    idx = [i for i, (w, ci) in enumerate(cs) if (q, w) in pc and ci in pc[(q, w)][1]]
    # distancia entre semanas de PC: ciclos trabajados entre el último ciclo de un PC y el primero del siguiente
    bloques = []
    for i in idx:
        if bloques and i == bloques[-1][1] + 1: bloques[-1][1] = i
        else: bloques.append([i, i])
    gaps = [b2[0] - b1[1] - 1 for b1, b2 in zip(bloques, bloques[1:])]
    sem_pc = sorted(w for (qq, w) in pc if qq == q)
    fila = [nice(q), len(sem_pc), sum(pc[(q, w)][2] for w in sem_pc), min(gaps) if gaps else '', max(gaps) if gaps else '']
    for w in range(len(SEM)):
        if (q, w) in pc:
            G, cic, d = pc[(q, w)]
            fila.append(f"{LETRA[G]} {'+'.join(str(c + 1) for c in cic)}")
        else: fila.append('')
    ws.append(fila)
    r = ws.max_row
    for w in range(len(SEM)):
        cell = ws.cell(r, 6 + w); cell.alignment = C; cell.border = B
        if (q, w) in pc: cell.fill = PatternFill('solid', fgColor=COLOR[pc[(q, w)][0]]); cell.font = Font(bold=True, size=9)
        elif not dias[(q, w)]: cell.fill = GRIS
    for c in range(1, 6): ws.cell(r, c).border = B; ws.cell(r, c).alignment = C
    prev = None
    for b in bloques:
        w0, c0 = cs[b[0]]; w1, c1 = cs[b[1]]
        G = pc[(q, w0)][0]
        dist_rows.append([nice(q), f'S{SEM[w0][1].isocalendar()[1]} ({fch(SEM[w0][1])}) ciclo {c0 + 1}',
                          f'S{SEM[w1][1].isocalendar()[1]} ciclo {c1 + 1}', G.capitalize(), b[1] - b[0] + 1,
                          (b[0] - prev - 1) if prev is not None else '',
                          sum(1 for (ww, cc) in cs[prev + 1:b[0]] if not (dias[(q, ww)] & set(CIC[cc]))) if prev is not None else ''])
        prev = b[1]
ws.column_dimensions['A'].width = 16
for c in range(2, 6): ws.column_dimensions[get_column_letter(c)].width = 9
for w in range(len(SEM)): ws.column_dimensions[get_column_letter(6 + w)].width = 6.5
ws.row_dimensions[1].height = 42
ws.freeze_panes = 'F2'
r = ws.max_row + 2
ws.cell(r, 1, 'Leyenda').font = Font(bold=True)
for i, (txt, col) in enumerate([('M = mañana', COLOR['MAÑANA']), ('T = tarde', COLOR['TARDE']), ('N = noche', COLOR['NOCHE']),
                                ('1 / 2 / 1+2 = ciclo(s) con PC', 'FFFFFF'), ('gris = semana sin trabajar', 'EDEDED')]):
    c = ws.cell(r + 1 + i, 1, txt); c.fill = PatternFill('solid', fgColor=col)

# 2) lista con distancias
w2 = wb.create_sheet('Distancias PC')
w2.append(['Persona', 'Empieza', 'Acaba', 'Turno', 'Ciclos seguidos con PC', 'Ciclos desde el PC anterior (vacaciones incluidas)', 'De ellos sin trabajar (vacaciones/libres)'])
for c in w2[1]: c.font = H; c.fill = HF; c.alignment = C
for f in dist_rows: w2.append(f)
for row in w2.iter_rows(min_row=2):
    for c in row: c.border = B; c.alignment = C
for i, wd in enumerate([16, 24, 16, 10, 12, 16, 16]): w2.column_dimensions[get_column_letter(i + 1)].width = wd
w2.freeze_panes = 'A2'; w2.auto_filter.ref = w2.dimensions

# 3) semanas por turno: quién lleva el PC
w3 = wb.create_sheet('PC por semana')
w3.append(['Semana', 'Mañana', 'Tarde', 'Noche'])
for c in w3[1]: c.font = H; c.fill = HF; c.alignment = C
for w in range(len(SEM)):
    fila = [f'S{SEM[w][1].isocalendar()[1]} ({fch(SEM[w][1])})']
    for G in ('MAÑANA', 'TARDE', 'NOCHE'):
        qs = [f"{nice(q)} ({'+'.join(str(c + 1) for c in pc[(q, w)][1])})" for q in ORDEN if (q, w) in pc and pc[(q, w)][0] == G]
        fila.append(', '.join(qs))
    w3.append(fila)
for row in w3.iter_rows(min_row=2):
    for c in row: c.border = B
for i, wd in enumerate([18, 26, 26, 26]): w3.column_dimensions[get_column_letter(i + 1)].width = wd
w3.freeze_panes = 'A2'
wb.save(OUT)
print('personas', len(ORDEN), 'semanas-turno con PC', len(pc))
