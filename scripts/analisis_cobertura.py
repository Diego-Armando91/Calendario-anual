"""Análisis de una rotación anual: días en que falta varios o carga entre los presentes (con el motivo) y tramos de
3 semanas de trabajo seguidas en que alguien no pasa por todas las tareas importantes.
  python analisis_cobertura.py ROTACION.xlsx salida.xlsx [finde]
El product care no cuenta como encajado. Con 'finde', la tarea del finde (columna K) también cuenta en los tramos."""
import sys, collections, datetime as dt
SRC, OUT = sys.argv[1:3]
FINDE = len(sys.argv) > 3 and sys.argv[3] == 'finde'      # (antes de base_calendario, que pisa sys.argv)
from comparar_excels_tareas import base_calendario, leer_tareas, MESES
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

g = base_calendario('../data/Calendario_2027_tareas_A_finde.xlsx')
SEM, nice, CIC = g['SEM'], g['nice'], g['CICLOS']
a = leer_tareas(SRC, g, FINDE)
GR = ('MAÑANA', 'TARDE', 'NOCHE')
DN = ['lun', 'mar', 'mié', 'jue', 'vie']
IMPS = ['VARIOS', 'CARGA', 'PRODUCT CARE', 'ENCAJADO']
ORDEN = ['JUANMA', 'CHEMA', 'ESTHER', 'BEA', 'DIEGO ARMANDO', 'DAVID P', 'DENIA', 'LORENA',
         'MICHEL', 'ALFREDO', 'IRENE', 'SOFIA', 'ARMANDO', 'RUBEN S', 'JUANMA V']
tk = lambda w, G, q, ci: (a.get((w, G, q)) or [None] * 3)[ci]


def fecha(w, d):
    f = SEM[w][1] + dt.timedelta(days=d)
    return f'{DN[d]} {f.day} {MESES[f.month - 1]}'


def grupo_de(w, q):
    for G, ge in g['grupos_semana'](w).items():
        if q in ge: return G
    return None


# secuencia de tareas de cada persona (ciclos 1 y 2, todos los turnos)
seq = collections.defaultdict(list)
for (w, G, q), ts in a.items():
    for ci in (0, 1):
        if ts[ci]: seq[q].append((w, ci, ts[ci]))
for q in seq: seq[q].sort()


def vecinas(q, w, ci):
    l = [x for x in seq[q] if x[2] != 'PRODUCT CARE' or True]
    idx = [i for i, x in enumerate(l) if (x[0], x[1]) == (w, ci)]
    if not idx: return None, None
    i = idx[0]
    return (l[i - 1][2] if i > 0 else None), (l[i + 1][2] if i + 1 < len(l) else None)


def jcm(w): return {d for d, c in g['trabajo'][w].get('JUANMA', {}).items() if c == 'CM'}


# 0) cruces con Juanma (central): la tarde no puede tener su misma tarea, salvo product care
cruces = []
for w in range(len(SEM)):
    tg = g['grupos_semana'](w).get('TARDE', {})
    for ci, d in enumerate(CIC):
        jd = jcm(w) & set(d); jt = tk(w, 'MAÑANA', 'JUANMA', ci)
        if not jd or jt in (None, 'PRODUCT CARE'): continue
        for q, ds in tg.items():
            if ds & jd and tk(w, 'TARDE', q, ci) == jt: cruces.append((str(SEM[w][1]), ci + 1, nice(q), jt))
print('cruces con Juanma', len(cruces), cruces[:10])

# 1) días sin varios o carga
filas = []
for w in range(len(SEM)):
    for G, ge in g['grupos_semana'](w).items():
        for ci, d in enumerate(CIC):
            pr = {q: ds & set(d) for q, ds in ge.items() if ds & set(d)}
            if not pr: continue
            act = set().union(*pr.values())
            for dd in sorted(act):
                pd = [q for q in pr if dd in pr[q]]; k = len(pd)
                if k < 2: continue
                ti = {tk(w, G, q, ci) for q in pd}
                if G == 'TARDE' and dd in jcm(w): ti.add(tk(w, 'MAÑANA', 'JUANMA', ci))   # Juanma (central) cuenta en la tarde
                falta = [t for t in ('VARIOS', 'CARGA') if t not in ti]
                if not falta: continue
                motivos = []
                for q in pd:
                    t = tk(w, G, q, ci)
                    if t == 'PRODUCT CARE': motivos.append(f'{nice(q)} lleva el product care'); continue
                    if t in falta: continue
                    uno = ci == 0 and len(pr[q]) == 1 and len(act) > 1
                    sem = {tk(w, gg, q, c) for gg in GR for c in (0, 1) if c != ci} - {None}
                    ant, sig = vecinas(q, w, ci)
                    bloq = []
                    for f in falta:
                        if uno: bloq.append('va 1 día (no lleva importante)'); break
                        if f in sem: bloq.append(f'ya hace {f.lower()} esa semana')
                        elif ant == f: bloq.append(f'hizo {f.lower()} en su ciclo anterior')
                        elif sig == f: bloq.append(f'hace {f.lower()} en su ciclo siguiente')
                    motivos.append(f"{nice(q)} ({(t or 'en blanco').lower()}): {', '.join(bloq) if bloq else 'podría cambiarse a mano'}")
                corregible = any('podría cambiarse' in m for m in motivos)
                filas.append([fecha(w, dd), G.capitalize(), k, ', '.join(f.lower() for f in falta),
                              ', '.join(f"{nice(q)} {(tk(w, G, q, ci) or '—').lower()}" for q in pd),
                              'sí' if corregible else 'no', '; '.join(motivos)])

# 2) tramos de 3 semanas de trabajo seguidas
tramos = []; resumen = collections.Counter(); ventanas = collections.Counter()
for q in ORDEN:
    sem_trab = sorted({w for (w, G, qq), ts in a.items() if qq == q and (ts[0] or ts[1])})
    for i in range(len(sem_trab) - 2):
        ws = sem_trab[i:i + 3]
        hechas = {t for w in ws for (ww, G, qq), ts in a.items() if ww == w and qq == q for t in ts[:3 if FINDE else 2]}
        falta = [t for t in IMPS if t not in hechas]
        ventanas[q] += 1
        if not falta: continue
        resumen[(q, 'pc')] += 'PRODUCT CARE' in falta
        resumen[(q, 'vce')] += any(t != 'PRODUCT CARE' for t in falta)
        hueco = ws[-1] - ws[0] > 2
        tramos.append([nice(q), f'{SEM[ws[0]][1].day} {MESES[SEM[ws[0]][1].month - 1]} – {(SEM[ws[-1]][1] + dt.timedelta(days=6)).day} '
                       f'{MESES[(SEM[ws[-1]][1] + dt.timedelta(days=6)).month - 1]}', ', '.join(t.lower() for t in falta),
                       ' · '.join('/'.join((tk(w, grupo_de(w, q), q, ci) or '—').lower() for ci in ((0, 1, 2) if FINDE else (0, 1))) for w in ws),
                       'sí' if hueco else '', 'sí' if any(t != 'PRODUCT CARE' for t in falta) else 'solo PC'])

# Excel
wb = openpyxl.Workbook()
H = Font(bold=True, color='FFFFFF'); HF = PatternFill('solid', fgColor='2E5597')
R = PatternFill('solid', fgColor='FCE4D6'); V = PatternFill('solid', fgColor='E2EFDA'); A = PatternFill('solid', fgColor='FFF2CC')
thin = Side(style='thin', color='BFBFBF'); B = Border(left=thin, right=thin, top=thin, bottom=thin)


def hoja(ws, cab, datos, anchos, color=None):
    ws.append(cab)
    for c in ws[1]: c.font = H; c.fill = HF; c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    for f in datos:
        ws.append(f)
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        for c in row: c.border = B; c.alignment = Alignment(vertical='center', wrap_text=True, horizontal=c.alignment.horizontal)
    for i, w_ in enumerate(anchos): ws.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = w_
    ws.freeze_panes = 'A2'; ws.auto_filter.ref = ws.dimensions
    if color:
        for r in range(2, ws.max_row + 1): color(ws, r)


ws = wb.active; ws.title = 'Resumen'
ws.append([f'Análisis de la rotación anual ({SRC.split("/")[-1]})']); ws['A1'].font = Font(bold=True, size=14, color='1F3864')
ws.append([])
ws.append(['Días en que falta varios o carga entre los presentes', len(filas)])
ws.append(['   … que podrían arreglarse a mano (alguien presente podría cambiar)', sum(f[5] == 'sí' for f in filas)])
ws.append(['   … bloqueados por las reglas (repetir, misma semana, 1 día, PC)', sum(f[5] == 'no' for f in filas)])
for G in ('Mañana', 'Tarde', 'Noche'):
    ws.append([f'   en {G.lower()}', sum(f[1] == G for f in filas)])
ws.append([])
ws.append(['Tramos de 3 semanas de trabajo seguidas sin pasar por las 4 importantes', len(tramos)])
ws.append(['   … les falta varios, carga o encajado (regla de las 3 semanas; el PC no cuenta como encajado)', sum(t[5] == 'sí' for t in tramos)])
ws.append(['   … solo les falta el product care (no cabe: cada uno lleva unas 8 semanas de PC al año)', sum(t[5] == 'solo PC' for t in tramos)])
ws.append([])
ws.append(['Persona', 'Tramos de 3 semanas', 'Sin varios, carga o encajado', 'Sin product care'])
r0 = ws.max_row
for c in ws[r0]: c.font = H; c.fill = HF
for q in ORDEN:
    ws.append([nice(q), ventanas[q], resumen[(q, 'vce')], resumen[(q, 'pc')]])
ws.column_dimensions['A'].width = 70; ws.column_dimensions['B'].width = 20
ws.column_dimensions['C'].width = 26; ws.column_dimensions['D'].width = 18

ws2 = wb.create_sheet('Días sin varios o carga')
hoja(ws2, ['Día', 'Turno', 'Personas ese día', 'Falta', 'Quién está y qué hace (ciclo)', '¿A mano?', 'Por qué no la coge nadie'],
     filas, [12, 9, 9, 12, 50, 9, 80],
     color=lambda ws_, r: setattr(ws_.cell(r, 6), 'fill', V if ws_.cell(r, 6).value == 'sí' else R))

ws3 = wb.create_sheet('Tramos 3 semanas')
hoja(ws3, ['Persona', 'Tramo (3 semanas de trabajo)', 'Le falta', 'Tareas semana a semana (ciclo 1/ciclo 2' + ('/finde)' if FINDE else ')'),
           'Con semanas sin trabajar en medio', '¿Falta varios, carga o encajado?'],
     tramos, [16, 22, 26, 62, 14, 14],
     color=lambda ws_, r: setattr(ws_.cell(r, 6), 'fill', R if ws_.cell(r, 6).value == 'sí' else A))
wb.save(OUT)
print('días', len(filas), 'a mano', sum(f[5] == 'sí' for f in filas), 'tramos', len(tramos),
      'vce', sum(t[5] == 'sí' for t in tramos), 'solo pc', sum(t[5] == 'solo PC' for t in tramos))
for q in ORDEN: print(nice(q), ventanas[q], resumen[(q, 'vce')], resumen[(q, 'pc')])
print(collections.Counter(f[1] for f in filas))
