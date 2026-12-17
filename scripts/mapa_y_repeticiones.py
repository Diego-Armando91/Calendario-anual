"""Rehace la pestaña MAPA DE CICLOS a partir de lo que pone CALENDARIO (columnas B = ciclo 1, C = ciclo 2), añade el
recuento por persona y una hoja «Repeticiones» (misma tarea dentro de un turno y ciclo, y cruces con Juanma central).
No toca ninguna tarea de CALENDARIO.
  python mapa_y_repeticiones.py ../data/Tareas_v2_Diego.xlsx ../salidas/Calendario_2027_tareas_v2_Diego_mapa.xlsx
"""
import sys, os, re, copy, collections, datetime as dt
SRC, OUT = sys.argv[1], sys.argv[2]
_src = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'rotacion_tareas.py'), encoding='utf-8').read()
_src = _src[:_src.index('PC_NIVEL =')]
_argv = sys.argv; sys.argv = ['rotacion_tareas.py', SRC, OUT]
exec(compile(_src, 'rotacion_tareas.py', 'exec'))
sys.argv = _argv

BASES = ['PRODUCT CARE', 'CARGA', 'VARIOS', 'ENCAJADO', 'ENCAJADO 2', 'RFID']
CORTO = {'PRODUCT CARE': 'PC', 'CARGA': 'Carga', 'VARIOS': 'Varios', 'ENCAJADO': 'Encajado', 'ENCAJADO 2': 'Encajado 2', 'RFID': 'RFID'}
CABECERAS = {'MAÑANA', 'TARDE', 'NOCHE', 'CICLO 1', 'CICLO 2', 'CENTRAL MÑN'}
DIA_N = {'LUNES': 0, 'MARTES': 1, 'MIERCOLES': 2, 'MIÉRCOLES': 2, 'JUEVES': 3, 'VIERNES': 4}
LETRA = 'LMXJVSD'
dl = lambda ds: ''.join(LETRA[d] for d in sorted(ds)) or '—'

def partes(txt):
    """'varios jueves / encajado viernes' -> [('VARIOS', {3}), ('ENCAJADO', {4})]; sin sufijo, días = None"""
    out = []
    for parte in txt.upper().split('/'):
        s = parte.strip()
        dias = set()
        while True:
            m = re.search(r'(?:\s+|,|\bY\b)*\b(LUNES|MARTES|MI[EÉ]RCOLES|JUEVES|VIERNES)\s*$', s)
            if not m: break
            dias.add(DIA_N[m.group(1)]); s = s[:m.start()].strip(' ,')
        s = re.sub(r'\s+Y$', '', s).strip()
        if s not in BASES: raise ValueError(f'tarea desconocida: {txt!r} -> {s!r}')
        out.append((s, dias or None))
    return out

# ---------- 1. cada fila de CALENDARIO -> (semana, turno, persona)
cal = wb['CALENDARIO']
pat = re.compile(r'XPD!([A-Z]+)(\d+)="(\w+)","([^"]*)"')
lunes2w = {l: i for i, (_, l) in enumerate(SEM)}
nombre2p = {}
for r in range(1, cal.max_row + 1):
    for c in range(4, 11):
        v = cal.cell(r, c).value
        m = pat.search(v) if isinstance(v, str) else None
        if m and m.group(4): nombre2p[m.group(4).strip().upper()] = persona_col(column_index_from_string(m.group(1)))[0]
def quien(texto):
    t = ' '.join(texto.upper().split())
    for n, p in sorted(nombre2p.items(), key=lambda x: -len(x[0])):
        if t == n or n.startswith(t) or t.startswith(n): return p
    return None
SEC = {'MAÑANA': 'M', 'TARDE': 'T', 'NOCHE': 'N', 'CENTRAL MÑN': 'CM'}

CELDAS = []            # dict(r, ci, txt, w, G, p, code, via)
SIN_ASIGNAR = []       # (fila, columna, texto, motivo)
cur = None; sec = None
for r in range(1, cal.max_row + 1):
    v4 = cal.cell(r, 4).value
    if isinstance(v4, dt.datetime): cur = lunes2w.get(v4.date()); sec = None
    elif isinstance(v4, str) and v4.strip().upper() in SEC: sec = SEC[v4.strip().upper()]
    tareas = [(ci, cal.cell(r, 2 + ci).value) for ci in (0, 1)]
    tareas = [(ci, t.strip()) for ci, t in tareas if isinstance(t, str) and t.strip() and t.strip().upper() not in CABECERAS]
    if not tareas: continue
    p = code = None; via = 'fórmula'
    for c in range(4, 11):
        v = cal.cell(r, c).value
        m = pat.search(v) if isinstance(v, str) and v.startswith('=') else None
        if m:
            p = persona_col(column_index_from_string(m.group(1)))[0]; code = m.group(3); break
    if p is None:
        for c in range(4, 11):
            v = cal.cell(r, c).value
            if isinstance(v, str) and v.strip() and not v.startswith('=') and 'VACACIONES' not in v.upper():
                p = quien(v)
                if p: code = sec; via = 'nombre a mano'; break
    for ci, t in tareas:
        if cur is None or p is None or GRUPO.get(code) is None:
            SIN_ASIGNAR.append((r, 'BC'[ci], t, 'sin semana' if cur is None else 'sin persona/turno')); continue
        CELDAS.append(dict(r=r, ci=ci, txt=t, w=cur, G=GRUPO[code], p=p, code=code, via=via))
print('celdas con tarea en CALENDARIO:', len(CELDAS), '| sin asignar:', len(SIN_ASIGNAR))

# por (semana, persona, ciclo)
POR = collections.defaultdict(list)
for x in CELDAS: POR[(x['w'], x['p'], x['ci'])].append(x)
DOBLES = {k: v for k, v in POR.items() if len(v) > 1}
if DOBLES: print('AVISO: persona con más de una fila con tarea en el mismo ciclo:', [(SEM[w][1], p, ci) for (w, p, ci) in DOBLES])

def dias_trab(w, G, p, ci):
    return grupos_semana(w).get(G, {}).get(p, set()) & set(CICLOS[ci])
SIN_DIAS = [(x['w'], x['G'], x['p'], x['ci'], x['txt']) for x in CELDAS if not dias_trab(x['w'], x['G'], x['p'], x['ci'])]

# ---------- 2. MAPA DE CICLOS
ws = wb['MAPA DE CICLOS']
COLOR = {'MAÑANA': 'FFE2EFDA', 'TARDE': 'FFE4DFEC', 'NOCHE': 'FFFCE4D6'}
filas_p = {}
for r in range(3, 18):
    v = ws.cell(r, 1).value
    if v: filas_p[v.strip()] = r
P_FILA = {p: filas_p[nice(p)] for p in starts.values() if nice(p) in filas_p}
falta_fila = [p for p in starts.values() if p not in P_FILA]
assert not falta_fila, falta_fila
# columnas de cada semana, leídas de la cabecera de la propia hoja
COL_W = {}
for c in range(2, ws.max_column + 1):
    v = ws.cell(1, c).value
    m = re.match(r'SEMANA (\d+)', v) if isinstance(v, str) else None
    if m: COL_W[int(m.group(1)) - 1] = c
assert len(COL_W) == len(SEM), (len(COL_W), len(SEM))
for w, c in COL_W.items():
    l = SEM[w][1]; assert ws.cell(1, c).value.endswith(f'{l.day:02d}-' + ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'][l.month - 1]), (w, ws.cell(1, c).value)
ULT = max(COL_W.values()) + 1

# estilos de referencia (copiados de la hoja tal y como está)
ref_llena = next(ws.cell(r, c) for r in range(3, 18) for c in range(2, ULT + 1) if ws.cell(r, c).value)
ref_vacia = next(ws.cell(r, c) for r in range(3, 18) for c in range(2, ULT + 1) if not ws.cell(r, c).value)
def estilo(dst, ref):
    dst.font = copy.copy(ref.font); dst.alignment = copy.copy(ref.alignment); dst.border = copy.copy(ref.border)
    dst.number_format = ref.number_format; dst.protection = copy.copy(ref.protection)
from openpyxl.styles import PatternFill, Border, Side, Font, Alignment
for p, r in P_FILA.items():
    for c in range(2, ULT + 1):
        x = ws.cell(r, c); x.value = None; estilo(x, ref_vacia); x.fill = PatternFill()
MAPA = {}     # (w, p, ci) -> texto
for (w, p, ci), xs in POR.items():
    xs = sorted(xs, key=lambda x: x['r'])
    txt = ' / '.join(x['txt'] for x in xs)
    MAPA[(w, p, ci)] = txt
    x = ws.cell(P_FILA[p], COL_W[w] + ci, txt); estilo(x, ref_llena)
    x.fill = PatternFill('solid', fgColor=COLOR[xs[0]['G']])

# ---------- 3. repeticiones dentro del turno y cruces de Juanma
TURNO_TXT = {'MAÑANA': 'Mañana (con Juanma)', 'TARDE': 'Tarde', 'NOCHE': 'Noche'}
REP = []      # dict
for w in range(len(SEM)):
    for G in ('MAÑANA', 'TARDE', 'NOCHE'):
        for ci in (0, 1):
            porT = collections.defaultdict(list)     # tarea -> [(p, días de esa tarea, días trabajados, texto)]
            for x in CELDAS:
                if (x['w'], x['G'], x['ci']) != (w, G, ci): continue
                dt_ = dias_trab(w, G, x['p'], ci)
                for t, ds in partes(x['txt']):
                    porT[t].append((x['p'], (ds & dt_) or ds if ds else dt_, dt_, x['txt']))
            for t, lst in porT.items():
                if len({p for p, *_ in lst}) < 2: continue
                comunes = set(); pares = []
                for i in range(len(lst)):
                    for j in range(i + 1, len(lst)):
                        co = lst[i][1] & lst[j][1]
                        if co: comunes |= co; pares.append(f'{nice(lst[i][0])}–{nice(lst[j][0])}: {dl(co)}')
                REP.append(dict(w=w, G=G, ci=ci, t=t, lst=lst, comunes=comunes, pares=pares,
                                ver='REAL' if comunes else 'justificada'))
CRUCES = []
for w in range(len(SEM)):
    cm = juanma_cm(w)
    for ci in (0, 1):
        cmc = cm & set(CICLOS[ci])
        if not cmc: continue
        jx = [x for x in CELDAS if (x['w'], x['p'], x['ci']) == (w, 'JUANMA', ci)]
        jt = {}
        for x in jx:
            for t, ds in partes(x['txt']):
                if t != 'PRODUCT CARE': jt[t] = (ds or dias_trab(w, x['G'], 'JUANMA', ci), x['txt'])
        for t, (jd, jtxt) in jt.items():
            for x in CELDAS:
                if x['w'] != w or x['ci'] != ci or x['p'] == 'JUANMA' or x['G'] not in ('MAÑANA', 'TARDE'): continue
                for t2, ds in partes(x['txt']):
                    if t2 != t: continue
                    dt_ = dias_trab(w, x['G'], x['p'], ci)
                    qd = (ds & dt_) or ds if ds else dt_
                    CRUCES.append(dict(w=w, G=x['G'], ci=ci, t=t, juanma=(jd, jtxt, cmc), otro=(x['p'], qd, dt_, x['txt']),
                                       comunes=qd & jd))

# marcas en el mapa: borde rojo = repetición real; borde naranja = cruce con Juanma
ROJO = Border(*(Side(style='medium', color='FF0000'),) * 4)
NARANJA = Border(*(Side(style='medium', color='FF9900'),) * 4)
for c_ in CRUCES:
    for p in ('JUANMA', c_['otro'][0]):
        ws.cell(P_FILA[p], COL_W[c_['w']] + c_['ci']).border = NARANJA
for rp in REP:
    if rp['ver'] != 'REAL': continue
    for p, ds, *_ in rp['lst']:
        if ds & rp['comunes'] or any(ds & q[1] for q in rp['lst'] if q[0] != p):
            ws.cell(P_FILA[p], COL_W[rp['w']] + rp['ci']).border = ROJO

# ---------- 4. recuento por persona al final de cada fila (fórmulas sobre la propia fila)
HDR_FILL = PatternFill('solid', fgColor='FF1F3864'); SUB_FILL = PatternFill('solid', fgColor='FFDCE6F1')
c0 = ULT + 2
etiquetas = ['PC', 'Carga', 'Varios', 'Encajado', 'Encajado 2', 'RFID', 'Ciclos con tarea']
for m in list(ws.merged_cells.ranges):
    if m.min_row == 1 and m.min_col >= ULT + 1: ws.unmerge_cells(str(m))
ws.merge_cells(start_row=1, start_column=c0, end_row=1, end_column=c0 + len(etiquetas) - 1)
h = ws.cell(1, c0, 'RECUENTO DEL AÑO (ciclos)'); estilo(h, ws.cell(1, 2)); h.fill = HDR_FILL
h.font = copy.copy(ws.cell(1, 2).font); h.alignment = Alignment(horizontal='center')
for k, e in enumerate(etiquetas):
    x = ws.cell(2, c0 + k, e); estilo(x, ws.cell(2, 2)); x.fill = SUB_FILL
    x.alignment = Alignment(horizontal='center', wrap_text=True)
    ws.column_dimensions[get_column_letter(c0 + k)].width = 11 if k < 6 else 13
ws.column_dimensions[get_column_letter(ULT + 1)].width = 3
L0, L1 = get_column_letter(2), get_column_letter(ULT)
def formulas(r):
    rng = f'${L0}{r}:${L1}{r}'
    return [f'=COUNTIF({rng},"*product care*")', f'=COUNTIF({rng},"*carga*")', f'=COUNTIF({rng},"*varios*")',
            f'=SUMPRODUCT(--ISNUMBER(SEARCH("encajado",SUBSTITUTE(LOWER({rng}),"encajado 2",""))))',
            f'=COUNTIF({rng},"*encajado 2*")', f'=COUNTIF({rng},"*rfid*")', f'=COUNTA({rng})']
for p, r in P_FILA.items():
    for k, f in enumerate(formulas(r)):
        x = ws.cell(r, c0 + k, f); estilo(x, ref_vacia); x.alignment = Alignment(horizontal='center')
        x.font = Font(size=9, bold=k == 6)
rt = max(P_FILA.values()) + 1
x = ws.cell(rt, c0 - 1, 'Total'); x.font = Font(bold=True, size=9); x.alignment = Alignment(horizontal='right')
r_ini, r_fin = min(P_FILA.values()), max(P_FILA.values())
for k in range(len(etiquetas)):
    cl = get_column_letter(c0 + k)
    x = ws.cell(rt, c0 + k, f'=SUM({cl}{r_ini}:{cl}{r_fin})'); estilo(x, ref_vacia); x.font = Font(bold=True, size=9)
    x.alignment = Alignment(horizontal='center'); x.fill = SUB_FILL

# leyenda: se actualiza el significado del borde rojo y se añade el naranja
fila_ley = next(r for r in range(rt, ws.max_row + 1) if ws.cell(r, 1).value in ('ciclos distintos', 'repetición real'))
ws.cell(fila_ley, 1).value = 'repetición real'
ws.cell(fila_ley, 2).value = ('Borde rojo: dos personas del mismo turno con la misma tarea en el mismo ciclo y algún día en común. '
                             'Las repeticiones justificadas (no coinciden ningún día) no se marcan: están en la hoja «Repeticiones».')
x = ws.cell(fila_ley + 1, 1, 'cruce Juanma'); x.border = NARANJA; x.font = copy.copy(ws.cell(fila_ley, 1).font)
ws.cell(fila_ley + 1, 2, 'Borde naranja: en un ciclo en que Juanma hace central, alguien de mañana o tarde lleva su misma tarea (sin contar el product care).').font = copy.copy(ws.cell(fila_ley, 2).font)
ws.cell(fila_ley + 2, 1, 'Recuento').font = copy.copy(ws.cell(fila_ley, 1).font)
ws.cell(fila_ley + 2, 2, 'Columnas del final: ciclos de cada persona con cada tarea (fórmulas sobre la fila). Una casilla con dos tareas '
        '(«varios jueves / encajado viernes») cuenta en las dos, por eso la suma puede pasar de «Ciclos con tarea».').font = copy.copy(ws.cell(fila_ley, 2).font)

# ---------- 5. hoja Repeticiones
if 'Repeticiones' in wb.sheetnames: del wb['Repeticiones']
hr = wb.create_sheet('Repeticiones', wb.sheetnames.index('MAPA DE CICLOS') + 1)
cab = ['Semana', 'Lunes', 'Turno', 'Ciclo', 'Tarea', 'Personas', 'Días de cada una (con la tarea / trabajados en el ciclo)',
       'Días en común', 'Veredicto']
filas = []
for rp in REP:
    filas.append((rp['w'], rp['G'], rp['ci'], 0 if rp['ver'] == 'REAL' else 1, [
        rp['w'] + 1, SEM[rp['w']][1], TURNO_TXT[rp['G']], f'Ciclo {rp["ci"] + 1} ({"L-X" if rp["ci"] == 0 else "J-V"})',
        CORTO[rp['t']].lower() if rp['t'] != 'PRODUCT CARE' else 'product care',
        ', '.join(nice(p) for p, *_ in rp['lst']),
        '; '.join(f'{nice(p)}: {dl(ds)}' + (f' (trabaja {dl(dt_)}, «{tx}»)' if ds != dt_ else '') for p, ds, dt_, tx in rp['lst']),
        '; '.join(rp['pares']) if rp['pares'] else '—',
        'repetición REAL' if rp['ver'] == 'REAL' else 'justificada (falta una persona cada día del ciclo)']))
for c_ in CRUCES:
    jd, jtxt, cmc = c_['juanma']; q, qd, qdt, qtx = c_['otro']
    filas.append((c_['w'], c_['G'], c_['ci'], 2, [
        c_['w'] + 1, SEM[c_['w']][1], TURNO_TXT[c_['G']], f'Ciclo {c_["ci"] + 1} ({"L-X" if c_["ci"] == 0 else "J-V"})',
        CORTO[c_['t']].lower(), f'Juanma (central), {nice(q)}',
        f'Juanma (central): {dl(jd)}, central {dl(cmc)}; {nice(q)} ({c_["G"].lower()}): {dl(qd)}',
        dl(c_['comunes']) if c_['comunes'] else '—', 'cruce Juanma']))
filas.sort(key=lambda f: (f[0], ['MAÑANA', 'TARDE', 'NOCHE'].index(f[1]), f[2], f[3]))
hr.append(cab)
for *_, f in filas: hr.append(f)
VER_FILL = {'repetición REAL': 'FFFFC7CE', 'cruce Juanma': 'FFFFE0B2'}
for c in hr[1]:
    c.font = Font(bold=True, color='FFFFFF'); c.fill = HDR_FILL; c.alignment = Alignment(wrap_text=True, vertical='center')
for row in hr.iter_rows(min_row=2):
    row[1].number_format = 'dd/mm/yyyy'
    col = VER_FILL.get(row[8].value)
    if col:
        for c in row: c.fill = PatternFill('solid', fgColor=col)
for col, wd in zip('ABCDEFGHI', (8, 11, 18, 13, 12, 34, 70, 26, 40)): hr.column_dimensions[col].width = wd
hr.freeze_panes = 'A2'; hr.auto_filter.ref = f'A1:I{hr.max_row}'
n_real = sum(1 for r in REP if r['ver'] == 'REAL'); n_just = len(REP) - n_real
hr.cell(1, 11, 'Resumen').font = Font(bold=True)
for i, (a, b) in enumerate([('Repeticiones justificadas', n_just), ('Repeticiones reales', n_real),
                            ('Cruces de Juanma', len(CRUCES)), ('Celdas de CALENDARIO sin asignar', len(SIN_ASIGNAR))], 2):
    hr.cell(i, 11, a); hr.cell(i, 12, b)
hr.cell(7, 11, 'Días: con sufijo («carga jueves») cuentan los días del sufijo; sin sufijo, los días que trabaja en el ciclo. '
               'Ciclo 1 = lunes a miércoles; ciclo 2 = jueves y viernes.')
hr.column_dimensions['K'].width = 32

wb.calculation.fullCalcOnLoad = True
wb.save(OUT)

# ---------- 6. cuadre CALENDARIO frente al mapa (leyendo el mapa ya escrito)
def cuenta(textos):
    c = collections.Counter()
    for t in textos:
        for b in {b for b, _ in partes(t)}: c[b] += 1
    return c
cal_pp = collections.defaultdict(collections.Counter)
for x in CELDAS:
    for b in {b for b, _ in partes(x['txt'])}: cal_pp[x['p']][b] += 1
import openpyxl as _ox
ws2 = _ox.load_workbook(OUT)['MAPA DE CICLOS']
map_pp = collections.defaultdict(collections.Counter)
for p, r in P_FILA.items():
    for c in range(2, ULT + 1):
        v = ws2.cell(r, c).value
        if isinstance(v, str) and v.strip():
            for b in {b for b, _ in partes(v)}: map_pp[p][b] += 1
ok = True
print(f'\n{"persona":18}' + ''.join(f'{CORTO[b]:>11}' for b in BASES) + '   (CALENDARIO / mapa)')
for p in P_FILA:
    lin = f'{nice(p):18}'
    for b in BASES:
        a, m = cal_pp[p][b], map_pp[p][b]; ok &= a == m
        lin += f'{f"{a}/{m}":>11}'
    print(lin)
tc = sum(cal_pp.values(), collections.Counter()); tm = sum(map_pp.values(), collections.Counter())
print(f'{"TOTAL":18}' + ''.join(f'{f"{tc[b]}/{tm[b]}":>11}' for b in BASES))
print('celdas con tarea: CALENDARIO', len(CELDAS), '| casillas del mapa', sum(1 for p, r in P_FILA.items() for c in range(2, ULT + 1) if ws2.cell(r, c).value))
print('CUADRE 100 %:', ok and tc == tm)
print('sin asignar:', SIN_ASIGNAR)
print('tarea en ciclo sin días trabajados:', [(SEM[w][1], G, nice(p), ci + 1, t) for w, G, p, ci, t in SIN_DIAS])
print('asignadas por nombre escrito a mano:', [(x['r'], nice(x['p'])) for x in CELDAS if x['via'] != 'fórmula'])
print(f'\nrepeticiones: {n_just} justificadas, {n_real} reales; cruces Juanma: {len(CRUCES)}')
for *_, f in filas:
    if f[8] != 'justificada (falta una persona cada día del ciclo)':
        print(' ', f[1].strftime('%d-%b'), f[2], f[3], f[4], '|', f[5], '|', f[6], '| común:', f[7], '|', f[8])
