"""Quita los repartos por días del ciclo 1 (columna B): a cada persona con «tarea lunes…» o «tarea … / tarea …» se le deja
una sola tarea para todo el ciclo, la que mejor le encaja en su rotación. El resto de celdas no se toca.
  python quitar_dias_c1.py ENTRADA.xlsx SALIDA.xlsx
"""
import sys, os, re, itertools, collections, datetime as dt
SRC, OUT = sys.argv[1], sys.argv[2]
_src = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'rotacion_tareas.py'), encoding='utf-8').read()
_src = _src[:_src.index('PC_NIVEL =')]
_argv = sys.argv; sys.argv = ['rotacion_tareas.py', SRC, OUT]
exec(compile(_src, 'rotacion_tareas.py', 'exec'))
sys.argv = _argv

L = ['CARGA', 'VARIOS', 'ENCAJADO', 'ENCAJADO 2', 'RFID']
DIAS = re.compile(r'\b(LUNES|MARTES|MI[EÉ]RCOLES|JUEVES|VIERNES)\b')
def tareas_txt(v):
    if not isinstance(v, str) or not v.strip(): return []
    out = []
    for parte in v.upper().split(' / '):
        t = re.sub(r'(\s*(,|\bY\b|LUNES|MARTES|MI[EÉ]RCOLES|JUEVES|VIERNES))+$', '', parte.strip()).strip()
        out.append(t)
    return out

cal = wb['CALENDARIO']
pat = re.compile(r'XPD!([A-Z]+)(\d+)="(\w+)"')
lunes2w = {l: i for i, (_, l) in enumerate(SEM)}
CELDA = {}     # (w, G, p) -> fila
cur = None
for r in range(1, cal.max_row + 1):
    v = cal.cell(r, 4).value
    if isinstance(v, dt.datetime): cur = lunes2w.get(v.date()); continue
    if cur is None: continue
    m = None
    for c in range(4, 11):
        v = cal.cell(r, c).value
        if isinstance(v, str) and v.startswith('='):
            m = pat.search(v)
            if m: break
    if not m: continue
    p, _ = persona_col(column_index_from_string(m.group(1)))
    G = GRUPO.get(m.group(3))
    if not G: continue
    if (cur, G, p) in CELDA and not (p == 'JUANMA' and m.group(3) == 'CM'): continue
    if any(isinstance(cal.cell(r, c).value, str) and cal.cell(r, c).value.strip() for c in (2, 3)) or (cur, G, p) not in CELDA:
        CELDA[(cur, G, p)] = r

def txt(w, G, p, ci):
    r = CELDA.get((w, G, p))
    return cal.cell(r, 2 + ci).value if r else None

# historia de cada persona: ciclo k = 2w + ci -> tareas
HIST = collections.defaultdict(dict)
for (w, G, p), r in CELDA.items():
    for ci in (0, 1):
        ts = tareas_txt(cal.cell(r, 2 + ci).value)
        if ts: HIST[p][2 * w + ci] = set(ts)

def coste(p, k, t):
    h = HIST[p]
    c = 0
    for dk, pen in ((-1, 1000), (1, 1000), (-2, 60), (2, 60)):
        if t in h.get(k + dk, set()): c += pen
    # cuanto más tiempo sin hacerla, mejor
    atras = next((d for d in range(1, 12) if t in h.get(k - d, set())), 12)
    alante = next((d for d in range(1, 12) if t in h.get(k + d, set())), 12)
    if t in ('CARGA', 'VARIOS', 'ENCAJADO'): c -= 10 * min(atras, alante)
    return c

cambios = []
for w in range(len(SEM)):
    for G in ('MAÑANA', 'TARDE', 'NOCHE'):
        gente = grupos_semana(w).get(G, {})
        pres = [p for p, ds in gente.items() if ds & {0, 1, 2}]
        afect = [p for p in pres if isinstance(txt(w, G, p, 0), str) and (DIAS.search(txt(w, G, p, 0).upper()) or ' / ' in txt(w, G, p, 0))]
        if not afect: continue
        usadas = set()
        for p in pres:
            if p in afect: continue
            usadas |= set(tareas_txt(txt(w, G, p, 0)))
        # Juanma: su tarea no se repite en mañana ni tarde, y él no coge la de la tarde
        prohib_j = set()
        if G == 'TARDE':
            j = tareas_txt(txt(w, 'MAÑANA', 'JUANMA', 0))
            if j and j[0] != 'PRODUCT CARE': usadas |= set(j)
        if G == 'MAÑANA' and 'JUANMA' in afect:
            for q in grupos_semana(w).get('TARDE', {}):
                prohib_j |= set(tareas_txt(txt(w, 'TARDE', q, 0))) - {'PRODUCT CARE'}
        libres = [t for t in L if t not in usadas]
        k = 2 * w
        mejor = None
        for perm in itertools.permutations(libres, len(afect)):
            if any(p == 'JUANMA' and t in prohib_j for p, t in zip(afect, perm)): continue
            c = sum(coste(p, k, t) for p, t in zip(afect, perm)) + 5 * sum(L.index(t) for t in perm)
            c += 400 * sum(1 for t in libres[:len(afect)] if t in ('CARGA', 'VARIOS', 'ENCAJADO') and t not in perm)
            if mejor is None or c < mejor[0]: mejor = (c, perm)
        for p, t in zip(afect, mejor[1]):
            r = CELDA[(w, G, p)]
            cambios.append((SEM[w][1], G, nice(p), cal.cell(r, 2).value, t.lower()))
            cal.cell(r, 2).value = t.lower()
            HIST[p][k] = {t}
if 'Cambios ciclo 1' in wb.sheetnames: del wb['Cambios ciclo 1']
hc = wb.create_sheet('Cambios ciclo 1', 1)
hc.append(['Semana (lunes)', 'Turno', 'Persona', 'Antes', 'Ahora'])
for l, G, p, a, b in cambios: hc.append([l.strftime('%d/%m/%Y'), G, p, a, b])
for col, wd in zip('ABCDE', (14, 10, 18, 48, 14)): hc.column_dimensions[col].width = wd
from openpyxl.styles import Font as _F
for c in hc[1]: c.font = _F(bold=True)
wb.save(OUT)
print('celdas cambiadas en el ciclo 1:', len(cambios))
for l, G, p, a, b in cambios: print(f'  {l.strftime("%d-%b")} {G:7} {p:18} {a!s:45} -> {b}')
