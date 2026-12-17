"""Añade las tareas del fin de semana (columna K) a una rotación anual sin tocar las de entre semana.
- Si el finde del turno (mañana o tarde) lo trabaja uno solo: varios.
- Si lo trabajan dos: uno varios y otro carga, eligiendo quién hace cada una para tapar los huecos más largos
  (ciclos trabajados sin hacer esa tarea alrededor de ese finde).
Las tareas del finde no cuentan como repetición; solo compensan las distancias.
  python anadir_finde.py ROTACION.xlsx salida.xlsx"""
import sys, re, copy, collections, datetime as dt
SRC, OUT = sys.argv[1:3]
from comparar_excels_tareas import base_calendario, leer_tareas
import openpyxl
from openpyxl.styles import Font, Alignment
from openpyxl.utils import column_index_from_string

g = base_calendario('../data/Calendario_2027_tareas_A_finde.xlsx')
SEM, CIC = g['SEM'], g['CICLOS']
a = leer_tareas(SRC, g, False)

# secuencia de cada persona: (orden, tarea); entre semana ciclo 1 = 2w, ciclo 2 = 2w+1, finde = 2w+1.5
seq = collections.defaultdict(list)
for (w, G, q), ts in a.items():
    for ci in (0, 1):
        if ts[ci]: seq[q].append((2 * w + ci, ts[ci]))
trab = collections.defaultdict(set)          # ciclos trabajados (para contar distancias)
for w in range(len(SEM)):
    for G, ge in g['grupos_semana'](w).items():
        for q, ds in ge.items():
            for ci, d in enumerate(CIC):
                if ds & set(d): trab[q].add(2 * w + ci)


def hueco(q, t, pos):
    """ciclos trabajados sin hacer t entre la última vez antes de pos y la siguiente después"""
    antes = [o for o, x in seq[q] if x == t and o < pos]
    despues = [o for o, x in seq[q] if x == t and o > pos]
    o0 = max(antes) if antes else -1
    o1 = min(despues) if despues else 10 ** 6
    return sum(1 for c in trab[q] if o0 < c < o1)


finde = {}                                   # (w, G, q) -> tarea
for w in range(len(SEM)):
    pos = 2 * w + 1.5
    for G, fs in g['finde_semana'](w).items():
        gente = sorted(fs)
        if not gente: continue
        n = max(sum(1 for q in fs if d in fs[q]) for d in (5, 6))
        if n <= 1 or len(gente) == 1:
            for q in gente: finde[(w, G, q)] = 'VARIOS'
            continue
        # dos (o más): varios y carga a quien más tiempo lleva sin ellas
        mejor = None
        for q1 in gente:
            for q2 in gente:
                if q1 == q2: continue
                v = hueco(q1, 'VARIOS', pos) + hueco(q2, 'CARGA', pos)
                if mejor is None or v > mejor[0]: mejor = (v, q1, q2)
        _, qv, qc = mejor
        finde[(w, G, qv)] = 'VARIOS'; finde[(w, G, qc)] = 'CARGA'
        for q in gente:
            if q not in (qv, qc): finde[(w, G, q)] = 'VARIOS'
    for (ww, G, q), t in finde.items():
        if ww == w: seq[q].append((pos, t))

# escribir en la columna K (fila de la persona cuyo sábado/domingo es de ese turno)
wb = openpyxl.load_workbook(SRC)
cal = wb['CALENDARIO']
pat = re.compile(r'XPD!([A-Z]+)(\d+)="(\w+)"')
lunes2w = {l: i for i, (_, l) in enumerate(SEM)}
BOLD = Font(name='Calibri', size=9, bold=True)
cur = None; puestas = set()
for r in range(1, cal.max_row + 1):
    v4 = cal.cell(r, 4).value
    if isinstance(v4, dt.datetime):
        cur = lunes2w.get(v4.date())
        for rr in (r, r + 1):          # cabecera: mismo formato que ciclo 2
            src, dst = cal.cell(rr, 3), cal.cell(rr, 11)
            dst.value = 'MAÑANA' if rr == r else 'FIN DE SEMANA'
            dst.font = copy.copy(src.font); dst.fill = copy.copy(src.fill); dst.border = copy.copy(src.border)
            dst.alignment = Alignment(horizontal='center', vertical='center')
        continue
    if cur is None: continue
    if isinstance(cal.cell(r, 4).value, str) and cal.cell(r, 4).value.strip().upper() == 'TARDE':
        src, dst = cal.cell(r, 2), cal.cell(r, 11)
        dst.value = 'TARDE'; dst.font = copy.copy(src.font); dst.fill = copy.copy(src.fill); dst.border = copy.copy(src.border)
        dst.alignment = Alignment(horizontal='center', vertical='center')
    for c in (9, 10):
        v = cal.cell(r, c).value
        m = pat.search(v) if isinstance(v, str) else None
        if not m: continue
        q = g['persona_col'](column_index_from_string(m.group(1)))[0]; G = g['GRUPO'].get(m.group(3))
        k = (cur, G, q)
        if k in finde and k not in puestas and g['trabajo'][cur][q].get(c - 4) == m.group(3):
            cell = cal.cell(r, 11, finde[k].lower()); cell.font = BOLD
            cell.alignment = Alignment(horizontal='center', vertical='center'); puestas.add(k)
        break
wb.save(OUT)
falta = [k for k in finde if k not in puestas]
cnt = collections.Counter(finde.values())
print('findes con tarea', len(finde), dict(cnt), 'escritas', len(puestas), 'sin fila', falta[:5], len(falta))
