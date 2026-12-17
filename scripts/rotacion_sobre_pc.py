"""Rotación del resto de tareas encima de un product care FIJO (el que ha pintado Diego).
  python rotacion_sobre_pc.py ../data/PC_base_Diego.xlsx ../salidas/Calendario_2027_tareas_sobre_PC.xlsx

El PC que hay escrito en CALENDARIO (columnas B = ciclo 1, C = ciclo 2) no se toca. Al resto de cada turno se le pinta,
según cuántos coinciden cada día (contando a quien lleva el PC):
  2 -> PC + carga; 3 -> + varios; 4 -> + encajado; 5 -> + encajado 2; 6 -> + RFID.
Juanma (central, código CM) coincide con la tarde: cuenta también en la tarde y su tarea (salvo el PC) no la puede llevar
nadie de la mañana ni de la tarde ese ciclo.
Se resuelve todo el año de una vez con un MILP (HiGHS):
  - cada día, las tareas que tocan quedan cubiertas (holgura muy cara) y carga/varios/encajado no se repiten el mismo día;
    si dos personas van en días distintos del ciclo pueden compartir tarea («carga jueves» / «carga viernes»);
  - quien va solo el lunes al ciclo 1 lleva encajado 2 o RFID; quien va solo martes o miércoles no lleva tarea salvo que haga falta;
  - no repetir tarea en ciclos seguidos (ni del ciclo 2 al ciclo 1 de la semana siguiente) y, menos, dos ciclos después;
  - en cada tramo de 3 semanas trabajadas (6 ciclos) cada uno pasa por varios, carga y encajado (el PC no cuenta como encajado);
  - cada persona, varios y carga igualados en el año; encajado repartido por igual entre todos.
"""
import sys, os, re, collections, datetime as dt
import numpy as np
from scipy.optimize import milp, LinearConstraint, Bounds
from scipy.sparse import coo_matrix

SRC, OUT = sys.argv[1], sys.argv[2]
_src = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'rotacion_tareas.py'), encoding='utf-8').read()
_src = _src[:_src.index('PC_NIVEL =')]
_argv = sys.argv; sys.argv = ['rotacion_tareas.py', SRC, OUT]
exec(compile(_src, 'rotacion_tareas.py', 'exec'))
sys.argv = _argv
from openpyxl.styles import Font, Alignment

E = lambda k, d: float(os.environ.get(k, d))
W_COB, W_REP, W_REP_EXTRA, W_MISMO = E('W_COB', '5000'), E('W_REP', '1000'), E('W_REP_EXTRA', '200'), E('W_MISMO', '60')
W3, W_UNO, W_FUERA, W_PARTIR = E('W3', '150'), E('W_UNO', '30'), E('W_FUERA', '15'), E('W_PARTIR', '8')
W_EXTRA2, W_VC, W_EQ_E = E('W_EXTRA2', '40'), E('W_VC', '20'), E('W_EQ_E', '30')
TIEMPO = E('TIEMPO', '1200')

L = ['CARGA', 'VARIOS', 'ENCAJADO', 'ENCAJADO 2', 'RFID']
UNICAS = ['CARGA', 'VARIOS', 'ENCAJADO']
NONE = 'NADA'

# ---------- product care fijo, leído de CALENDARIO
cal = wb['CALENDARIO']
pat = re.compile(r'XPD!([A-Z]+)(\d+)="(\w+)"')
lunes2w = {l: i for i, (_, l) in enumerate(SEM)}
FILAS = collections.defaultdict(list)     # (w, grupo, persona) -> [(fila, código)]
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
    if G: FILAS[(cur, G, p)].append((r, m.group(3)))
PC = set()        # (w, G, p, ci)
for (w, G, p), filas in FILAS.items():
    for r, _ in filas:
        for ci, col in enumerate((2, 3)):
            v = cal.cell(r, col).value
            if isinstance(v, str) and v.strip().upper().startswith('PRODUCT CARE'): PC.add((w, G, p, ci))
print('product care fijo (persona-ciclo):', len(PC))

# ---------- huecos (semana, turno, ciclo)
SLOTS = []     # dict
for w in range(len(SEM)):
    gs = grupos_semana(w)
    cm = juanma_cm(w)
    for G, gente in gs.items():
        for ci, c in enumerate(CICLOS):
            pres = {p: ds & set(c) for p, ds in gente.items() if ds & set(c)}
            if not pres: continue
            SLOTS.append(dict(w=w, G=G, ci=ci, pres=pres, pc={p for p in pres if (w, G, p, ci) in PC},
                              cm=(cm & set(c)) if G == 'MAÑANA' and 'JUANMA' in pres else set()))
falta = [(w, G, p, ci) for (w, G, p, ci) in PC if not any(s['w'] == w and s['G'] == G and s['ci'] == ci and p in s['pres'] for s in SLOTS)]
if falta: print('AVISO: PC en quien no trabaja ese ciclo:', falta[:10])
IDX = {(s['w'], s['G'], s['ci']): s for s in SLOTS}

# ---------- variables
var = {}; cost = []; ints = []; KIND = []
def nv(c, key=None, binaria=True, kind='y'):
    i = len(cost); cost.append(c); ints.append(1 if binaria else 0); KIND.append(kind)
    if key is not None: var[key] = i
    return i
rows = []      # (dict idx->coef, lo, hi)
def fila(coefs, lo, hi): rows.append((coefs, lo, hi))

Y = {}         # (slot_id, p, t) -> idx: la persona hace la tarea t algún día del ciclo
Z = {}         # (slot_id, p, día, t) -> idx: la hace ese día
W_DOBLE = E('W_DOBLE', '400')    # dos tareas en el mismo ciclo, repartidas por días (solo si no hay otra forma de cubrir)
for si, s in enumerate(SLOTS):
    act = set().union(*s['pres'].values())
    for p, ds in s['pres'].items():
        if p in s['pc']: continue
        uno = s['ci'] == 0 and len(ds) == 1 and len(act) > 1
        opts = ['ENCAJADO 2', 'RFID'] if (uno and ds == {0}) else list(L)
        if uno and ds != {0}: opts.append(NONE)
        for t in opts:
            c = W_DOBLE
            if uno and t != NONE: c += W_UNO
            if t == 'RFID': c += 3
            Y[(si, p, t)] = nv(c)
            for d in ds:
                Z[(si, p, d, t)] = nv(0)
                fila({Z[(si, p, d, t)]: 1, Y[(si, p, t)]: -1}, -np.inf, 0)
        for d in ds: fila({Z[(si, p, d, t)]: 1 for t in opts}, 1, 1)

def presentes(s, d):
    return [p for p, ds in s['pres'].items() if d in ds]

# cobertura y unicidad por día
for si, s in enumerate(SLOTS):
    act = sorted(set().union(*s['pres'].values()))
    juanma = None
    if s['G'] == 'TARDE':
        sm = IDX.get((s['w'], 'MAÑANA', s['ci']))
        if sm and sm['cm'] and 'JUANMA' not in sm['pc']: juanma = (SLOTS.index(sm), sm['cm'])
    s['juanma'] = juanma
    for d in act:
        pr = presentes(s, d)
        quien = [(si, p) for p in pr if p not in s['pc']]
        if juanma and d in juanma[1]: quien.append((juanma[0], 'JUANMA'))
        lunes_solo = [p for p in pr if s['ci'] == 0 and s['pres'][p] == {0} and len(act) > 1 and p not in s['pc']]
        n = len(pr) - len(lunes_solo) + (1 if juanma and d in juanma[1] else 0)   # quien va solo el lunes: encajado 2 / RFID aparte
        haypc = any(p in s['pc'] for p in pr)
        req = L[:max(0, n - (1 if haypc else 0))]
        s.setdefault('req', {})[d] = req
        for t in L:
            ids_ = [Z[(a, p, d, t)] for a, p in quien if (a, p, d, t) in Z]
            if not ids_:
                if t in req: nv(W_COB, binaria=False, kind='imposible')
                continue
            if t in req:
                sl = nv(W_COB, binaria=False, kind='cob'); fila({**{i: 1 for i in ids_}, sl: 1}, 1, np.inf)
            if t in UNICAS: fila({i: 1 for i in ids_}, -np.inf, 1)
            else:
                ex = nv(W_EXTRA2, binaria=False, kind='extra2'); fila({**{i: 1 for i in ids_}, ex: -1}, -np.inf, 1)
    # tarea que no toca algún día de los que va (p. ej. encajado con solo 3): leve
    for p, ds in s['pres'].items():
        if p in s['pc']: continue
        for d in ds:
            for t in UNICAS:
                if (si, p, d, t) in Z and t not in s['req'].get(d, []): cost[Z[(si, p, d, t)]] += W_FUERA
    # compartir tarea en días distintos del ciclo: leve
    for t in UNICAS:
        ids_ = [Y[(si, p, t)] for p in s['pres'] if (si, p, t) in Y]
        if len(ids_) > 1:
            h = nv(W_PARTIR, binaria=False, kind='partir'); fila({**{i: 1 for i in ids_}, h: -1}, -np.inf, 1)

# Juanma: su tarea (salvo el PC) no la lleva nadie más de la mañana ni de la tarde en ese ciclo, ningún día
JUANMA_CICLO = os.environ.get('JUANMA_CICLO', '1') == '1'   # 0: solo se prohíbe coincidir el mismo día
for si, s in enumerate(SLOTS if JUANMA_CICLO else []):
    if s['G'] != 'MAÑANA' or 'JUANMA' not in s['pres'] or 'JUANMA' in s['pc']: continue
    otros = [(si, p) for p in s['pres'] if p != 'JUANMA' and p not in s['pc']]
    st = IDX.get((s['w'], 'TARDE', s['ci']))
    if st and s['cm']: otros += [(SLOTS.index(st), p) for p in st['pres'] if p not in st['pc']]
    for t in L:
        if (si, 'JUANMA', t) not in Y: continue
        for a, p in otros:
            if (a, p, t) in Y: fila({Y[(si, 'JUANMA', t)]: 1, Y[(a, p, t)]: 1}, -np.inf, 1)

# ---------- por persona y ciclo del año
K = 2 * len(SEM)
POR = collections.defaultdict(lambda: collections.defaultdict(list))   # p -> k -> [(t, idx)]
TRAB = collections.defaultdict(set)    # p -> ciclos en que trabaja (con tarea o PC)
for (si, p, t), i in Y.items():
    if t == NONE: continue
    s = SLOTS[si]; k = 2 * s['w'] + s['ci']
    POR[p][k].append((t, i))
for s in SLOTS:
    for p in s['pres']: TRAB[p].add(2 * s['w'] + s['ci'])
def ids(p, k, t): return [i for tt, i in POR[p].get(k, []) if tt == t]
for p in POR:
    for k in range(K):
        for t in L:
            a = ids(p, k, t)
            if not a: continue
            for dk, w_ in ((1, W_REP if t in UNICAS else W_REP_EXTRA), (2, W_MISMO if t in UNICAS else 0)):
                b = ids(p, k + dk, t)
                if b and w_:
                    r = nv(w_, binaria=False, kind='rep%d' % dk); fila({**{i: 1 for i in a + b}, r: -1}, -np.inf, 1)
    # 3 semanas: 6 ciclos seguidos trabajados -> varios, carga y encajado
    for k0 in range(K - 5):
        win = range(k0, k0 + 6)
        if not all(k in TRAB[p] for k in win): continue
        for t in UNICAS:
            a = [i for k in win for i in ids(p, k, t)]
            m = nv(W3, binaria=False, kind='tres')
            fila({**{i: 1 for i in a}, m: 1}, 1, np.inf)
    # varios y carga igualados en el año
    v = [i for k in POR[p] for i in ids(p, k, 'VARIOS')]; c = [i for k in POR[p] for i in ids(p, k, 'CARGA')]
    dv = nv(W_VC, binaria=False, kind='vc')
    fila({**{i: 1 for i in v}, **{i: -1 for i in c}, dv: -1}, -np.inf, 0)
    fila({**{i: 1 for i in v}, **{i: -1 for i in c}, dv: 1}, 0, np.inf)
# encajado: reparto igual (en proporción a los ciclos con tarea)
LO = nv(0, binaria=False); HI = nv(0, binaria=False)
cost[HI] += W_EQ_E; cost[LO] -= W_EQ_E
for p in POR:
    n = sum(1 for k in TRAB[p])
    if n < 20: continue
    e = [i for k in POR[p] for i in ids(p, k, 'ENCAJADO')]
    f = 100.0 / n
    fila({**{i: f for i in e}, HI: -1}, -np.inf, 0)
    fila({**{i: f for i in e}, LO: -1}, 0, np.inf)

# ---------- resolver
N = len(cost)
data, ri, ci_ = [], [], []
lo, hi = [], []
for r, (cf, a, b) in enumerate(rows):
    for i, x in cf.items(): ri.append(r); ci_.append(i); data.append(x)
    lo.append(a); hi.append(b)
A = coo_matrix((data, (ri, ci_)), shape=(len(rows), N)).tocsr()
ub = np.array([1 if b else np.inf for b in ints], float)
print(f'variables {N} ({sum(ints)} binarias), restricciones {len(rows)}', flush=True)
res = milp(np.array(cost), constraints=LinearConstraint(A, lo, hi), integrality=np.array(ints), bounds=Bounds(0, ub),
           options={'time_limit': TIEMPO, 'mip_rel_gap': E('GAP', '0.005'), 'disp': os.environ.get('DISP') == '1'})
if res.x is not None:
    br = collections.Counter()
    for i, k in enumerate(KIND): br[k] += cost[i] * res.x[i]
    print('coste por tipo:', {k: round(v) for k, v in br.items()})
print('estado:', res.message, '| coste', round(res.fun, 1) if res.x is not None else None, flush=True)
x = res.x
# ---------- mejora por bloques (LNS): se liberan unas semanas y el resto queda fijo
SEMVAR = np.full(len(cost), -1)
for (si, p, t), i in Y.items(): SEMVAR[i] = SLOTS[si]['w']
for (si, p, d, t), i in Z.items(): SEMVAR[i] = SLOTS[si]['w']
c_arr = np.array(cost); I_arr = np.array(ints)
mejor = float(c_arr @ x)
for pasada in range(int(E('PASADAS', '2'))):
    BLO = int(E('BLOQUE', '8'))
    for a in list(range(0, len(SEM), BLO // 2)):
        libre = (SEMVAR < 0) | ((SEMVAR >= a) & (SEMVAR < a + BLO))
        lb = np.where(libre, 0, np.round(x)); ubb = np.where(libre, ub, np.round(x))
        r2 = milp(c_arr, constraints=LinearConstraint(A, lo, hi), integrality=I_arr, bounds=Bounds(lb, ubb),
                  options={'time_limit': E('T_BLOQUE', '60'), 'mip_rel_gap': 0.0})
        if r2.x is not None and c_arr @ r2.x < mejor - 1e-6:
            x = r2.x; mejor = float(c_arr @ x)
    print(f'LNS pasada {pasada + 1}: coste {mejor:.0f}', flush=True)
br = collections.Counter()
for i, k in enumerate(KIND): br[k] += cost[i] * x[i]
print('coste por tipo:', {k: round(v) for k, v in br.items()})
if os.environ.get('DUMP'):
    import pickle; pickle.dump(dict(KIND=KIND,ints=ints,A=A,lo=lo,hi=hi,x=x,Y=Y,Z=Z,SLOTS=SLOTS,cost=cost), open(os.environ['DUMP'],'wb'))

# ---------- asignación
ASIGD = collections.defaultdict(dict)      # (si, p) -> {día: tarea}
for (si, p, d, t), i in Z.items():
    if x[i] > 0.5: ASIGD[(si, p)][d] = t
def tareas_de(si, p): return {t for t in ASIGD.get((si, p), {}).values() if t != NONE}
DIA = ['lunes', 'martes', 'miércoles', 'jueves', 'viernes']
def dias_txt(ds):
    ds = [DIA[d] for d in sorted(ds)]
    return ds[0] if len(ds) == 1 else ', '.join(ds[:-1]) + ' y ' + ds[-1]
def etiqueta(si, p):
    dd = ASIGD.get((si, p), {})
    por_t = collections.defaultdict(set)
    for d, t in dd.items():
        if t != NONE: por_t[t].add(d)
    if not por_t: return None
    s = SLOTS[si]
    partes = []
    for t, ds in sorted(por_t.items(), key=lambda kv: min(kv[1])):
        compartida = t in UNICAS and any(q != p and t in tareas_de(si, q) for q in s['pres'])
        if len(por_t) > 1 or compartida: partes.append(t.lower() + ' ' + dias_txt(ds))
        else: partes.append(t.lower())
    return ' / '.join(partes)

# comprobaciones
sin_cubrir = []; dobles = 0
for si, s in enumerate(SLOTS):
    for p in s['pres']:
        if len(tareas_de(si, p)) > 1: dobles += 1
    for d, req in s.get('req', {}).items():
        tiene = [ASIGD.get((si, p), {}).get(d) for p in presentes(s, d) if p not in s['pc']]
        if s['juanma'] and d in s['juanma'][1]: tiene.append(ASIGD.get((s['juanma'][0], 'JUANMA'), {}).get(d))
        for t in req:
            if t not in tiene: sin_cubrir.append((SEM[s['w']][1] + dt.timedelta(d), s['G'], t))
cruces = 0
for si, s in enumerate(SLOTS):
    if JUANMA_CICLO and s['G'] == 'MAÑANA' and 'JUANMA' in s['pres'] and 'JUANMA' not in s['pc']:
        tj = tareas_de(si, 'JUANMA')
        st = IDX.get((s['w'], 'TARDE', s['ci']))
        otros = [(si, p) for p in s['pres'] if p != 'JUANMA'] + ([(SLOTS.index(st), p) for p in st['pres']] if st and s['cm'] else [])
        cruces += sum(1 for a, p in otros if tj & tareas_de(a, p))
for si, s in (enumerate(SLOTS) if not JUANMA_CICLO else []):
    if s['juanma']:
        dj = ASIGD.get((s['juanma'][0], 'JUANMA'), {})
        for p, ds in s['pres'].items():
            for d in ds & s['juanma'][1]:
                if dj.get(d) not in (None, NONE) and ASIGD.get((si, p), {}).get(d) == dj.get(d): cruces += 1
reps = sum(1 for p in POR for k in range(K - 1) for t in UNICAS if any(x[i] > .5 for i in ids(p, k, t)) and any(x[i] > .5 for i in ids(p, k + 1, t)))
tramos = 0
for p in POR:
    for k0 in range(K - 5):
        win = range(k0, k0 + 6)
        if all(k in TRAB[p] for k in win):
            for t in UNICAS:
                if not any(x[i] > .5 for k in win for i in ids(p, k, t)): tramos += 1
print(f'dos tareas en un ciclo {dobles} | sin cubrir {len(sin_cubrir)} | cruces con Juanma {cruces} | repeticiones seguidas {reps} | tramos de 3 semanas sin V/C/E {tramos}')
for f, G, t in sin_cubrir[:25]: print('   sin cubrir', f.strftime('%a %d-%b'), G, t)

# ---------- escribir (el PC no se toca)
BOLD = Font(name='Calibri', size=9, bold=True)
escritas = 0
for si, s in enumerate(SLOTS):
    for p in s['pres']:
        if p in s['pc']: continue
        filas = FILAS.get((s['w'], s['G'], p), [])
        if not filas: continue
        if p == 'JUANMA' and any(cod == 'CM' for _, cod in filas): filas = [f for f in filas if f[1] == 'CM']
        r = filas[0][0]
        cell = cal.cell(r, 2 + s['ci'])
        if isinstance(cell.value, str) and cell.value.strip().upper().startswith('PRODUCT CARE'): continue
        cell.value = etiqueta(si, p); cell.font = BOLD
        cell.alignment = Alignment(horizontal='center', vertical='center'); escritas += 1
wb.save(OUT)
print('celdas escritas', escritas, '->', OUT)

# resumen por persona
cnt = collections.defaultdict(collections.Counter)
for (si, p) in ASIGD:
    for t in tareas_de(si, p): cnt[p][t] += 1
for (w, G, p, ci) in PC: cnt[p]['PC'] += 1
print(f"{'persona':18} {'PC':>4} {'carga':>6} {'varios':>6} {'encaj':>6} {'enc2':>5} {'rfid':>5}  (ciclos)")
for p in sorted(cnt, key=nice):
    c = cnt[p]; print(f"{nice(p):18} {c['PC']:4} {c['CARGA']:6} {c['VARIOS']:6} {c['ENCAJADO']:6} {c['ENCAJADO 2']:5} {c['RFID']:5}")

if os.environ.get('DEBUG'):
    for f, G, t in sin_cubrir[:8]:
        w = lunes2w[f - dt.timedelta(f.weekday())]; ci = 0 if f.weekday() < 3 else 1
        si = SLOTS.index(IDX[(w, G, ci)]); s = SLOTS[si]
        print(f, G, t, 'req', s['req'], 'pc', s['pc'], 'juanma', s['juanma'])
        for p, ds in s['pres'].items(): print('    ', nice(p), sorted(ds), ASIGD.get((si, p)))
        if s['juanma']: print('     JUANMA cm', s['juanma'][1], ASIGD.get((s['juanma'][0], 'JUANMA')))
