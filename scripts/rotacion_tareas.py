"""Rotación de tareas de los apoyos sobre la planificación anual 2027 (Excel PUNTEAR: hoja oculta XPD + hoja CALENDARIO).
  python rotacion_tareas.py ../data/Calendario_2027_PUNTEAR.xlsx ../salidas/Calendario_2027_tareas.xlsx

Reglas (pactadas con Diego):
- Cada turno reparte sus tareas por separado: mañana (M, con Juanma central incluido), tarde (T) y noche (N).
- Ciclo 1 = lunes a miércoles (columna B), ciclo 2 = jueves y viernes (columna C). Quien solo va el fin de semana no lleva tarea.
- Tareas según cuántos coinciden (el día de más gente del ciclo): 2 -> Varios, Carga; 3 -> + Encajado; 4 -> + Product care;
  5 -> + Encajado 2; 6 -> + RFID. Lo que se absorbe (Encajado con 2, Product care con 3) no se pinta.
- Todos los que van algún día del ciclo llevan tarea; las importantes (Varios, Carga, Encajado, Product care) se dan antes a
  quien va el ciclo completo; a quien va solo parte del ciclo, mejor Encajado 2 o RFID.
- Product care: una persona que trabaje los 5 días (lunes a viernes) en ese turno y lo mantiene toda la semana. En la mañana lo
  puede llevar Juanma (entonces nadie más de la mañana); la tarde siempre tiene su Product care si son 4 o más.
- Product care: si no hay nadie de 5 días, alguien de L-M-J-V (está en los dos ciclos); si nadie está en los dos ciclos, no se fuerza
  y esa tarea pasa a Encajado 2. Nadie se aleja más de una semana de PC (5 días; en la tarde, 40 h) de lo que le toca por sus días.
- Entre ciclo 1 y 2 se cambia de tarea (salvo Product care) y no se repite tarea de una semana a la siguiente.
- Variedad: en 2–3 semanas seguidas cada uno debe pasar por las distintas tareas del apoyo (se castiga repetir una tarea en los
  5 ciclos siguientes, más cuanto más cerca).
- Reparto lo más igualado posible a lo largo del año (por días), dentro de cada turno y en el total de cada persona.
- Product care de la tarde se cuenta también en horas: 5 h los días que Juanma lleva Product care (él cubre hasta las 18:00) y 8 h el resto.
- Solo cuenta la planificación de XPD; lo escrito a mano en CALENDARIO no se tiene en cuenta.
"""
import sys, re, random, itertools, collections, datetime as dt, copy
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter, column_index_from_string

SRC, OUT = sys.argv[1], sys.argv[2]
SEED_TRIES = int(sys.argv[3]) if len(sys.argv) > 3 else 60
MODO = sys.argv[4] if len(sys.argv) > 4 else 'anual'      # 'anual': manda el reparto del año; 'norepetir': manda no repetir
# rep: misma tarea en el ciclo siguiente; mismo: dos ciclos después (≈ mismo ciclo de la semana anterior);
# var: 3 a 5 ciclos después (dentro de 2–3 semanas), para que en ese tiempo se pase por todas las tareas
PESOS = {'anual': dict(rep=6, mismo=3, var=0.4, iters=600000, g_ult=60, g_mismo=25, g_var=4),
         'norepetir': dict(rep=400, mismo=60, var=8, iters=600000, g_ult=100000, g_mismo=3000, g_var=200),
         'fijos': dict(rep=12, mismo=5, var=0.8, iters=900000, g_ult=60, g_mismo=25, g_var=4)}[MODO]
VENTANA = 5        # ciclos hacia atrás/adelante que se miran para la variedad (≈ 2–3 semanas)
def dist_pen(d, a, b, c):
    return a if d == 1 else b if d == 2 else c if d <= VENTANA else 0
# Prioridad de cada persona (modo 'fijos'): Juanma marca la mañana y la tarde (su PC), luego Chema y la noche fija,
# después la tarde fija; los que rotan se adaptan a ellos y sus porcentajes pueden quedar peor.
ROTAN = {'ESTHER', 'DAVID P', 'DIEGO ARMANDO', 'LORENA', 'BEA', 'DENIA'}
PRIO_FIJOS = {'JUANMA': 6, 'CHEMA': 4, 'ARMANDO': 4, 'RUBEN S': 4, 'JUANMA V': 4,
              'MICHEL': 2.5, 'ALFREDO': 2.5, 'IRENE': 2.5, 'SOFIA': 2.5}
def objetivo_pc(p):
    # el product care no lo quiere nadie. En 'fijos' los fijos llevan algo menos de lo que les toca (sin pasar de una semana)
    if MODO != 'fijos': return 0
    return -0.7 if p == 'JUANMA' else -0.5 if prio(p) >= 4 else -0.3 if prio(p) >= 2 else 0
def prio(p):
    if MODO != 'fijos': return 1
    return PRIO_FIJOS.get(p, 0.3 if p in ROTAN else 1)
TAREAS = ['VARIOS', 'CARGA', 'ENCAJADO', 'PRODUCT CARE', 'ENCAJADO 2', 'RFID']
IMPORTANTES = {'VARIOS', 'CARGA', 'ENCAJADO', 'PRODUCT CARE'}
GRUPO = {'M': 'MAÑANA', 'CM': 'MAÑANA', 'T': 'TARDE', 'N': 'NOCHE'}
CICLOS = [(0, 1, 2), (3, 4)]
NICE = {'DAVID P': 'David P', 'DIEGO ARMANDO': 'Diego', 'JUANMA': 'Juanma (central)', 'JUANMA V': 'Juanma V', 'RUBEN S': 'Rubén S', 'SOFIA': 'Sofía'}
nice = lambda p: NICE.get(p, p.title())

wb = openpyxl.load_workbook(SRC)
X = wb['XPD']
starts = {c: X.cell(1, c).value.strip().upper() for c in range(1, X.max_column + 1) if isinstance(X.cell(1, c).value, str)}
starts = dict(sorted(starts.items()))
def persona_col(ci):
    p = None
    for c, n in starts.items():
        if c <= ci: p = n
    return p, ci - [c for c in starts if c <= ci][-1]
base = dt.date(1899, 12, 30)
SEM = []      # (fila XPD, lunes)
for r in range(4, X.max_row + 1):
    a = X.cell(r, 1).value
    if isinstance(a, (int, float)): SEM.append((r, base + dt.timedelta(int(a))))
# trabajo[w][persona] = {día(0-6): código}
trabajo = []
for r, lunes in SEM:
    d = collections.defaultdict(dict)
    for c0, p in starts.items():
        for k in range(7):
            v = X.cell(r, c0 + k).value
            if isinstance(v, str) and v.strip(): d[p][k] = v.strip().upper()
    trabajo.append(d)

def grupos_semana(w):
    """grupo -> {persona: set(días laborables)}"""
    g = collections.defaultdict(dict)
    for p, dias in trabajo[w].items():
        lab = {k: c for k, c in dias.items() if k < 5 and c in GRUPO}
        porg = collections.defaultdict(set)
        for k, c in lab.items(): porg[GRUPO[c]].add(k)
        for G, ds in porg.items(): g[G][p] = ds
    return g

def candidatos_pc(gente):
    """Quién puede llevar el Product care: alguien de 5 días; si no hay, alguien de L-M-J-V (está en los dos ciclos);
    si no, quien más días tenga estando en los dos ciclos. Si nadie está en los dos ciclos, no se fuerza PC."""
    cinco = [p for p, ds in gente.items() if len(ds) == 5]
    if cinco: return cinco
    ambos = {p: ds for p, ds in gente.items() if ds & {0, 1, 2} and ds & {3, 4}}
    lmjv = [p for p, ds in ambos.items() if {0, 1, 3, 4} <= ds]
    if lmjv: return lmjv
    if not ambos: return []
    m = max(len(ds) for ds in ambos.values())
    return [p for p, ds in ambos.items() if len(ds) == m]

def tareas_para(n, slots):
    base = ['VARIOS'] if n <= 1 else TAREAS[:min(n, 6)]
    extra = ['ENCAJADO 2', 'RFID'] if 'ENCAJADO 2' not in base else (['RFID'] if 'RFID' not in base else [])
    lst = list(base)
    while len(lst) < slots: lst.append(extra.pop(0) if extra else 'ENCAJADO 2')
    return lst

def plan_pc(seed=0):
    """Reparte el Product care de todo el año por turnos: primero la mañana (para saber cuándo lo lleva Juanma),
    luego noche y tarde. Iguala la carga (días; en la tarde, horas) en proporción a las semanas de cada uno en el turno
    y evita repetir dos semanas seguidas."""
    rnd = random.Random(seed); plan = {}; jdias = {}
    sem_en = collections.Counter()
    nec = {}
    for w in range(len(SEM)):
        G = grupos_semana(w)
        for grupo, gente in G.items():
            for p in gente: sem_en[(grupo, p)] += 1
            info = []
            for dias in CICLOS:
                pres = {p: ds & set(dias) for p, ds in gente.items() if ds & set(dias)}
                n = max((sum(1 for p in pres if d in pres[p]) for d in dias), default=0)
                info.append((pres, n))
            if any('PRODUCT CARE' in tareas_para(n, len(pres)) for pres, n in info):
                cand = candidatos_pc(gente)
                if not cand: continue
                dias_pc = {p: set().union(*[pres[p] for pres, n in info if p in pres and 'PRODUCT CARE' in tareas_para(n, len(pres))]) for p in cand}
                nec[(w, grupo)] = dias_pc
    dias_en = collections.Counter()
    for w in range(len(SEM)):
        for grupo, gente in grupos_semana(w).items():
            for p, ds in gente.items(): dias_en[(grupo, p)] += len(ds)
    for grupo in ('MAÑANA', 'NOCHE', 'TARDE'):
        semanas = [w for (w, g) in nec if g == grupo]
        if not semanas: continue
        def peso(w, p):
            ds = nec[(w, grupo)][p]
            if grupo == 'TARDE': return sum(5 if d in jdias.get(w, set()) else 8 for d in ds)
            return len(ds)
        UNIDAD = 40 if grupo == 'TARDE' else 5          # una semana de PC: 5 días (en la tarde, 40 h)
        gente_g = sorted({p for w in semanas for p in nec[(w, grupo)]})
        carga = collections.Counter(); asignado = {}
        cdias = collections.Counter()                    # días de PC (en la tarde se igualan días y horas)
        def justo(cg, unidad):
            """lo que le toca a cada uno: el total repartido según sus días en el turno (y, en 'fijos', algo menos a los fijos)"""
            tot = sum(cg.values()); dd = sum(dias_en[(grupo, q)] for q in gente_g)
            base = {q: tot * dias_en[(grupo, q)] / dd for q in gente_g}
            quita = {q: -objetivo_pc(q) * unidad for q in gente_g}
            resto = [q for q in gente_g if quita[q] == 0 and dias_en[(grupo, q)] >= 40]
            extra = sum(quita.values()) / max(sum(dias_en[(grupo, q)] for q in resto), 1)
            return {q: base[q] - quita[q] + (extra * dias_en[(grupo, q)] if q in resto else 0) for q in gente_g}
        def desv(cg, unidad):
            j = justo(cg, unidad); c = 0
            for q in gente_g:
                d = (cg[q] - j[q]) / unidad
                c += d * d + 200 * max(0, abs(d) - 0.7) ** 2      # nadie más de una semana lejos de lo suyo
            return c
        def obj():
            cons = sum((3 if asignado[w] == 'JUANMA' else 1) for w in asignado if asignado.get(w + 1) == asignado[w])
            c = desv(carga, UNIDAD) + 0.5 * cons
            if grupo == 'TARDE': c += desv(cdias, 5)
            return c
        for w in sorted(semanas, key=lambda w: (len(nec[(w, grupo)]), rnd.random())):
            def c0(q):
                v = (carga[q] + peso(w, q)) / max(dias_en[(grupo, q)], 1) * (1 - 0.15 * objetivo_pc(q))
                if asignado.get(w - 1) == q or asignado.get(w + 1) == q: v *= 1.5
                return v + rnd.random() * 1e-6
            q = min(nec[(w, grupo)], key=c0); asignado[w] = q; carga[q] += peso(w, q); cdias[q] += len(nec[(w, grupo)][q])
        best = obj()
        for _ in range(30000):
            w = rnd.choice(semanas); old = asignado[w]; new = rnd.choice(list(nec[(w, grupo)]))
            if new == old: continue
            carga[old] -= peso(w, old); carga[new] += peso(w, new); asignado[w] = new
            cdias[old] -= len(nec[(w, grupo)][old]); cdias[new] += len(nec[(w, grupo)][new])
            o = obj()
            if o <= best: best = o
            else:
                carga[new] -= peso(w, new); carga[old] += peso(w, old); asignado[w] = old
                cdias[new] -= len(nec[(w, grupo)][new]); cdias[old] += len(nec[(w, grupo)][old])
        for w, q in asignado.items():
            plan[(w, grupo)] = q
            if grupo == 'MAÑANA' and q == 'JUANMA': jdias[w] = nec[(w, grupo)][q]
    return plan

PLAN_PC = plan_pc()

def resolver(seed):
    rnd = random.Random(seed)
    cnt_g = collections.defaultdict(lambda: collections.Counter())    # (grupo, persona) -> tarea -> días
    cnt_a = collections.defaultdict(collections.Counter)                # persona -> tarea -> días
    tot_g = collections.Counter(); tot_a = collections.Counter()
    pc_horas = collections.Counter()                                    # persona -> horas de PC en la tarde
    previo = collections.defaultdict(set)                               # persona -> tareas de la semana anterior
    hist = collections.defaultdict(list)                                # persona -> [(semana, tarea)] de sus ciclos, en orden
    asig = {}                                                           # (w, grupo, persona) -> [t1, t2]
    jpc = {}                                                            # w -> días en que Juanma lleva PC
    for w in range(len(SEM)):
        G = grupos_semana(w); ahora = collections.defaultdict(set)
        for grupo in ('MAÑANA', 'NOCHE', 'TARDE'):        # tarde la última: depende de si Juanma lleva PC
            gente = G.get(grupo, {})
            if not gente: continue
            info = []
            for ci, dias in enumerate(CICLOS):
                pres = {p: ds & set(dias) for p, ds in gente.items() if ds & set(dias)}
                n = max((sum(1 for p in pres if d in pres[p]) for d in dias), default=0)
                info.append((pres, n))
            # Product care de la semana
            necesita = any('PRODUCT CARE' in tareas_para(n, len(pres)) for pres, n in info)
            pc = PLAN_PC.get((w, grupo))
            if necesita and pc is None:
                cand = candidatos_pc(gente)
                def coste_pc(p):
                    if grupo == 'TARDE': return pc_horas[p] / max(tot_g[(grupo, p)], 1) + (5 if 'PRODUCT CARE' in previo[p] else 0) + rnd.random() * 0.01
                    return cnt_g[(grupo, p)]['PRODUCT CARE'] / max(tot_g[(grupo, p)], 1) + (5 if 'PRODUCT CARE' in previo[p] else 0) + rnd.random() * 0.01
                pc = min(cand, key=coste_pc) if cand else None
            for ci, (pres, n) in enumerate(info):
                if not pres: continue
                gentes = list(pres); lst = tareas_para(n, len(gentes))
                activos = set().union(*pres.values())   # días del ciclo en que trabaja alguien del turno (sin festivos ni cierres)
                uno = {p: ci == 0 and len(pres[p]) == 1 and len(activos) > 1 for p in gentes}   # viene 1 día al ciclo 1: nada importante
                elig = sum(1 for p in gentes if not uno[p])
                imp = [t for t in lst if t in IMPORTANTES]
                while len(imp) > elig:                    # no hay bastantes para las importantes: la menos prioritaria se absorbe
                    t = imp.pop(); i = lst.index(t); lst[i] = 'ENCAJADO 2' if 'ENCAJADO 2' not in lst else 'RFID'
                if 'PRODUCT CARE' in lst and pc not in pres:     # nadie válido para el PC: no se fuerza
                    lst[lst.index('PRODUCT CARE')] = 'ENCAJADO 2' if 'ENCAJADO 2' not in lst else 'RFID'
                fijo = {}
                if pc in pres:
                    if 'PRODUCT CARE' in lst: fijo[pc] = 'PRODUCT CARE'
                    elif 'ENCAJADO' in lst: fijo[pc] = 'ENCAJADO'     # con 3 absorbe el PC
                resto_t = list(lst)
                for p, t in fijo.items(): resto_t.remove(t)
                resto_p = [p for p in gentes if p not in fijo]
                rnd.shuffle(resto_p)
                completo = {p: pres[p] >= activos for p in gentes}
                def coste(p, t):
                    key = (grupo, p)
                    c = 100 * cnt_g[key][t] / max(tot_g[key], 1) + 40 * cnt_a[p][t] / max(tot_a[p], 1)
                    if ci == 1 and asig.get((w, grupo, p), [None])[0] == t and t != 'PRODUCT CARE': c += 100000
                    if t != 'PRODUCT CARE':        # variedad: no repetir en el ciclo siguiente, ni en las 2–3 semanas siguientes
                        for d, (ww, tt) in enumerate(reversed(hist[p][-VENTANA:]), 1):
                            if tt == t and (d == 1 or w - ww <= 2): c += dist_pen(d, PESOS['g_ult'], PESOS['g_mismo'], PESOS['g_var'])
                    if not completo[p] and t in IMPORTANTES: c += 150
                    if completo[p] and t not in IMPORTANTES and any(not completo[q] for q in resto_p): c += 60
                    if t == 'PRODUCT CARE': c += 1000      # el PC solo para quien lo lleva toda la semana
                    c *= prio(p)
                    if uno[p] and t in IMPORTANTES: c += 10 ** 6
                    return c
                mejor = None
                for perm in itertools.permutations(resto_t, len(resto_p)) if len(resto_p) <= 7 else [tuple(resto_t[:len(resto_p)])]:
                    s = sum(coste(p, t) for p, t in zip(resto_p, perm))
                    if mejor is None or s < mejor[0]: mejor = (s, perm)
                elec = dict(fijo); elec.update(zip(resto_p, mejor[1]))
                for p, t in elec.items():
                    asig.setdefault((w, grupo, p), [None, None])[ci] = t
                    nd = len(pres[p])
                    cnt_g[(grupo, p)][t] += nd; cnt_a[p][t] += nd; tot_g[(grupo, p)] += nd; tot_a[p] += nd
                    ahora[p].add(t); hist[p].append((w, t))
                    if t == 'PRODUCT CARE':
                        if grupo == 'MAÑANA' and p == 'JUANMA': jpc.setdefault(w, set()).update(pres[p])
                        if grupo == 'TARDE':
                            pc_horas[p] += sum(5 if d in jpc.get(w, set()) else 8 for d in pres[p])
        previo = ahora
    return asig, cnt_g, cnt_a, pc_horas, jpc

def puntuacion(cnt_g):
    # desigualdad: para cada turno y tarea, rango de porcentajes entre los habituales del turno
    s = 0
    porg = collections.defaultdict(list)
    for (g, p), c in cnt_g.items():
        tot = sum(c.values())
        if tot >= 40: porg[g].append((p, c, tot))
    for g, lst in porg.items():
        for t in TAREAS:
            vals = [100 * c[t] / tot for p, c, tot in lst]
            if vals: s += max(vals) - min(vals)
            if MODO == 'fijos':      # aquí cuenta sobre todo cómo quedan los fijos
                vf = [100 * c[t] / tot for p, c, tot in lst if prio(p) >= 2]
                if len(vf) > 1: s += 4 * (max(vf) - min(vf))
    return s

mejor = None
for seed in range(SEED_TRIES):
    r = resolver(seed); sc = puntuacion(r[1])
    if mejor is None or sc < mejor[0]: mejor = (sc, seed, r)
sc, seed, (asig, cnt_g, cnt_a, pc_horas, jpc) = mejor
print('mejor semilla', seed, 'desigualdad', round(sc, 1))

# ---------- mejora del reparto anual intercambiando tareas dentro de un mismo ciclo
SLOT = {}     # (w, grupo, ci) -> {persona: días}
for w in range(len(SEM)):
    for grupo, gente in grupos_semana(w).items():
        for ci, dias in enumerate(CICLOS):
            pres = {p: ds & set(dias) for p, ds in gente.items() if ds & set(dias)}
            if pres: SLOT[(w, grupo, ci)] = pres
def uno_dia(w, g, ci, p):
    pres = SLOT[(w, g, ci)]; act = set().union(*pres.values())
    return ci == 0 and len(pres[p]) == 1 and len(act) > 1
def parcial(w, g, ci, p):
    pres = SLOT[(w, g, ci)]; return pres[p] < set().union(*pres.values())
def mejorar(asig, cnt_g, seed):
    rnd = random.Random(seed)
    tot = {k: sum(c.values()) for k, c in cnt_g.items()}
    regs = collections.defaultdict(list)
    for (g, p), t_ in tot.items():
        if t_ >= 40: regs[g].append(p)
    def bal(g, t):
        ps = regs[g]
        if not ps: return 0
        sh = [cnt_g[(g, p)][t] / tot[(g, p)] for p in ps]; pw = [prio(p) for p in ps]
        m = sum(x * k for x, k in zip(sh, pw)) / sum(pw)
        return 1e4 * sum(k * (x - m) ** 2 for x, k in zip(sh, pw))
    seq = collections.defaultdict(list)
    for (w, g, p), ts in asig.items():
        for ci, t in enumerate(ts):
            if t: seq[p].append((w, ci, g))
    for p in seq: seq[p].sort()
    pos = {(p, w, ci): i for p, l in seq.items() for i, (w, ci, g) in enumerate(l)}
    def tarea(p, w, ci, g): return asig[(w, g, p)][ci]
    def rep_local(p, w, ci, g, t):
        if t == 'PRODUCT CARE': return 0
        c = 0; i = pos[(p, w, ci)]; l = seq[p]
        for j in range(max(0, i - VENTANA), min(len(l), i + VENTANA + 1)):
            if j == i: continue
            ww, cc, gg = l[j]
            if (abs(j - i) > 1 and abs(ww - w) > 2) or asig[(ww, gg, p)][cc] != t: continue
            if ww == w: c += 10 ** 6                      # misma semana: prohibido
            else: c += dist_pen(abs(j - i), PESOS['rep'], PESOS['mismo'], PESOS['var']) * prio(p)
        return c
    def extra(w, g, ci, p, t):
        c = 0
        if t in IMPORTANTES and uno_dia(w, g, ci, p): c += 10 ** 6
        if t in IMPORTANTES and parcial(w, g, ci, p): c += 2
        return c
    slots = [k for k, v in SLOT.items() if len(v) >= 2]
    mejoras = 0
    for it in range(PESOS['iters']):
        w, g, ci = rnd.choice(slots); ps = list(SLOT[(w, g, ci)])
        p, q = rnd.sample(ps, 2)
        tp, tq = asig[(w, g, p)][ci], asig[(w, g, q)][ci]
        if tp == tq or 'PRODUCT CARE' in (tp, tq): continue
        dp, dq = len(SLOT[(w, g, ci)][p]), len(SLOT[(w, g, ci)][q])
        antes = bal(g, tp) + bal(g, tq) + rep_local(p, w, ci, g, tp) + rep_local(q, w, ci, g, tq) + extra(w, g, ci, p, tp) + extra(w, g, ci, q, tq)
        def aplicar(a, b, da, db, ta, tb):
            cnt_g[(g, a)][ta] -= da; cnt_g[(g, a)][tb] += da; cnt_g[(g, b)][tb] -= db; cnt_g[(g, b)][ta] += db
            asig[(w, g, a)][ci] = tb; asig[(w, g, b)][ci] = ta
        aplicar(p, q, dp, dq, tp, tq)
        despues = bal(g, tp) + bal(g, tq) + rep_local(p, w, ci, g, tq) + rep_local(q, w, ci, g, tp) + extra(w, g, ci, p, tq) + extra(w, g, ci, q, tp)
        if despues <= antes: mejoras += 1
        else: aplicar(p, q, dp, dq, tq, tp)
    return mejoras
print('intercambios aceptados', mejorar(asig, cnt_g, seed))
# recalcular cuentas por persona tras la mejora
cnt_a = collections.defaultdict(collections.Counter)
for (g, p), c in cnt_g.items(): cnt_a[p].update(c)
print('desigualdad tras mejorar', round(puntuacion(cnt_g), 1))

# ---------- escribir en CALENDARIO (columnas B = ciclo 1, C = ciclo 2)
cal = wb['CALENDARIO']
pat = re.compile(r'XPD!([A-Z]+)(\d+)="(\w+)"')
fila_sem = {}
for r in range(1, cal.max_row + 1):
    v = cal.cell(r, 4).value
    if isinstance(v, dt.datetime): fila_sem[r] = v.date()
lunes2w = {l: i for i, (_, l) in enumerate(SEM)}
cur = None; escritas = 0; usadas = set()
BOLD = Font(name='Calibri', size=9, bold=True)
for r in range(1, cal.max_row + 1):
    if r in fila_sem: cur = lunes2w.get(fila_sem[r]); continue
    if cur is None: continue
    m = None
    for c in range(4, 11):
        v = cal.cell(r, c).value
        if isinstance(v, str) and v.startswith('='):
            m = pat.search(v)
            if m: break
    if not m: continue
    p, _ = persona_col(column_index_from_string(m.group(1)))
    grupo = GRUPO.get(m.group(3))
    key = (cur, grupo, p)
    if key not in asig or key in usadas: continue
    if grupo == 'MAÑANA' and p == 'JUANMA' and m.group(3) != 'CM' and any(
            (cur, 'MAÑANA', 'JUANMA') == k for k in asig):
        # Juanma: la tarea va en su fila de la central (CM); si no tiene fila CM esa semana, en esta
        tiene_cm = any(isinstance(cal.cell(rr, cc).value, str) and 'XPD!' in cal.cell(rr, cc).value and '"CM"' in cal.cell(rr, cc).value
                       for rr in range(r - 12, r + 12) if rr > 0 and (rr not in fila_sem) for cc in range(4, 11))
        if tiene_cm: continue
    t1, t2 = asig[key]
    for col, t in ((2, t1), (3, t2)):
        cell = cal.cell(r, col); cell.value = t.lower() if t else None
        cell.font = BOLD; cell.alignment = Alignment(horizontal='center', vertical='center')
    usadas.add(key); escritas += 1
print('filas con tarea', escritas, 'de', len(asig))
# cabeceras de los ciclos en cada semana (formato de Diego): turno en B:C combinado y fila «CICLO 1 / CICLO 2»
from openpyxl.styles.colors import Color
med = Side(style='medium'); CAJA = Border(left=med, right=med, top=med, bottom=med)
F_TURNO = PatternFill('solid', fgColor=Color(theme=7, tint=0.3999755851924192))
F_CICLO = PatternFill('solid', fgColor=Color(theme=7, tint=0.5999938962981048))
def cab(r, texto, fill, merge=True, col=2):
    if merge:
        for m in list(cal.merged_cells.ranges):
            if m.min_row == r and m.min_col == 2: cal.unmerge_cells(str(m))
        cal.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    c = cal.cell(r, col, texto); c.font = Font(name='Calibri', size=11, bold=True); c.fill = fill
    c.alignment = Alignment(horizontal='center', vertical='center')
    for cc in (2, 3) if merge else (col,):
        cal.cell(r, cc).border = CAJA
        if merge: cal.cell(r, cc).fill = fill
for r in range(1, cal.max_row + 1):
    d = cal.cell(r, 4).value
    if isinstance(d, dt.datetime):
        cab(r, 'MAÑANA', F_TURNO)
        cab(r + 1, 'CICLO 1', F_CICLO, merge=False, col=2); cab(r + 1, 'CICLO 2', F_CICLO, merge=False, col=3)
    elif isinstance(d, str) and d.strip().upper() in ('TARDE', 'NOCHE') and not isinstance(cal.cell(r - 1, 4).value, dt.datetime) and cal.cell(r - 1, 4).value != 'LUNES':
        cab(r, d.strip().upper(), F_TURNO)
faltan = [k for k in asig if k not in usadas]
if faltan: print('sin fila en CALENDARIO:', faltan[:10], len(faltan))

# ---------- hojas de cuentas
HDR = PatternFill('solid', fgColor='1F3864'); HF = Font(bold=True, color='FFFFFF'); TIT = Font(bold=True, size=13, color='1F3864')
thin = Side(style='thin', color='BBBBBB'); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
COLS = ['ENCAJADO', 'ENCAJADO 2', 'CARGA', 'VARIOS', 'PRODUCT CARE', 'RFID']
CAB = ['Operario', 'Encajado', 'Encajado 2', 'Carga', 'Varios', 'PC', 'RFID', 'Total']
def tabla(ws, r0, titulo, filas, extra_pc=None, nota=None):
    ws.cell(r0, 1, titulo).font = TIT
    r = r0 + 1
    cab = CAB + (['Horas PC'] if extra_pc is not None else [])
    for i, h in enumerate(cab, 1):
        c = ws.cell(r, i, h); c.fill = HDR; c.font = HF; c.alignment = Alignment(horizontal='center'); c.border = BOX
    for nombre, cnt in filas:
        r += 1; ws.cell(r, 1, nombre).border = BOX
        for i, t in enumerate(COLS, 2):
            c = ws.cell(r, i, cnt.get(t, 0)); c.border = BOX; c.alignment = Alignment(horizontal='center')
        c = ws.cell(r, 8, f'=SUM(B{r}:G{r})'); c.border = BOX; c.font = Font(bold=True); c.alignment = Alignment(horizontal='center')
        if extra_pc is not None:
            c = ws.cell(r, 9, extra_pc.get(nombre, 0)); c.border = BOX; c.alignment = Alignment(horizontal='center')
    fin = r
    # porcentajes
    r += 2; ws.cell(r, 1, 'Porcentaje sobre el total de cada uno').font = Font(bold=True, italic=True, color='555555')
    r += 1
    for i, h in enumerate(CAB[:-1], 1):
        c = ws.cell(r, i, h); c.fill = HDR; c.font = HF; c.alignment = Alignment(horizontal='center'); c.border = BOX
    for k in range(len(filas)):
        r += 1; src = r0 + 2 + k
        ws.cell(r, 1, f'=A{src}').border = BOX
        for i in range(2, 8):
            L = get_column_letter(i)
            c = ws.cell(r, i, f'=IF($H${src}=0,0,{L}{src}/$H${src})'); c.number_format = '0%'; c.border = BOX; c.alignment = Alignment(horizontal='center')
    if nota:
        r += 2; ws.cell(r, 1, nota).alignment = Alignment(wrap_text=True, vertical='top'); ws.merge_cells(start_row=r, start_column=1, end_row=r + 3, end_column=9); r += 3
    return r + 2
def ancho(ws):
    ws.column_dimensions['A'].width = 22
    for i in range(2, 10): ws.column_dimensions[get_column_letter(i)].width = 12

def personas_grupo(g, minimo=1):
    return sorted({p for (gg, p), c in cnt_g.items() if gg == g and sum(c.values()) >= minimo}, key=lambda p: -sum(cnt_g[(g, p)].values()))

ws = wb.create_sheet('Cuentas turnos'); ancho(ws); r = 1
ws.cell(r, 1, 'Días con cada tarea en 2027, por turno (planificación anual)').font = Font(bold=True, size=15); r += 2
NOTA_T = ('Product care de la tarde: la columna «Horas PC» cuenta 5 h los días que Juanma (central, 10:00-18:00) lleva el Product care '
          'de la mañana, porque la tarde solo lo cubre desde las 18:00, y 8 h el resto. El reparto del Product care de la tarde se ha igualado por horas.')
for g in ('MAÑANA', 'TARDE', 'NOCHE'):
    filas = [(nice(p), cnt_g[(g, p)]) for p in personas_grupo(g)]
    r = tabla(ws, r, g.capitalize(), filas,
              extra_pc={nice(p): pc_horas[p] for p in personas_grupo(g)} if g == 'TARDE' else None,
              nota=NOTA_T if g == 'TARDE' else None)

def hoja_rot(nombre, titulo, gente, ga, gb):
    ws = wb.create_sheet(nombre); ancho(ws); r = 1
    ws.cell(r, 1, titulo).font = Font(bold=True, size=15); r += 2
    r = tabla(ws, r, 'Total del año (los dos turnos)', [(nice(p), cnt_g[(ga, p)] + cnt_g[(gb, p)]) for p in gente])
    r = tabla(ws, r, f'Solo en {ga.lower()}', [(nice(p), cnt_g[(ga, p)]) for p in gente])
    r = tabla(ws, r, f'Solo en {gb.lower()}', [(nice(p), cnt_g[(gb, p)]) for p in gente])
hoja_rot('Rotación mañana-noche', 'Rotan mañana y noche: Esther, David, Diego y Lorena', ['ESTHER', 'DAVID P', 'DIEGO ARMANDO', 'LORENA'], 'MAÑANA', 'NOCHE')
hoja_rot('Rotación mañana-tarde', 'Rotan mañana y tarde: Bea y Denia', ['BEA', 'DENIA'], 'MAÑANA', 'TARDE')

ws = wb.create_sheet('Anual por persona'); ancho(ws); r = 1
ws.cell(r, 1, 'Total anual de cada persona (todas las semanas, también las que cubre en otro turno)').font = Font(bold=True, size=15); r += 2
orden = ['ESTHER', 'CHEMA', 'BEA', 'DIEGO ARMANDO', 'JUANMA', 'DAVID P', 'ARMANDO', 'JUANMA V', 'RUBEN S', 'LORENA', 'MICHEL', 'ALFREDO', 'IRENE', 'DENIA', 'SOFIA']
r = tabla(ws, r, 'Días con cada tarea', [(nice(p), cnt_a[p]) for p in orden if p in cnt_a])
r += 1; ws.cell(r, 1, 'Semanas cubriendo otro turno (cuentan en este total):').font = Font(bold=True); r += 1
for p in ('MICHEL', 'ALFREDO', 'RUBEN S', 'ARMANDO'):
    otros = {g: sum(c.values()) for (g, pp), c in cnt_g.items() if pp == p}
    habitual = max(otros, key=otros.get) if otros else None
    txt = ', '.join(f'{g.lower()}: {v} días' for g, v in otros.items() if g != habitual)
    ws.cell(r, 1, nice(p)); ws.cell(r, 2, txt or 'ninguna'); r += 1

ws = wb.create_sheet('Criterios'); ws.column_dimensions['A'].width = 120
for i, l in enumerate(__doc__.strip().split('\n')[3:], 1):
    ws.cell(i, 1, l.strip('- ').strip()).alignment = Alignment(wrap_text=True)
wb.save(OUT); print('ok', OUT)

# resumen por consola
for g in ('MAÑANA', 'TARDE', 'NOCHE'):
    print('==', g)
    for p in personas_grupo(g, 30):
        c = cnt_g[(g, p)]; tot = sum(c.values())
        if True: print(f'  {nice(p):18s} tot {tot:4d} ' + ' '.join(f'{t[:6]} {100*c[t]/tot:4.0f}%' for t in COLS) + (f'  PCh {pc_horas[p]}' if g == 'TARDE' else ''))
