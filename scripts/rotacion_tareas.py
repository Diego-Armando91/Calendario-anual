"""Rotación de tareas de los apoyos sobre la planificación anual 2027 (Excel PUNTEAR: hoja oculta XPD + hoja CALENDARIO).
  python rotacion_tareas.py ../data/Calendario_2027_PUNTEAR.xlsx ../salidas/Calendario_2027_tareas.xlsx

Reglas (pactadas con Diego):
- Cada turno reparte sus tareas por separado: mañana (M, con Juanma central incluido), tarde (T) y noche (N).
- Ciclo 1 = lunes a miércoles (columna B), ciclo 2 = jueves y viernes (columna C). Quien solo va el fin de semana no lleva tarea.
- Tareas según cuántos coinciden (el día de más gente del ciclo), fórmula de Diego (ORDEN_PC=1): 2 -> Varios, Carga;
  3 -> + Product care; 4 -> + Encajado; 5 -> + Encajado 2; 6 (Juanma 3 h con la tarde) -> + RFID. Quien lleva el PC lo
  mantiene toda la semana (no se parte). Con ORDEN_PC=0, la fórmula antigua: 3 -> + Encajado; 4 -> + Product care.
- Cobertura día a día (COBERTURA=1): cada día del ciclo, los que están deben tener varios y carga (con 3, además PC o encajado;
  con 4, los dos). Las importantes van a quien hace el ciclo entero; encajado 2 / RFID a quien falta algún día. Si algún día
  del ciclo solo quedan 2 y uno lleva el PC, ese ciclo esos dos hacen varios y carga (el PC se deja ese ciclo).
- PC en semanas con cierre o festivo: quien más días trabaja entre semana.
- Todos los que van algún día del ciclo llevan tarea; las importantes (Varios, Carga, Encajado, Product care) se dan antes a
  quien va el ciclo completo; a quien va solo parte del ciclo, mejor Encajado 2 o RFID.
- Product care: una persona que trabaje los 5 días (lunes a viernes) en ese turno y lo mantiene toda la semana. En la mañana lo
  puede llevar Juanma (entonces nadie más de la mañana); la tarde siempre tiene su Product care si son 4 o más.
- Product care: lo lleva quien hace la semana completa; si no hay, alguien de 4 días con al menos 2 en cada ciclo; si no hay nadie así, no se fuerza. Nunca dos semanas seguidas de PC, ni cambiando de turno. Se reparte entre las 15 personas a la vez, da igual el turno: como mucho 5 días de diferencia entre quien más y quien menos.
  y esa tarea pasa a Encajado 2. Nadie se aleja más de una semana de PC (5 días; en la tarde, 40 h) de lo que le toca por sus días.
- Entre ciclo 1 y 2 se cambia de tarea (salvo Product care) y no se repite tarea de una semana a la siguiente.
- Variedad: en 2–3 semanas seguidas cada uno debe pasar por las distintas tareas del apoyo (se castiga repetir una tarea en los
  5 ciclos siguientes, más cuanto más cerca).
- Reparto lo más igualado posible a lo largo del año (por días), dentro de cada turno y en el total de cada persona.
- Product care de la tarde se cuenta también en horas: 5 h los días que Juanma lleva Product care (él cubre hasta las 18:00) y 8 h el resto.
- Solo cuenta la planificación de XPD; lo escrito a mano en CALENDARIO no se tiene en cuenta.
"""
import sys, os, re, random, itertools, collections, datetime as dt, copy
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter, column_index_from_string

SRC, OUT = sys.argv[1], sys.argv[2]
SEED_TRIES = int(sys.argv[3]) if len(sys.argv) > 3 else 60
MODO = sys.argv[4] if len(sys.argv) > 4 else 'anual'      # 'anual': manda el reparto del año; 'norepetir': manda no repetir
FINDE = len(sys.argv) > 5 and sys.argv[5] == 'finde'      # prueba: también tareas el fin de semana (mañana y tarde), columna K
NC = 3 if FINDE else 2                                     # tareas por semana y turno: ciclo 1, ciclo 2 (y fin de semana)
# rep: misma tarea en el ciclo siguiente; mismo: dos ciclos después (≈ mismo ciclo de la semana anterior);
# var: 3 a 5 ciclos después (dentro de 2–3 semanas), para que en ese tiempo se pase por todas las tareas
PESOS = {'anual': dict(rep=6, mismo=3, var=0.4, iters=600000, g_ult=60, g_mismo=25, g_var=4),
         'norepetir': dict(rep=400, mismo=60, var=8, iters=600000, g_ult=100000, g_mismo=3000, g_var=200),
         'fijos': dict(rep=12, mismo=5, var=0.8, iters=900000, g_ult=60, g_mismo=25, g_var=4)}[MODO]
if FINDE: PESOS.update(rep=PESOS['rep'] * 2.5, g_ult=PESOS['g_ult'] * 2.5)
REP_X = float(os.environ.get('REP_X', '1'))     # subir el castigo a repetir la tarea del ciclo anterior
PESOS.update(rep=PESOS['rep'] * REP_X, g_ult=PESOS['g_ult'] * REP_X)   # con finde hay más varios: se castiga más repetir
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
ORDEN_PC = os.environ.get('ORDEN_PC', '1') == '1'     # fórmula de Diego: el PC va antes que el encajado (con 3: varios, carga, PC)
TAREAS = (['VARIOS', 'CARGA', 'PRODUCT CARE', 'ENCAJADO', 'ENCAJADO 2', 'RFID'] if ORDEN_PC
          else ['VARIOS', 'CARGA', 'ENCAJADO', 'PRODUCT CARE', 'ENCAJADO 2', 'RFID'])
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

# ---------- manda lo que se VE en CALENDARIO: cada fórmula se evalúa (aunque apunte a otra semana de XPD)
# y se cuentan los nombres escritos a mano y las celdas borradas
CAMBIOS_MANO = []
VAC_SEM = set()   # (semana, grupo) con una nota 'X VACACIONES' en la hoja CALENDARIO
def leer_calendario_visible():
    cal = wb['CALENDARIO']
    pat_f = re.compile(r'XPD!([A-Z]+)(\d+)="(\w+)","([^"]*)"')
    lunes2w = {l: i for i, (_, l) in enumerate(SEM)}
    nombre2p = {}
    for r in range(1, cal.max_row + 1):
        for c in range(4, 11):
            v = cal.cell(r, c).value
            m = pat_f.search(v) if isinstance(v, str) else None
            if m and m.group(4): nombre2p[m.group(4).strip().upper()] = persona_col(column_index_from_string(m.group(1)))[0]
    def quien(texto):
        t = ' '.join(texto.upper().split())
        for n, p in sorted(nombre2p.items(), key=lambda x: -len(x[0])):
            if t == n or n.startswith(t) or t.startswith(n): return p
        return None
    SEC = {'MAÑANA': 'M', 'TARDE': 'T', 'NOCHE': 'N', 'CENTRAL MÑN': 'CM'}
    vis = [collections.defaultdict(dict) for _ in SEM]
    cur = None; sec = None
    for r in range(1, cal.max_row + 1):
        v4 = cal.cell(r, 4).value
        if isinstance(v4, dt.datetime): cur = lunes2w.get(v4.date()); sec = None; continue
        if cur is None: continue
        if isinstance(v4, str) and v4.strip().upper() in SEC: sec = SEC[v4.strip().upper()]; continue
        if isinstance(v4, str) and 'VACACIONES' in v4.upper():
            VAC_SEM.add((cur, GRUPO.get(sec) if sec else None)); continue
        celdas = [(c, cal.cell(r, c).value) for c in range(4, 11)]
        ms = [pat_f.search(v) for c, v in celdas if isinstance(v, str) and v.startswith('=')]
        code = next((m.group(3) for m in ms if m), sec)
        if code is None: continue
        for c, v in celdas:
            k = c - 4
            if isinstance(v, str) and v.startswith('='):
                m = pat_f.search(v)
                if not m: continue
                xv = X[f'{m.group(1)}{m.group(2)}'].value
                if isinstance(xv, str) and xv.strip().upper() == m.group(3):
                    vis[cur][persona_col(column_index_from_string(m.group(1)))[0]][k] = m.group(3)
            elif isinstance(v, str) and v.strip() and 'VACACIONES' not in v.upper() and v.strip().upper() not in SEC:
                p = quien(v)
                if p: vis[cur][p][k] = code
    for w in range(len(SEM)):
        for p in set(trabajo[w]) | set(vis[w]):
            for k in range(7):
                a, b = trabajo[w][p].get(k), vis[w][p].get(k)
                if a in GRUPO or b in GRUPO:
                    if a != b: CAMBIOS_MANO.append((SEM[w][1] + dt.timedelta(k), p, a, b))
        # se conservan los códigos que no son turnos (vacaciones, etc.) y se cambian los turnos por lo visible
        for p in list(trabajo[w]):
            for k in [k for k, c in trabajo[w][p].items() if c in GRUPO]: del trabajo[w][p][k]
        for p, d in vis[w].items():
            for k, c in d.items(): trabajo[w][p][k] = c
leer_calendario_visible()

def grupos_semana(w):
    """grupo -> {persona: set(días laborables)}"""
    g = collections.defaultdict(dict)
    for p, dias in trabajo[w].items():
        lab = {k: c for k, c in dias.items() if k < 5 and c in GRUPO}
        porg = collections.defaultdict(set)
        for k, c in lab.items(): porg[GRUPO[c]].add(k)
        for G, ds in porg.items(): g[G][p] = ds
    return g

def finde_semana(w):
    """grupo -> {persona: días de fin de semana (5 sábado, 6 domingo)}; solo mañana y tarde"""
    g = collections.defaultdict(dict)
    if not FINDE: return g
    for p, dias in trabajo[w].items():
        for k in (5, 6):
            c = dias.get(k)
            if c in GRUPO and GRUPO[c] in ('MAÑANA', 'TARDE'): g[GRUPO[c]].setdefault(p, set()).add(k)
    return g

def descolgado(w, p, ds_ciclo, activos):
    """en la prueba con fin de semana: quien va 1 solo día a un ciclo y además trabaja el finde se queda sin tarea en ese ciclo"""
    return FINDE and len(ds_ciclo) == 1 and len(activos) > 1 and any(p in v for v in finde_semana(w).values())

UNO_FUERA = os.environ.get('UNO_FUERA', '1') == '1'
UNO_CICLOS = os.environ.get('UNO_CICLOS', '1')     # '1': solo en el ciclo 1 (lunes a miércoles)
def sin_uno(pres, dias):
    """quien va 1 solo día al ciclo (ciclo 1 o 2) no lleva tarea, salve que haga falta: si sin él baja el número de
    tareas del ciclo (p. ej. jueves 4 con él y viernes 3), se queda y lleva la que sobre"""
    if not UNO_FUERA or len(pres) < 2 or (UNO_CICLOS == '1' and 0 not in dias): return pres
    act = set().union(*pres.values())
    unos = [p for p, ds in pres.items() if len(ds) == 1 and len(act) > 1]
    resto = {p: ds for p, ds in pres.items() if p not in unos}
    if not unos or not resto: return pres
    n = max(sum(1 for p in pres if d in pres[p]) for d in act)
    n_sin = max(sum(1 for p in resto if d in resto[p]) for d in act)
    return resto if n_sin >= n else pres

FDS_W = float(os.environ.get('FDS_W', '100000'))   # repetir la tarea del finde al arrancar la semana siguiente
def fds_exento(w, g):
    """paso del finde de la semana w al primer ciclo de w+1: se permite repetir en verano o cubriendo vacaciones"""
    if w + 1 >= len(SEM): return True
    lun = SEM[w + 1][1]
    if dt.date(lun.year, 7, 1) <= lun <= dt.date(lun.year, 9, 3): return True
    return any((ww, gg) in VAC_SEM for ww in (w, w + 1) for gg in (g, None))
def fds_pen(w, g):
    return 0      # la tarea del finde no cuenta como repetición (con 1 persona absorbe tareas)

def solo_finde(w, p):
    """trabaja el finde sin coincidir con nadie de su turno (allí hará varios)"""
    for g, pres in finde_semana(w).items():
        if p in pres: return max(sum(1 for q in pres if d in pres[q]) for d in (5, 6)) <= 1
    return False

def niveles_pc(gente):
    """(semana completa, 4 días): semana completa = trabaja todos los días que se abren esa semana (5, o 4 si hay cierre);
    4 días = al menos 4 y al menos 2 en cada ciclo (o el ciclo entero si ese ciclo tiene un solo día abierto)."""
    act = set().union(*gente.values()) if gente else set()
    comp = [p for p, ds in gente.items() if len(ds) >= 4 and ds >= act]
    if len(act) < 5 and not comp and gente:      # semana con cierre o festivo: quien más días trabaja entre semana
        mx = max(len(ds) for ds in gente.values())
        if mx >= 2: comp = [p for p, ds in gente.items() if len(ds) == mx]
    cuatro = [p for p, ds in gente.items() if p not in comp and len(ds) >= 4 and
              all(len(ds & set(c)) >= min(2, len(act & set(c))) for c in CICLOS)]
    return comp, cuatro

def candidatos_pc(gente):
    """Quién puede llevar el Product care: quien hace la semana completa; si no hay, alguien de 4 días con al menos 2 en cada ciclo.
    Si no hay nadie así, no se fuerza PC."""
    comp, cuatro = niveles_pc(gente)
    minimo = int(os.environ.get('PC_ELEG', '4'))      # 0: regla normal; 3/4: cualquiera con al menos esos días (rompe la regla)
    if minimo:
        cuatro = cuatro + [p for p, ds in gente.items() if p not in comp and p not in cuatro and len(ds) >= minimo]
    return comp + cuatro

SOLO_DOS = os.environ.get('SOLO_DOS', '1') == '1'
def solo_dos(pres, p):
    """algún día del ciclo en que va p solo están 2: ese ciclo hacen varios y carga, sin product care"""
    return SOLO_DOS and any(sum(1 for q in pres if d in pres[q]) <= 2 for d in pres[p])

def tareas_para(n, slots):
    base = ['VARIOS'] if n <= 1 else TAREAS[:min(n, 6)]
    extra = ['ENCAJADO 2', 'RFID'] if 'ENCAJADO 2' not in base else (['RFID'] if 'RFID' not in base else [])
    lst = list(base)
    while len(lst) < slots: lst.append(extra.pop(0) if extra else 'ENCAJADO 2')
    return lst

TARDE3 = os.environ.get('TARDE3', '0') == '1'      # (desactivado: con 3 en la tarde son varios, carga y product care)
def tareas_g(grupo, n, slots):
    """tareas del ciclo; en la tarde, con 3 o menos no hay product care: el del PC hace encajado (Juanma se va y se quedan 3)"""
    lst = tareas_para(n, slots)
    if TARDE3 and grupo == 'TARDE' and n <= 3 and 'PRODUCT CARE' in lst:
        lst[lst.index('PRODUCT CARE')] = 'ENCAJADO' if 'ENCAJADO' not in lst else 'ENCAJADO 2'
    return lst

CRUCE = os.environ.get('CRUCE', '1') == '1'
def juanma_cm(w):
    """días que Juanma hace la central de mañana (coincide 3 horas con la tarde)"""
    return {d for d, c in trabajo[w].get('JUANMA', {}).items() if c == 'CM'}

PC_NIVEL = float(os.environ.get('PC_NIVEL', '20'))   # preferir a los de 5 días (sin pasar por encima del reparto justo)
def plan_pc(seed=0):
    """Reparte el Product care de todo el año por turnos: primero la mañana (para saber cuándo lo lleva Juanma),
    luego noche y tarde. Iguala la carga (días; en la tarde, horas) en proporción a las semanas de cada uno en el turno
    y evita repetir dos semanas seguidas."""
    rnd = random.Random(seed); plan = {}; jdias = {}
    pcsem = collections.defaultdict(set)      # persona -> semanas con PC (cualquier turno)
    sem_en = collections.Counter()
    nec = {}
    for w in range(len(SEM)):
        G = grupos_semana(w)
        for grupo, gente in G.items():
            for p in gente: sem_en[(grupo, p)] += 1
            info = []
            for dias in CICLOS:
                pres = {p: ds & set(dias) for p, ds in gente.items() if ds & set(dias)}
                act0 = set().union(*pres.values()) if pres else set()
                pres = {p: ds for p, ds in pres.items() if not descolgado(w, p, ds, act0)}
                pres = sin_uno(pres, dias)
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
        carga = collections.Counter(); asignado = {}; mias = collections.defaultdict(set)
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
        def bloqueado(w, q):
            # nunca dos semanas seguidas de PC, ni cambiando de turno
            return any(x in pcsem[q] or (x in mias[q]) for x in (w - 1, w + 1))
        COMP = {w: set(niveles_pc(grupos_semana(w)[grupo])[0]) for w in semanas}
        def cinco(w, q): return q in COMP[w]
        def mal_nivel(w):
            q = asignado.get(w)
            libres = [r for r in nec[(w, grupo)] if not bloqueado(w, r)]
            if q is None: return 10      # semana con candidatos y sin PC: se reordenan las de alrededor para dejar a alguien libre
            return 1 if (not cinco(w, q) and any(cinco(w, r) for r in libres)) else 0
        def obj():
            c = desv(carga, UNIDAD) + PC_NIVEL * sum(mal_nivel(w) for w in semanas)
            if grupo == 'TARDE': c += desv(cdias, 5)
            return c
        for w in sorted(semanas, key=lambda w: (len(nec[(w, grupo)]), rnd.random())):
            def c0(q):
                v = (carga[q] + peso(w, q)) / max(dias_en[(grupo, q)], 1) * (1 - 0.15 * objetivo_pc(q))
                if asignado.get(w - 1) == q or asignado.get(w + 1) == q: v *= 1.5
                return v + rnd.random() * 1e-6
            libres = [r for r in nec[(w, grupo)] if not bloqueado(w, r)]
            if any(cinco(w, r) for r in libres): libres = [r for r in libres if cinco(w, r)]
            if not libres: asignado[w] = None; continue
            q = min(libres, key=c0); asignado[w] = q; mias[q].add(w); carga[q] += peso(w, q); cdias[q] += len(nec[(w, grupo)][q])
        best = obj()
        for _ in range(30000):
            w = rnd.choice(semanas); old = asignado[w]; new = rnd.choice(list(nec[(w, grupo)]) + [None])
            if new == old or (new is not None and bloqueado(w, new)): continue
            def mover(a, b):
                if a is not None: carga[a] -= peso(w, a); cdias[a] -= len(nec[(w, grupo)][a]); mias[a].discard(w)
                if b is not None: carga[b] += peso(w, b); cdias[b] += len(nec[(w, grupo)][b]); mias[b].add(w)
                asignado[w] = b
            mover(old, new)
            o = obj()
            if o <= best: best = o
            else: mover(new, old)
        for w, q in asignado.items():
            plan[(w, grupo)] = q
            if q is not None: pcsem[q].add(w)
            if grupo == 'MAÑANA' and q == 'JUANMA': jdias[w] = nec[(w, grupo)][q]
    # reparación entre turnos: semana sin PC cuyo candidato está bloqueado por su PC de una semana vecina en otro turno
    def semanas_de(q): return {ww for (ww, gg), qq in plan.items() if qq == q}
    for (w, grupo), q0 in list(plan.items()):
        if q0 is not None or not nec.get((w, grupo)): continue
        hecho = False
        for q in nec[(w, grupo)]:
            if hecho or q == 'JUANMA': continue
            vec = [(ww, gg) for (ww, gg), qq in plan.items() if qq == q and abs(ww - w) == 1]
            if len(vec) != 1: continue
            (ww, gg), = vec
            comp_v = niveles_pc(grupos_semana(ww)[gg])[0]
            for r in nec[(ww, gg)]:
                if r in (q, 'JUANMA') or (q in comp_v and r not in comp_v): continue
                if {ww - 1, ww + 1} & (semanas_de(r) - {ww}): continue
                plan[(ww, gg)] = r
                if {w - 1, w + 1} & semanas_de(q): plan[(ww, gg)] = q; continue
                plan[(w, grupo)] = q; hecho = True; break
    return plan

PC_RANGO = float(os.environ.get('PC_RANGO', '2'))
W_ESP = float(os.environ.get('W_ESP', '1000'))        # separación entre semanas de PC de una persona
W_ESP_MIN = float(os.environ.get('W_ESP_MIN', '3000'))   # MILP: dos PC con solo 1 semana en medio
W_IGUAL = float(os.environ.get('W_IGUAL', '400'))
W_5DIAS = float(os.environ.get('W_5DIAS', '200'))       # MILP: el PC lo lleva quien hace la semana completa
W_ESP_VAC = float(os.environ.get('W_ESP_VAC', '250'))   # MILP: pasarse del máximo en una ventana con vacaciones
ESP_MIN = int(os.environ.get('ESP_MIN', '2'))        # semanas: 2 = al menos 2 ciclos (una semana) entre dos PC
ESP_MAX = int(os.environ.get('ESP_MAX', '6'))        # semanas: 6 = como mucho 5 semanas (10 ciclos) entre dos PC (vacaciones incluidas)
PEN_SIN_PC = float(os.environ.get('PEN_SIN_PC', '20000'))
def plan_pc_global(seed=0):
    """Reparte el Product care del año entre las 15 personas a la vez, da igual el turno: todos casi los mismos días
    (como mucho 5 de diferencia entre el que más y el que menos). Lo lleva quien hace la semana completa; si no hay,
    alguien de 4 días con 2 en cada ciclo. Nunca dos semanas seguidas de PC, ni cambiando de turno."""
    import math
    rnd = random.Random(seed)
    nec = {}; comp = {}
    for w in range(len(SEM)):
        for grupo, gente in grupos_semana(w).items():
            info = []
            for dias in CICLOS:
                pres = {p: ds & set(dias) for p, ds in gente.items() if ds & set(dias)}
                act0 = set().union(*pres.values()) if pres else set()
                pres = {p: ds for p, ds in pres.items() if not descolgado(w, p, ds, act0)}
                pres = sin_uno(pres, dias)
                n = max((sum(1 for p in pres if d in pres[p]) for d in dias), default=0)
                info.append((pres, n))
            if not any('PRODUCT CARE' in tareas_g(grupo, n, len(pres)) for pres, n in info): continue
            cand = candidatos_pc(gente)
            if not cand: continue
            nec[(w, grupo)] = {p: len(set().union(*[pres[p] for pres, n in info if p in pres and 'PRODUCT CARE' in tareas_g(grupo, n, len(pres)) and not solo_dos(pres, p)]))
                               for p in cand}
            comp[(w, grupo)] = set(niveles_pc(gente)[0])
    gente_tot = sorted({p for w in range(len(SEM)) for p in trabajo[w]})
    tot = collections.Counter({p: 0 for p in gente_tot})
    semanas = collections.defaultdict(collections.Counter)      # persona -> semana -> veces con PC
    asig = {}
    def libre(p, w):
        return semanas[p][w] == 0 and semanas[p][w - 1] == 0 and semanas[p][w + 1] == 0
    def pen_k(k, q):
        if q is None: return PEN_SIN_PC                         # semana con candidatos y sin PC
        return 15.0 if (q not in comp[k] and comp[k]) else 0.0    # mejor quien hace la semana completa
    def f_tot():
        v = list(tot.values()); m = sum(v) / len(v)
        rango = max(v) - min(v)
        return sum((x - m) ** 2 for x in v) + 60 * max(0, rango - PC_RANGO) ** 2
    claves = sorted(nec, key=lambda k: (len(nec[k]), rnd.random()))
    for k in claves:
        w = k[0]
        ok = [p for p in nec[k] if libre(p, w)]
        if any(p in comp[k] for p in ok): ok = [p for p in ok if p in comp[k]]
        if not ok: asig[k] = None; continue
        q = min(ok, key=lambda p: (tot[p], rnd.random())); asig[k] = q; tot[q] += nec[k][q]; semanas[q][w] += 1
    def poner(k, q, signo):
        if q is None: return
        tot[q] += signo * nec[k][q]; semanas[q][k[0]] += signo
    # separación entre semanas de PC de cada persona (cuentan las vacaciones): ni menos de ESP_MIN semanas ni más de ESP_MAX
    def esp(p):
        if p is None or W_ESP <= 0: return 0.0
        ws = sorted(w for w, c in semanas[p].items() if c > 0); c = 0.0
        for a_, b_ in zip(ws, ws[1:]):
            d = b_ - a_
            if d > ESP_MAX: c += W_ESP * (d - ESP_MAX) * (1 + (d - ESP_MAX))
            if d < ESP_MIN: c += W_ESP * 3 * (ESP_MIN - d)
        return c
    ftot_prev = [f_tot()]
    keys = list(asig); N = int(os.environ.get('PC_ITER', '400000'))
    T0 = float(os.environ.get('PC_T0', '8'))
    for it in range(N):
        T = T0 * (1 - it / N) + 0.01
        if rnd.random() < 0.5:      # cambiar quién lo lleva una semana
            k = rnd.choice(keys); old = asig[k]; new = rnd.choice(list(nec[k]) + [None])
            if new == old: continue
            e0 = esp(old) + esp(new)
            poner(k, old, -1)
            if new is not None and not libre(new, k[0]): poner(k, old, +1); continue
            poner(k, new, +1); asig[k] = new
            nuevo_total = f_tot()
            delta = nuevo_total - ftot_prev[0] + pen_k(k, new) - pen_k(k, old) + esp(old) + esp(new) - e0
            if delta <= 0 or rnd.random() < math.exp(-delta / T): ftot_prev[0] = nuevo_total
            else: poner(k, new, -1); poner(k, old, +1); asig[k] = old
        else:                        # intercambiar los titulares de dos semanas del mismo turno
            k1, k2 = rnd.sample(keys, 2); a1, a2 = asig[k1], asig[k2]
            if a1 == a2 or a1 not in nec[k2] or a2 not in nec[k1]: continue
            e0 = esp(a1) + esp(a2)
            poner(k1, a1, -1); poner(k2, a2, -1)
            if (a2 is not None and not libre(a2, k1[0])) or (a1 is not None and not libre(a1, k2[0])):
                poner(k1, a1, +1); poner(k2, a2, +1); continue
            poner(k1, a2, +1); poner(k2, a1, +1)
            if (a2 is not None and semanas[a2][k1[0]] > 1) or (a1 is not None and semanas[a1][k2[0]] > 1) or \
               (a2 is not None and (semanas[a2][k1[0] - 1] or semanas[a2][k1[0] + 1])) or (a1 is not None and (semanas[a1][k2[0] - 1] or semanas[a1][k2[0] + 1])):
                poner(k1, a2, -1); poner(k2, a1, -1); poner(k1, a1, +1); poner(k2, a2, +1); continue
            asig[k1], asig[k2] = a2, a1
            nuevo_total = f_tot()
            delta = nuevo_total - ftot_prev[0] + pen_k(k1, a2) + pen_k(k2, a1) - pen_k(k1, a1) - pen_k(k2, a2) + esp(a1) + esp(a2) - e0
            if delta <= 0 or rnd.random() < math.exp(-delta / T): ftot_prev[0] = nuevo_total
            else:
                poner(k1, a2, -1); poner(k2, a1, -1); poner(k1, a1, +1); poner(k2, a2, +1); asig[k1], asig[k2] = a1, a2
    print('plan PC: días por persona', min(tot.values()), '-', max(tot.values()), '| semanas sin PC', sum(1 for v in asig.values() if v is None),
          '| separación fuera de rango', sum(1 for p in gente_tot if esp(p) > 0))
    return dict(asig)

def plan_pc_milp():
    """Plan del product care con un modelo exacto (MILP): una persona por turno y semana; entre dos semanas de PC de la
    misma persona, al menos ESP_MIN semanas y como mucho ESP_MAX (las vacaciones cuentan); días repartidos por igual."""
    import numpy as np
    from scipy.optimize import milp, LinearConstraint, Bounds
    from scipy.sparse import lil_matrix
    nec = {}; comp = {}
    for w in range(len(SEM)):
        for grupo, gente in grupos_semana(w).items():
            info = []
            for dias in CICLOS:
                pres = {p: ds & set(dias) for p, ds in gente.items() if ds & set(dias)}
                act0 = set().union(*pres.values()) if pres else set()
                pres = {p: ds for p, ds in pres.items() if not descolgado(w, p, ds, act0)}
                pres = sin_uno(pres, dias)
                n = max((sum(1 for p in pres if d in pres[p]) for d in dias), default=0)
                info.append((pres, n))
            if not any('PRODUCT CARE' in tareas_g(grupo, n, len(pres)) for pres, n in info): continue
            cand = candidatos_pc(gente)
            if not cand: continue
            nec[(w, grupo)] = {p: len(set().union(*[pres[p] for pres, n in info if p in pres and 'PRODUCT CARE' in tareas_g(grupo, n, len(pres)) and not solo_dos(pres, p)]))
                               for p in cand}
            comp[(w, grupo)] = set(niveles_pc(gente)[0])
    gente = sorted({p for w in range(len(SEM)) for p in trabajo[w]})
    var = [(k, p) for k in nec for p in nec[k] if nec[k][p] > 0]
    nx = len(var); iv = {v: i for i, v in enumerate(var)}
    nk = len(nec); keys = list(nec); ik = {k: i for i, k in enumerate(keys)}
    W = len(SEM); LMAX = ESP_MAX
    win_max = [(p, w) for p in gente for w in range(0, W - LMAX + 1)]     # cada LMAX semanas, al menos una de PC
    por_p0 = collections.defaultdict(lambda: collections.defaultdict(list))
    for (k, p), i in iv.items(): por_p0[p][k[0]].append(i)
    # variables: x (nx), sin_pc (nk), holgura de ventana (len(win_max)), L, U
    win_min = [(p, w) for p in gente for w in range(W) if sum(len(por_p0[p][ww]) for ww in range(w, min(W, w + ESP_MIN))) > 1]
    nh = len(win_max); nm = len(win_min); N_ = nx + nk + nh + nm + 2; iL, iU = N_ - 2, N_ - 1
    c = np.zeros(N_)
    for (k, p), i in iv.items(): c[i] = W_5DIAS if (comp[k] and p not in comp[k]) else 0.0
    c[nx:nx + nk] = PEN_SIN_PC; c[nx + nk + nh:nx + nk + nh + nm] = W_ESP_MIN
    for j, (p, w) in enumerate(win_max):       # en vacaciones se es más flexible
        vac = any(p not in trabajo[ww] or not any(d in trabajo[ww][p] for d in range(5)) for ww in range(w, w + LMAX))
        c[nx + nk + j] = W_ESP_VAC if vac else W_ESP
    c[iU] = W_IGUAL; c[iL] = -W_IGUAL
    filas = []; lo = []; hi = []
    def fila(): r = {}; filas.append(r); return r
    for k in keys:                                  # una persona (o ninguna, penalizado) por turno y semana
        r = fila(); r[nx + ik[k]] = 1
        for p in nec[k]:
            if (k, p) in iv: r[iv[(k, p)]] = 1
        lo.append(1); hi.append(1)
    por_p = collections.defaultdict(lambda: collections.defaultdict(list))
    for (k, p), i in iv.items(): por_p[p][k[0]].append(i)
    for j, (p, w) in enumerate(win_min):            # al menos ESP_MIN semanas entre dos PC (dos seguidas, nunca)
        idx = [i for ww in range(w, min(W, w + ESP_MIN)) for i in por_p[p][ww]]
        r = fila(); [r.__setitem__(i, 1) for i in idx]; r[nx + nk + nh + j] = -1; lo.append(0); hi.append(1)
        idx2 = [i for ww in range(w, min(W, w + 2)) for i in por_p[p][ww]]
        if len(idx2) > 1:
            r = fila(); [r.__setitem__(i, 1) for i in idx2]; lo.append(0); hi.append(1)
    for j, (p, w) in enumerate(win_max):            # como mucho ESP_MAX semanas entre dos PC (holgura penalizada)
        r = fila()
        for ww in range(w, w + LMAX):
            for i in por_p[p][ww]: r[i] = 1
        r[nx + nk + j] = 1; lo.append(1); hi.append(np.inf)
    for p in gente:                                 # reparto de días: L <= días <= U
        r = fila(); r[iL] = -1
        for ww, ids in por_p[p].items():
            for i in ids: r[i] = nec[var[i][0]][p]
        lo.append(0); hi.append(np.inf)
        r = fila(); r[iU] = -1
        for ww, ids in por_p[p].items():
            for i in ids: r[i] = nec[var[i][0]][p]
        lo.append(-np.inf); hi.append(0)
    A = lil_matrix((len(filas), N_))
    for f, r in enumerate(filas):
        for i, v in r.items(): A[f, i] = v
    integ = np.zeros(N_); integ[:nx + nk] = 1
    ub = np.full(N_, 1.0); ub[nx + nk:nx + nk + nh] = np.inf; ub[iL] = ub[iU] = np.inf
    res = milp(c, constraints=LinearConstraint(A.tocsr(), lo, hi), integrality=integ, bounds=Bounds(np.zeros(N_), ub),
               options={'time_limit': float(os.environ.get('PC_TIEMPO', '240')), 'mip_rel_gap': 0.01})
    x = res.x
    asig = {k: None for k in keys}
    for (k, p), i in iv.items():
        if x[i] > 0.5: asig[k] = p
    tot = collections.Counter({p: 0 for p in gente})
    for k, p in asig.items():
        if p: tot[p] += nec[k][p]
    hol = sum(1 for j in range(nh) if x[nx + nk + j] > 0.5); holm = sum(1 for j in range(nm) if x[nx + nk + nh + j] > 0.5)
    print('plan PC (MILP):', res.message[:40], '| días por persona', min(tot.values()), '-', max(tot.values()),
          '| semanas sin PC', sum(1 for v in asig.values() if v is None), '| ventanas sin PC', hol, '| PC con 1 semana en medio', holm)
    return asig

PC_GLOBAL = os.environ.get('PC_GLOBAL', '1') == '1'
PLAN_PC = plan_pc_milp() if os.environ.get('PC_MILP', '1') == '1' else plan_pc_global(int(os.environ.get('PLAN_SEED', '0'))) if PC_GLOBAL else plan_pc(int(os.environ.get('PLAN_SEED', '0')))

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
                act0 = set().union(*pres.values()) if pres else set()
                pres = {p: ds for p, ds in pres.items() if not descolgado(w, p, ds, act0)}
                pres = sin_uno(pres, dias)
                n = max((sum(1 for p in pres if d in pres[p]) for d in dias), default=0)
                info.append((pres, n))
            # Product care de la semana
            necesita = any('PRODUCT CARE' in tareas_para(n, len(pres)) for pres, n in info)
            pc = PLAN_PC.get((w, grupo))
            if necesita and pc is None and (w, grupo) not in PLAN_PC:
                cand = candidatos_pc(gente)
                def coste_pc(p):
                    if grupo == 'TARDE': return pc_horas[p] / max(tot_g[(grupo, p)], 1) + (5 if 'PRODUCT CARE' in previo[p] else 0) + rnd.random() * 0.01
                    return cnt_g[(grupo, p)]['PRODUCT CARE'] / max(tot_g[(grupo, p)], 1) + (5 if 'PRODUCT CARE' in previo[p] else 0) + rnd.random() * 0.01
                pc = min(cand, key=coste_pc) if cand else None
            for ci, (pres, n) in enumerate(info):
                if not pres: continue
                gentes = list(pres); lst = tareas_para(n, len(gentes))
                activos = set().union(*pres.values())   # días del ciclo en que trabaja alguien del turno (sin festivos ni cierres)
                uno = {p: (ci == 0 or FINDE) and len(pres[p]) == 1 and len(activos) > 1 for p in gentes}   # viene 1 día al ciclo (1; con finde, cualquiera): nada importante
                elig = sum(1 for p in gentes if not uno[p])
                imp = [t for t in lst if t in IMPORTANTES]
                if pc in pres and 'PRODUCT CARE' in imp and (ORDEN_PC or 'ENCAJADO' in imp):   # el PC cruza toda la semana: no se parte
                    imp.remove('PRODUCT CARE'); imp.insert(0 if ORDEN_PC else imp.index('ENCAJADO'), 'PRODUCT CARE')
                while len(imp) > elig:                    # no hay bastantes para las importantes: la menos prioritaria se absorbe
                    t = imp.pop(); i = lst.index(t); lst[i] = 'ENCAJADO 2' if 'ENCAJADO 2' not in lst else 'RFID'
                if 'PRODUCT CARE' in lst and pc not in pres:     # nadie válido para el PC: no se fuerza
                    lst[lst.index('PRODUCT CARE')] = 'ENCAJADO' if 'ENCAJADO' not in lst else ('ENCAJADO 2' if 'ENCAJADO 2' not in lst else 'RFID')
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
                    if t != 'PRODUCT CARE' and any(t in asig.get((w, gg, p), ()) for gg in ('MAÑANA', 'TARDE', 'NOCHE')): c += 100000
                    if t != 'PRODUCT CARE':        # variedad: no repetir en el ciclo siguiente, ni en las 2–3 semanas siguientes
                        for d, (ww, tt) in enumerate(reversed(hist[p][-VENTANA:]), 1):
                            if tt == t and (d == 1 or w - ww <= 2): c += dist_pen(d, PESOS['g_ult'], PESOS['g_mismo'], PESOS['g_var'])
                    if FINDE and t == 'VARIOS' and solo_finde(w, p): c += 100000   # el finde hará varios
                    if FINDE and w > 0 and (ci == 0 or not (asig.get((w, grupo, p)) or [None])[0]):   # primer ciclo tras el finde
                        for gg in ('MAÑANA', 'TARDE'):
                            a_ = asig.get((w - 1, gg, p))
                            if a_ and a_[2] == t: c += fds_pen(w - 1, gg)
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
                    asig.setdefault((w, grupo, p), [None] * NC)[ci] = t
                    nd = len(pres[p])
                    cnt_g[(grupo, p)][t] += nd; cnt_a[p][t] += nd; tot_g[(grupo, p)] += nd; tot_a[p] += nd
                    ahora[p].add(t); hist[p].append((w, t))
                    if t == 'PRODUCT CARE':
                        if grupo == 'MAÑANA' and p == 'JUANMA': jpc.setdefault(w, set()).update(pres[p])
                        if grupo == 'TARDE':
                            pc_horas[p] += sum(5 if d in jpc.get(w, set()) else 8 for d in pres[p])
        # fin de semana (prueba): 1 persona -> varios; 2 -> varios y carga; no repetir la tarea de entre semana
        for grupo, pres in finde_semana(w).items():
            n = max(sum(1 for p in pres if d in pres[p]) for d in (5, 6))
            gentes = list(pres); rnd.shuffle(gentes)
            if n <= 1: elec = {p: 'VARIOS' for p in gentes}
            else:
                lst = ['VARIOS', 'CARGA', 'ENCAJADO', 'ENCAJADO 2', 'RFID'][:max(n, len(gentes))]
                def coste_f(p, t):
                    key = (grupo, p)
                    c = 100 * cnt_g[key][t] / max(tot_g[key], 1) + 40 * cnt_a[p][t] / max(tot_a[p], 1)
                    if any(t in asig.get((w, gg, p), ()) for gg in ('MAÑANA', 'TARDE', 'NOCHE')): c += 100000
                    for d, (ww, tt) in enumerate(reversed(hist[p][-VENTANA:]), 1):
                        if tt == t and (d == 1 or w - ww <= 2): c += dist_pen(d, PESOS['g_ult'], PESOS['g_mismo'], PESOS['g_var'])
                    return c * prio(p)
                mejor = min(itertools.permutations(lst, len(gentes)), key=lambda perm: sum(coste_f(p, t) for p, t in zip(gentes, perm)))
                elec = dict(zip(gentes, mejor))
            for p, t in elec.items():
                asig.setdefault((w, grupo, p), [None] * NC)[2] = t
                nd = len(pres[p])
                cnt_g[(grupo, p)][t] += nd; cnt_a[p][t] += nd; tot_g[(grupo, p)] += nd; tot_a[p] += nd
                ahora[p].add(t)      # el finde no entra en el historial de repeticiones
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
BASE = int(os.environ.get('SEMILLA_BASE', '0'))      # para probar otros arranques
for seed in range(BASE, BASE + SEED_TRIES):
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
            act0 = set().union(*pres.values()) if pres else set()
            pres = {p: ds for p, ds in pres.items() if not descolgado(w, p, ds, act0) and (w, grupo, p) in asig and asig[(w, grupo, p)][ci]}
            if pres: SLOT[(w, grupo, ci)] = pres
    for grupo, pres in finde_semana(w).items():
        if any(sum(1 for p in pres if d in pres[p]) >= 2 for d in (5, 6)): SLOT[(w, grupo, 2)] = pres   # finde con 2: varios/carga
def uno_dia(w, g, ci, p):
    if ci == 2: return False
    pres = SLOT[(w, g, ci)]; act = set().union(*pres.values())
    return (ci == 0 or FINDE) and len(pres[p]) == 1 and len(act) > 1
def parcial(w, g, ci, p):
    if ci == 2: return False
    pres = SLOT[(w, g, ci)]; return pres[p] < set().union(*pres.values())
GRUPOS_ = ('MAÑANA', 'TARDE', 'NOCHE')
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
            if t and ci < 2: seq[p].append((w, ci, g))      # el finde no cuenta para repeticiones
    for p in seq: seq[p].sort()
    pos = {(p, w, ci): i for p, l in seq.items() for i, (w, ci, g) in enumerate(l)}
    def tarea(p, w, ci, g): return asig[(w, g, p)][ci]
    def rep_local(p, w, ci, g, t):
        if t == 'PRODUCT CARE': return 0
        if ci == 2:      # finde: solo que no repita la de entre semana
            return 10 ** 6 * sum(1 for gg in GRUPOS_ for tt in asig.get((w, gg, p), [None] * NC)[:2] if tt == t)
        c = 10 ** 6 * sum(1 for gg in GRUPOS_ if NC > 2 and asig.get((w, gg, p), [None] * NC)[2] == t)
        i = pos[(p, w, ci)]; l = seq[p]
        for j in range(max(0, i - VENTANA), min(len(l), i + VENTANA + 1)):
            if j == i: continue
            ww, cc, gg = l[j]
            if (abs(j - i) > 1 and abs(ww - w) > 2) or asig[(ww, gg, p)][cc] != t: continue
            if ww == w: c += 10 ** 6                      # misma semana: prohibido
            elif abs(j - i) == 1 and FINDE and ((cc == 2 and ww == w - 1) or (ci == 2 and ww == w + 1)):
                wf, gf = (ww, gg) if cc == 2 else (w, g)
                c += fds_pen(wf, gf)                      # finde -> arranque de la semana siguiente
            else: c += dist_pen(abs(j - i), PESOS['rep'], PESOS['mismo'], PESOS['var']) * prio(p)
        return c
    def extra(w, g, ci, p, t):
        c = 0
        if t in IMPORTANTES and uno_dia(w, g, ci, p): c += 10 ** 8      # manda más que no repetir en la semana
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

def reparar(asig, cnt_g):
    """semanas en que alguien repite tarea (p. ej. varios entre semana y el finde): se prueban juntas todas las combinaciones
    de los dos ciclos de ese turno y se queda la que no repite y cambia menos cosas"""
    arregladas = 0
    for w in range(len(SEM)):
        for g in ('MAÑANA', 'TARDE', 'NOCHE'):
            ks = [k for k in asig if k[0] == w and k[1] == g]
            def dup(p):
                ts = [t for gg in ('MAÑANA', 'TARDE', 'NOCHE') for t in asig.get((w, gg, p), ()) if t and t != 'PRODUCT CARE']
                return len(ts) - len(set(ts))
            if not any(dup(k[2]) for k in ks): continue
            slots = [ci for ci in (0, 1) if (w, g, ci) in SLOT]
            opciones = []
            for ci in slots:
                ps = [p for p in SLOT[(w, g, ci)] if asig[(w, g, p)][ci] != 'PRODUCT CARE']
                ts = [asig[(w, g, p)][ci] for p in ps]
                perms = sorted(set(itertools.permutations(ts)))[:5000]
                opciones.append((ci, ps, ts, perms))
            antes = {(ci, p): asig[(w, g, p)][ci] for ci, ps, ts, _ in opciones for p in ps}
            mejor = None
            for combo in itertools.islice(itertools.product(*[o[3] for o in opciones]), 200000):
                for (ci, ps, ts, _), perm in zip(opciones, combo):
                    for p, t in zip(ps, perm): asig[(w, g, p)][ci] = t
                c = sum(dup(k[2]) for k in ks) * 10 ** 6
                for (ci, ps, ts, _), perm in zip(opciones, combo):
                    for p, t in zip(ps, perm):
                        if t in IMPORTANTES and uno_dia(w, g, ci, p): c += 10 ** 8     # esta manda más que no repetir
                        if t != antes[(ci, p)]: c += 1
                        if w > 0 and (ci == 0 or not asig[(w, g, p)][0]):
                            for gg in ('MAÑANA', 'TARDE'):
                                a_ = asig.get((w - 1, gg, p))
                                if a_ and a_[2] == t: c += fds_pen(w - 1, gg)
                if mejor is None or c < mejor[0]: mejor = (c, combo)
            for (ci, ps, ts, _), perm in zip(opciones, mejor[1]):
                for p, t in zip(ps, perm):
                    old = antes[(ci, p)]; asig[(w, g, p)][ci] = t
                    if t != old:
                        nd = len(SLOT[(w, g, ci)][p]); cnt_g[(g, p)][old] -= nd; cnt_g[(g, p)][t] += nd
            arregladas += 1
    return arregladas
if FINDE: print('semanas reparadas', reparar(asig, cnt_g))
# recalcular cuentas por persona tras la mejora
cnt_a = collections.defaultdict(collections.Counter)
for (g, p), c in cnt_g.items(): cnt_a[p].update(c)
print('desigualdad tras mejorar', round(puntuacion(cnt_g), 1))

# ---------- PASO 1 (prueba por partes): solo product care para todos + rotación limpia de Juanma (central) y Chema en la mañana
PASO = os.environ.get('PASO', '')
PARTIDO = {}      # (w, grupo, persona, ciclo) -> 'jueves' / 'viernes' cuando dos comparten la tarea del ciclo 2
PASO_N = PASO
UNO_SUAVE = os.environ.get('UNO_SUAVE', '0') == '1'; W_UNO = float(os.environ.get('W_UNO', '150'))   # 1 día al ciclo: importante solo si hace falta
if PASO in ('1', '2', '3', '4', '5'):
    FIJOS_M = ['JUANMA', 'CHEMA']
    ORDEN_T = ['VARIOS', 'CARGA', 'ENCAJADO']          # el orden de la rueda
    nuevo = {}
    # 1) product care de todos según el plan (o encajado si con 3 en el ciclo el PC se absorbe)
    info_c = {}      # (w, grupo, ci) -> (pres, lst, activos)
    for w in range(len(SEM)):
        for grupo, gente in grupos_semana(w).items():
            for ci, dias in enumerate(CICLOS):
                pres = {p: ds & set(dias) for p, ds in gente.items() if ds & set(dias)}
                act0 = set().union(*pres.values()) if pres else set()
                pres = {p: ds for p, ds in pres.items() if not descolgado(w, p, ds, act0)}
                pres = sin_uno(pres, dias)
                if not pres: continue
                n = max(sum(1 for p in pres if d in pres[p]) for d in dias)
                lst = tareas_g(grupo, n, len(pres)); activos = set().union(*pres.values())
                pc = PLAN_PC.get((w, grupo))
                if pc in pres and solo_dos(pres, pc): pc = None      # algún día quedan 2: varios y carga todo el ciclo, sin PC
                uno = {p: (ci == 0 or FINDE or (UNO_FUERA and UNO_CICLOS == '12')) and len(pres[p]) == 1 and len(activos) > 1 for p in pres}
                elig = len(pres) if UNO_SUAVE else sum(1 for p in pres if not uno[p]); imp = [t for t in lst if t in IMPORTANTES]
                if pc in pres and 'PRODUCT CARE' in imp and (ORDEN_PC or 'ENCAJADO' in imp):   # el PC no se parte
                    imp.remove('PRODUCT CARE'); imp.insert(0 if ORDEN_PC else imp.index('ENCAJADO'), 'PRODUCT CARE')
                while len(imp) > elig:
                    t = imp.pop(); i = lst.index(t); lst[i] = 'ENCAJADO 2' if 'ENCAJADO 2' not in lst else 'RFID'
                if 'PRODUCT CARE' in lst and pc not in pres: lst[lst.index('PRODUCT CARE')] = 'ENCAJADO' if 'ENCAJADO' not in lst else ('ENCAJADO 2' if 'ENCAJADO 2' not in lst else 'RFID')
                if pc in pres:
                    t = 'PRODUCT CARE' if 'PRODUCT CARE' in lst else ('ENCAJADO' if 'ENCAJADO' in lst else None)
                    if t:
                        nuevo.setdefault((w, grupo, pc), [None] * NC)[ci] = t; lst.remove(t)
                info_c[(w, grupo, ci)] = (pres, lst, activos, uno)
    BASE_FIJA = {k: list(v) for k, v in nuevo.items()}
    def limpiar(personas, solo=None, menos=None):
        for k in list(nuevo):
            w_, g_, q_ = k
            if q_ not in personas or (solo and g_ != solo) or (menos and g_ == menos): continue
            if k in BASE_FIJA: nuevo[k] = list(BASE_FIJA[k])
            else: del nuevo[k]
    def prohibidas(q, w, G, ci):
        """Juanma (central) y la tarde coinciden 3 horas: no pueden tener la misma tarea (salvo product care)"""
        if not CRUCE or ci == 2: return set()
        jd = juanma_cm(w) & set(CICLOS[ci])
        if not jd: return set()
        if G == 'TARDE':
            pr = info_c.get((w, 'TARDE', ci), ({},))[0]
            if q in pr and not (pr[q] & jd): return set()
            jt = (nuevo.get((w, 'MAÑANA', 'JUANMA')) or [None] * NC)[ci]
            return {jt} - {None, 'PRODUCT CARE'}
        if G == 'MAÑANA' and q == 'JUANMA':
            pr = info_c.get((w, 'TARDE', ci), ({},))[0]
            return {(nuevo.get((w, 'TARDE', x)) or [None] * NC)[ci] for x in pr if pr[x] & jd} - {None, 'PRODUCT CARE'}
        return set()
    def relevo(lst, quitar):
        """la tarea que deja Juanma al irse la coge el de encajado 2 (o RFID)"""
        return ['ENCAJADO 2' if 'ENCAJADO 2' not in lst else 'RFID'] if quitar & set(lst) else []
    PEN_HUECO = int(os.environ.get('PEN_HUECO', '80')); PEN_ACTIVA = [False]
    COBERTURA = os.environ.get('COBERTURA', '1') == '1'; PROCESADOS = set(); W_COB = float(os.environ.get('W_COB', '400'))
    def pen_cob(w, G, ci, FJ_, asig_fj):
        # cada día del ciclo: varios y carga cubiertos (y PC/encajado con 3, y los dos con 4) por los que están ese día;
        # las importantes, mejor a quien va el ciclo entero
        if ci == 2 or (w, G, ci) not in info_c: return 0
        pres, lst, activos, uno = info_c[(w, G, ci)]
        def tk(q): return asig_fj[q] if q in asig_fj else (nuevo.get((w, G, q)) or [None] * NC)[ci]
        hay_pc = 'PRODUCT CARE' in {tk(q) for q in pres}
        c = 0
        for d in activos:
            pr_d = [q for q in pres if d in pres[q]]; k = len(pr_d)
            if k < 2: continue
            tiene = {tk(q) for q in pr_d}
            if CRUCE and G == 'TARDE' and d in juanma_cm(w):      # Juanma cuenta también en la tarde
                tiene.add((nuevo.get((w, 'MAÑANA', 'JUANMA')) or [None] * NC)[ci])
            falta = [W_COB for t in ('VARIOS', 'CARGA') if t not in tiene]
            if k >= 3 and not ({'PRODUCT CARE', 'ENCAJADO'} & tiene): falta.append(W_COB * 0.4)
            if k >= 4 and hay_pc and 'ENCAJADO' not in tiene: falta.append(W_COB * 0.3)
            libres = sum(1 for q in pr_d if q not in FJ_ and q not in PROCESADOS and not tk(q))
            falta.sort(); c += sum(falta[:max(0, len(falta) - libres)])
        for q in pres:
            t = tk(q)
            if t in ('VARIOS', 'CARGA', 'ENCAJADO') and not pres[q] >= activos:
                c += (W_UNO if uno[q] else 0) + (6 if t == 'ENCAJADO' else 12)   # mejor a quien va el ciclo entero
        return c
    def pen_hueco(w, G, ci, FJ_, asig_fj):
        if COBERTURA: return pen_cob(w, G, ci, FJ_, asig_fj)
        # tarea sin hacer mientras alguien del ciclo está en blanco
        if ci == 2 or int(PASO_N) < 5 or not PEN_ACTIVA[0] or (w, G, ci) not in info_c: return 0
        pres, lst, activos, uno = info_c[(w, G, ci)]
        hechas = {(nuevo.get((w, G, q)) or [None] * NC)[ci] for q in pres if q not in FJ_} | set(asig_fj.values())
        blanco = any(not (nuevo.get((w, G, q)) or [None] * NC)[ci] for q in pres if q not in FJ_) or \
                 any(q in pres and not t for q, t in asig_fj.items())
        return PEN_HUECO * sum(1 for t in lst if t not in hechas) if blanco else 0
    # 2) ruedas limpias de los fijos (programación dinámica sobre sus ciclos, también el finde en mañana y tarde)
    RUEDAS = [('MAÑANA', ['JUANMA', 'CHEMA']), ('NOCHE', ['ARMANDO', 'RUBEN S', 'JUANMA V']),
              ('TARDE', ['MICHEL', 'ALFREDO', 'IRENE', 'SOFIA'])][:min(int(PASO_N), 3)]
    SOLO_PC = os.environ.get('SOLO_PC', '0') == '1'      # solo el product care (paso a paso)
    if SOLO_PC: RUEDAS = []
    def coste_t(t, ult):
        if t is None or t == 'PRODUCT CARE': return 0
        c = 0
        if ult == t: c += 1000                                   # repetir la del ciclo anterior
        if t in ORDEN_T and ult in ORDEN_T and t != ORDEN_T[(ORDEN_T.index(ult) + 1) % 3]: c += 6   # se sale del orden de la rueda
        if t not in ORDEN_T: c += 4                              # encajado 2 / RFID: mejor las de la rueda
        return c
    def rueda(G, FJ):
        slots = []
        for w in range(len(SEM)):
            for ci in (0, 1):
                k = (w, G, ci)
                if k in info_c and any(p in info_c[k][0] for p in FJ): slots.append((w, ci))
            if FINDE and G in ('MAÑANA', 'TARDE'):
                fs = finde_semana(w).get(G, {})
                if any(p in fs for p in FJ): slots.append((w, 2))
        def opciones(w, ci):
            res = {}
            if ci == 2:
                fs = finde_semana(w)[G]; n = max(sum(1 for p in fs if d in fs[p]) for d in (5, 6))
                base = ['VARIOS'] if n <= 1 else ['VARIOS', 'CARGA']
                ya = {(nuevo.get((w, G, q)) or [None] * NC)[2] for q in fs if q not in FJ} - {None}
                for p in FJ: res[p] = ([t for t in base if t not in ya] + [None]) if p in fs else [None]
                return res
            pres, lst, activos, uno = info_c[(w, G, ci)]
            for p in FJ:
                if p not in pres: res[p] = [None]; continue
                fijo = (nuevo.get((w, G, p)) or [None] * NC)[ci]
                proh = prohibidas(p, w, G, ci)
                if fijo and (fijo not in proh or p == 'JUANMA'): res[p] = [fijo]; continue
                if fijo: res[p] = relevo(lst, proh) or ['RFID']; continue
                ts = sorted((set(lst) - proh) | set(relevo(lst, proh)), key=lambda t: TAREAS.index(t))
                if uno[p] and not UNO_SUAVE: ts = [t for t in ts if t not in IMPORTANTES] + [None]   # 1 día: tarea menor o en blanco
                elif uno[p]: ts = ts + [None]
                elif int(PASO_N) >= 5: ts = ts + [None]                             # si los rotativos ya lo cubren todo
                res[p] = ts
            return res
        nF = len(FJ)
        est = {(tuple([None] * nF), tuple([frozenset()] * nF), -1): (0, None)}
        for (w, ci) in slots:
            ops = opciones(w, ci)
            # los que no son fijos y ya tienen tarea fija en este ciclo (PC): sus tareas no se pueden repetir
            ocupadas = set()
            if True:
                for (ww, gg, q), ts in nuevo.items():
                    if ww == w and gg == G and q not in FJ and ts[ci]: ocupadas.add(ts[ci])
            nxt = {}
            for (ult, sem, ws), (c0, prev) in est.items():
                if ws != w: sem = tuple([frozenset()] * nF)
                for combo in itertools.product(*[ops[p] for p in FJ]):
                    reales = [t for t in combo if t and t != 'PRODUCT CARE']
                    if len(reales) != len(set(reales)) or set(reales) & ocupadas: continue
                    if any(t and t != 'PRODUCT CARE' and t in sem[i] for i, t in enumerate(combo)): continue
                    c = c0 + (sum(coste_t(t, ult[i]) for i, t in enumerate(combo)) if ci < 2 else 0)
                    c += sum(50 for i, t in enumerate(combo) if t is None and ops[FJ[i]] != [None])   # en blanco si no cuadra
                    c += pen_hueco(w, G, ci, FJ, dict(zip(FJ, combo)))
                    nu = tuple(ult[i] if (ci == 2 or not t) else t for i, t in enumerate(combo))   # el PC corta la cadena
                    ns = tuple(sem[i] | ({t} if t else set()) for i, t in enumerate(combo))
                    key = (nu, ns, w)
                    if key not in nxt or c < nxt[key][0]: nxt[key] = (c, (prev, (w, ci, combo)))
            est = nxt
        c, nodo = min(est.values(), key=lambda x: x[0])
        while nodo:
            nodo, (w, ci, combo) = nodo
            for p, t in zip(FJ, combo):
                if t: nuevo.setdefault((w, G, p), [None] * NC)[ci] = t
        print('PASO: rueda', G, FJ, 'coste', c)
        PROCESADOS.update(FJ)
    ROT_PRIMERO = int(PASO_N) >= 4 and os.environ.get('ROT_PRIMERO', '1') == '1'
    if not ROT_PRIMERO:
        for G, FJ in RUEDAS: rueda(G, FJ)

    # 3) paso 4: Bea y Denia, una sola rueda que las sigue al cambiar de mañana a tarde
    def rueda_rot(FJ, fuera=None):
        fuera = fuera or {}
        def grp(w, p):
            for gg, gente in grupos_semana(w).items():
                if p in gente: return gg
            return None
        slots = []
        for w in range(len(SEM)):
            for ci in (0, 1):
                if any((w, grp(w, p), ci) in info_c and p in info_c[(w, grp(w, p), ci)][0] for p in FJ): slots.append((w, ci))
            if FINDE and any(p in finde_semana(w).get(grp(w, p), {}) for p in FJ if grp(w, p) in ('MAÑANA', 'TARDE')):
                slots.append((w, 2))
        def opciones(w, ci):
            res = {}
            for p in FJ:
                G = grp(w, p)
                if fuera.get(p) == G:      # semanas de su turno fijo: ya están puestas, solo se siguen
                    res[p] = [(nuevo.get((w, G, p)) or [None] * NC)[ci]]; continue
                if ci == 2:
                    fs = finde_semana(w).get(G, {}) if G in ('MAÑANA', 'TARDE') else {}
                    if p not in fs: res[p] = [None]; continue
                    if any((nuevo.get((w, G, q)) or [None] * NC)[2] for q in fs if q not in FJ):
                        res[p] = [None]; continue      # ese finde ya lo cubre un fijo
                    n = max(sum(1 for q in fs if d in fs[q]) for d in (5, 6))
                    res[p] = ['VARIOS'] if n <= 1 else ['VARIOS', 'CARGA']; continue
                k = (w, G, ci)
                if k not in info_c or p not in info_c[k][0]: res[p] = [None]; continue
                pres, lst, activos, uno = info_c[k]
                fijo = (nuevo.get((w, G, p)) or [None] * NC)[ci]
                proh = prohibidas(p, w, G, ci)
                if fijo and (fijo not in proh or p == 'JUANMA'): res[p] = [fijo]; continue
                if fijo: res[p] = relevo(lst, proh) or ['RFID']; continue
                ocup = {(nuevo.get((w, G, q)) or [None] * NC)[ci] for q in pres if q not in FJ} - {None}
                ts = sorted((set(lst) - ocup - proh) | (set(relevo(lst, proh)) - ocup), key=lambda t: TAREAS.index(t))
                if uno[p] and not UNO_SUAVE: ts = [t for t in ts if t not in IMPORTANTES]
                res[p] = ts + [None]
            return res
        nF = len(FJ)
        est = {(tuple([None] * nF), tuple([frozenset()] * nF), -1): (0, None)}
        for (w, ci) in slots:
            ops = opciones(w, ci); gs = [grp(w, p) for p in FJ]
            nxt = {}
            for (ult, sem, ws), (c0, prev) in est.items():
                if ws != w: sem = tuple([frozenset()] * nF)
                for combo in itertools.product(*[ops[p] for p in FJ]):
                    if any(gs[i] == gs[j] and combo[i] and combo[i] == combo[j] and (ci == 2 or combo[i] != 'PRODUCT CARE')
                           for i in range(nF) for j in range(i + 1, nF)): continue
                    if any(t and t != 'PRODUCT CARE' and t in sem[i] for i, t in enumerate(combo)): continue
                    c = c0 + (sum(coste_t(t, ult[i]) for i, t in enumerate(combo)) if ci < 2 else 0)
                    c += sum(60 for i, t in enumerate(combo) if t is None and ops[FJ[i]] != [None])
                    for G_ in set(gs):
                        if G_ and fuera.get(FJ[0]) != G_:
                            c += pen_hueco(w, G_, ci, FJ, {FJ[i]: combo[i] for i in range(nF) if gs[i] == G_})
                    c += sum(3 for i, t in enumerate(combo) if t and ci < 2 and gs[i] == 'NOCHE' and t == 'VARIOS' and False)
                    nu = tuple(ult[i] if (ci == 2 or not t) else t for i, t in enumerate(combo))   # el PC corta la cadena
                    ns = tuple(sem[i] | ({t} if t else set()) for i, t in enumerate(combo))
                    key = (nu, ns, w)
                    if key not in nxt or c < nxt[key][0]: nxt[key] = (c, (prev, (w, ci, combo)))
            est = nxt
        c, nodo = min(est.values(), key=lambda x: x[0])
        while nodo:
            nodo, (w, ci, combo) = nodo
            for p, t in zip(FJ, combo):
                if t: nuevo.setdefault((w, grp(w, p), p), [None] * NC)[ci] = t
        print('PASO: rueda rotativa', FJ, 'coste', c)
        PROCESADOS.update(FJ)
    if int(PASO_N) >= 4: rueda_rot(['BEA', 'DENIA'])
    RONDAS = int(os.environ.get('RONDAS', '3')) if int(PASO_N) >= 5 else 1
    ROT5_ANTES = os.environ.get('ROT5_ANTES', '0') == '1'
    if int(PASO_N) >= 5 and ROT5_ANTES:
        rueda_rot(['ESTHER', 'DAVID P']); rueda_rot(['DIEGO ARMANDO', 'LORENA'])
    if ROT_PRIMERO:
        for G, FJ in RUEDAS: rueda(G, FJ)
    if int(PASO_N) >= 5 and not ROT5_ANTES:
        rueda_rot(['ESTHER', 'DAVID P']); rueda_rot(['DIEGO ARMANDO', 'LORENA'])
    if int(PASO_N) >= 5:      # fijos en semanas fuera de su turno (verano, coberturas)
        for G, FJ in RUEDAS:
            for p in FJ:
                if any(p in gente for w in range(len(SEM)) for gg, gente in grupos_semana(w).items() if gg != G):
                    rueda_rot([p], fuera={p: G})
    for ronda in range(1, RONDAS):     # cada rueda se rehace sabiendo lo que tienen las demás
        print('PASO: ronda', ronda + 1)
        PEN_ACTIVA[0] = True
        limpiar({'BEA', 'DENIA'}); rueda_rot(['BEA', 'DENIA'])
        for G, FJ in RUEDAS: limpiar(set(FJ), solo=G); rueda(G, FJ)
        limpiar({'ESTHER', 'DAVID P'}); rueda_rot(['ESTHER', 'DAVID P'])
        limpiar({'DIEGO ARMANDO', 'LORENA'}); rueda_rot(['DIEGO ARMANDO', 'LORENA'])
        for G, FJ in RUEDAS:
            for p in FJ:
                if any(p in gente for w in range(len(SEM)) for gg, gente in grupos_semana(w).items() if gg != G):
                    limpiar({p}, menos=G); rueda_rot([p], fuera={p: G})

    # 4) que no quede una tarea sin hacer con alguien en blanco: cadenas de cambio sin crear repeticiones
    def t_de(w, G, q, ci): return (nuevo.get((w, G, q)) or [None] * NC)[ci]
    def vale(q, w, G, ci, t, quitar=None):
        if t is None: return True
        pres, lst, activos, uno = info_c[(w, G, ci)]
        if uno[q] and t in IMPORTANTES and not UNO_SUAVE: return False
        if t == 'PRODUCT CARE': return False
        if t in prohibidas(q, w, G, ci): return False
        semana = {t_de(w, gg, q, c) for gg in ('MAÑANA', 'TARDE', 'NOCHE') for c in range(NC) if (gg, c) != (G, ci)} - {None}
        if t in semana: return False
        seq = sorted((ww, c, gg) for (ww, gg, qq), ts in nuevo.items() if qq == q for c in (0, 1) if ts[c] and (ww, c) != (w, ci))
        ant = [x for x in seq if (x[0], x[1]) < (w, ci)]; sig = [x for x in seq if (x[0], x[1]) > (w, ci)]
        if ant and t_de(ant[-1][0], ant[-1][2], q, ant[-1][1]) == t: return False
        if sig and t_de(sig[0][0], sig[0][2], q, sig[0][1]) == t: return False
        return True
    RELLENAR = os.environ.get('RELLENAR', '0') == '1'; rellenos = []
    # 4a) intercambios dentro de cada ciclo para que cada día estén varios y carga (sin crear repeticiones)
    if COBERTURA and int(PASO_N) >= 5:
        mejoras = 0
        for vuelta in range(4):
            cambio = False
            for (w, G, ci), (pres, lst, activos, uno) in info_c.items():
                if ci == 2: continue
                base = pen_cob(w, G, ci, set(), {})
                if base < W_COB * 0.3: continue
                gente = list(pres)
                for i in range(len(gente)):
                    for j in range(len(gente)):
                        q, r_ = gente[i], gente[j]
                        tq, tr = t_de(w, G, q, ci), t_de(w, G, r_, ci)
                        if 'PRODUCT CARE' in (tq, tr): continue
                        if i < j and tq != tr:     # intercambio
                            nuevo.setdefault((w, G, q), [None] * NC); nuevo.setdefault((w, G, r_), [None] * NC)
                            nuevo[(w, G, q)][ci], nuevo[(w, G, r_)][ci] = None, None
                            ok = vale(q, w, G, ci, tr) and vale(r_, w, G, ci, tq)
                            nuevo[(w, G, q)][ci], nuevo[(w, G, r_)][ci] = tr, tq
                            if ok and pen_cob(w, G, ci, set(), {}) < base - 1:
                                base = pen_cob(w, G, ci, set(), {}); mejoras += 1; cambio = True
                            else:
                                nuevo[(w, G, q)][ci], nuevo[(w, G, r_)][ci] = tq, tr
                        elif i == j:                 # cambiar a una tarea que falta
                            for u in lst:
                                if u == tq or u == 'PRODUCT CARE' or u in {t_de(w, G, x, ci) for x in pres}: continue
                                nuevo.setdefault((w, G, q), [None] * NC)[ci] = None
                                ok = vale(q, w, G, ci, u)
                                nuevo[(w, G, q)][ci] = u
                                if ok and pen_cob(w, G, ci, set(), {}) < base - 1:
                                    base = pen_cob(w, G, ci, set(), {}); mejoras += 1; cambio = True; tq = u
                                else: nuevo[(w, G, q)][ci] = tq
            if not cambio: break
        print('PASO: intercambios de cobertura', mejoras)
    YA = {'BEA', 'DENIA', 'JUANMA', 'CHEMA', 'MICHEL', 'ALFREDO', 'IRENE', 'SOFIA'} | (
        {'ESTHER', 'DAVID P', 'DIEGO ARMANDO', 'LORENA', 'ARMANDO', 'RUBEN S', 'JUANMA V'} if int(PASO_N) >= 5 else set())
    if int(PASO_N) >= 4:
        arregl = 0; quedan = []
        for (w, G, ci), (pres, lst, activos, uno) in sorted(info_c.items(), key=lambda x: (x[0][0], x[0][2])):
            if G == 'NOCHE' and int(PASO_N) < 5: continue
            for _ in range(3):
                hechas = [t_de(w, G, q, ci) for q in pres] + ([t_de(w, 'MAÑANA', 'JUANMA', ci)] if CRUCE and G == 'TARDE' and juanma_cm(w) & set(CICLOS[ci]) else [])
                falta = [t for t in lst if t not in hechas]
                blancos = [q for q in pres if not t_de(w, G, q, ci) and q in YA]
                if not falta or not blancos: break
                hecho = False
                for u in falta:
                    for b in blancos:
                        if vale(b, w, G, ci, u):
                            nuevo.setdefault((w, G, b), [None] * NC)[ci] = u; hecho = True; break
                        for q in pres:           # b coge la de q y q coge la que falta
                            tq = t_de(w, G, q, ci)
                            if q == b or q not in YA or not tq or tq == 'PRODUCT CARE': continue
                            if vale(b, w, G, ci, tq) and vale(q, w, G, ci, u):
                                nuevo[(w, G, q)][ci] = u; nuevo.setdefault((w, G, b), [None] * NC)[ci] = tq; hecho = True; break
                        if hecho: break
                        for q in pres:           # cadena de 3: b coge la de q, q la de r, r la que falta
                            tq = t_de(w, G, q, ci)
                            if q == b or q not in YA or not tq or tq == 'PRODUCT CARE' or not vale(b, w, G, ci, tq): continue
                            for r in pres:
                                tr = t_de(w, G, r, ci)
                                if r in (b, q) or r not in YA or not tr or tr == 'PRODUCT CARE': continue
                                if vale(q, w, G, ci, tr) and vale(r, w, G, ci, u):
                                    nuevo[(w, G, r)][ci] = u; nuevo[(w, G, q)][ci] = tr
                                    nuevo.setdefault((w, G, b), [None] * NC)[ci] = tq; hecho = True; break
                            if hecho: break
                        if hecho: break
                    if hecho: break
                if not hecho: break
                arregl += 1
            hechas = [t_de(w, G, q, ci) for q in pres] + ([t_de(w, 'MAÑANA', 'JUANMA', ci)] if CRUCE and G == 'TARDE' and juanma_cm(w) & set(CICLOS[ci]) else [])
            falta = [t for t in lst if t not in hechas]; blancos = [q for q in pres if not t_de(w, G, q, ci) and q in YA]
            if falta and blancos:
                pres_ = info_c[(w, G, ci)][0]; uno_ = info_c[(w, G, ci)][3]
                def sem_(q): return {t_de(w, gg, q, c) for gg in ('MAÑANA', 'TARDE', 'NOCHE') for c in range(NC)} - {None}
                ok = [(q, u) for u in falta for q in blancos if not (uno_[q] and u in IMPORTANTES) and u not in sem_(q) and u not in prohibidas(q, w, G, ci)]
                if ok and RELLENAR:
                    q, u = ok[0]; nuevo.setdefault((w, G, q), [None] * NC)[ci] = u; rellenos.append((SEM[w][1], G, ci, q, u)); continue
                quedan.append((SEM[w][1], G, ci, falta, blancos, 'se podria repitiendo' if ok else 'ni repitiendo'))
        print('PASO: huecos arreglados', arregl, 'quedan', len(quedan), 'rellenados repitiendo', len(rellenos))
        for x in rellenos: print('   relleno', x)
        for x in quedan: print('   queda', x)
    # 4a') quien va solo el lunes al ciclo 1 (trabaja el finde y libra martes y miércoles): siempre encajado 2 o RFID
    LUNES = {}
    if os.environ.get('LUNES_E2', '1') == '1' and int(PASO_N) >= 5:
        for w in range(len(SEM)):
            for G, gente in grupos_semana(w).items():
                for p, ds in gente.items():
                    if ds & {0, 1, 2} != {0} or len(gente) < 2 or t_de(w, G, p, 0) == 'PRODUCT CARE': continue
                    sem = {t_de(w, gg, p, c) for gg in ('MAÑANA', 'TARDE', 'NOCHE') for c in range(NC) if (gg, c) != (G, 0)}
                    ant = max(((ww, c, gg) for (ww, gg, qq), ts in nuevo.items() if qq == p for c in (0, 1)
                               if ts[c] and (ww, c) < (w, 0)), default=None)
                    prev = t_de(ant[0], ant[2], p, ant[1]) if ant else None
                    ya = {t_de(w, G, q, 0) for q in gente if q != p}
                    proh = prohibidas(p, w, G, 0)
                    t = min(('ENCAJADO 2', 'RFID'), key=lambda u: (u in proh) * 1000 + (u in sem or u == prev) * 100 + (u in ya) + (u == 'RFID') * 0.5)
                    nuevo.setdefault((w, G, p), [None] * NC)[0] = t; LUNES[(w, G, p, 0)] = t
        c_ = collections.Counter(LUNES.values())
        print('PASO: solo el lunes -> encajado 2', c_['ENCAJADO 2'], 'RFID', c_['RFID'])
    # 4b) ciclo 2 partido: si una persona va solo el jueves y otra solo el viernes, comparten una tarea
    #     (p. ej. «carga jueves» y «carga viernes»), como si fueran una persona que hace el ciclo entero
    if os.environ.get('PARTIR', '1') == '1' and int(PASO_N) >= 5:
        npart = 0
        for (w, G, ci), (pres, lst, activos, uno) in sorted(info_c.items()):
            if ci != 1: continue
            sj = [q for q in pres if pres[q] == {3} and t_de(w, G, q, ci) != 'PRODUCT CARE']
            sv = [q for q in pres if pres[q] == {4} and t_de(w, G, q, ci) != 'PRODUCT CARE']
            usados = set()
            for a_ in sj:
                mejor = None
                for b_ in sv:
                    if b_ in usados: continue
                    ta, tb = t_de(w, G, a_, ci), t_de(w, G, b_, ci)
                    base = pen_cob(w, G, ci, set(), {})
                    otros = {t_de(w, G, x, ci) for x in pres if x not in (a_, b_)}
                    for X in TAREAS:
                        if X == 'PRODUCT CARE' or X in otros: continue
                        nuevo.setdefault((w, G, a_), [None] * NC)[ci] = None; nuevo.setdefault((w, G, b_), [None] * NC)[ci] = None
                        ok = vale(a_, w, G, ci, X) and vale(b_, w, G, ci, X)
                        nuevo[(w, G, a_)][ci] = X; nuevo[(w, G, b_)][ci] = X
                        p_ = pen_cob(w, G, ci, set(), {}) - 5 * (TAREAS.index(X) > 3)
                        nuevo[(w, G, a_)][ci] = ta; nuevo[(w, G, b_)][ci] = tb
                        if ok and p_ < base - 1 and (mejor is None or p_ < mejor[0]): mejor = (p_, b_, X)
                if mejor:
                    _, b_, X = mejor
                    nuevo[(w, G, a_)][ci] = X; nuevo[(w, G, b_)][ci] = X
                    PARTIDO[(w, G, a_, ci)] = 'jueves'; PARTIDO[(w, G, b_, ci)] = 'viernes'
                    usados.add(b_); npart += 1
        print('PASO: ciclos 2 partidos (jueves/viernes)', npart)
    # 5) regla de las 3 semanas: en cada 3 semanas de trabajo seguidas, cada persona pasa por varios, carga y encajado
    #    (el product care no cuenta como encajado; con finde, la tarea del finde cuenta). Ver tres_semanas.py
    if os.environ.get('TRES', '1') == '1' and int(PASO_N) >= 5:
        import pickle
        from tres_semanas import mejorar_tres
        if os.environ.get('DUMP3'): pickle.dump((nuevo, info_c, PROCESADOS), open(os.environ['DUMP3'], 'wb'))
        mejorar_tres(nuevo, info_c, NC, pen_cob, IMPORTANTES, UNO_SUAVE, fijas=set(PARTIDO) | set(LUNES), prohibidas=prohibidas if CRUCE else None, W3=float(os.environ.get('W3', '200')),
                     iters=int(os.environ.get('ITER3', '3000000')), seed=int(os.environ.get('SEED3', '1')))
    asig = nuevo
    if SOLO_PC: asig = {k: [t if t == 'PRODUCT CARE' else None for t in v] for k, v in nuevo.items() if 'PRODUCT CARE' in v}
    # cuentas
    cnt_g = collections.defaultdict(collections.Counter); jpc = {}; pc_horas = collections.Counter()
    for (w, g_, p), ts in asig.items():
        for ci, t in enumerate(ts):
            if not t: continue
            ds = finde_semana(w)[g_].get(p, set()) if ci == 2 else info_c.get((w, g_, ci), ({},))[0].get(p, set())
            cnt_g[(g_, p)][t] += len(ds)
            if t == 'PRODUCT CARE' and g_ == 'MAÑANA' and p == 'JUANMA': jpc.setdefault(w, set()).update(ds)
    for (w, g_, p), ts in asig.items():
        if g_ != 'TARDE': continue
        for ci, t in enumerate(ts[:2]):
            if t == 'PRODUCT CARE': pc_horas[p] += sum(5 if d in jpc.get(w, set()) else 8 for d in info_c[(w, g_, ci)][0][p])
    cnt_a = collections.defaultdict(collections.Counter)
    for (g_, p), c in cnt_g.items(): cnt_a[p].update(c)

# ---------- escribir en CALENDARIO (columnas B = ciclo 1, C = ciclo 2)
cal = wb['CALENDARIO']
pat = re.compile(r'XPD!([A-Z]+)(\d+)="(\w+)"')
fila_sem = {}
for r in range(1, cal.max_row + 1):
    v = cal.cell(r, 4).value
    if isinstance(v, dt.datetime): fila_sem[r] = v.date()
lunes2w = {l: i for i, (_, l) in enumerate(SEM)}
# borrar tareas antiguas de B y C (si el origen ya traía una rotación, no deben quedar restos)
for r in range(1, cal.max_row + 1):
    if r in fila_sem: continue
    for c in (2, 3):
        v = cal.cell(r, c).value
        if isinstance(v, str) and re.sub(r'\s*(JUEVES|VIERNES)$', '', v.strip().upper()) in TAREAS: cal.cell(r, c).value = None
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
    t1, t2 = asig[key][:2]
    for col, t in ((2, t1), (3, t2)):
        dia = PARTIDO.get((cur, grupo, p, col - 2))
        cell = cal.cell(r, col); cell.value = (t.lower() + (' ' + dia if dia else '')) if t else None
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
faltan = [k for k in asig if k not in usadas and any(asig[k][:2])]
if faltan: print('sin fila en CALENDARIO:', faltan[:10], len(faltan))

if True:
    # ---------- columna K: tarea del fin de semana, en la fila de la persona cuyo sábado/domingo es de ese turno
    for r in range(1, cal.max_row + 1):
        if cal.cell(r, 11).value is not None: cal.cell(r, 11).value = None
    cur = None; puestas = set()
    def cabK(r, texto, fill):
        c = cal.cell(r, 11, texto); c.font = Font(name='Calibri', size=11, bold=True); c.fill = fill
        c.alignment = Alignment(horizontal='center', vertical='center'); c.border = CAJA
    for r in range(1, cal.max_row + 1):
        if not FINDE:          # sin finde: la columna K queda vacía y sin formato
            if cal.cell(r, 11).has_style: cal.cell(r, 11).style = 'Normal'
            continue
        if r in fila_sem:
            cur = lunes2w.get(fila_sem[r]); cabK(r, 'MAÑANA', F_TURNO); cabK(r + 1, 'FIN DE SEMANA', F_CICLO); continue
        b = cal.cell(r, 2).value
        if isinstance(b, str) and b.strip().upper() == 'TARDE' and cal.cell(r, 4).value == 'TARDE': cabK(r, 'TARDE', F_TURNO)
        if cur is None: continue
        for c in (9, 10):        # sábado y domingo
            v = cal.cell(r, c).value
            m = pat.search(v) if isinstance(v, str) else None
            if not m: continue
            pp, _ = persona_col(column_index_from_string(m.group(1))); g = GRUPO.get(m.group(3))
            k = (cur, g, pp)
            if g in ('MAÑANA', 'TARDE') and k in asig and asig[k][2] and trabajo[cur][pp].get(c - 4) == m.group(3) and k not in puestas:
                cell = cal.cell(r, 11, asig[k][2].lower()); cell.font = BOLD; cell.alignment = Alignment(horizontal='center', vertical='center')
                puestas.add(k)
            break
    sin = [k for k in asig if len(asig[k]) > 2 and asig[k][2] and k not in puestas]
    print('tareas de finde escritas', len(puestas), 'sin fila', sin[:5])

    # ---------- MAPA DE CICLOS: por persona y semana, Tarea 1 y Tarea 2 (la del finde siempre en la 2)
    ws = wb['MAPA DE CICLOS'] if 'MAPA DE CICLOS' in wb.sheetnames else wb.create_sheet('MAPA DE CICLOS')
    BORDE_ROJO = Border(*(Side(style='medium', color='FF0000'),) * 4); MARCADAS = []
    COLOR = {'MAÑANA': 'E2EFDA', 'TARDE': 'E4DFEC', 'NOCHE': 'FCE4D6'}
    filas_p = {}
    for r in range(3, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if v: filas_p[v.strip()] = r
    sem_es = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic']
    for w, (_, lunes) in enumerate(SEM):
        c0 = 2 + 2 * w
        for m in list(ws.merged_cells.ranges):
            if m.min_row == 1 and m.min_col == c0: ws.unmerge_cells(str(m))
        ws.merge_cells(start_row=1, start_column=c0, end_row=1, end_column=c0 + 1)
        h = ws.cell(1, c0, f'SEMANA {w + 1} · {lunes.day:02d}-{sem_es[lunes.month - 1]}')
        h.font = Font(bold=True, color='FFFFFF'); h.fill = PatternFill('solid', fgColor='1F3864')
        h.alignment = Alignment(horizontal='center')
        for k, t in ((0, 'TAREA 1'), (1, 'TAREA 2')):
            x = ws.cell(2, c0 + k, t); x.font = Font(bold=True, size=9); x.alignment = Alignment(horizontal='center')
            x.fill = PatternFill('solid', fgColor='DCE6F1'); ws.column_dimensions[get_column_letter(c0 + k)].width = 12.5
        marcas = collections.defaultdict(list)      # (turno, columna, tarea) -> [(fila, ciclo de origen)]
        for p in starts.values():
            r = filas_p.get(nice(p))
            if not r: continue
            bloques = []        # (ciclo, tarea, días, turno)
            for g in ('MAÑANA', 'TARDE', 'NOCHE'):
                ts = asig.get((w, g, p))
                if not ts: continue
                for ci, t in enumerate(ts):
                    if not t: continue
                    if ci == 2: nd = len(finde_semana(w)[g].get(p, ()))
                    else: nd = len(SLOT.get((w, g, ci), {}).get(p, ())) or len(grupos_semana(w)[g].get(p, set()) & set(CICLOS[ci]))
                    bloques.append((ci, t, nd, g))
            bloques.sort()
            while len(bloques) > 2:      # sobra uno: fuera el de menos días; a igualdad, el que menos importa
                q = min(bloques, key=lambda b: (b[2], b[1] in IMPORTANTES, b[0] == 2))
                bloques.remove(q)
            fin = [b for b in bloques if b[0] == 2]; entre = [b for b in bloques if b[0] != 2]
            if fin: celdas = [(0, entre[0] if entre else None), (1, fin[0])]
            else: celdas = [(b[0], b) for b in entre]
            for k in (0, 1):
                ws.cell(r, c0 + k).value = None; ws.cell(r, c0 + k).fill = PatternFill()
            for k, b in celdas:
                if not b: continue
                x = ws.cell(r, c0 + k, b[1].lower()); x.font = Font(size=9, bold=b[0] == 2)
                x.alignment = Alignment(horizontal='center'); x.fill = PatternFill('solid', fgColor=COLOR[b[3]])
                if b[1] != 'PRODUCT CARE': marcas[(b[3], k, b[1])].append((r, b[0]))
            for k in (0, 1): ws.cell(r, c0 + k).border = Border(*(Side(style='thin', color='BBBBBB'),) * 4)
        # misma tarea en la misma columna y turno, pero de ciclos distintos: no coinciden en días (borde rojo)
        for (g_, k, t), lst in marcas.items():
            if len(lst) > 1 and len({ci for _, ci in lst}) > 1:
                for r, _ in lst: ws.cell(r, c0 + k).border = BORDE_ROJO; MARCADAS.append((w, g_, t))
    ws.freeze_panes = 'B3'; ws.column_dimensions['A'].width = 17
    n0 = 3 + len(filas_p) + 1
    ley = [('Mañana', 'E2EFDA'), ('Tarde', 'E4DFEC'), ('Noche', 'FCE4D6')]
    ws.cell(n0, 1, 'Leyenda').font = Font(bold=True)
    for i, (t, col) in enumerate(ley):
        x = ws.cell(n0 + 1 + i, 1, t); x.fill = PatternFill('solid', fgColor=col)
    ws.cell(n0 + 4, 1, 'En negrita, la tarea del fin de semana (siempre en Tarea 2). Si una semana tiene tres tareas, no se apunta la del ciclo de 1 solo día.'
            if FINDE else 'Tarea 1 = ciclo 1 (lunes a miércoles); Tarea 2 = ciclo 2 (jueves y viernes). Esta versión no pone tareas el fin de semana.')
    x = ws.cell(n0 + 5, 1, 'ciclos distintos'); x.border = BORDE_ROJO; x.font = Font(size=9)
    ws.cell(n0 + 5, 2, 'Borde rojo: dos personas del mismo turno con la misma tarea en esa columna, pero de ciclos distintos '
            '(una la hace de lunes a miércoles y la otra de jueves a viernes o en el finde). No coinciden en días: no es una repetición.').font = Font(size=9)
    print('casillas en ciclos distintos (borde rojo):', len(MARCADAS))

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

for _n in ('Cuentas turnos', 'Rotación mañana-noche', 'Rotación mañana-tarde', 'Anual por persona', 'Criterios'):
    if _n in wb.sheetnames: del wb[_n]       # si el Excel de partida ya las tiene, se rehacen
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
if FINDE:
    for j, l in enumerate(['PRUEBA CON FIN DE SEMANA (columna K y hoja MAPA DE CICLOS):',
                           'El fin de semana de mañana y tarde también lleva tarea y cuenta en el anual: 1 persona -> Varios; 2 -> Varios y Carga.',
                           'La tarea del finde no repite la de entre semana de esa misma semana.',
                           'La tarea del finde no cuenta como repetición (con 1 persona absorbe tareas): tras el finde se puede arrancar con Varios o Carga.',
                           'Quien va 1 solo día a un ciclo (1 o 2) no lleva tarea importante (Encajado 2, RFID o en blanco); si además trabaja el finde, ese ciclo queda en blanco.',
                           'MAPA DE CICLOS: Tarea 1 y Tarea 2 de cada semana; la del finde siempre en Tarea 2; si hay tres, no se apunta la del ciclo de 1 día.'], i + 2):
        ws.cell(j, 1, l).alignment = Alignment(wrap_text=True)
wb.save(OUT); print('ok', OUT)

# resumen por consola
for g in ('MAÑANA', 'TARDE', 'NOCHE'):
    print('==', g)
    for p in personas_grupo(g, 30):
        c = cnt_g[(g, p)]; tot = sum(c.values())
        if True: print(f'  {nice(p):18s} tot {tot:4d} ' + ' '.join(f'{t[:6]} {100*c[t]/tot:4.0f}%' for t in COLS) + (f'  PCh {pc_horas[p]}' if g == 'TARDE' else ''))
