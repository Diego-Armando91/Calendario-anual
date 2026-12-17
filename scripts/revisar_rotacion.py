"""Revisión de una rotación de tareas editada a mano (PC fijo) y búsqueda de mejoras por intercambios.
No toca el archivo de entrada. Si se pasa SALIDA, guarda una copia con los cambios propuestos (celdas en amarillo),
el mapa de ciclos actualizado en esas casillas y la hoja «Cambios propuestos».
  python revisar_rotacion.py ../data/Tareas_v3_Diego.xlsx [../salidas/Propuesta_mejoras_rotacion.xlsx]

Medidas (las mismas antes y después):
- repeticiones seguidas: misma tarea (no PC) en dos ciclos de calendario seguidos trabajados (ciclo 1->2 o 2->1 de la
  semana siguiente). Se separan carga/varios/encajado de encajado 2/RFID.
- tramos de 3 semanas: 3 semanas de calendario seguidas trabajadas (las 3 con algún ciclo) en las que falta varios,
  carga o encajado (una fila por persona, tramo y tarea que falta). El PC no cuenta como encajado.
- distancias: ciclos trabajados entre una vez y la siguiente que hace la tarea.
- reparto anual: días con cada tarea, por turno y en total.
Movimientos que prueba: cambiar la tarea entre dos personas del mismo turno y ciclo (Juanma central entra con la mañana).
Solo se acepta si no empeora ninguna regla dura: cobertura de cada día, tareas repetidas el mismo día, cruce con Juanma,
quien va solo el lunes con encajado 2/RFID, y que el día del sufijo («carga jueves») lo trabaje quien la recibe.
"""
import sys, os, re, copy, collections, datetime as dt
SRC = sys.argv[1]
OUT_PROP = sys.argv[2] if len(sys.argv) > 2 else None
_src = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'rotacion_tareas.py'), encoding='utf-8').read()
_src = _src[:_src.index('PC_NIVEL =')]
_argv = sys.argv; sys.argv = ['rotacion_tareas.py', SRC, '/dev/null']
exec(compile(_src, 'rotacion_tareas.py', 'exec'))
sys.argv = _argv
from openpyxl.styles import PatternFill, Font, Alignment
import openpyxl

BASES = ['PRODUCT CARE', 'CARGA', 'VARIOS', 'ENCAJADO', 'ENCAJADO 2', 'RFID']
L = ['CARGA', 'VARIOS', 'ENCAJADO', 'ENCAJADO 2', 'RFID']
UNICAS = ['CARGA', 'VARIOS', 'ENCAJADO']
VCE = ['VARIOS', 'CARGA', 'ENCAJADO']
CABECERAS = {'MAÑANA', 'TARDE', 'NOCHE', 'CICLO 1', 'CICLO 2', 'CENTRAL MÑN'}
DIA_N = {'LUNES': 0, 'MARTES': 1, 'MIERCOLES': 2, 'MIÉRCOLES': 2, 'JUEVES': 3, 'VIERNES': 4}
MES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic']
fch = lambda d: f'{d.day} {MES[d.month - 1]}'
LIMITE = 5


def partes(txt):
    out = []
    for parte in txt.upper().split('/'):
        s = parte.strip(); dias = set()
        while True:
            m = re.search(r'(?:\s+|,|\bY\b)*\b(LUNES|MARTES|MI[EÉ]RCOLES|JUEVES|VIERNES)\s*$', s)
            if not m: break
            dias.add(DIA_N[m.group(1)]); s = s[:m.start()].strip(' ,')
        s = re.sub(r'\s+Y$', '', s).strip()
        if s not in BASES: raise ValueError(f'tarea desconocida: {txt!r}')
        out.append((s, dias or None))
    return out


# ---------- 1. CALENDARIO -> celdas
cal = wb['CALENDARIO']
pat = re.compile(r'XPD!([A-Z]+)(\d+)="(\w+)","([^"]*)"')
lunes2w = {l: i for i, (_, l) in enumerate(SEM)}
SEC = {'MAÑANA': 'M', 'TARDE': 'T', 'NOCHE': 'N', 'CENTRAL MÑN': 'CM'}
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

FILA = {}      # (w, p) -> [(fila, grupo)] filas de la persona esa semana
TXT = {}       # (w, p, ci) -> texto de la tarea
POS = {}       # (w, p, ci) -> (fila, columna)
cur = None; sec = None
for r in range(1, cal.max_row + 1):
    v4 = cal.cell(r, 4).value
    if isinstance(v4, dt.datetime): cur = lunes2w.get(v4.date()); sec = None
    elif isinstance(v4, str) and v4.strip().upper() in SEC: sec = SEC[v4.strip().upper()]
    if cur is None: continue
    p = code = None
    for c in range(4, 11):
        v = cal.cell(r, c).value
        m = pat.search(v) if isinstance(v, str) and v.startswith('=') else None
        if m: p = persona_col(column_index_from_string(m.group(1)))[0]; code = m.group(3); break
    if p is None:
        for c in range(4, 11):
            v = cal.cell(r, c).value
            if isinstance(v, str) and v.strip() and not v.startswith('=') and 'VACACIONES' not in v.upper() \
                    and v.strip().upper() not in SEC:
                p = quien(v)
                if p: code = sec; break
    if p is None or GRUPO.get(code) is None: continue
    FILA.setdefault((cur, p), []).append((r, GRUPO[code]))
    for ci in (0, 1):
        t = cal.cell(r, 2 + ci).value
        if isinstance(t, str) and t.strip() and t.strip().upper() not in CABECERAS:
            assert (cur, p, ci) not in TXT, ('dos tareas', SEM[cur][1], p, ci)
            TXT[(cur, p, ci)] = t.strip(); POS[(cur, p, ci)] = (r, 2 + ci)
TXT0 = dict(TXT)
print('celdas con tarea:', len(TXT))

# ---------- 2. quién va cada día de cada ciclo
PRES = {}      # (w, G, ci) -> {p: días}
GP = {}        # (w, p) -> grupo (de la semana, para el reparto por turno)
for w in range(len(SEM)):
    gs = grupos_semana(w)
    for G, gente in gs.items():
        for p, ds in gente.items():
            GP[(w, p)] = G
        for ci, c in enumerate(CICLOS):
            pres = {p: ds & set(c) for p, ds in gente.items() if ds & set(c)}
            if pres: PRES[(w, G, ci)] = pres
CM = {w: juanma_cm(w) for w in range(len(SEM))}
def dias_p(w, p, ci):
    for G in ('MAÑANA', 'TARDE', 'NOCHE'):
        if p in PRES.get((w, G, ci), {}): return PRES[(w, G, ci)][p]
    return set()
def es_pc(w, p, ci): return TXT.get((w, p, ci), '').upper().startswith('PRODUCT CARE')
def tareas_dia(w, p, ci):
    """{día: tarea} (sin PC) de la persona en el ciclo"""
    t = TXT.get((w, p, ci))
    if not t: return {}
    ds = dias_p(w, p, ci); out = {}
    for b, dd in partes(t):
        if b == 'PRODUCT CARE': continue
        for d in (dd if dd else ds): out[d] = b
    return out
def bases(w, p, ci):
    t = TXT.get((w, p, ci))
    return {('PC' if b == 'PRODUCT CARE' else b) for b, _ in partes(t)} if t else set()

# ---------- 3. reglas duras de cada (semana, ciclo): mañana+central y tarde juntas, noche aparte
def duras(w, ci):
    """dict de contadores: falta (tarea obligatoria sin cubrir un día), doble (carga/varios/encajado dos veces el
    mismo día), cruce (tarea de Juanma central en otro de mañana/tarde), lunes (solo lunes sin enc2/rfid),
    sufijo (tarea con día que no trabaja), sin_tarea (va ese día y no tiene tarea ni es día suelto)"""
    res = collections.Counter()
    jm = PRES.get((w, 'MAÑANA', ci), {})
    cm = CM[w] & set(CICLOS[ci]) if 'JUANMA' in jm else set()
    j_pc = es_pc(w, 'JUANMA', ci)
    for G in ('MAÑANA', 'TARDE', 'NOCHE'):
        pres = PRES.get((w, G, ci))
        if not pres: continue
        act = sorted(set().union(*pres.values()))
        td = {p: tareas_dia(w, p, ci) for p in pres}
        for p in pres:
            t = TXT.get((w, p, ci))
            if t:
                for b, dd in partes(t):
                    if dd and not dd <= pres[p]: res['sufijo'] += 1
        for d in act:
            pr = [p for p in pres if d in pres[p]]
            haypc = any(es_pc(w, p, ci) for p in pr)
            lunes_solo = [p for p in pr if ci == 0 and pres[p] == {0} and len(act) > 1 and not es_pc(w, p, ci)]
            tienen = [td[p].get(d) for p in pr if not es_pc(w, p, ci)]
            extra_j = G == 'TARDE' and d in cm and not j_pc
            if extra_j: tienen.append(tareas_dia(w, 'JUANMA', ci).get(d))
            n = len(pr) - len(lunes_solo) + (1 if extra_j else 0)
            req = L[:max(0, n - (1 if haypc else 0))]
            for t in req:
                if t not in tienen: res['falta'] += 1
            for t in UNICAS:
                if tienen.count(t) > 1: res['doble'] += 1
        for p in pres:
            if ci == 0 and pres[p] == {0} and len(act) > 1 and not es_pc(w, p, ci):
                b = set(tareas_dia(w, p, ci).values())
                if b - {'ENCAJADO 2', 'RFID'}: res['lunes'] += 1
    if 'JUANMA' in jm and not j_pc:
        tj = set(tareas_dia(w, 'JUANMA', ci).values())
        otros = [p for p in jm if p != 'JUANMA']
        if cm: otros += list(PRES.get((w, 'TARDE', ci), {}))
        for p in otros:
            res['cruce'] += len(tj & set(tareas_dia(w, p, ci).values()))
    return res

# ---------- 4. medidas por persona
PERS = sorted({p for (w, p) in GP})
K = 2 * len(SEM)
def ciclos_trab(p):
    return [2 * w + ci for w in range(len(SEM)) for ci in (0, 1) if dias_p(w, p, ci)]
CT = {p: ciclos_trab(p) for p in PERS}
SEMS = {p: sorted({k // 2 for k in CT[p]}) for p in PERS}
def tk(p, k): return bases(k // 2, p, k % 2)

W = dict(rep=1000, rep_x=200, rep2=40, tramo=150, dist=40, dist2=10, eq=4)
def medidas(p):
    ks = CT[p]; ks_set = set(ks); m = collections.Counter(); dist = {t: [] for t in VCE}
    T = {k: tk(p, k) for k in ks}
    for k in ks:
        if k + 1 in ks_set:
            for t in T[k] & T[k + 1] - {'PC'}:
                m['rep' if t in UNICAS else 'rep_x'] += 1
        if k + 2 in ks_set:
            for t in (T[k] & T[k + 2]) & set(UNICAS): m['rep2'] += 1
    sw = SEMS[p]
    tramos = []
    for i in range(len(sw) - 2):
        if sw[i + 2] - sw[i] != 2: continue
        hechas = set().union(*(T.get(2 * w + ci, set()) for w in sw[i:i + 3] for ci in (0, 1)))
        for t in VCE:
            if t not in hechas: m['tramo'] += 1; m['tramo_' + t] += 1; tramos.append((sw[i], t))
    for t in VCE:
        idx = [i for i, k in enumerate(ks) if t in T[k]]
        for a, b in zip(idx, idx[1:]):
            n = b - a - 1; dist[t].append((n, ks[b]))
            if n > LIMITE: m['dist'] += n - LIMITE; m['dist2'] += (n - LIMITE) ** 2
    return m, dist, tramos
def coste_p(m): return sum(W[k] * m[k] for k in ('rep', 'rep_x', 'rep2', 'tramo', 'dist', 'dist2'))

# reparto anual por días: (persona, grupo) -> Counter tarea -> días ; y días trabajados en el grupo
def reparto():
    R = collections.defaultdict(collections.Counter); D = collections.Counter()
    for (w, G, ci), pres in PRES.items():
        for p, ds in pres.items():
            D[(p, G)] += len(ds)
            if es_pc(w, p, ci): R[(p, G)]['PC'] += len(ds); continue
            for d, t in tareas_dia(w, p, ci).items(): R[(p, G)][t] += 1
    return R, D
def coste_eq(R, D):
    """desigualdad del reparto: en cada turno y tarea, desviación del % de días con la tarea frente a la media del
    turno (solo quien tiene 40 días o más en el turno) + lo mismo en el total de cada persona"""
    c = 0.0
    for G in ('MAÑANA', 'TARDE', 'NOCHE'):
        ps = [p for p in PERS if D[(p, G)] >= 40]
        for t in VCE:
            r = [100 * R[(p, G)][t] / D[(p, G)] for p in ps]
            if r: mu = sum(r) / len(r); c += sum((x - mu) ** 2 for x in r)
    tot = {p: (sum((R[(p, G)] for G in ('MAÑANA', 'TARDE', 'NOCHE')), collections.Counter()),
               sum(D[(p, G)] for G in ('MAÑANA', 'TARDE', 'NOCHE'))) for p in PERS}
    for t in VCE:
        r = [100 * a[t] / d for a, d in tot.values() if d >= 40]
        mu = sum(r) / len(r); c += sum((x - mu) ** 2 for x in r)
    return W['eq'] * c

# ---------- 5. foto
def foto():
    M = {p: medidas(p) for p in PERS}
    R, D = reparto()
    du = collections.Counter()
    for w in range(len(SEM)):
        for ci in (0, 1): du.update(duras(w, ci))
    return M, R, D, du
def resumen(M, R, D, du, titulo):
    tot = sum((m for m, _, _ in M.values()), collections.Counter())
    print(f'\n===== {titulo}')
    print('reglas duras (cobertura etc.):', dict(du))
    print(f"repeticiones seguidas carga/varios/encajado {tot['rep']} | encajado2/rfid {tot['rep_x']} | misma tarea 2 ciclos después {tot['rep2']}")
    print('tramos de 3 semanas que fallan:', tot['tramo'], {t: tot['tramo_' + t] for t in VCE})
    for t in VCE:
        ns = [n for _, d, _ in M.values() for n, _ in d[t]]
        print(f'  distancia {t.lower():9} máx {max(ns):2}  media {sum(ns) / len(ns):.2f}  huecos >5: {sum(1 for n in ns if n > 5)}')
    return tot

M0, R0, D0, DU0 = foto()
TOT0 = resumen(M0, R0, D0, DU0, 'ANTES (archivo de Diego)')
FALTA_T = collections.Counter()
for w in range(len(SEM)):
    for ci in (0, 1):
        d = duras(w, ci)
        if d['lunes'] or d['cruce'] or d['doble'] or d['sufijo']: print('   aviso', fch(SEM[w][1]), 'ciclo', ci + 1, dict(d))

# ---------- 6. búsqueda local (intercambio de la tarea entre dos personas del mismo turno y ciclo)
def candidatos():
    out = []
    for w in range(len(SEM)):
        for ci in (0, 1):
            for G in ('MAÑANA', 'TARDE', 'NOCHE'):
                ps = [p for p in PRES.get((w, G, ci), {}) if TXT.get((w, p, ci)) and not es_pc(w, p, ci)]
                for i in range(len(ps)):
                    for j in range(i + 1, len(ps)):
                        if TXT[(w, ps[i], ci)].lower() != TXT[(w, ps[j], ci)].lower():
                            out.append((w, ci, G, ps[i], ps[j]))
    return out
# correcciones a mano de reglas duras (no son intercambios): (lunes, persona, ciclo, antes, después, motivo)
CORRECCIONES = [(dt.date(2027, 1, 18), 'DENIA', 0, 'encajado', 'encajado 2',
                 'el martes coincide con Juanma central, que ya lleva encajado (cruce y encajado doble); '
                 'con 5 en la tarde el martes toca encajado 2; quita además su repetición encajado->encajado')]
CORR_HECHAS = []
for lun, p, ci, a, b, mot in CORRECCIONES:
    w = lunes2w[lun]
    if TXT.get((w, p, ci), '').lower() == a:
        TXT[(w, p, ci)] = b; CORR_HECHAS.append((w, p, ci, a, b, mot))
        print('corrección:', fch(lun), nice(p), 'ciclo', ci + 1, a, '->', b)
M0b, R0b, _, _ = foto()
CAND = candidatos()
print('intercambios posibles:', len(CAND))
MC = {p: M0b[p][0] for p in PERS}
CP = {p: coste_p(MC[p]) for p in PERS}
R, D = copy.deepcopy(R0b), D0
CEQ = coste_eq(R, D)
DUC = {(w, ci): duras(w, ci) for w in range(len(SEM)) for ci in (0, 1)}
def aplicar(w, ci, a, b):
    TXT[(w, a, ci)], TXT[(w, b, ci)] = TXT[(w, b, ci)], TXT[(w, a, ci)]
def mover_reparto(w, ci, G, a, b, signo):
    for p in (a, b):
        for d, t in tareas_dia(w, p, ci).items(): R[(p, G)][t] += signo
def evaluar(w, ci, G, a, b):
    """(ok, ganancia, ma, mb, de) del intercambio, dejando todo como estaba"""
    global CEQ
    d0 = DUC[(w, ci)]
    aplicar(w, ci, a, b)
    d1 = duras(w, ci)
    ok = all(d1[k] <= d0[k] for k in set(d0) | set(d1))
    res = (False, 0, None, None, 0)
    if ok:
        ma, mb = medidas(a)[0], medidas(b)[0]
        dp = coste_p(ma) + coste_p(mb) - CP[a] - CP[b]
        aplicar(w, ci, a, b); mover_reparto(w, ci, G, a, b, -1); aplicar(w, ci, a, b); mover_reparto(w, ci, G, a, b, +1)
        de = coste_eq(R, D) - CEQ
        mover_reparto(w, ci, G, a, b, -1); aplicar(w, ci, a, b); mover_reparto(w, ci, G, a, b, +1); aplicar(w, ci, a, b)
        res = (True, -(dp + de), ma, mb, de)
    aplicar(w, ci, a, b)
    return res
def confirmar(w, ci, G, a, b, ma, mb, de):
    global CEQ
    mover_reparto(w, ci, G, a, b, -1); aplicar(w, ci, a, b); mover_reparto(w, ci, G, a, b, +1)
    CEQ += de; MC[a], MC[b] = ma, mb; CP[a], CP[b] = coste_p(ma), coste_p(mb); DUC[(w, ci)] = duras(w, ci)
SA = int(os.environ.get('SA', '0'))
if SA:
    import random, math
    random.seed(int(os.environ.get('SEED', '1')))
    T0 = float(os.environ.get('T0', '150'))
    for it in range(SA):
        T = T0 * (1 - it / SA) + 1
        w, ci, G, a, b = random.choice(CAND)
        if TXT[(w, a, ci)].lower() == TXT[(w, b, ci)].lower(): continue
        ok, g, ma, mb, de = evaluar(w, ci, G, a, b)
        if ok and (g > 0 or random.random() < math.exp(g / T)): confirmar(w, ci, G, a, b, ma, mb, de)
    print('recocido hecho:', sum(1 for k in TXT if TXT[k] != TXT0[k]), 'celdas distintas del original')
CAMBIOS = []
MIN_GAN = float(os.environ.get('MIN_GAN', '30'))
STRICT = os.environ.get('STRICT', '1') == '1'   # no se acepta un cambio que empeore repeticiones, tramos o distancias
while True:
    mejor = None
    for (w, ci, G, a, b) in CAND:
        if TXT[(w, a, ci)].lower() == TXT[(w, b, ci)].lower(): continue
        d0 = DUC[(w, ci)]
        aplicar(w, ci, a, b)
        d1 = duras(w, ci)
        ok = all(d1[k] <= d0[k] for k in set(d0) | set(d1))
        if ok:
            ma, mb = medidas(a)[0], medidas(b)[0]
            dp = coste_p(ma) + coste_p(mb) - CP[a] - CP[b]
            aplicar(w, ci, a, b); mover_reparto(w, ci, G, a, b, -1); aplicar(w, ci, a, b); mover_reparto(w, ci, G, a, b, +1)
            de = coste_eq(R, D) - CEQ
            mover_reparto(w, ci, G, a, b, -1); aplicar(w, ci, a, b); mover_reparto(w, ci, G, a, b, +1); aplicar(w, ci, a, b)
            g = -(dp + de)
            if STRICT and any(ma[k] + mb[k] > MC[a][k] + MC[b][k] for k in ('rep', 'rep_x', 'tramo', 'dist')): g = -1
            if g > MIN_GAN and (mejor is None or g > mejor[0]): mejor = (g, w, ci, G, a, b, ma, mb, dp, de)
        aplicar(w, ci, a, b)
    if not mejor: break
    g, w, ci, G, a, b, ma, mb, dp, de = mejor
    antes = (TXT[(w, a, ci)], TXT[(w, b, ci)])
    mo = []
    for k, txt in (('rep', 'quita repetición seguida'), ('rep_x', 'quita repetición de enc2/rfid'),
                   ('tramo', 'arregla tramo de 3 semanas'), ('dist', 'acorta distancia larga'), ('rep2', 'menos repetición a 2 ciclos')):
        dv = ma[k] + mb[k] - MC[a][k] - MC[b][k]
        if dv < 0: mo.append(f'{txt} ({-dv})')
        elif dv > 0: mo.append(f'(+{dv} {k})')
    if de < -1: mo.append('reparto anual más igualado')
    mover_reparto(w, ci, G, a, b, -1); aplicar(w, ci, a, b); mover_reparto(w, ci, G, a, b, +1)
    CEQ += de; MC[a], MC[b] = ma, mb; CP[a], CP[b] = coste_p(ma), coste_p(mb); DUC[(w, ci)] = duras(w, ci)
    CAMBIOS.append(dict(w=w, ci=ci, G=G, a=a, b=b, antes=antes, gan=g, motivo='; '.join(mo)))
    print(f'  {len(CAMBIOS):3} {fch(SEM[w][1])} {G} ciclo {ci + 1}: {nice(a)} «{antes[0]}» <-> {nice(b)} «{antes[1]}»  gana {g:.0f} (reparto {-de:.0f})  {"; ".join(mo)}')

M1, R1, D1, DU1 = foto()
TOT1 = resumen(M1, R1, D1, DU1, f'DESPUÉS ({len(CAMBIOS)} intercambios)')

# reparto anual
def tabla_reparto(R, D, titulo):
    print(f'\n--- reparto anual (días) {titulo}')
    for G in ('MAÑANA', 'TARDE', 'NOCHE'):
        ps = [p for p in PERS if D[(p, G)] >= 40]
        lin = f'{G:7}'
        for t in VCE + ['ENCAJADO 2', 'RFID', 'PC']:
            v = [R[(p, G)][t] for p in ps]; pc = [100 * R[(p, G)][t] / D[(p, G)] for p in ps]
            lin += f' | {t.lower()[:8]:8} {min(v):3}-{max(v):3} días ({min(pc):4.1f}-{max(pc):4.1f} %)'
        print(lin)
    tot = {p: sum((R[(p, G)] for G in ('MAÑANA', 'TARDE', 'NOCHE')), collections.Counter()) for p in PERS}
    dd = {p: sum(D[(p, G)] for G in ('MAÑANA', 'TARDE', 'NOCHE')) for p in PERS}
    lin = 'TOTAL  '
    for t in VCE + ['ENCAJADO 2', 'RFID', 'PC']:
        v = [tot[p][t] for p in PERS]; pc = [100 * tot[p][t] / dd[p] for p in PERS]
        lin += f' | {t.lower()[:8]:8} {min(v):3}-{max(v):3} días ({min(pc):4.1f}-{max(pc):4.1f} %)'
    print(lin)
    return tot, dd
tabla_reparto(R0, D0, 'ANTES')
tabla_reparto(R1, D1, 'DESPUÉS')

# detalle de lo que queda (después): repeticiones seguidas y peores distancias
def detalle(M, titulo):
    print(f'\n--- {titulo}')
    for p in PERS:
        m, dist, tramos = M[p]
        ks = CT[p]; ks_set = set(ks)
        for k in ks:
            if k + 1 in ks_set:
                c = tk(p, k) & tk(p, k + 1) - {'PC'}
                if c: print(f'  rep {nice(p):16} {fch(SEM[k // 2][1])} c{k % 2 + 1} -> c{(k + 1) % 2 + 1}: {",".join(x.lower() for x in c)}')
        for t in VCE:
            for n, kk in dist[t]:
                if n >= 8:
                    i1 = ks.index(kk); gap = ks[i1 - n:i1]
                    pcs = sum(1 for k in gap if 'PC' in tk(p, k))
                    otro = sum(1 for k in gap if 'PC' not in tk(p, k) and any(
                        t in bases(k // 2, q, k % 2) for q in PRES.get((k // 2, GP[(k // 2, p)], k % 2), {}) if q != p))
                    print(f'  dist {nice(p):16} {t.lower():9} {n} ciclos ({fch(SEM[gap[0] // 2][1])} c{gap[0] % 2 + 1} -> {fch(SEM[kk // 2][1])} c{kk % 2 + 1}): PC {pcs}, la lleva otro {otro}, no existe {n - pcs - otro}')
detalle(M1, 'quedan (después)')

# ---------- 7. por qué no se puede: tramos que fallan después, con la causa
def causa_tramo(p, w0, t):
    """en las 3 semanas: ciclos con PC, ciclos trabajados y ciclos sin PC en los que la tarea existe en su turno"""
    pcs = sum(1 for w in range(w0, w0 + 3) for ci in (0, 1) if es_pc(w, p, ci))
    trab = sum(1 for w in range(w0, w0 + 3) for ci in (0, 1) if dias_p(w, p, ci))
    hay = []
    for w in range(w0, w0 + 3):
        for ci in (0, 1):
            if not dias_p(w, p, ci) or es_pc(w, p, ci): continue
            G = GP[(w, p)]
            if any(t in bases(w, q, ci) for q in PRES.get((w, G, ci), {})) or \
               (G == 'TARDE' and t in bases(w, 'JUANMA', ci)): hay.append(2 * w + ci)
    return pcs, trab, hay
QUEDAN = []
for p in PERS:
    for w0, t in M1[p][2]:
        pcs, trab, hay = causa_tramo(p, w0, t)
        if not hay: c = 'no existe' if pcs < 2 else 'no existe (y PC)'
        elif len(hay) == 1: c = 'solo 1 ciclo'
        else: c = 'cobertura/otras'
        QUEDAN.append((p, w0, t, c, pcs, trab, len(hay)))
print('\n--- tramos que quedan y causa:', collections.Counter((t, c) for p, w0, t, c, *_ in QUEDAN))
for p, w0, t, c, pcs, trab, nh in QUEDAN:
    if c == 'cobertura/otras' and os.environ.get('VER'): print(f'  {nice(p):16} {fch(SEM[w0][1])} falta {t.lower():9} PC {pcs}/{trab} ciclos, tarea existe en {nh}')

# ---------- 8. guardar propuesta
if OUT_PROP and (CAMBIOS or CORR_HECHAS):
    wb2 = openpyxl.load_workbook(SRC)
    c2 = wb2['CALENDARIO']; mp = wb2['MAPA DE CICLOS']
    AMA = PatternFill('solid', fgColor='FFFFFF00')
    filas_p = {mp.cell(r, 1).value.strip(): r for r in range(3, 18) if mp.cell(r, 1).value}
    col_w = {}
    for c in range(2, mp.max_column + 1):
        v = mp.cell(1, c).value
        mm = re.match(r'SEMANA (\d+)', v) if isinstance(v, str) else None
        if mm: col_w[int(mm.group(1)) - 1] = c
    finales = {}
    for (w, p, ci, a, b, mot) in CORR_HECHAS: finales[(w, p, ci)] = None
    for x in CAMBIOS:
        for p in (x['a'], x['b']): finales[(x['w'], p, x['ci'])] = x
    for (w, p, ci) in finales:
        r, c = POS[(w, p, ci)]
        cell = c2.cell(r, c); cell.value = TXT[(w, p, ci)]; cell.fill = AMA
        if nice(p) in filas_p and w in col_w:
            mc = mp.cell(filas_p[nice(p)], col_w[w] + ci); mc.value = TXT[(w, p, ci)]; mc.fill = AMA
    if 'Cambios propuestos' in wb2.sheetnames: del wb2['Cambios propuestos']
    hc = wb2.create_sheet('Cambios propuestos', 0)
    hc.append(['Nº', 'Semana (lunes)', 'Turno', 'Ciclo', 'Persona', 'Antes', 'Después', 'Intercambio con', 'Ganancia', 'Motivo'])
    for c in hc[1]:
        c.font = Font(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='FF1F3864')
        c.alignment = Alignment(wrap_text=True, vertical='center')
    for (w, p, ci, a, b, mot) in CORR_HECHAS:
        hc.append(['0', SEM[w][1], GP[(w, p)].capitalize(), 'Ciclo 1 (L-X)' if ci == 0 else 'Ciclo 2 (J-V)', nice(p), a, b,
                   '(corrección, no intercambio)', '', mot])
    for i, x in enumerate(CAMBIOS, 1):
        cic = 'Ciclo 1 (L-X)' if x['ci'] == 0 else 'Ciclo 2 (J-V)'
        hc.append([i, SEM[x['w']][1], x['G'].capitalize(), cic, nice(x['a']), x['antes'][0], x['antes'][1], nice(x['b']), round(x['gan']), x['motivo']])
        hc.append([i, SEM[x['w']][1], x['G'].capitalize(), cic, nice(x['b']), x['antes'][1], x['antes'][0], nice(x['a']), '', ''])
    for row in hc.iter_rows(min_row=2): row[1].number_format = 'dd/mm/yyyy'
    for col, wd in zip('ABCDEFGHIJ', (5, 13, 9, 13, 16, 24, 24, 16, 9, 60)): hc.column_dimensions[col].width = wd
    hc.freeze_panes = 'A2'
    n = hc.max_row + 2
    hc.cell(n, 1, 'Antes -> después').font = Font(bold=True)
    filas = [('Repeticiones seguidas carga/varios/encajado', TOT0['rep'], TOT1['rep']),
             ('Repeticiones seguidas encajado 2/RFID', TOT0['rep_x'], TOT1['rep_x']),
             ('Misma tarea 2 ciclos después', TOT0['rep2'], TOT1['rep2']),
             ('Tramos de 3 semanas que fallan (total)', TOT0['tramo'], TOT1['tramo'])] + \
            [(f'   … sin {t.lower()}', TOT0['tramo_' + t], TOT1['tramo_' + t]) for t in VCE]
    for t in VCE:
        a0 = [x for _, d, _ in M0.values() for x, _ in d[t]]; a1 = [x for _, d, _ in M1.values() for x, _ in d[t]]
        filas += [(f'Distancia {t.lower()}: máx / media (ciclos)', f'{max(a0)} / {sum(a0) / len(a0):.2f}', f'{max(a1)} / {sum(a1) / len(a1):.2f}'),
                  (f'Huecos de {t.lower()} de más de 5 ciclos', sum(1 for x in a0 if x > 5), sum(1 for x in a1 if x > 5))]
    hc.cell(n + 1, 1, 'Medida'); hc.cell(n + 1, 6, 'Antes'); hc.cell(n + 1, 7, 'Después')
    for j, (a, b0, b1) in enumerate(filas, n + 2):
        hc.cell(j, 1, a); hc.cell(j, 6, b0); hc.cell(j, 7, b1)
    hc.cell(j + 2, 1, 'Celdas cambiadas en amarillo en CALENDARIO y MAPA DE CICLOS. El product care no se ha tocado. '
                      'Las hojas de recuento («Anual por persona», «Cuentas turnos», «Repeticiones») son las del archivo original.')
    wb2.save(OUT_PROP)
    print('\nguardado', OUT_PROP, '| celdas cambiadas', len(finales))

# ---------- 9. oferta y demanda: ¿hay bastantes ciclos con encajado (y carga/varios) para todos?
print('\n--- oferta (ciclos de turno en que existe la tarea) frente a demanda (1 vez cada 6 ciclos trabajados)')
for G in ('MAÑANA', 'TARDE', 'NOCHE'):
    lin = f'{G:7}'
    for t in VCE:
        ofer = sum(1 for (w, g, ci), pres in PRES.items() if g == G and
                   any(t in bases(w, q, ci) for q in pres))
        dem = sum(len(pres) for (w, g, ci), pres in PRES.items() if g == G) / 6
        lin += f' | {t.lower():8} oferta {ofer:3} demanda {dem:5.0f} ({100 * ofer / dem:3.0f} %)'
    print(lin)
for p in PERS:
    ks = CT[p]
    print(f'  {nice(p):16} ciclos {len(ks):3} PC {sum(1 for k in ks if "PC" in tk(p, k)):3} '
          + ' '.join(f'{t.lower()[:3]} {sum(1 for k in ks if t in tk(p, k)):2} (necesita {len(ks) / 6:4.1f})' for t in VCE))
