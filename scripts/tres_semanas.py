"""Regla de las 3 semanas: en cada 3 semanas de trabajo seguidas, cada persona pasa por varios, carga y encajado
(el product care NO cuenta como encajado: corta la cadena pero no sustituye a ninguna). En la versión con finde, la tarea
del finde también cuenta: con 1 persona, varios; con 2, varios y carga.

Recocido simulado sobre las tareas de cada ciclo (intercambios entre dos personas, giros entre tres y cambios a la
tarea que falta). Nunca crea repeticiones (la misma tarea en ciclos seguidos o dos veces en la misma semana), no da
importantes a quien va un solo día y no toca el product care. El objetivo suma W3 por tramo incumplido y la
penalización de cobertura diaria (días sin varios o carga, etc.), así que solo se pierde cobertura si compensa."""
import collections, math, random

GR = ('MAÑANA', 'TARDE', 'NOCHE')
VCE = ('VARIOS', 'CARGA', 'ENCAJADO')
PC = 'PRODUCT CARE'


def mejorar_tres(nuevo, info_c, NC, pen_cob, IMPORTANTES, UNO_SUAVE, fijas=(), prohibidas=None, W3=150, iters=300000, seed=0, log=print):
    rng = random.Random(seed)
    KQ = collections.defaultdict(set)
    for k in nuevo: KQ[k[2]].add(k)

    def t_de(w, G, q, ci): return (nuevo.get((w, G, q)) or [None] * NC)[ci]

    def poner(w, G, q, ci, t):
        if (w, G, q) not in nuevo:
            nuevo[(w, G, q)] = [None] * NC; KQ[q].add((w, G, q))
        nuevo[(w, G, q)][ci] = t

    def vale(q, w, G, ci, t):
        if t is None: return True
        uno = info_c[(w, G, ci)][3]
        if t == PC or (uno[q] and t in IMPORTANTES and not UNO_SUAVE): return False
        if prohibidas and t in prohibidas(q, w, G, ci): return False
        ant = sig = None
        for (ww, gg, _) in KQ[q]:
            ts = nuevo[(ww, gg, q)]
            for c in (0, 1):
                if not ts[c] or (ww, c) == (w, ci): continue
                if ww == w and ts[c] == t: return False          # misma tarea dos veces en la semana
                if (ww, c) < (w, ci):
                    if ant is None or (ww, c) > ant[0]: ant = ((ww, c), ts[c])
                elif sig is None or (ww, c) < sig[0]: sig = ((ww, c), ts[c])
        if ant and ant[1] == t: return False
        if sig and sig[1] == t: return False
        return True

    def viol(q):
        d = {}
        for k in KQ[q]:
            ts = nuevo[k]
            if ts[0] or ts[1]:
                d.setdefault(k[0], set()).update(t for t in ts[:2] if t)
                if len(ts) > 2 and ts[2]: d[k[0]].add(ts[2])
        ws = sorted(d); n = 0
        for i in range(len(ws) - 2):
            h = d[ws[i]] | d[ws[i + 1]] | d[ws[i + 2]]
            n += any(t not in h for t in VCE)
        return n

    V = {q: viol(q) for q in list(KQ)}
    ciclos = [k for k, v in info_c.items() if k[2] != 2 and len(v[0]) >= 2]
    COB = {k: pen_cob(*k, set(), {}) for k in ciclos}
    total = W3 * sum(V.values()) + sum(COB.values())
    log(f'PASO: 3 semanas — tramos sin varios/carga/encajado {sum(V.values())}, cobertura {sum(COB.values()):.0f}')
    mejor, foto = total, {k: list(v) for k, v in nuevo.items()}
    T0 = W3 * float(__import__('os').environ.get('T3F', '1.5')); acept = 0
    for it in range(iters):
        T = T0 * (1 - it / iters) + 1
        w, G, ci = k = rng.choice(ciclos)
        pres, lst = info_c[k][0], info_c[k][1]
        gente = [q for q in pres if t_de(w, G, q, ci) != PC and (w, G, q, ci) not in fijas]
        if len(gente) < 1: continue
        r = rng.random()
        if r < 0.55 and len(gente) >= 2:
            a, b = rng.sample(gente, 2); cambio = {a: t_de(w, G, b, ci), b: t_de(w, G, a, ci)}
        elif r < 0.8 and len(gente) >= 3:
            a, b, c = rng.sample(gente, 3)
            cambio = {a: t_de(w, G, b, ci), b: t_de(w, G, c, ci), c: t_de(w, G, a, ci)}
        else:
            ya = {t_de(w, G, x, ci) for x in pres}
            libres = [u for u in lst if u != PC and u not in ya]
            if not libres: continue
            a = rng.choice(gente); cambio = {a: rng.choice(libres)}
        antes = {q: t_de(w, G, q, ci) for q in cambio}
        if all(antes[q] == t for q, t in cambio.items()): continue
        for q in cambio: poner(w, G, q, ci, None)
        ok = all(vale(q, w, G, ci, t) for q, t in cambio.items())
        for q, t in cambio.items(): poner(w, G, q, ci, t)
        if not ok:
            for q, t in antes.items(): poner(w, G, q, ci, t)
            continue
        nv = {q: viol(q) for q in cambio}; nc = pen_cob(w, G, ci, set(), {})
        k2 = (w, 'TARDE', ci) if (G == 'MAÑANA' and 'JUANMA' in cambio and (w, 'TARDE', ci) in COB) else None
        nc2 = pen_cob(*k2, set(), {}) if k2 else 0
        delta = W3 * sum(nv[q] - V[q] for q in cambio) + nc - COB[k] + (nc2 - COB[k2] if k2 else 0)
        if delta <= 0 or rng.random() < math.exp(-delta / T):
            V.update(nv); COB[k] = nc; total += delta; acept += 1
            if k2: COB[k2] = nc2
            if total < mejor - 1e-6:
                mejor = total; foto = {kk: list(v) for kk, v in nuevo.items()}
        else:
            for q, t in antes.items(): poner(w, G, q, ci, t)
    nuevo.clear(); nuevo.update(foto)
    KQ.clear()
    for kk in nuevo: KQ[kk[2]].add(kk)
    V = {q: viol(q) for q in list(KQ)}; cob = sum(pen_cob(*kk, set(), {}) for kk in ciclos)
    log(f'PASO: 3 semanas — después {sum(V.values())} tramos, cobertura {cob:.0f} (aceptados {acept})')
    return V
