"""Métricas de una rotación de tareas (se usa desde informe_3opciones.py)."""
import sys, runpy, io, contextlib, collections
GRUPOS = ('MAÑANA', 'TARDE', 'NOCHE')
TAREAS = ['VARIOS', 'CARGA', 'ENCAJADO', 'ENCAJADO 2', 'PRODUCT CARE']

def etq(SEM, x):
    w, ci = x[0], x[1]
    return f"{SEM[w][1].strftime('%d/%m')} · " + ('finde' if ci == 2 else f'ciclo {ci + 1}')

def correr(src, out, modo, semillas='60', finde=False):
    sys.argv = ['x', src, out, semillas, modo] + (['finde'] if finde else [])
    with contextlib.redirect_stdout(io.StringIO()): g = runpy.run_path('rotacion_tareas.py')
    return g

def metricas(g):
    asig, cnt_g, SLOT, IMP, SEM, nice = g['asig'], g['cnt_g'], g['SLOT'], g['IMPORTANTES'], g['SEM'], g['nice']
    seq = collections.defaultdict(list); rep = collections.Counter(); samec = collections.Counter(); reps = []
    same = 0
    for (w, gr, p), ts in asig.items():
        tt = [t for t in ts if t and t != 'PRODUCT CARE']
        if len(tt) != len(set(tt)): same += 1
        for ci, t in enumerate(ts):
            if not t: continue
            seq[p].append((w, ci, t, gr))
            if t != 'PRODUCT CARE' and any((w - 1, gg, p) in asig and asig[(w - 1, gg, p)][ci] == t for gg in GRUPOS): samec[p] += 1
    for p, l in seq.items():
        l.sort()
        lc = [x for x in l if x[1] < 2]      # el finde no cuenta como repetición
        for a, b in zip(lc, lc[1:]):
            if a[2] == b[2] != 'PRODUCT CARE':
                rep[p] += 1
                reps.append((b[0], nice(p), b[3].capitalize(), a[2].lower(),
                             etq(SEM, a), etq(SEM, b)))
    # variedad: tareas distintas en cada tramo de 3 semanas seguidas (solo tramos con 5 o más ciclos con tarea)
    var = {}
    for p, l in seq.items():
        ws = sorted({x[0] for x in l}); vals = []
        for w0 in ws:
            tramo = [x[2] for x in l if w0 <= x[0] <= w0 + 2]
            if len(tramo) >= 5: vals.append((len(set(tramo)), {'VARIOS', 'CARGA', 'ENCAJADO'} <= set(tramo)))
        var[p] = (sum(v for v, _ in vals) / len(vals) if vals else 0, sum(1 for v, _ in vals if v <= 2), len(vals),
                  sum(1 for _, ok in vals if ok))
    uno = menor = 0
    for (w, gr, ci), pres in SLOT.items():
        act = set().union(*pres.values())
        if ci == 2: continue
        full = [p for p in pres if pres[p] >= act]; part = [p for p in pres if p not in full]
        for p, ds in pres.items():
            if ci < 2 and (ci == 0 or g['FINDE']) and len(ds) == 1 and len(act) > 1 and asig[(w, gr, p)][ci] in IMP: uno += 1
        if any(asig[(w, gr, p)][ci] not in IMP for p in full) and any(asig[(w, gr, p)][ci] in IMP for p in part): menor += 1
    pct = {}; dias = {}
    for (gg, p), c in cnt_g.items():
        tot = sum(c.values())
        if tot >= 40: pct[(gg, p)] = {t: 100 * c[t] / tot for t in TAREAS}; dias[(gg, p)] = tot
    # Product care en días (tarde: también horas) frente a lo que toca por días en el turno
    lab = collections.Counter()      # días de lunes a viernes en cada turno (el PC solo es entre semana)
    for w in range(len(SEM)):
        for G, gente in g['grupos_semana'](w).items():
            for p, ds in gente.items(): lab[(G, p)] += len(ds)
    pc = {}
    for G in GRUPOS:
        gente = [(p, c) for (gg, p), c in cnt_g.items() if gg == G]
        totpc = sum(c['PRODUCT CARE'] for p, c in gente); totd = sum(lab[(G, p)] for p, c in gente)
        toth = sum(g['pc_horas'].values()) if G == 'TARDE' else 0
        for p, c in gente:
            if sum(c.values()) < 40: continue
            d = lab[(G, p)]
            pc[(G, p)] = dict(dias=c['PRODUCT CARE'], justo=totpc * d / totd,
                              horas=g['pc_horas'][p] if G == 'TARDE' else None, justo_h=toth * d / totd if G == 'TARDE' else None)
    rng = {}
    for G in GRUPOS:
        for t in TAREAS:
            v = [x[t] for (gg, q), x in pct.items() if gg == G]
            rng[(G, t)] = (max(v) - min(v), min(v), max(v))
    jw = sorted(w for (w, gr), p in g['PLAN_PC'].items() if gr == 'MAÑANA' and p == 'JUANMA')
    fds = []      # finde -> primer ciclo de la semana siguiente con la misma tarea: (lunes, persona, tarea, exento)
    if 'fds_exento' in g:
        for p, l in seq.items():
            for a, b in zip(l, l[1:]):
                if a[1] == 2 and b[0] == a[0] + 1 and a[2] == b[2]:
                    fds.append((SEM[b[0]][1], nice(p), a[2].lower(), g['fds_exento'](a[0], a[3])))
    return dict(finde=sum(1 for ts in asig.values() if len(ts) > 2 and ts[2]), rep=rep, samec=samec, reps=sorted(reps), same=same, var=var, uno=uno, menor=menor, pct=pct, dias=dias, pc=pc,
                rng=rng, fds=sorted(fds), nice=nice, prio=g['prio'], jpc=(len(jw), sum(1 for a, b in zip(jw, jw[1:]) if b == a + 1)))
