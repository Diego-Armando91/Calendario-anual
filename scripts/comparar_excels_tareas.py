"""Compara dos Excel de rotación de tareas tal como están (columnas B, C y K de CALENDARIO),
evaluándolos sobre lo que se ve en el calendario. Saca un PDF con métricas, repeticiones, semanas y posibles razones.
  python comparar_excels_tareas.py A.xlsx "Opción A anual" sin  B.xlsx "A con finde v3" con  salida.pdf
(sin = no se leen las tareas de finde de la columna K; con = sí)"""
import sys, re, collections, datetime as dt
import openpyxl
from openpyxl.utils import column_index_from_string
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import cm
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle, PageBreak

GR = ('MAÑANA', 'TARDE', 'NOCHE')
TAR = ['VARIOS', 'CARGA', 'ENCAJADO', 'ENCAJADO 2', 'PRODUCT CARE']
MESES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic']
DIAS = ['lun', 'mar', 'mié', 'jue', 'vie', 'sáb', 'dom']


def base_calendario(src):
    """trabajo visible, semanas y utilidades de rotacion_tareas.py (sin resolver nada)"""
    sys.argv = ['x', src, '/dev/null', '1', 'anual', 'finde']
    code = open('rotacion_tareas.py').read()
    code = code[:code.index('def resolver(')]
    g = {'__name__': 'base'}
    exec(compile(code, 'rotacion_tareas.py', 'exec'), g)
    return g


DIAS_RE = re.compile(r'(\s*(,|\bY\b|LUNES|MARTES|MI[EÉ]RCOLES|JUEVES|VIERNES))+$')
def norm_tarea(x):
    if not isinstance(x, str): return None
    x = x.strip().upper().split(' / ')[0]
    x = DIAS_RE.sub('', x)
    return re.sub(r'(?<=[A-Z])[12]$', '', x).strip()


def leer_tareas(src, g, con_finde):
    wb = openpyxl.load_workbook(src)
    cal = wb['CALENDARIO']
    pat = re.compile(r'XPD!([A-Z]+)(\d+)="(\w+)"')
    lunes2w = {l: i for i, (_, l) in enumerate(g['SEM'])}
    asig = {}
    cur = None
    for r in range(1, cal.max_row + 1):
        v4 = cal.cell(r, 4).value
        if isinstance(v4, dt.datetime):
            cur = lunes2w.get(v4.date()); continue
        if cur is None: continue
        m = None
        for c in range(4, 11):
            v = cal.cell(r, c).value
            if isinstance(v, str) and v.startswith('='):
                m = pat.search(v)
                if m: break
        if not m: continue
        p = g['persona_col'](column_index_from_string(m.group(1)))[0]
        grupo = g['GRUPO'].get(m.group(3))
        if not grupo: continue
        vals = [cal.cell(r, 2).value, cal.cell(r, 3).value, cal.cell(r, 11).value if con_finde else None]
        vals = [norm_tarea(x) for x in vals]   # «carga jueves» = carga; «varios lunes / carga miércoles» = la primera
        vals = [x if x in g['TAREAS'] else None for x in vals]
        if not any(vals): continue
        k = (cur, grupo, p)
        a = asig.setdefault(k, [None, None, None])
        for i, x in enumerate(vals):
            if x and not a[i]: a[i] = x
    return asig


def evaluar(asig, g, con_finde):
    SEM, nice = g['SEM'], g['nice']
    IMP = g['IMPORTANTES']
    # presencia visible por ciclo
    pres = {}      # (w, grupo, ci) -> {p: días}
    for w in range(len(SEM)):
        for grupo, gente in g['grupos_semana'](w).items():
            for ci, dias in enumerate(g['CICLOS']):
                pr = {p: ds & set(dias) for p, ds in gente.items() if ds & set(dias)}
                if pr: pres[(w, grupo, ci)] = pr
        fs = g['finde_semana'](w) if con_finde else {}
        for grupo, pr in fs.items(): pres[(w, grupo, 2)] = pr
    sin_ver = []      # tarea a alguien que no se ve ese ciclo
    for (w, grupo, p), ts in asig.items():
        for ci, t in enumerate(ts):
            if t and p not in pres.get((w, grupo, ci), {}): sin_ver.append((w, ci, nice(p), t))
    sin_tarea = 0      # alguien visible sin tarea (con compañeros en el ciclo)
    for (w, grupo, ci), pr in pres.items():
        if len(pr) < 2: continue
        act = set().union(*pr.values())
        for p in pr:
            if ci < 2 and con_finde and g['descolgado'](w, p, pr[p], act): continue   # 1 día y trabaja el finde: en blanco por regla
            if not (asig.get((w, grupo, p)) or [None] * 3)[ci]: sin_tarea += 1
    def t_(w, grupo, p, ci): return (asig.get((w, grupo, p)) or [None] * 3)[ci]
    # cuentas
    cnt = collections.defaultdict(collections.Counter)
    jpc = collections.defaultdict(set)
    for (w, grupo, ci), pr in pres.items():
        for p, ds in pr.items():
            t = t_(w, grupo, p, ci)
            if t:
                cnt[(grupo, p)][t] += len(ds)
                if t == 'PRODUCT CARE' and grupo == 'MAÑANA' and p == 'JUANMA': jpc[w] |= ds
    pc_h = collections.Counter()
    for (w, grupo, ci), pr in pres.items():
        if grupo != 'TARDE': continue
        for p, ds in pr.items():
            if t_(w, grupo, p, ci) == 'PRODUCT CARE': pc_h[p] += sum(5 if d in jpc[w] else 8 for d in ds)
    pct = {}
    for k, c in cnt.items():
        tot = sum(c.values())
        if tot >= 40: pct[k] = {t: 100 * c[t] / tot for t in TAR}
    rng = {(G, t): max([x[t] for (gg, _), x in pct.items() if gg == G] or [0]) - min([x[t] for (gg, _), x in pct.items() if gg == G] or [0])
           for G in GR for t in TAR}
    lab = collections.Counter()
    for w in range(len(SEM)):
        for G, gente in g['grupos_semana'](w).items():
            for p, ds in gente.items(): lab[(G, p)] += len(ds)
    pc = {}
    for G in GR:
        gente = [(p, c) for (gg, p), c in cnt.items() if gg == G and sum(c.values()) >= 40]
        tpc = sum(c['PRODUCT CARE'] for p, c in gente); td = sum(lab[(G, p)] for p, c in gente)
        th = sum(pc_h[p] for p, c in gente) if G == 'TARDE' else 0
        for p, c in gente:
            pc[(G, p)] = dict(dias=c['PRODUCT CARE'], justo=tpc * lab[(G, p)] / td,
                              horas=pc_h[p] if G == 'TARDE' else None, justo_h=th * lab[(G, p)] / td if G == 'TARDE' else None)
    # secuencias y repeticiones (el finde no cuenta)
    seq = collections.defaultdict(list)
    for (w, grupo, p), ts in asig.items():
        for ci, t in enumerate(ts):
            if t and ci < 2 and p in pres.get((w, grupo, ci), {}): seq[p].append((w, ci, t, grupo))
    for p in seq: seq[p].sort()
    same = sum(1 for ts in asig.values() if len([t for t in ts if t and t != 'PRODUCT CARE']) != len({t for t in ts if t and t != 'PRODUCT CARE'}))
    samec = sum(1 for (w, grupo, p), ts in asig.items() for ci in (0, 1)
                if ts[ci] and ts[ci] != 'PRODUCT CARE' and any(t_(w - 1, gg, p, ci) == ts[ci] for gg in GR))
    reps = []
    for p, l in seq.items():
        for i in range(1, len(l)):
            a, b = l[i - 1], l[i]
            if a[2] == b[2] != 'PRODUCT CARE':
                reps.append((p, a, b, l[i + 1] if i + 1 < len(l) else None))
    reps.sort(key=lambda x: (x[2][0], x[2][1], nice(x[0])))
    # variedad
    var = {}
    for p, l in seq.items():
        vals = []
        for w0 in sorted({x[0] for x in l}):
            tramo = [x[2] for x in l if w0 <= x[0] <= w0 + 2]
            if len(tramo) >= 5: vals.append(({'VARIOS', 'CARGA', 'ENCAJADO'} <= set(tramo), len(set(tramo))))
        var[p] = (sum(1 for ok, _ in vals if ok), len(vals), sum(n for _, n in vals) / max(len(vals), 1))
    uno = 0
    for (w, grupo, ci), pr in pres.items():
        if ci == 2: continue
        act = set().union(*pr.values())
        for p, ds in pr.items():
            if (ci == 0 or con_finde) and len(ds) == 1 and len(act) > 1 and t_(w, grupo, p, ci) in IMP: uno += 1

    # razones y posible cambio para cada repetición
    def previo_siguiente(p, w, ci):
        l = seq[p]; idx = next((i for i, x in enumerate(l) if x[0] == w and x[1] == ci), None)
        if idx is None: return None, None
        return (l[idx - 1][2] if idx > 0 else None), (l[idx + 1][2] if idx + 1 < len(l) else None)
    def semana_tareas(p, w, excl_ci):
        return {t_(w, gg, p, c) for gg in GR for c in range(3) if c != excl_ci} - {None, 'PRODUCT CARE'}
    def valido(p, w, grupo, ci, t):
        if t == 'PRODUCT CARE': return False
        a, s = previo_siguiente(p, w, ci)
        if t in (a, s): return False
        if t in semana_tareas(p, w, ci): return False
        pr = pres[(w, grupo, ci)]; act = set().union(*pr.values())
        if t in IMP and (ci == 0 or con_finde) and len(pr[p]) == 1 and len(act) > 1: return False
        return True
    def verano(w):
        lun = SEM[w][1]; return dt.date(lun.year, 7, 1) <= lun <= dt.date(lun.year, 9, 3)
    filas = []
    for p, a, b, sig in reps:
        w, ci, t, grupo = b
        pr = pres[(w, grupo, ci)]
        razones = []
        if b[0] - a[0] > 1: razones.append(f'entre medias no tiene tarea en {b[0] - a[0] - 1} semana(s) (vacaciones, descanso u otro turno)')
        if verano(w): razones.append('verano')
        if any((ww, gg) in g['VAC_SEM'] for ww in (w - 1, w) for gg in (grupo, None)): razones.append(f'vacaciones en {grupo.lower()}')
        n = len(pr)
        if n <= 2: razones.append(f'solo {n} en el ciclo: únicamente varios y carga')
        if t == 'ENCAJADO 2': razones.append('encajado 2 es la tarea que sobra')
        if a[3] != grupo: razones.append(f'cambia de turno ({a[3].lower()} → {grupo.lower()})')
        pcq = [q for q in pr if t_(w, grupo, q, ci) == 'PRODUCT CARE']
        if pcq and n <= 4: razones.append(f'{nice(pcq[0])} lleva el PC y quedan pocas tareas para repartir')
        act = set().union(*pr.values())
        if len(pr[p]) < len(act): razones.append(f'va {len(pr[p])} de {len(act)} días al ciclo')
        cambios = []
        for q in pr:
            if q == p: continue
            tq = t_(w, grupo, q, ci)
            if not tq or tq == t: continue
            if valido(p, w, grupo, ci, tq) and valido(q, w, grupo, ci, t): cambios.append(f'{nice(q)} ({tq.lower()})')
        if not cambios: razones.append('ningún cambio dentro del ciclo la evita sin crear otra repetición')
        if not razones: razones.append('el modelo la deja para no desequilibrar el reparto anual')
        filas.append(dict(p=nice(p), turno=grupo.capitalize(), t=t.lower(), w=w, ci=ci, a=a, b=b,
                          razones='; '.join(razones), cambio=', '.join(cambios) if cambios else '—'))
    pcw = collections.defaultdict(set)
    for (w, grupo, p), ts in asig.items():
        if 'PRODUCT CARE' in ts[:2] and any(p in pres.get((w, grupo, c), {}) for c in (0, 1)): pcw[(grupo, p)].add(w)
    pc_seg = sorted((w, nice(p), grupo) for (grupo, p), ws in pcw.items() for w in ws if w + 1 in ws)
    return dict(pc_seg=pc_seg, cnt=cnt, pct=pct, rng=rng, pc=pc, reps=filas, same=same, samec=samec, var=var, uno=uno,
                sin_ver=sin_ver, sin_tarea=sin_tarea, finde=sum(1 for ts in asig.values() if ts[2]),
                nrep=collections.Counter(f['p'] for f in filas))


def ciclo_txt(SEM, w, ci):
    lun = SEM[w][1]
    d0, d1 = ((0, 2), (3, 4), (5, 6))[ci]
    a, b = lun + dt.timedelta(d0), lun + dt.timedelta(d1)
    nom = ('C1', 'C2', 'finde')[ci]
    return f'{a.day}-{b.day} {MESES[b.month - 1]}' if a.month == b.month else f'{a.day} {MESES[a.month - 1]}-{b.day} {MESES[b.month - 1]}', nom


def main():
    fa, na, ma, fb, nb, mb, out = sys.argv[1:8]
    g = base_calendario(fb)
    SEM, nice = g['SEM'], g['nice']
    R = {}
    for f, n, mo in ((fa, na, ma), (fb, nb, mb)):
        R[n] = evaluar(leer_tareas(f, g, mo == 'con'), g, mo == 'con')
    A, B = R[na], R[nb]

    ss = getSampleStyleSheet()
    H1 = ParagraphStyle('h1', parent=ss['Heading1'], fontSize=15, textColor=colors.HexColor('#1F3864'), spaceAfter=4)
    H2 = ParagraphStyle('h2', parent=ss['Heading2'], fontSize=11.5, textColor=colors.HexColor('#2E5597'), spaceBefore=6, spaceAfter=3)
    BD = ParagraphStyle('b', parent=ss['BodyText'], fontSize=8.8, leading=11.2, spaceAfter=2)
    SM = ParagraphStyle('sm', parent=BD, fontSize=7.4, leading=9.2, textColor=colors.HexColor('#333333'))
    TC = ParagraphStyle('tc', parent=BD, fontSize=7, leading=8.4, spaceAfter=0)
    VERDE, ROJO = colors.HexColor('#E2EFDA'), colors.HexColor('#FCE4D6')
    P = lambda x, st=BD: Paragraph(x, st)
    pt = lambda x, n=1: f'{x:.{n}f}'.replace('.', ',')

    def tbl(data, widths, hl=(), fs=7.6, pad=1.4, left=1):
        t = Table(data, colWidths=widths, repeatRows=1)
        st = [('FONT', (0, 0), (-1, -1), 'Helvetica', fs), ('FONT', (0, 0), (-1, 0), 'Helvetica-Bold', fs),
              ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#DCE6F1')), ('GRID', (0, 0), (-1, -1), 0.25, colors.HexColor('#B0B0B0')),
              ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'), ('ALIGN', (left, 1), (-1, -1), 'CENTER'),
              ('TOPPADDING', (0, 0), (-1, -1), pad), ('BOTTOMPADDING', (0, 0), (-1, -1), pad)]
        for c, r_, col in hl: st.append(('BACKGROUND', (c, r_), (c, r_), col))
        t.setStyle(TableStyle(st)); return t

    orden = ['JUANMA', 'CHEMA', 'ESTHER', 'BEA', 'DIEGO ARMANDO', 'DAVID P', 'DENIA', 'LORENA',
             'MICHEL', 'ALFREDO', 'IRENE', 'SOFIA', 'ARMANDO', 'RUBEN S', 'JUANMA V']
    def pctot(r):
        t = collections.Counter({nice(p): 0 for p in orden})
        for (G, p), c in r['cnt'].items(): t[nice(p)] += c['PRODUCT CARE']
        return t
    def resumen(r):
        V = r['var'].values()
        return dict(rep=len(r['reps']), samec=r['samec'], same=r['same'], uno=r['uno'], finde=r['finde'],
                    vce=100 * sum(v[0] for v in V) / max(sum(v[1] for v in V), 1), dist=sum(v[2] for v in V) / len(V),
                    rng=max(r['rng'][(G, t)] for G in GR for t in TAR[:-1]),
                    pcmin=min(pctot(r).values()), pcmax=max(pctot(r).values()),
                    pcr=max(pctot(r).values()) - min(pctot(r).values()),
                    sinver=len(r['sin_ver']), sintarea=r['sin_tarea'])
    SA, SB = resumen(A), resumen(B)

    s = [P(f'Rotación de tareas 2027 — {na} frente a {nb}', H1)]
    s.append(P(f'Se comparan los dos Excel <b>tal como están</b> (columnas B y C de CALENDARIO; en «{nb}» también la K del finde) y se miden los dos '
               'sobre <b>lo que se ve en la hoja CALENDARIO</b>, con las mismas reglas. La tarea del finde no cuenta como repetición: '
               'con 1 persona absorbe tareas, así que tras el finde se puede arrancar con varios o carga.'))
    s.append(P(f'«{na}» se hizo antes de leer el calendario visible (solo con XPD) y sin finde; los ejemplos de finde que había en su columna K no se cuentan.'
               if A['sin_ver'] else f'Las dos están hechas sobre el calendario visible. «{na}» no pone tareas el fin de semana.', SM))

    s.append(P('1. Resumen', H2))
    filas = [('Tareas de fin de semana', 'finde', None), ('Repite la tarea del ciclo anterior (sin contar el finde)', 'rep', 0),
             ('Repite en el mismo ciclo la tarea de la semana anterior', 'samec', 0),
             ('Tramos de 3 semanas en que hace varios, carga y encajado', 'vce', 1), ('Tareas distintas de media en 3 semanas', 'dist', 1),
             ('Diferencia máxima entre compañeros (puntos de %, sin PC)', 'rng', 0),
             ('Product care: días de quien menos hace (las 15 personas, todos los turnos)', 'pcmin', None),
             ('Product care: días de quien más hace', 'pcmax', None),
             ('Product care: diferencia entre quien más y quien menos (días)', 'pcr', 0),
             ('Quien va 1 día al ciclo con tarea importante', 'uno', 0), ('Repetir tarea dentro de la misma semana', 'same', 0),
             ('Tareas puestas a alguien que no se ve en el calendario', 'sinver', 0),
             ('Personas que se ven en el calendario sin tarea (con compañeros)', 'sintarea', 0)]
    data = [['', na, nb]]; hl = []
    for i, (txt, k, mas) in enumerate(filas, 1):
        va, vb = SA[k], SB[k]
        f = (lambda v: f'{pt(v, 0)} %') if k == 'vce' else (lambda v: pt(v, 2) if k == 'dist' else pt(v) if k in ('rng', 'pcd') else f'{v:.0f}')
        data.append([P(txt, TC), f(va), f(vb)])
        if mas is not None and round(va, 1) != round(vb, 1):
            best = 1 if ((va > vb) if mas else (va < vb)) else 2
            hl += [(best, i, VERDE), (3 - best, i, ROJO)]
    s.append(tbl(data, [10 * cm, 3.4 * cm, 3.4 * cm], hl=hl))
    s.append(P('Verde: mejor en esa fila; rojo: peor.', SM))
    if A['sin_ver']:
        ej = ', '.join(f"{x[2]} {ciclo_txt(SEM, x[0], x[1])[0]}" for x in sorted(A['sin_ver'])[:8])
        s.append(P(f'En «{na}» hay {len(A["sin_ver"])} tareas puestas a gente que en el calendario visible no trabaja ese ciclo '
                   f'(por ejemplo: {ej}…), porque se hizo solo con XPD. En «{nb}» no hay ninguna.', SM))

    # reparto anual
    s.append(P('2. Reparto anual por turno (% de sus días con cada tarea)', H2))
    s.append(P(f'Cada celda: <b>{na} / {nb}</b>. En «{nb}» los días incluyen sábados y domingos.', SM))
    for G in GR:
        ps = [p for p in orden if (G, p) in A['pct'] or (G, p) in B['pct']]
        data = [[G.capitalize(), 'Días'] + ['Varios', 'Carga', 'Encajado', 'Encajado 2', 'Product care']]
        for p in ps:
            da = sum(A['cnt'][(G, p)].values()); db = sum(B['cnt'][(G, p)].values())
            fila = [nice(p), f'{da} / {db}']
            for t in TAR:
                xa = A['pct'].get((G, p), {}).get(t); xb = B['pct'].get((G, p), {}).get(t)
                fila.append(f"{pt(xa) if xa is not None else '—'} / {pt(xb) if xb is not None else '—'}")
            data.append(fila)
        data.append(['Diferencia', ''] + [f"{pt(A['rng'][(G, t)])} / {pt(B['rng'][(G, t)])}" for t in TAR])
        t = tbl(data, [2.7 * cm, 1.8 * cm] + [2.3 * cm] * 5, fs=7.2, pad=1.1)
        t.setStyle(TableStyle([('FONT', (0, len(data) - 1), (-1, len(data) - 1), 'Helvetica-Bold', 7.2),
                               ('BACKGROUND', (0, len(data) - 1), (-1, len(data) - 1), colors.HexColor('#F2F2F2')),
                               ('ALIGN', (0, 1), (0, -1), 'LEFT')]))
        s += [t, P('', SM)]

    # PC y por persona
    s.append(P('3. Product care y repeticiones por persona', H2))
    TA, TB = pctot(A), pctot(B)
    def desg(r, p):
        partes = [f"{G[0]} {r['cnt'][(G, p)]['PRODUCT CARE']}" for G in GR if r['cnt'][(G, p)]['PRODUCT CARE']]
        return ' + '.join(partes) if len(partes) > 1 else ''
    data = [['Persona', f'PC {na}', 'por turno', f'PC {nb}', 'por turno', 'Repite (1)', 'Repite (2)']]
    for p in orden:
        n = nice(p)
        data.append([n, TA[n], desg(A, p), TB[n], desg(B, p), A['nrep'].get(n, 0), B['nrep'].get(n, 0)])
    data.append(['Diferencia', f'{min(TA.values())}–{max(TA.values())} ({max(TA.values()) - min(TA.values())})', '',
                 f'{min(TB.values())}–{max(TB.values())} ({max(TB.values()) - min(TB.values())})', '', '', ''])
    t = tbl(data, [2.7 * cm, 2.7 * cm, 2.6 * cm, 2.7 * cm, 2.6 * cm, 1.8 * cm, 1.8 * cm], fs=7.2, pad=1.1)
    t.setStyle(TableStyle([('FONT', (0, len(data) - 1), (-1, len(data) - 1), 'Helvetica-Bold', 7.2),
                           ('BACKGROUND', (0, len(data) - 1), (-1, len(data) - 1), colors.HexColor('#F2F2F2'))]))
    s.append(t)
    s.append(P('PC: días de product care en el año sumando todos los turnos; «por turno» lo desglosa cuando la persona lo hace en más de uno '
               '(M mañana, T tarde, N noche). El reparto se hace entre las 15 personas a la vez, da igual el turno: como mucho 5 días de diferencia '
               'entre quien más y quien menos. Lo lleva quien hace la semana completa; si no hay, alguien de 4 días con 2 en cada ciclo. '
               f'Repite (1) y (2): cuántas veces repite esa persona la tarea del ciclo anterior en {na} y en {nb} (el PC no cuenta).', SM))
    def segs(r):
        return '; '.join(f"{x[1]} ({x[2].lower()}) {SEM[x[0]][1].day}-{MESES[SEM[x[0]][1].month - 1]} y {SEM[x[0] + 1][1].day}-{MESES[SEM[x[0] + 1][1].month - 1]}"
                         for x in r['pc_seg']) or 'ninguna'
    s.append(P(f'<b>Product care dos semanas seguidas</b> — {na} ({len(A["pc_seg"])}): {segs(A)}. {nb} ({len(B["pc_seg"])}): {segs(B)}.', SM))

    # listas de repeticiones
    def lista(nombre, r):
        out = [PageBreak() if nombre == nb else P('', SM), P(f'4{"a" if nombre == na else "b"}. Repeticiones en «{nombre}»: semanas y posibles razones ({len(r["reps"])})', H2)]
        out.append(P('«Antes» y «Después»: la tanda anterior de esa persona y la que repite (C1 = lunes a miércoles, C2 = jueves y viernes). '
                     '«Cambio posible con»: compañero del mismo ciclo con quien intercambiar la tarea sin que ninguno de los dos repita '
                     '(antes, después ni en la misma semana) ni rompa la regla de 1 día; el precio es mover un poco el reparto anual.', SM))
        data = [['Semana', 'Persona', 'Turno', 'Tarea', 'Antes', 'Después', 'Posibles razones', 'Cambio posible con']]
        for f in r['reps']:
            a, b = f['a'], f['b']
            ta, na_ = ciclo_txt(SEM, a[0], a[1]); tb, nb_ = ciclo_txt(SEM, b[0], b[1])
            lun = SEM[f['w']][1]
            data.append([f'{lun.day:02d}-{MESES[lun.month - 1]}', f['p'], f['turno'], f['t'], f'{na_} {ta}', f'{nb_} {tb}',
                         P(f['razones'], TC), P(f['cambio'], TC)])
        t = tbl(data, [1.35 * cm, 2.1 * cm, 1.35 * cm, 1.6 * cm, 2.1 * cm, 2.1 * cm, 5.2 * cm, 2.8 * cm], fs=6.9, pad=1.2)
        t.setStyle(TableStyle([('VALIGN', (0, 0), (-1, -1), 'MIDDLE')]))
        out.append(t)
        return out
    s += lista(na, A)
    s += lista(nb, B)

    # conclusiones
    s.append(P('5. Conclusión', H2))
    meses = lambda r: collections.Counter(MESES[SEM[f['w']][1].month - 1] for f in r['reps'])
    cA, cB = meses(A), meses(B)
    ver = lambda r: sum(1 for f in r['reps'] if 'verano' in f['razones'] or 'vacaciones' in f['razones'])
    s.append(P(f'<b>{na}</b>: {SA["rep"]} repeticiones de ciclo a ciclo ({ver(A)} en verano o con vacaciones), '
               f'diferencia máxima entre compañeros {pt(SA["rng"])} puntos y variedad {pt(SA["vce"], 0)} %. No reparte tareas de finde'
               + (f' y tiene {SA["sinver"]} tareas puestas a gente que no se ve en el calendario.' if SA['sinver'] else ', y cuadra con el calendario visible.')))
    s.append(P(f'<b>{nb}</b>: {SB["rep"]} repeticiones ({ver(B)} en verano o con vacaciones), diferencia máxima {pt(SB["rng"])} puntos y '
               f'variedad {pt(SB["vce"], 0)} %, con {SB["finde"]} tareas de finde contadas en el anual y todo cuadrado con el calendario visible.'))
    s.append(P('Las razones más habituales: ciclos con solo 2 personas (únicamente varios y carga), semanas de verano o de vacaciones con '
               'menos gente, encajado 2 de noche (la tarea que sobra) y personas que vuelven tras semanas sin tarea. Las que tienen '
               '«Cambio posible con» se pueden arreglar a mano intercambiando con ese compañero.'))
    doc = SimpleDocTemplate(out, pagesize=A4, leftMargin=1.4 * cm, rightMargin=1.4 * cm, topMargin=1.2 * cm, bottomMargin=1.2 * cm,
                            title=f'Rotación de tareas 2027 — {na} frente a {nb}')
    doc.build(s)
    print('ok', out, SA, SB)


if __name__ == '__main__':
    main()
