"""PDF que compara la opción A (manda el reparto anual) con la C (prioridad a los fijos: Juanma, Chema, noche fija y tarde fija).
  python informe_fijos.py ../data/Calendario_2027_PUNTEAR.xlsx ../salidas/Rotacion_tareas_2027_A_vs_C.pdf"""
import sys, runpy, io, contextlib, collections
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import cm
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle, PageBreak

SRC, OUT = sys.argv[1], sys.argv[2]
TMP = '/tmp/claude-0/-home-user-calendario-anual/1533c88d-5ea5-5a26-9626-1013b74ca0e7/scratchpad/'
TAREAS = ['VARIOS', 'CARGA', 'ENCAJADO', 'ENCAJADO 2', 'PRODUCT CARE']
GRUPOS = ('MAÑANA', 'TARDE', 'NOCHE')

def correr(modo):
    sys.argv = ['x', SRC, TMP + f'_fij_{modo}.xlsx', '60', modo]
    with contextlib.redirect_stdout(io.StringIO()): g = runpy.run_path('rotacion_tareas.py')
    asig, cnt_g, nice = g['asig'], g['cnt_g'], g['nice']
    seq = collections.defaultdict(list); rep = collections.Counter(); samec = collections.Counter()
    for (w, gr, p), ts in asig.items():
        for ci, t in enumerate(ts):
            if not t: continue
            seq[p].append((w, ci, t))
            if t != 'PRODUCT CARE' and any((w - 1, gg, p) in asig and asig[(w - 1, gg, p)][ci] == t for gg in GRUPOS): samec[p] += 1
    for p, l in seq.items():
        l.sort(); rep[p] = sum(1 for a, b in zip(l, l[1:]) if a[2] == b[2] != 'PRODUCT CARE')
    pct = {}; dias = {}
    for (gg, p), c in cnt_g.items():
        tot = sum(c.values())
        if tot >= 40: pct[(gg, p)] = {t: 100 * c[t] / tot for t in TAREAS}; dias[(gg, p)] = tot
    jw = sorted(w for (w, gr), p in g['PLAN_PC'].items() if gr == 'MAÑANA' and p == 'JUANMA')
    return dict(dias=dias, rep=rep, samec=samec, pct=pct, nice=nice, prio=g['prio'], pch=g['pc_horas'],
                jpc=(len(jw), sum(1 for a, b in zip(jw, jw[1:]) if b == a + 1)))

A = correr('anual'); C = correr('fijos'); nice = A['nice']; prio = C['prio']
ORDEN = ['JUANMA', 'CHEMA', 'ARMANDO', 'RUBEN S', 'JUANMA V', 'MICHEL', 'ALFREDO', 'IRENE', 'SOFIA',
         'ESTHER', 'DAVID P', 'DIEGO ARMANDO', 'LORENA', 'BEA', 'DENIA']
def tipo(p): return 'Prioridad máxima' if p == 'JUANMA' else 'Fijo prioritario' if prio(p) >= 4 else 'Fijo tarde' if prio(p) >= 2 else 'Rota (se adapta)'

def desv(R, p):
    """mayor distancia (puntos de %) de la persona a la media de su turno, en sus turnos habituales"""
    m = 0
    for G in GRUPOS:
        if (G, p) not in R['pct']: continue
        regs = [v for (gg, q), v in R['pct'].items() if gg == G]
        for t in TAREAS[:-1]:
            media = sum(v[t] for v in regs) / len(regs)
            m = max(m, abs(R['pct'][(G, p)][t] - media))
    return m
def rango(R, G, filtro):
    out = 0
    for t in TAREAS[:-1]:
        v = [x[t] for (gg, q), x in R['pct'].items() if gg == G and filtro(q)]
        if len(v) > 1: out = max(out, max(v) - min(v))
    return out
pt = lambda x: f'{x:.1f}'.replace('.', ',')

ss = getSampleStyleSheet()
H1 = ParagraphStyle('h1', parent=ss['Heading1'], fontSize=17, textColor=colors.HexColor('#1F3864'), spaceAfter=6)
H2 = ParagraphStyle('h2', parent=ss['Heading2'], fontSize=12.5, textColor=colors.HexColor('#2E5597'), spaceBefore=7, spaceAfter=3)
B_ = ParagraphStyle('b', parent=ss['BodyText'], fontSize=9.4, leading=12.2, spaceAfter=2)
SM = ParagraphStyle('sm', parent=B_, fontSize=8, leading=10.3, textColor=colors.HexColor('#444444'))
VERDE, ROJO = colors.HexColor('#E2EFDA'), colors.HexColor('#FCE4D6')
P = lambda x, st=B_: Paragraph(x, st)
def tbl(data, widths, hl=(), fs=8.3, pad=1.8, spans=()):
    t = Table(data, colWidths=widths, repeatRows=1)
    st = [('FONT', (0, 0), (-1, -1), 'Helvetica', fs), ('FONT', (0, 0), (-1, 0), 'Helvetica-Bold', fs),
          ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#DCE6F1')), ('GRID', (0, 0), (-1, -1), 0.25, colors.HexColor('#B0B0B0')),
          ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'), ('ALIGN', (1, 1), (-1, -1), 'CENTER'),
          ('TOPPADDING', (0, 0), (-1, -1), pad), ('BOTTOMPADDING', (0, 0), (-1, -1), pad)] + list(spans)
    for c, r, col in hl: st.append(('BACKGROUND', (c, r), (c, r), col))
    t.setStyle(TableStyle(st)); return t
def comp(a, b, menos_mejor=True):
    if a == b: return None
    return VERDE if (b < a) == menos_mejor else ROJO

s = [P('Rotación de tareas 2027 — opción A frente a opción C (prioridad a los fijos)', H1)]
s += [P('La <b>opción C</b> sale de la A (manda el reparto anual) con un cambio: no todos pesan igual. Primero se cuida a <b>Juanma</b>, '
        'que con su product care de la mañana marca cómo se reparte el de la tarde; luego a <b>Chema</b> en la mañana y a <b>Armando, Rubén S y Juanma V</b> '
        'en la noche; después a la tarde fija (Michel, Alfredo, Irene y Sofía). Los que rotan (Esther, David P, Diego, Lorena, Bea y Denia) '
        'se adaptan a ellos: sus porcentajes y sus repeticiones pueden quedar peor.'),
      P('Las reglas de base no cambian: nadie repite tarea en la misma semana, quien viene 1 solo día al ciclo 1 no lleva tarea importante, '
        'y el product care sigue siendo para quien trabaja los 5 días de la semana.'),
      P('<b>Product care</b>: como no le gusta a nadie, en la C se lo quitamos a los fijos y lo llevan más los que rotan. '
        'Juanma lo lleva %d semanas en la mañana (en la A, %d), ninguna seguida. No siempre se puede pasar al que rota: '
        'si esa semana no trabaja los 5 días, el PC tiene que llevarlo un fijo.' % (C['jpc'][0], A['jpc'][0]))]

s += [P('Persona a persona', H2)]
data = [['Persona', 'Grupo', 'Repite ciclo\nanterior (A → C)', 'Mismo ciclo semana\nanterior (A → C)', 'Máx. distancia a la\nmedia, puntos (A → C)']]
hl = []
for i, p in enumerate(ORDEN, 1):
    da, dc = desv(A, p), desv(C, p)
    data.append([nice(p), tipo(p), f"{A['rep'][p]} → {C['rep'][p]}", f"{A['samec'][p]} → {C['samec'][p]}", f"{pt(da)} → {pt(dc)}"])
    for col, (a, b) in ((2, (A['rep'][p], C['rep'][p])), (3, (A['samec'][p], C['samec'][p])), (4, (round(da, 1), round(dc, 1)))):
        c = comp(a, b)
        if c: hl.append((col, i, c))
s.append(tbl(data, [2.9 * cm, 3.2 * cm, 3.4 * cm, 3.7 * cm, 3.8 * cm], hl=hl))
s.append(P('Verde: mejora en la C; rojo: empeora. «Máx. distancia a la media»: en la tarea en la que más se aleja, cuántos puntos de % está '
           '(sin contar el PC) por encima o por debajo de la media de su turno (0 sería perfecto). Las repeticiones cuentan todo el año, también semanas en otro turno.', SM))

s += [P('Product care: % de sus días en su turno habitual', H2)]
def turno_hab(R, p):
    return max((G for G in GRUPOS if (G, p) in R['pct']), key=lambda G: R['dias'][(G, p)])
data = [['Persona', 'Grupo', 'Turno', 'PC opción A', 'PC opción C', 'Horas PC tarde (A → C)']]; hl = []
for i, p in enumerate(ORDEN, 1):
    G = turno_hab(C, p); a, c = A['pct'][(G, p)]['PRODUCT CARE'], C['pct'][(G, p)]['PRODUCT CARE']
    hh = f"{A['pch'][p]} → {C['pch'][p]}" if A['pch'][p] or C['pch'][p] else '—'
    data.append([nice(p), tipo(p), G.capitalize(), f'{pt(a)} %', f'{pt(c)} %', hh])
    if abs(c - a) >= 0.5: hl.append((4, i, VERDE if c < a else ROJO))
s.append(tbl(data, [2.9 * cm, 3.2 * cm, 2 * cm, 2.6 * cm, 2.6 * cm, 3.6 * cm], hl=hl))
s.append(P('Verde: lleva menos PC que en la A; rojo: lleva más. En la tarde, los días en que Juanma lleva el PC de la mañana cuentan 5 h, y el resto, 8 h.', SM))

s += [P('Cómo queda cada turno (diferencia máxima entre compañeros, puntos de %)', H2)]
data = [['Turno', 'Entre los fijos (A → C)', 'Todos (A → C)']]; hl = []
for i, G in enumerate(GRUPOS, 1):
    fa, fc = rango(A, G, lambda q: prio(q) >= 2), rango(C, G, lambda q: prio(q) >= 2)
    ta, tc = rango(A, G, lambda q: True), rango(C, G, lambda q: True)
    data.append([G.capitalize(), f'{pt(fa)} → {pt(fc)}', f'{pt(ta)} → {pt(tc)}'])
    for col, (a, b) in ((1, (round(fa, 1), round(fc, 1))), (2, (round(ta, 1), round(tc, 1)))):
        c = comp(a, b)
        if c: hl.append((col, i, c))
s.append(tbl(data, [3 * cm, 5 * cm, 5 * cm], hl=hl))
s.append(P('En la mañana los fijos son Chema y Juanma; en la tarde, Michel, Alfredo, Irene y Sofía; en la noche, Armando, Rubén S y Juanma V. '
           'Sin el product care, que se reparte a propósito de forma desigual (tabla de arriba).', SM))

# conclusiones automáticas
fij = [p for p in ORDEN if prio(p) >= 4]; rot = [p for p in ORDEN if prio(p) < 2]; tf = [p for p in ORDEN if 2 <= prio(p) < 4]
sm = lambda R, k, L: sum(R[k][p] for p in L)
s += [P('Qué cambia', H2)]
s += [P(f"• <b>Juanma, Chema y la noche fija</b>: repeticiones del ciclo anterior {sm(A, 'rep', fij)} → {sm(C, 'rep', fij)}; "
        f"del mismo ciclo de la semana anterior {sm(A, 'samec', fij)} → {sm(C, 'samec', fij)}."),
      P(f"• <b>Tarde fija</b>: repeticiones {sm(A, 'rep', tf)} → {sm(C, 'rep', tf)}; mismo ciclo {sm(A, 'samec', tf)} → {sm(C, 'samec', tf)}. "
        "También mejoran algo, aunque pesan menos que los de arriba."),
      P(f"• <b>Los que rotan</b> cargan con el ajuste: repeticiones {sm(A, 'rep', rot)} → {sm(C, 'rep', rot)}; "
        f"mismo ciclo {sm(A, 'samec', rot)} → {sm(C, 'samec', rot)}; y algún porcentaje se aleja más de la media."),
      P('• Si se quiere, se puede subir o bajar la prioridad de alguien (por ejemplo, que la tarde fija pese igual que la noche fija) y volver a sacarlo.')]

SimpleDocTemplate(OUT, pagesize=A4, leftMargin=1.6 * cm, rightMargin=1.6 * cm, topMargin=1.4 * cm, bottomMargin=1.4 * cm,
                  title='Rotación de tareas 2027 — A frente a C').build(s)
print('ok', OUT)
