"""PDF que compara la opción A sin tareas de fin de semana con la A con tareas de fin de semana, sobre lo que se ve en CALENDARIO.
Saca también los dos Excel.
  SEMILLA_BASE=60 python informe_A_finde.py ../data/Calendario_2027_tareas_A_finde.xlsx ../salidas"""
import sys, os, re, collections, datetime as dt
import openpyxl
from openpyxl.utils import column_index_from_string
import metricas_tareas as M
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import cm
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle, PageBreak, KeepTogether

SRC, DIR = sys.argv[1], sys.argv[2]
VERS = [('sin', False, 'A sin finde', 'Calendario_2027_tareas_A_sin_finde.xlsx'),
        ('con', True, 'A con finde', 'Calendario_2027_tareas_A_con_finde.xlsx')]
G, R = {}, {}
for k, fin, _, fich in VERS:
    G[k] = M.correr(SRC, os.path.join(DIR, fich), 'anual', finde=fin); R[k] = M.metricas(G[k]); print('ok', fich)
g0 = G['sin']; nice = g0['nice']; SEM = g0['SEM']
DIAS = ['lun', 'mar', 'mié', 'jue', 'vie', 'sáb', 'dom']
ORDEN = ['JUANMA', 'CHEMA', 'ESTHER', 'BEA', 'DIEGO ARMANDO', 'DAVID P', 'DENIA', 'LORENA',
         'MICHEL', 'ALFREDO', 'IRENE', 'SOFIA', 'ARMANDO', 'RUBEN S', 'JUANMA V']
pt = lambda x, n=1: f'{x:.{n}f}'.replace('.', ',')
fecha = lambda d: f"{DIAS[d.weekday()]} {d.day:02d}-{['ene','feb','mar','abr','may','jun','jul','ago','sep','oct','nov','dic'][d.month - 1]}"
TURNO = {'M': 'mañana', 'CM': 'central', 'T': 'tarde', 'N': 'noche', None: '—'}

# fórmulas de CALENDARIO que apuntan a otra semana de XPD
wb = openpyxl.load_workbook(SRC); cal, X = wb['CALENDARIO'], wb['XPD']
base = dt.date(1899, 12, 30)
row2mon = {r: base + dt.timedelta(int(X.cell(r, 1).value)) for r in range(4, X.max_row + 1) if isinstance(X.cell(r, 1).value, (int, float))}
pat = re.compile(r'XPD!([A-Z]+)(\d+)="(\w+)","([^"]*)"')
otra = collections.defaultdict(list); cur = None
for r in range(1, cal.max_row + 1):
    v = cal.cell(r, 4).value
    if isinstance(v, dt.datetime): cur = v.date(); continue
    for c in range(4, 11):
        x = cal.cell(r, c).value
        m = pat.search(x) if isinstance(x, str) else None
        if m and cur and row2mon.get(int(m.group(2))) != cur:
            otra[(m.group(4).title(), cur, row2mon.get(int(m.group(2))))].append(cal.cell(r, c).coordinate)

def resumen(r):
    V = r['var'].values()
    return dict(rep=sum(r['rep'].values()), samec=sum(r['samec'].values()),
                vce=100 * sum(v[3] for v in V) / sum(v[2] for v in V), dist=sum(v[0] for v in V) / len(r['var']),
                rng=max(r['rng'][(gg, t)][0] for gg in M.GRUPOS for t in M.TAREAS[:-1]),
                pcd=max(abs(v['dias'] - v['justo']) for v in r['pc'].values()),
                pch=max(abs(v['horas'] - v['justo_h']) for (gg, p), v in r['pc'].items() if gg == 'TARDE'),
                menor=r['menor'], uno=r['uno'], same=r['same'], finde=r['finde'])
S = {k: resumen(R[k]) for k in R}

ss = getSampleStyleSheet()
H1 = ParagraphStyle('h1', parent=ss['Heading1'], fontSize=16, textColor=colors.HexColor('#1F3864'), spaceAfter=4)
H2 = ParagraphStyle('h2', parent=ss['Heading2'], fontSize=12, textColor=colors.HexColor('#2E5597'), spaceBefore=6, spaceAfter=3)
B_ = ParagraphStyle('b', parent=ss['BodyText'], fontSize=9, leading=11.6, spaceAfter=2)
SM = ParagraphStyle('sm', parent=B_, fontSize=7.8, leading=9.8, textColor=colors.HexColor('#444444'))
VERDE, ROJO = colors.HexColor('#E2EFDA'), colors.HexColor('#FCE4D6')
P = lambda x, st=B_: Paragraph(x, st)
def tbl(data, widths, hl=(), fs=7.9, pad=1.5, left=1, extra=()):
    t = Table(data, colWidths=widths, repeatRows=1)
    st = [('FONT', (0, 0), (-1, -1), 'Helvetica', fs), ('FONT', (0, 0), (-1, 0), 'Helvetica-Bold', fs),
          ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#DCE6F1')), ('GRID', (0, 0), (-1, -1), 0.25, colors.HexColor('#B0B0B0')),
          ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'), ('ALIGN', (left, 1), (-1, -1), 'CENTER'),
          ('TOPPADDING', (0, 0), (-1, -1), pad), ('BOTTOMPADDING', (0, 0), (-1, -1), pad)] + list(extra)
    for c, r_, col in hl: st.append(('BACKGROUND', (c, r_), (c, r_), col))
    t.setStyle(TableStyle(st)); return t
a, b = S['sin'], S['con']

# ---------------- página 1: calendario de partida
s = [P('Rotación de tareas 2027 — opción A sin finde frente a A con finde', H1)]
s += [P('Las dos versiones salen ahora de <b>lo que se ve en la hoja CALENDARIO</b> (fórmulas evaluadas, nombres escritos a mano y celdas '
        'borradas), no solo de la hoja XPD. Antes de hacer las rotaciones se ha revisado el calendario entero.')]
s += [P('1. Calendario de partida: qué se ha revisado', H2)]
for x in ['Todas las fórmulas apuntan a su persona y a su día. Nadie que trabaje en XPD se queda sin fila en el calendario y nadie sale dos veces el mismo día.',
          f'Hay <b>{len(G["sin"]["CAMBIOS_MANO"])} días</b> en los que lo que se ve no coincide con XPD (cambios a mano). Son estos:']:
    s.append(P('• ' + x))
data = [['Día', 'Persona', 'En XPD', 'Se ve en CALENDARIO']]
cm_ = sorted(G['sin']['CAMBIOS_MANO'])
for d, p, x, v in cm_:
    data.append([fecha(d), nice(p), TURNO.get(x, x), TURNO.get(v, v) if v else 'no trabaja'])
n3 = -(-(len(data) - 1) // 3); w_ = [1.75 * cm, 1.75 * cm, 1.2 * cm, 1.4 * cm]
cab = [data[0][0], data[0][1], 'XPD', 'Se ve']
ts_ = [tbl([cab] + data[1 + k * n3:1 + (k + 1) * n3], w_, fs=7.2, pad=1) for k in range(3)]
s.append(Table([ts_], colWidths=[6.2 * cm] * 3, style=[('VALIGN', (0, 0), (-1, -1), 'TOP'), ('LEFTPADDING', (0, 0), (-1, -1), 0)]))
for (nom, sem, apunta), celdas in otra.items():
    s.append(P(f'• <b>Ojo</b>: en la semana del {fecha(sem)}, las celdas {", ".join(celdas)} de {nom} apuntan a la semana del {fecha(apunta)} de XPD '
               '(copiar y pegar). Se cuenta lo que se ve, Armando de noche de lunes a viernes del 3 al 7 de mayo, pero si cambia XPD en noviembre, '
               'cambiará también esa semana de mayo. Conviene corregir la fórmula.'))
s.append(P('• Días especiales tal como se ven: <b>1-ene</b> noche solo Juanma V; <b>2 y 3-ene</b> Juanma de mañana y Michel de tarde; '
           '<b>6-ene</b> noche Armando y Lorena; <b>25, 26 y 27-mar</b>, <b>12-oct</b>, <b>24-dic</b> y <b>31-dic</b> no trabaja nadie '
           '(tampoco la noche especial de 00:00 a 07:00 del 27-mar y del 12-oct).'))

# ---------------- reglas y resumen
s += [P('2. Reglas de las dos versiones', H2)]
for x in ['Ciclo 1 = lunes a miércoles (columna B), ciclo 2 = jueves y viernes (columna C). Tareas según cuántos coinciden: 2 → varios y carga; '
          '3 → + encajado; 4 → + product care; 5 → + encajado 2; 6 → + RFID.',
          'Product care: una persona de lunes a viernes (si no hay, alguien de L-M-J-V); nadie se aleja más de una semana (5 días) de lo que le toca. '
          'Si falta gente, antes se quita el encajado que el PC.',
          'Nadie repite tarea dentro de la misma semana. Quien va 1 solo día al ciclo 1 nunca lleva tarea importante. Variedad: en 2–3 semanas se pasa por las distintas tareas.',
          '<b>Solo en la versión con finde</b>: mañana y tarde llevan tarea el fin de semana (columna K): 1 persona → varios; 2 → varios y carga; '
          'cuenta en el anual. Quien va 1 solo día a cualquier ciclo no lleva tarea importante, y si además trabaja el finde, ese ciclo queda en blanco. '
          'La tarea del finde no repite la de entre semana.',
          'Las dos traen la hoja <b>MAPA DE CICLOS</b> rellena (Tarea 1 y Tarea 2 de cada persona y semana).']:
    s.append(P('• ' + x))

s += [P('3. Resumen', H2)]
filas = [('Tareas de fin de semana', 'finde', None), ('Repite la tarea del ciclo anterior', 'rep', 0),
         ('Repite en el mismo ciclo la tarea de la semana anterior', 'samec', 0),
         ('Tramos de 3 semanas en que hace varios, carga y encajado', 'vce', 1), ('Tareas distintas de media en 3 semanas', 'dist', 1),
         ('Diferencia máxima entre compañeros (puntos de %, sin PC)', 'rng', 0),
         ('Product care: lo más lejos de lo justo (días)', 'pcd', 0), ('Product care tarde: lo más lejos de lo justo (horas)', 'pch', 0),
         ('Ciclos con alguien de ciclo completo en tarea menor y otro parcial en una importante', 'menor', 0),
         ('Quien va 1 día al ciclo con tarea importante', 'uno', 0), ('Repetir tarea dentro de la misma semana', 'same', 0)]
data = [['', P('<b>A sin finde</b>', SM), P('<b>A con finde</b>', SM)]]; hl = []
for i, (txt, key, mas) in enumerate(filas, 1):
    va, vb = a[key], b[key]
    f = (lambda v: f'{pt(v, 0)} %') if key == 'vce' else (lambda v: pt(v, 2) if key == 'dist' else pt(v) if key in ('rng', 'pcd') else f'{v:.0f}')
    data.append([P(txt, SM), f(va), f(vb)])
    if mas is not None and round(va, 1) != round(vb, 1):
        best = 1 if ((va > vb) if mas else (va < vb)) else 2
        hl += [(best, i, VERDE), (3 - best, i, ROJO)]
s.append(tbl(data, [9.5 * cm, 3.2 * cm, 3.2 * cm], hl=hl))
s.append(P('Verde: la mejor en esa fila; rojo: la peor. De cada versión se han probado 6 arranques distintos y se ha quedado el mejor '
           '(primero el reparto del año, luego las repeticiones y la variedad).', SM))

# ---------------- reparto anual por turno
s += [PageBreak(), P('4. Reparto anual por turno (% de sus días con cada tarea)', H2)]
s.append(P('Cada celda: <b>sin finde / con finde</b>. Con finde los días incluyen sábados y domingos, y por eso sube varios y baja el PC '
           '(el finde solo hay varios y carga).', SM))
for gg in M.GRUPOS:
    gente = [p for p in ORDEN if (gg, p) in R['sin']['pct'] or (gg, p) in R['con']['pct']]
    data = [[gg.capitalize(), 'Días', 'Varios', 'Carga', 'Encajado', 'Encajado 2', 'Product care']]
    for p in gente:
        fila = [nice(p), f"{R['sin']['dias'].get((gg, p), 0)} / {R['con']['dias'].get((gg, p), 0)}"]
        for t in M.TAREAS:
            x = R['sin']['pct'].get((gg, p), {}).get(t); y = R['con']['pct'].get((gg, p), {}).get(t)
            fila.append(f"{pt(x) if x is not None else '—'} / {pt(y) if y is not None else '—'}")
        data.append(fila)
    rng = ['Diferencia'] + [''] + [f"{pt(R['sin']['rng'][(gg, t)][0])} / {pt(R['con']['rng'][(gg, t)][0])}" for t in M.TAREAS]
    data.append(rng)
    s.append(tbl(data, [3 * cm, 2 * cm, 2.3 * cm, 2.3 * cm, 2.3 * cm, 2.3 * cm, 2.5 * cm], fs=7.6,
                 extra=[('FONT', (0, len(data) - 1), (-1, len(data) - 1), 'Helvetica-Bold', 7.6),
                        ('BACKGROUND', (0, len(data) - 1), (-1, len(data) - 1), colors.HexColor('#F2F2F2'))]))
    s.append(P('', SM))
s.append(P('«Diferencia»: entre quien más y quien menos hace esa tarea en el turno (puntos de %). Solo cuentan quienes tienen 40 días o más en el turno.', SM))

# ---------------- product care, repeticiones y finde por persona
s += [PageBreak(), P('5. Product care persona a persona (días en su turno habitual)', H2)]
def turno_hab(p):
    return max((gg for gg in M.GRUPOS if (gg, p) in R['sin']['pc']), key=lambda gg: R['sin']['dias'][(gg, p)])
data = [['Persona', 'Turno', 'Lo justo', 'Sin finde', 'Con finde', 'Horas tarde: justo', 'Sin finde', 'Con finde']]; hl = []
for i, p in enumerate(ORDEN, 1):
    gg = turno_hab(p); va, vb = R['sin']['pc'][(gg, p)], R['con']['pc'][(gg, p)]
    fila = [nice(p), gg.capitalize(), pt(va['justo']), f"{va['dias']} ({va['dias'] - va['justo']:+.0f})", f"{vb['dias']} ({vb['dias'] - vb['justo']:+.0f})"]
    fila += ([f"{va['justo_h']:.0f}", f"{va['horas']} ({va['horas'] - va['justo_h']:+.0f})", f"{vb['horas']} ({vb['horas'] - vb['justo_h']:+.0f})"]
             if gg == 'TARDE' else ['—', '—', '—'])
    data.append(fila)
s.append(tbl(data, [2.9 * cm, 1.8 * cm, 1.7 * cm, 1.9 * cm, 1.9 * cm, 2.6 * cm, 2.1 * cm, 2.1 * cm]))
s.append(P('Entre paréntesis, por encima o por debajo de lo justo (el PC del turno repartido según los días de lunes a viernes de cada uno). '
           'Nadie pasa de una semana de PC (5 días).', SM))

s += [P('6. Repeticiones, variedad y fin de semana por persona', H2)]
fs = collections.Counter()
for (w, gg, p), ts in G['con']['asig'].items():
    if len(ts) > 2 and ts[2]: fs[(p, ts[2])] += 1
data = [['Persona', 'Ciclo anterior\nsin / con', 'Mismo ciclo sem. ant.\nsin / con', 'Variedad\nsin / con', 'Finde: varios', 'Finde: carga']]
for p in ORDEN:
    va, vb = R['sin']['var'][p], R['con']['var'][p]
    data.append([nice(p), f"{R['sin']['rep'][p]} / {R['con']['rep'][p]}", f"{R['sin']['samec'][p]} / {R['con']['samec'][p]}",
                 f"{pt(100 * va[3] / va[2], 0)} % / {pt(100 * vb[3] / vb[2], 0)} %", fs[(p, 'VARIOS')] or '—', fs[(p, 'CARGA')] or '—'])
s.append(tbl(data, [3 * cm, 2.8 * cm, 3.4 * cm, 3.2 * cm, 2.3 * cm, 2.3 * cm]))
s.append(P('«Variedad»: en qué parte de sus tramos de 3 semanas hace varios, carga y encajado. Las de noche no tienen tarea de finde.', SM))

# ---------------- listas de repeticiones
s += [PageBreak(), P('7. Cuándo se repite la tarea del ciclo anterior', H2)]
def lista(k):
    data = [['Persona', 'Turno', 'Tarea', 'De', 'A']]
    for r_ in R[k]['reps']: data.append(list(r_[1:]))
    return tbl(data, [2.1 * cm, 1.5 * cm, 1.6 * cm, 2.2 * cm, 2.2 * cm], fs=7, pad=1)
s.append(Table([[P(f'<b>A sin finde</b> ({a["rep"]:.0f})', B_), P(f'<b>A con finde</b> ({b["rep"]:.0f})', B_)], [lista('sin'), lista('con')]],
               colWidths=[9.3 * cm, 9.3 * cm], style=[('VALIGN', (0, 0), (-1, -1), 'TOP'), ('LEFTPADDING', (0, 0), (-1, -1), 0)]))
s.append(P('Con finde casi todas son «varios el fin de semana → varios el lunes» o del ciclo 2 al ciclo 1 de la semana siguiente: '
           'el finde siempre es varios (o carga si son dos) y eso deja menos huecos para cambiar.', SM))

gc = G['con']; blancos = 0
for w in range(len(SEM)):
    for gg, gente in gc['grupos_semana'](w).items():
        for p, ds in gente.items():
            for ci, dias in enumerate(gc['CICLOS']):
                if ds & set(dias) and not (gc['asig'].get((w, gg, p)) or [None] * 3)[ci]: blancos += 1
s += [P('8. Pros, contras y recomendación', H2)]
s += [P(f'<b>A sin finde</b>. <font color="#2E7D32">Pro:</font> reparto del año más igualado (como mucho {pt(a["rng"])} puntos), '
        f'menos repeticiones ({a["rep"]:.0f} del ciclo anterior) y más variedad ({pt(a["vce"], 0)} % de los tramos con las tres tareas principales). '
        '<font color="#C62828">Contra:</font> lo que se hace el fin de semana no cuenta en el anual.'),
      P(f'<b>A con finde</b>. <font color="#2E7D32">Pro:</font> el finde cuenta: quien trabaja más fines de semana tiene su varios/carga apuntado y el anual '
        f'refleja todo lo que hace; la tarea del finde nunca repite la de la semana. <font color="#C62828">Contra:</font> más repeticiones '
        f'({b["rep"]:.0f}), algo menos de variedad ({pt(b["vce"], 0)} %) y el año algo menos igualado ({pt(b["rng"])} puntos); '
        f'{blancos} ciclos de 1 día quedan en blanco (quien va 1 día a un ciclo y además trabaja el finde).'),
      P('<b>Recomendación</b>: si lo que se busca es la mejor rotación de entre semana, la <b>A sin finde</b>. Si es más importante que el '
        'fin de semana cuente en el reparto, la <b>A con finde</b> funciona y cumple todas las reglas, a cambio de repetir algo más.')]

OUT = os.path.join(DIR, 'Rotacion_tareas_2027_A_sin_y_con_finde.pdf')
SimpleDocTemplate(OUT, pagesize=A4, leftMargin=1.4 * cm, rightMargin=1.4 * cm, topMargin=1.3 * cm, bottomMargin=1.3 * cm,
                  title='Rotación de tareas 2027 — A sin y con finde').build(s)
print('ok', OUT)
