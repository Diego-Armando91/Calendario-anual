"""PDF que compara las tres opciones de rotación de tareas 2027 y saca sus Excel.
  python informe_3opciones.py ../data/Calendario_2027_PUNTEAR.xlsx ../salidas"""
import sys, os
import metricas_tareas as M
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import cm
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle, PageBreak

SRC, DIR = sys.argv[1], sys.argv[2]
OPC = [('A', 'anual', 'manda el reparto anual', 'Calendario_2027_tareas_opcion_A_anual.xlsx'),
       ('B', 'norepetir', 'manda no repetir', 'Calendario_2027_tareas_opcion_B_no_repetir.xlsx'),
       ('C', 'fijos', 'prioridad a los fijos', 'Calendario_2027_tareas_opcion_C_fijos.xlsx')]
R = {}
for k, modo, _, fich in OPC:
    R[k] = M.metricas(M.correr(SRC, os.path.join(DIR, fich), modo)); print('ok', fich)
nice = R['A']['nice']; prio = R['C']['prio']
ORDEN = ['JUANMA', 'CHEMA', 'ARMANDO', 'RUBEN S', 'JUANMA V', 'MICHEL', 'ALFREDO', 'IRENE', 'SOFIA',
         'ESTHER', 'DAVID P', 'DIEGO ARMANDO', 'LORENA', 'BEA', 'DENIA']
pt = lambda x, n=1: f'{x:.{n}f}'.replace('.', ',')

def resumen(r):
    V = r['var'].values()
    return dict(rep=sum(r['rep'].values()), samec=sum(r['samec'].values()),
                vce=100 * sum(v[3] for v in V) / sum(v[2] for v in V), dist=sum(v[0] for v in V) / len(r['var']),
                rng=max(r['rng'][(G, t)][0] for G in M.GRUPOS for t in M.TAREAS[:-1]),
                pcd=max(abs(v['dias'] - v['justo']) for v in r['pc'].values()),
                pch=max(abs(v['horas'] - v['justo_h']) for (G, p), v in r['pc'].items() if G == 'TARDE'),
                menor=r['menor'], uno=r['uno'], same=r['same'])
S = {k: resumen(R[k]) for k in R}

ss = getSampleStyleSheet()
H1 = ParagraphStyle('h1', parent=ss['Heading1'], fontSize=16.5, textColor=colors.HexColor('#1F3864'), spaceAfter=5)
H2 = ParagraphStyle('h2', parent=ss['Heading2'], fontSize=12.5, textColor=colors.HexColor('#2E5597'), spaceBefore=7, spaceAfter=3)
B_ = ParagraphStyle('b', parent=ss['BodyText'], fontSize=9.3, leading=12, spaceAfter=2)
SM = ParagraphStyle('sm', parent=B_, fontSize=7.9, leading=10, textColor=colors.HexColor('#444444'))
VERDE, ROJO = colors.HexColor('#E2EFDA'), colors.HexColor('#FCE4D6')
P = lambda x, st=B_: Paragraph(x, st)
def tbl(data, widths, hl=(), fs=8.2, pad=1.8, left=1):
    t = Table(data, colWidths=widths, repeatRows=1)
    st = [('FONT', (0, 0), (-1, -1), 'Helvetica', fs), ('FONT', (0, 0), (-1, 0), 'Helvetica-Bold', fs),
          ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#DCE6F1')), ('GRID', (0, 0), (-1, -1), 0.25, colors.HexColor('#B0B0B0')),
          ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'), ('ALIGN', (left, 1), (-1, -1), 'CENTER'),
          ('TOPPADDING', (0, 0), (-1, -1), pad), ('BOTTOMPADDING', (0, 0), (-1, -1), pad)]
    for c, r, col in hl: st.append(('BACKGROUND', (c, r), (c, r), col))
    t.setStyle(TableStyle(st)); return t

s = [P('Rotación de tareas 2027 — las tres opciones (versión 2)', H1)]
s += [P('Qué ha cambiado', H2)]
for x in ['<b>Product care</b>: lo lleva una sola persona de lunes a viernes. Si nadie trabaja los 5 días, se busca a alguien de L-M-J-V '
          '(está en los dos ciclos); si nadie está en los dos ciclos, no se fuerza y esa tarea pasa a encajado 2.',
          '<b>Product care igualado por días</b>: nadie se aleja más de <b>una semana de PC (5 días)</b> de lo que le toca según sus días en el turno. '
          'En la tarde se igualan a la vez los días y las horas (5 h los días que Juanma lleva el PC de la mañana).',
          '<b>Variedad</b>: en cada 2–3 semanas seguidas, que cada uno pase por las distintas tareas del apoyo (varios, carga, encajado y, cuando toca, '
          'encajado 2 o product care). Repetir una tarea se castiga más cuanto más cerca esté.',
          '<b>Opción C</b>: ahora los fijos no ganan días de PC a costa de los que rotan; solo llevan un poco menos de lo que les toca, nunca más de '
          'una semana de diferencia.']:
    s.append(P('• ' + x))

s += [P('Resumen rápido', H2)]
filas = [('Repite la tarea del ciclo anterior', 'rep', 0), ('Repite en el mismo ciclo la tarea de la semana anterior', 'samec', 0),
         ('Tramos de 3 semanas en que hace varios, carga y encajado', 'vce', 1), ('Tareas distintas de media en 3 semanas', 'dist', 1),
         ('Diferencia máxima entre compañeros (puntos de %, sin PC)', 'rng', 0),
         ('Product care: lo más lejos de lo justo (días)', 'pcd', 0), ('Product care tarde: lo más lejos de lo justo (horas)', 'pch', 0),
         ('Ciclos con alguien de ciclo completo en tarea menor mientras otro parcial lleva una importante', 'menor', 0),
         ('Quien viene 1 día al ciclo 1 con tarea importante', 'uno', 0), ('Repetir tarea dentro de la misma semana', 'same', 0)]
data = [[''] + [P(f'<b>{k}</b> · {d}', SM) for k, _, d, _ in OPC]]; hl = []
for i, (txt, key, mas) in enumerate(filas, 1):
    vals = [S[k][key] for k, *_ in OPC]
    fmt = (lambda v: f'{pt(v, 0)} %') if key == 'vce' else (lambda v: pt(v, 2) if key == 'dist' else pt(v) if key in ('rng', 'pcd') else f'{v:.0f}')
    data.append([P(txt, SM)] + [fmt(v) for v in vals])
    r = [round(v, 1) for v in vals]
    if max(r) != min(r):
        best = max(r) if mas else min(r); worst = min(r) if mas else max(r)
        for j, v in enumerate(r, 1):
            if v == best: hl.append((j, i, VERDE))
            elif v == worst: hl.append((j, i, ROJO))
s.append(tbl(data, [7.4 * cm, 3.3 * cm, 3.3 * cm, 3.3 * cm], hl=hl))
s.append(P('Verde: la mejor en esa fila; rojo: la peor. «Repite»: cuenta todo el año, también después de vacaciones o al cubrir otro turno. '
           'Un «tramo de 3 semanas» es cada bloque de 3 semanas seguidas en que la persona tiene al menos 5 ciclos con tarea.', SM))

s += [P('Pros y contras', H2)]
a, b, c = S['A'], S['B'], S['C']
for k, titulo, pros, contras in [
    ('A', 'Opción A — manda el reparto anual',
     f"El año queda muy igualado (como mucho {pt(a['rng'])} puntos entre compañeros) y la variedad es buena.",
     f"{a['rep']:.0f} veces repite alguien la tarea del ciclo anterior y {a['samec']:.0f} la del mismo ciclo de la semana anterior."),
    ('B', 'Opción B — manda no repetir',
     f"Es la que menos repite ({b['rep']:.0f} y {b['samec']:.0f}) y la más variada (en el {pt(b['vce'], 0)} % de los tramos hace las tres tareas principales).",
     f"El año queda menos igualado (hasta {pt(b['rng'])} puntos) y en {b['menor']:.0f} ciclos alguien de ciclo completo lleva tarea menor mientras otro parcial lleva una importante."),
    ('C', 'Opción C — prioridad a los fijos',
     "Juanma, Chema, la noche fija y la tarde fija casi no repiten y llevan algo menos de PC (sin pasar de una semana).",
     f"Los que rotan cargan con el ajuste: más repeticiones y hasta {pt(c['rng'])} puntos de diferencia.")]:
    s.append(P(f'<b>{titulo}</b>. <font color="#2E7D32">Pro:</font> {pros} <font color="#C62828">Contra:</font> {contras}'))

# --- página 2: product care
s += [PageBreak(), P('Product care persona a persona (días en su turno habitual)', H2)]
def turno_hab(p):
    return max((G for G in M.GRUPOS if (G, p) in R['A']['pc']), key=lambda G: R['A']['dias'][(G, p)])
data = [['Persona', 'Turno', 'Lo justo', 'A y B', 'C', 'Horas tarde: justo', 'A y B', 'C']]; hl = []
for i, p in enumerate(ORDEN, 1):
    G = turno_hab(p); va, vc = R['A']['pc'][(G, p)], R['C']['pc'][(G, p)]
    fila = [nice(p), G.capitalize(), pt(va['justo']), f"{va['dias']} ({va['dias'] - va['justo']:+.0f})".replace('+-', '-'),
            f"{vc['dias']} ({vc['dias'] - vc['justo']:+.0f})"]
    if G == 'TARDE':
        fila += [f"{va['justo_h']:.0f}", f"{va['horas']} ({va['horas'] - va['justo_h']:+.0f})", f"{vc['horas']} ({vc['horas'] - vc['justo_h']:+.0f})"]
    else: fila += ['—', '—', '—']
    data.append(fila)
    for col, v in ((3, va), (4, vc)):
        d = v['dias'] - v['justo']
        if abs(d) >= 2.5: hl.append((col, i, VERDE if d < 0 else ROJO))
s.append(tbl(data, [2.9 * cm, 1.8 * cm, 1.7 * cm, 1.9 * cm, 1.9 * cm, 2.6 * cm, 2.1 * cm, 2.1 * cm]))
s[-1].setStyle(TableStyle([('BACKGROUND', (c_, r_), (c_, r_), col) for c_, r_, col in hl]))
s.append(P('Entre paréntesis, días (u horas) por encima o por debajo de lo justo. «Lo justo» es el total de PC del turno repartido según los días '
           'de cada uno en ese turno. Verde: lleva 2,5 días o más por debajo; rojo: 2,5 o más por encima. Nadie pasa de 5 días (una semana de PC). '
           f"Juanma lleva el PC de la mañana {R['A']['jpc'][0]} semanas en A y B y {R['C']['jpc'][0]} en C, ninguna seguida. "
           'La A y la B tienen el mismo reparto de PC; solo cambia el resto de tareas.', SM))

s += [P('Repeticiones persona a persona (ciclo anterior / mismo ciclo de la semana anterior)', H2)]
data = [['Persona', 'A', 'B', 'C', 'Variedad A', 'Variedad B', 'Variedad C']]; hl = []
for i, p in enumerate(ORDEN, 1):
    fila = [nice(p) + (' (fijo)' if prio(p) >= 2 else '')]
    for k in 'ABC': fila.append(f"{R[k]['rep'][p]} / {R[k]['samec'][p]}")
    for k in 'ABC':
        v = R[k]['var'][p]; fila.append(f"{pt(100 * v[3] / v[2], 0)} %" if v[2] else '—')
    data.append(fila)
s.append(tbl(data, [3.6 * cm, 2.2 * cm, 2.2 * cm, 2.2 * cm, 2.4 * cm, 2.4 * cm, 2.4 * cm]))
s.append(P('«Variedad»: en qué parte de sus tramos de 3 semanas hace varios, carga y encajado. Las repeticiones cuentan todo el año, '
           'también las de después de vacaciones.', SM))

s += [P('Reglas que se mantienen', H2)]
for x in ['Ciclo 1 = lunes a miércoles (columna B) y ciclo 2 = jueves y viernes (columna C); cada uno con una sola tarea por ciclo. '
          'Quien no trabaja ese ciclo (o solo va el fin de semana) no lleva tarea.',
          'Tareas según cuántos coinciden: 2 → varios y carga; 3 → + encajado (absorbe el PC); 4 → + product care; 5 → + encajado 2; 6 → + RFID. '
          '<i>El año pasado con 2 eran carga + encajado y con 3, carga + varios + PC: si prefieres esas, se cambian.</i>',
          'En la mañana cuenta Juanma (central); cuando él lleva el PC, nadie más de la mañana lo lleva. La tarde siempre tiene su PC si son 4 o más.',
          'Quien viene 1 solo día al ciclo 1 nunca lleva tarea importante. Nadie repite tarea dentro de la misma semana.']:
    s.append(P('• ' + x))

OUT = os.path.join(DIR, 'Rotacion_tareas_2027_tres_opciones.pdf')
SimpleDocTemplate(OUT, pagesize=A4, leftMargin=1.5 * cm, rightMargin=1.5 * cm, topMargin=1.3 * cm, bottomMargin=1.3 * cm,
                  title='Rotación de tareas 2027 — tres opciones').build(s)
print('ok', OUT)
