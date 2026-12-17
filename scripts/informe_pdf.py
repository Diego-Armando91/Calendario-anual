"""Informe PDF de la rotación de tareas 2027 (para compartir con el equipo).
  python informe_pdf.py ../salidas/Calendario_2027_tareas_v5_cuentas.xlsx ../salidas/Informe_rotacion_tareas_2027.pdf
"""
import sys, openpyxl
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import cm
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak, KeepTogether

SRC, OUT = sys.argv[1], sys.argv[2]
wb = openpyxl.load_workbook(SRC)
anual = {r[0]: r[1:7] for r in wb['Anual por persona'].iter_rows(min_row=5, max_row=19, values_only=True) if r[0]}
cob = {r[0]: [x or 0 for x in r[1:18]] for r in wb['Coberturas'].iter_rows(min_row=5, max_row=19, values_only=True) if r[0]}
det = [r for r in wb['Coberturas detalle'].iter_rows(min_row=2, values_only=True)]
rep = [r for r in wb['Repeticiones'].iter_rows(min_row=2, values_only=True) if r and r[0]]

AZUL = colors.HexColor('#1F3864'); GRIS = colors.HexColor('#F2F2F2'); CLARO = colors.HexColor('#DCE6F1')
ss = getSampleStyleSheet()
T = ParagraphStyle('T', parent=ss['Title'], textColor=AZUL, fontSize=20, spaceAfter=4)
SUB = ParagraphStyle('S', parent=ss['Normal'], fontSize=10, textColor=colors.HexColor('#555555'), alignment=1, spaceAfter=10)
H = ParagraphStyle('H', parent=ss['Heading2'], textColor=AZUL, fontSize=13, spaceBefore=8, spaceAfter=4)
N = ParagraphStyle('N', parent=ss['Normal'], fontSize=9.5, leading=13, spaceAfter=4)
B = ParagraphStyle('B', parent=N, leftIndent=12, bulletIndent=2)
C = ParagraphStyle('C', parent=N, fontSize=8.5, leading=11, spaceAfter=0)
CB = ParagraphStyle('CB', parent=C, fontName='Helvetica-Bold')
CHL = ParagraphStyle('CHL', parent=C, textColor=colors.white, fontName='Helvetica-Bold')
CH = ParagraphStyle('CH', parent=C, fontSize=7.5, leading=9, alignment=1, textColor=colors.white)
def p(t, st=N): return Paragraph(t, st)
def bl(items): return [Paragraph(t, B, bulletText='•') for t in items]
def tabla(data, widths, head=True, zebra=True, font=8.5):
    t = Table(data, colWidths=widths, repeatRows=1 if head else 0)
    st = [('FONTSIZE', (0, 0), (-1, -1), font), ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
          ('GRID', (0, 0), (-1, -1), 0.3, colors.HexColor('#BBBBBB')),
          ('TOPPADDING', (0, 0), (-1, -1), 3), ('BOTTOMPADDING', (0, 0), (-1, -1), 3)]
    if head: st += [('BACKGROUND', (0, 0), (-1, 0), AZUL), ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
                    ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold')]
    if zebra:
        for i in range(1 if head else 0, len(data)):
            if i % 2 == 0: st.append(('BACKGROUND', (0, i), (-1, i), GRIS))
    t.setStyle(TableStyle(st)); return t

s = []
# ---------------- página 1: pestañas
s.append(p('Rotación de tareas 2027 · Expedición', T))
s.append(p('Resumen del trabajo hecho y guía del Excel «Calendario_2027_tareas_v5_cuentas.xlsx»', SUB))
s.append(p('Qué hay en cada pestaña', H))
PEST = [
    ('CALENDARIO', 'El cuadrante semana a semana. Columna B = tarea del ciclo 1 (lunes a miércoles); columna C = ciclo 2 (jueves y viernes). Es la hoja que manda: todo lo demás se cuenta desde aquí.'),
    ('XPD', 'Hoja oculta con la planificación de turnos (quién trabaja cada día y en qué turno). De aquí salen los nombres del CALENDARIO.'),
    ('MAPA DE CICLOS', 'Una fila por persona y dos columnas por semana (tarea 1 y tarea 2) con todas las tareas, coloreadas por turno. Al final, el recuento de ciclos de cada tarea.'),
    ('MAPA PRODUCT CARE', 'El mismo mapa pero solo con el product care. Sirve para ver de un vistazo cómo está repartido el PC y por qué el resto de tareas está colocado así.'),
    ('Repeticiones', 'Casos en que dos personas del mismo turno llevan la misma tarea en el mismo ciclo. Todas son «justificadas»: van en días distintos (una el jueves, la otra el viernes).'),
    ('Cambios ciclo 1', 'Lista de las celdas del ciclo 1 en las que se quitó el reparto por días y se dejó una sola tarea por persona.'),
    ('Criterios', 'Notas del generador antiguo. Las reglas vigentes son las de este informe (página 2).'),
    ('Cuentas turnos', 'Días con cada tarea por persona, separado por mañana, tarde y noche, con porcentajes. En la tarde, horas de PC (5 h los días que Juanma lleva el PC de la mañana).'),
    ('Rotación mañana-noche', 'Cuentas de quienes rotan mañana y noche (Esther, David, Diego y Lorena): total del año y cada turno por separado.'),
    ('Rotación mañana-tarde', 'Lo mismo para quienes rotan mañana y tarde (Bea y Denia).'),
    ('Anual por persona', 'Total del año de cada persona en días, sumando todos los turnos.'),
    ('Cuentas por ciclos', 'Las mismas cuentas pero en ciclos en vez de días (coincide con el recuento del mapa).'),
    ('Cuentas por mes', 'Días de cada tarea mes a mes y por persona.'),
    ('Coberturas', 'Días en que cada persona cubre carga, varios o encajado sin llevarla (porque ese día falta alguien): desde el PC, el encajado 2, el RFID o sin tarea.'),
    ('Coberturas detalle', 'Cada uno de esos casos: fecha, turno, tarea que falta, motivo y quién la cubre. Tiene filtros.'),
]
s.append(tabla([[p('<b>Pestaña</b>', CHL), p('<b>Qué representa</b>', CHL)]] + [[p(f'<b>{a}</b>', C), p(b, C)] for a, b in PEST],
               [4.2 * cm, 13 * cm]))
s.append(Spacer(1, 6))
s.append(p('Glosario: <b>ciclo 1</b> = lunes a miércoles; <b>ciclo 2</b> = jueves y viernes; <b>PC</b> = product care; '
           '<b>Juanma central</b> = turno CM de mañana, que coincide 3 horas con la tarde.', C))
s.append(PageBreak())

# ---------------- página 2: cómo y reglas
s.append(p('Cómo lo hemos hecho', H))
s.append(p('Hemos ido <b>por partes</b>: primero se cuadró el <b>product care</b> y, una vez fijado, se colocaron las demás tareas alrededor de él.', N))
s += bl([
    '<b>Paso 1: product care.</b> Se repartió para que cada persona lo hiciera unas 10-11 semanas al año (entre 40 y 51 días), '
    'preferentemente quien trabaja la semana completa, nunca dos semanas seguidas y sin pasar mucho tiempo sin repetirlo '
    '(lo ideal, como máximo 5 semanas; en vacaciones se es más flexible). Diego lo revisó a mano y desde ahí el PC es <b>inamovible</b>.',
    '<b>Paso 2: resto de tareas.</b> Con el PC fijo, se calculó con un modelo de optimización el reparto de carga, varios, '
    'encajado, encajado 2 y RFID de todo el año a la vez, y después Diego lo retocó a mano para nivelar.',
    '<b>Paso 3: cuentas y comprobaciones.</b> Mapas, cuentas por turno, repeticiones y coberturas, todo recalculado desde el CALENDARIO.',
])
s.append(p('Reglas', H))
s.append(tabla([[p('<b>Gente ese día (con el del PC)</b>', CHL), p('<b>Tareas</b>', CHL)]] + [[p(a, C), p(b, C)] for a, b in [
    ('2', 'PC + carga'), ('3', 'PC + carga + varios'), ('4', 'PC + carga + varios + encajado'),
    ('5', '+ encajado 2'), ('6 (o 5 + Juanma central)', '+ RFID')]], [6 * cm, 11.2 * cm]))
s.append(Spacer(1, 4))
s += bl([
    '<b>Juanma central</b> coincide 3 horas con la tarde: su tarea (salvo el PC, que sí se comparte) no la puede llevar nadie de la mañana '
    'ni de la tarde ese ciclo. Cuando se va, la tarea que deja la coge el de encajado 2 (o RFID).',
    '<b>Una tarea por persona y ciclo</b> en el ciclo 1. Quien va solo el lunes lleva encajado 2 o RFID; quien va un solo día '
    '(martes o miércoles) no lleva tarea salvo que haga falta.',
    '<b>No repetir</b> la misma tarea en dos ciclos seguidos (tampoco del ciclo 2 al ciclo 1 de la semana siguiente) ni dos veces la misma semana. '
    'El PC corta la cadena, pero no cuenta como encajado.',
    '<b>Regla de las 3 semanas:</b> en 3 semanas trabajadas (6 ciclos) cada uno debería pasar por varios, carga y encajado. '
    'Si hay semanas sin trabajar en medio, el tramo no cuenta.',
    '<b>Reparto igualado</b> en el año (por días) dentro de cada turno y en el total de cada persona.',
])
s.append(p('El ciclo 2 partido (jueves / viernes)', H))
s.append(p('Muchas semanas una persona libra el jueves y otra el viernes. En vez de dar a cada una una tarea distinta para un solo día, '
           '<b>se parte la tarea</b>: «carga jueves» para una y «carga viernes» para la otra (lo mismo con varios o encajado). '
           'Así la tarea queda cubierta los dos días con una persona menos y, además, <b>permite meter más veces la carga (o el varios) '
           'a quien lleva tiempo sin hacerla</b>, cortando los ciclos largos sin ir. En el ciclo 1 no se parte: ahí cada uno lleva una sola tarea.', N))
s.append(PageBreak())

# ---------------- página 3: resultados
s.append(p('Cómo ha quedado (versión 5)', H))
tot = {k: sum(v[i] for v in anual.values()) for i, k in enumerate(['enc', 'enc2', 'carga', 'varios', 'pc', 'rfid'])}
s += bl([
    f'Días-persona con cada tarea en el año: carga: {tot["carga"]} · varios: {tot["varios"]} · PC: {tot["pc"]} · encajado: {tot["enc"]} · '
    f'encajado 2: {tot["enc2"]} · RFID: {tot["rfid"]}.',
    'El mapa de ciclos cuadra al 100 % con el CALENDARIO (todas las tareas, persona por persona).',
    f'Repeticiones dentro del mismo turno: {len(rep)}, todas en días distintos (ciclo 2 partido). Ninguna real y ningún cruce con Juanma.',
    'El encajado es la tarea que más tarda en volver: solo existe cuando hay 4 o más, y en la noche y en semanas cortas hay pocos ciclos así.',
])
fil = [[p(f'<b>{h}</b>', CHL) for h in ['Persona', 'PC', 'Carga', 'Varios', 'Encajado', 'Encaj. 2', 'RFID', 'Total']]]
for n, v in anual.items():
    e, e2, ca, va, pc, rf = v
    fil.append([p(n, C)] + [str(x) for x in (pc, ca, va, e, e2, rf)] + [str(sum(v))])
t = tabla(fil, [3.6 * cm] + [1.85 * cm] * 7)
t.setStyle(TableStyle([('ALIGN', (1, 1), (-1, -1), 'CENTER')]))
s.append(p('Días con cada tarea en el año (pestaña «Anual por persona»)', H)); s.append(t)
s.append(PageBreak())

# ---------------- página 4: coberturas
s.append(p('Coberturas: lo que se hace de verdad', H))
s.append(p('Las cuentas «reales» solo miden la tarea que lleva escrita cada uno. Pero cuando <b>faltan compañeros</b> (libranzas, vacaciones, '
           'días sueltos), las tareas básicas (carga, varios y encajado) tienen que hacerse igual, y alguien las cubre dejando de lado la suya:', N))
s += bl([
    '<b>Encajado</b>: lo absorbe quien lleva el <b>PC</b>; si no está, quien va sin tarea, el de encajado 2 o el de RFID.',
    '<b>Carga y varios</b>: quien va sin tarea, el de <b>encajado 2</b> o el de <b>RFID</b> (el PC solo si no queda nadie).',
    'En la tarde, cuando <b>Juanma central se va</b>, la tarea que deja la cubre la tarde de la misma forma.',
])
s.append(p('Por eso, <b>aunque alguien tenga un porcentaje bajo de una tarea en las cuentas, en la práctica la hace más veces</b>: '
           'la cubre cuando falta gente. La tabla suma las dos cosas.', N))
fil = [[p(f'<b>{h}</b>', CH) for h in ['Persona', 'Encajado<br/>escrito', '+<br/>cubre', '=<br/>real', 'Carga<br/>escrita', '+<br/>cubre', '=<br/>real',
                                      'Varios<br/>escrito', '+<br/>cubre', '=<br/>real', 'Días<br/>cubre']]]
for n, v in anual.items():
    e, e2, ca, va, pc, rf = v
    c = cob[n]
    ce, cc, cv = c[1] + c[5] + c[9] + c[13], c[2] + c[6] + c[10] + c[14], c[3] + c[7] + c[11] + c[15]
    fil.append([p(n, C), e, ce or '', e + ce, ca, cc or '', ca + cc, va, cv or '', va + cv, c[16]])
t = tabla(fil, [3.0 * cm] + [1.7 * cm, 1.2 * cm, 1.2 * cm] * 3 + [1.4 * cm])
st = [('ALIGN', (1, 1), (-1, -1), 'CENTER')]
for col in (3, 6, 9): st += [('BACKGROUND', (col, 1), (col, -1), CLARO), ('FONTNAME', (col, 1), (col, -1), 'Helvetica-Bold')]
t.setStyle(TableStyle(st)); s.append(t)
s.append(Spacer(1, 6))
n_cub = sum(1 for r in det if r[5] and not str(r[5]).startswith('nadie'))
n_sin = sum(1 for r in det if r[5] and str(r[5]).startswith('nadie'))
pc_enc = sum(1 for r in det if r[6] == 'product care' and r[3] == 'encajado')
juan = sum(1 for r in det if r[4] == 'la deja Juanma al irse' and not str(r[5]).startswith('nadie'))
s += bl([
    f'En total hay <b>{n_cub} tareas-día cubiertas</b> por alguien que no las lleva. Lo más habitual es el PC haciendo encajado ({pc_enc} veces).',
    f'{juan} de esas coberturas son en la tarde, por la tarea que deja Juanma al irse.',
    'Los que más cubren son los de la tarde (Michel, Irene, Alfredo y Sofía, en torno al 25 % de sus días) y Armando en la noche (cubre encajado desde el PC).',
    f'Quedan <b>{n_sin} tareas-día sin nadie</b> que las cubra, casi todas encajado en la noche en días con muy poca gente '
    '(viernes sin quien lleva el PC, 1 de enero, 29 de marzo, 17-19 de noviembre…).',
])
s.append(p('Lo que no se puede mejorar', H))
s += bl([
    'Con el PC fijo, cada persona tiene entre 18 y 22 ciclos de PC al año (22-25 % de sus ciclos): casi todos los tramos largos sin '
    'una tarea tienen una semana de PC en medio.',
    'En la noche no hay ciclos con encajado suficientes para que todos lo hagan cada 3 semanas; en la práctica lo cubre el PC (tabla de arriba).',
])

def pie(cv, doc):
    cv.saveState(); cv.setFont('Helvetica', 7.5); cv.setFillColor(colors.HexColor('#777777'))
    cv.drawString(1.6 * cm, 1 * cm, 'Rotación de tareas 2027 · Expedición'); cv.drawRightString(A4[0] - 1.6 * cm, 1 * cm, f'Página {doc.page}')
    cv.restoreState()
doc = SimpleDocTemplate(OUT, pagesize=A4, leftMargin=1.6 * cm, rightMargin=1.6 * cm, topMargin=1.5 * cm, bottomMargin=1.6 * cm,
                        title='Rotación de tareas 2027', author='Expedición')
doc.build(s, onFirstPage=pie, onLaterPages=pie)
print('ok', OUT)
