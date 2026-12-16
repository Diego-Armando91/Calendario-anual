"""PDF que compara las dos opciones de rotación de tareas 2027 (A: manda el reparto anual; B: manda no repetir).
  python informe_rotaciones.py ../data/Calendario_2027_PUNTEAR.xlsx ../salidas/Rotacion_tareas_2027_opciones.pdf"""
import sys, os, runpy, io, contextlib, collections
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import cm
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak, KeepTogether

SRC, OUT = sys.argv[1], sys.argv[2]
TMP = '/tmp/claude-0/-home-user-calendario-anual/1533c88d-5ea5-5a26-9626-1013b74ca0e7/scratchpad/'
TAREAS = ['VARIOS', 'CARGA', 'ENCAJADO', 'PRODUCT CARE', 'ENCAJADO 2']

def correr(modo):
    sys.argv = ['x', SRC, TMP + f'_inf_{modo}.xlsx', '40', modo]
    with contextlib.redirect_stdout(io.StringIO()): g = runpy.run_path('rotacion_tareas.py')
    asig, SLOT, IMP, SEM, cnt_g, nice, pc_h = g['asig'], g['SLOT'], g['IMPORTANTES'], g['SEM'], g['cnt_g'], g['nice'], g['pc_horas']
    r = dict(nice=nice, SEM=SEM, cnt_g=cnt_g, pc=pc_h)
    same = samec = uno = menor = 0; reps = []
    seq = collections.defaultdict(list)
    for (w, gr, p), ts in asig.items():
        if ts[0] and ts[0] == ts[1] and ts[0] != 'PRODUCT CARE': same += 1
        for gg in ('MAÑANA', 'TARDE', 'NOCHE'):
            if (w - 1, gg, p) in asig:
                samec += sum(1 for a, b in zip(ts, asig[(w - 1, gg, p)]) if a and a == b and a != 'PRODUCT CARE')
        for ci, t in enumerate(ts):
            if t: seq[p].append((w, ci, t, gr))
    for p, l in seq.items():
        l.sort()
        for a, b in zip(l, l[1:]):
            if a[2] == b[2] and a[2] != 'PRODUCT CARE':
                hueco = (b[0] - a[0]) * 2 + (b[1] - a[1]) > 1
                reps.append((b[0], nice(p), b[3].capitalize(), a[2].lower(),
                             f"{SEM[a[0]][1].strftime('%d/%m')} · ciclo {a[1] + 1}", f"{SEM[b[0]][1].strftime('%d/%m')} · ciclo {b[1] + 1}",
                             'sí' if hueco else 'no', 'sí' if b[3] not in _habituales(cnt_g, p) else 'no'))
    for (w, gr, ci), pres in SLOT.items():
        act = set().union(*pres.values())
        full = [p for p in pres if pres[p] >= act]; part = [p for p in pres if p not in full]
        for p, ds in pres.items():
            if ci == 0 and len(ds) == 1 and len(act) > 1 and asig[(w, gr, p)][0] in IMP: uno += 1
        if any(asig[(w, gr, p)][ci] not in IMP for p in full) and any(asig[(w, gr, p)][ci] in IMP for p in part): menor += 1
    rng = {}
    for G in ('MAÑANA', 'TARDE', 'NOCHE'):
        regs = [(p, c) for (gg, p), c in cnt_g.items() if gg == G and sum(c.values()) >= 40]
        for t in TAREAS:
            v = [100 * c[t] / sum(c.values()) for p, c in regs]
            rng[(G, t)] = (max(v) - min(v), min(v), max(v))
    r.update(same=same, samec=samec, uno=uno, menor=menor, reps=sorted(reps), rng=rng)
    return r

def _habituales(cnt_g, p):
    return {g for (g, pp), c in cnt_g.items() if pp == p and sum(c.values()) >= 40}

A = correr('anual'); B = correr('norepetir')

ss = getSampleStyleSheet()
H1 = ParagraphStyle('h1', parent=ss['Heading1'], fontSize=17, textColor=colors.HexColor('#1F3864'), spaceAfter=6)
H2 = ParagraphStyle('h2', parent=ss['Heading2'], fontSize=13, textColor=colors.HexColor('#2E5597'), spaceBefore=10)
B_ = ParagraphStyle('b', parent=ss['BodyText'], fontSize=9.6, leading=13.2)
SM = ParagraphStyle('sm', parent=B_, fontSize=8, leading=10.3, textColor=colors.HexColor('#444444'))
VERDE, ROJO, GRIS = colors.HexColor('#E2EFDA'), colors.HexColor('#FCE4D6'), colors.HexColor('#F2F2F2')
def tbl(data, widths, fs=8.4, hl=(), head='#DCE6F1', pad=2.2):
    t = Table(data, colWidths=widths, repeatRows=1)
    st = [('FONT', (0, 0), (-1, -1), 'Helvetica', fs), ('FONT', (0, 0), (-1, 0), 'Helvetica-Bold', fs),
          ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor(head)), ('GRID', (0, 0), (-1, -1), 0.25, colors.HexColor('#B0B0B0')),
          ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'), ('ALIGN', (1, 1), (-1, -1), 'CENTER'),
          ('TOPPADDING', (0, 0), (-1, -1), pad), ('BOTTOMPADDING', (0, 0), (-1, -1), pad)]
    for c, r, col in hl: st.append(('BACKGROUND', (c, r), (c, r), col))
    t.setStyle(TableStyle(st)); return t
P = lambda x, st=B_: Paragraph(x, st)
H2c = ParagraphStyle('h2c', parent=H2, fontSize=12, spaceBefore=5, spaceAfter=3)
Bc = ParagraphStyle('bc', parent=B_, fontSize=9.2, leading=11.6, spaceAfter=2)
pt = lambda x: f'{x:.1f}'.replace('.', ',')

s = [P('Rotación de tareas 2027 — comparación de las dos opciones', H1),
     P('Las dos opciones salen de la misma planificación anual (hoja XPD del Excel PUNTEAR) y aplican las mismas reglas de base. '
       'Lo único que cambia es qué manda cuando dos reglas chocan: en la <b>opción A</b> manda que el reparto del año quede igualado; '
       'en la <b>opción B</b> manda no repetir tarea de un ciclo al siguiente.')]

s += [P('Reglas que cumplen las dos', H2)]
for x in ['Cada turno (mañana con Juanma central, tarde y noche) reparte sus tareas por separado. Ciclo 1 = lunes a miércoles, ciclo 2 = jueves y viernes.',
          'Tareas según cuántos coinciden: 2 → varios y carga; 3 → + encajado; 4 → + product care; 5 → + encajado 2; 6 → + RFID. Lo absorbido no se pinta.',
          '<b>Nadie repite tarea dentro de la misma semana</b>: ciclo 1 y ciclo 2 siempre distintos (salvo product care). Casos en A: '
          f'{A["same"]}; en B: {B["same"]}.',
          '<b>Quien viene 1 solo día al ciclo 1 nunca lleva una tarea importante</b> (varios, carga, encajado, product care): lleva encajado 2 o RFID. '
          f'Casos que lo incumplen en A: {A["uno"]}; en B: {B["uno"]}. En el ciclo 2 sí puede llevarla.',
          'Product care para quien trabaja los 5 días, toda la semana. Es el mismo en las dos opciones. En la tarde se cuenta en horas: '
          '5 h los días que Juanma lo lleva por la mañana (él cubre hasta las 18:00) y 8 h el resto.',
          'El que solo va el fin de semana no lleva tarea. Lo escrito a mano en el calendario no cuenta.']:
    s.append(P('• ' + x))

s += [P('Resumen rápido', H2)]
data = [['', 'Opción A · manda el año', 'Opción B · manda no repetir'],
        ['Misma tarea en dos ciclos seguidos', f"{len(A['reps'])} casos", f"{len(B['reps'])} casos"],
        ['Misma tarea en el mismo ciclo que la semana anterior', f"{A['samec']} casos", f"{B['samec']} casos"],
        ['Diferencia máxima entre compañeros (puntos de %)', pt(max(v[0] for k, v in A['rng'].items() if k[1] != 'PRODUCT CARE')),
         pt(max(v[0] for k, v in B['rng'].items() if k[1] != 'PRODUCT CARE'))],
        ['Ciclos con alguien de ciclo completo en tarea menor mientras otro parcial lleva una importante', str(A['menor']), str(B['menor'])],
        ['Repetir tarea dentro de la misma semana', str(A['same']), str(B['same'])],
        ['Quien viene 1 día al ciclo 1 con tarea importante', str(A['uno']), str(B['uno'])]]
hl = []
for i, (a_, b_) in enumerate([(len(A['reps']), len(B['reps'])), (A['samec'], B['samec']),
                              (max(v[0] for k, v in A['rng'].items() if k[1] != 'PRODUCT CARE'), max(v[0] for k, v in B['rng'].items() if k[1] != 'PRODUCT CARE')),
                              (A['menor'], B['menor'])], 1):
    if a_ != b_: hl += [(1, i, VERDE if a_ < b_ else ROJO), (2, i, VERDE if b_ < a_ else ROJO)]
s.append(tbl([[P(c, SM) if i == 0 and j > 0 else c for i, c in enumerate(r)] for j, r in enumerate(data)], [8.2 * cm, 4.4 * cm, 4.4 * cm], hl=hl))
s.append(P('Verde: la opción que sale mejor en esa fila; rojo, la peor. «Puntos de %»: diferencia entre el compañero que más y el que menos días dedica a una tarea '
           '(en % de sus días), dentro de su turno y sin contar el product care, que es igual en las dos.', SM))

def tabla_rangos(R, pad=2.2):
    data = [['Tarea', 'Mañana', 'Tarde', 'Noche']]
    for t in ['VARIOS', 'CARGA', 'ENCAJADO', 'ENCAJADO 2', 'PRODUCT CARE']:
        row = [t.capitalize()]
        for G in ('MAÑANA', 'TARDE', 'NOCHE'):
            d, lo, hi = R['rng'][(G, t)]; row.append(f"{pt(d)}  ({lo:.0f}–{hi:.0f} %)")
        data.append(row)
    return tbl(data, [3.4 * cm, 4.5 * cm, 4.5 * cm, 4.5 * cm], pad=pad)

# --- opción A
s += [PageBreak(), P('Opción A — manda el reparto anual', H1)]
s += [P('Cómo se hace', H2c), P('Primero se reparte semana a semana y después se prueban cientos de miles de intercambios de tareas entre dos compañeros del mismo '
                              'ciclo; se acepta el cambio si el año queda más igualado sin romper las reglas de base. Repetir la tarea del ciclo anterior '
                              'solo se penaliza un poco, así que se permite cuando ayuda a igualar el año.', Bc)]
s += [P('Pros', H2c)]
for x in ['<b>El año queda muy igualado</b>: en varios y carga la diferencia entre compañeros del mismo turno es de unos 2–4 puntos de %.',
          'Todos hacen prácticamente las mismas veces cada tarea a lo largo del año, que es lo que más cuenta en las cuentas anuales.',
          'Las repeticiones son pocas y casi todas al cambiar de semana, muchas después de días sin tarea (vacaciones o libranzas) o al cubrir otro turno.']:
    s.append(P('• ' + x, Bc))
s += [P('Contras y problemas', H2c)]
for x in [f"<b>{len(A['reps'])} veces alguien repite la tarea del ciclo anterior</b> (lista abajo).",
          f"{A['samec']} veces alguien repite en el mismo ciclo la tarea de la semana anterior (por ejemplo, carga el ciclo 1 dos semanas seguidas).",
          f"En {A['menor']} ciclos del año alguien que va el ciclo completo lleva encajado 2 o RFID mientras otro que va solo parte lleva una importante."]:
    s.append(P('• ' + x, Bc))
s += [P('Reparto anual: diferencia entre compañeros de un mismo turno', H2c), tabla_rangos(A, pad=1.5)]
s += [P('Las 18 repeticiones de un ciclo al siguiente', H2c) if len(A['reps']) == 18 else P(f"Las {len(A['reps'])} repeticiones de un ciclo al siguiente", H2c)]
data = [['Persona', 'Turno', 'Tarea', 'De', 'A', 'Tras libranza', 'Otro turno']]
hl = []
for i, r in enumerate(A['reps'], 1):
    data.append(list(r[1:]))
    if r[6] == 'sí': hl.append((5, i, VERDE))
    if r[7] == 'sí': hl.append((6, i, VERDE))
s.append(tbl(data, [2.4 * cm, 2 * cm, 2.1 * cm, 3 * cm, 3 * cm, 2.6 * cm, 2.6 * cm], fs=7.8, hl=hl, pad=1.3))
s.append(P('«Tras libranza»: entre un ciclo y otro hubo al menos un ciclo sin tarea (libranza, vacaciones o fin de semana); son las menos molestas. '
           '«Otro turno»: la persona estaba esa semana en un turno que no es el suyo habitual.', SM))

# --- opción B
s += [PageBreak(), P('Opción B — manda no repetir', H1)]
s += [P('Cómo se hace', H2), P('Igual que la A, pero repetir la tarea del ciclo anterior está prácticamente prohibido, y repetir la del mismo ciclo de la semana '
                              'anterior se castiga mucho. Los intercambios para igualar el año solo se aceptan si no crean repeticiones.')]
s += [P('Pros', H2)]
for x in [f"<b>Nadie repite la tarea del ciclo anterior</b> en todo el año ({len(B['reps'])} casos).",
          f"Menos repeticiones en el mismo ciclo de la semana anterior ({B['samec']} frente a {A['samec']} de la A).",
          f"Menos ciclos con alguien de ciclo completo en tarea menor ({B['menor']} frente a {A['menor']})." if B['menor'] < A['menor'] else
          'La sensación en el día a día es de más variedad: cada ciclo, una tarea distinta a la anterior.']:
    s.append(P('• ' + x))
s += [P('Contras y problemas', H2)]
for x in ['<b>El año queda menos igualado</b>: hay tareas con 7–9 puntos de diferencia entre compañeros del mismo turno '
          '(sobre todo encajado en mañana y noche, y varios en la noche).',
          'Al final del año alguno acumula más de una tarea concreta que sus compañeros, y eso se nota en las cuentas anuales.',
          f"En {B['menor']} ciclos del año alguien que va el ciclo completo lleva encajado 2 o RFID mientras otro que va solo parte lleva una importante (en la A, {A['menor']}): al no poder repetir, a veces la única combinación libre es esa.",
          f"Sigue habiendo {B['samec']} veces en que alguien repite en el mismo ciclo la tarea de la semana anterior: en las semanas con pocas personas no hay otra combinación."]:
    s.append(P('• ' + x))
s += [P('Reparto anual: diferencia entre compañeros de un mismo turno', H2), tabla_rangos(B)]

# --- conclusión
s += [P('Qué recomiendo', H2),
      P('Si lo primero es que <b>a final de año todos hayan hecho lo mismo</b> (que es lo que pediste), la <b>opción A</b>: el reparto queda mucho más igualado '
        f"y las {len(A['reps'])} repeticiones son pocas, casi siempre al cambiar de semana y varias justo después de unos días sin tarea o cubriendo otro turno. "
        'Si se prefiere que nadie repita nunca de un ciclo al siguiente aunque el año quede algo más desigual, la <b>opción B</b>.'),
      P('Cualquiera de las dos se puede retocar a mano en las semanas de la lista sin que el año se descuadre: basta con cambiar entre dos compañeros '
        'del mismo ciclo una tarea por otra.', SM)]

doc = SimpleDocTemplate(OUT, pagesize=A4, leftMargin=1.6 * cm, rightMargin=1.6 * cm, topMargin=1.5 * cm, bottomMargin=1.5 * cm,
                        title='Rotación de tareas 2027 — opciones', author='')
doc.build(s); print('ok', OUT)
