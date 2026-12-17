"""Informe PDF de la rotación por pasos con la fórmula de Diego (con 3: varios, carga y product care).
  python informe_formula_pc.py ANUAL.xlsx CON_FINDE.xlsx salida.pdf
Mide los dos Excel tal como están, sobre lo que se ve en CALENDARIO."""
import sys, collections
SRC_A, SRC_F, OUT = sys.argv[1:4]
from comparar_excels_tareas import base_calendario, leer_tareas, evaluar, ciclo_txt, MESES
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import cm
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle, KeepTogether

g = base_calendario('../data/Calendario_2027_tareas_A_finde.xlsx')
SEM, nice, CICLOS = g['SEM'], g['nice'], g['CICLOS']
IMP = g['IMPORTANTES']
GR = ('MAÑANA', 'TARDE', 'NOCHE')
ORDEN = ['JUANMA', 'CHEMA', 'ESTHER', 'BEA', 'DIEGO ARMANDO', 'DAVID P', 'DENIA', 'LORENA',
         'MICHEL', 'ALFREDO', 'IRENE', 'SOFIA', 'ARMANDO', 'RUBEN S', 'JUANMA V']
DIAS = ['lun', 'mar', 'mié', 'jue', 'vie']


def fecha(w, ci):
    d0, d1 = CICLOS[ci][0], CICLOS[ci][-1]
    import datetime as dt
    a = SEM[w][1] + dt.timedelta(days=d0); b = SEM[w][1] + dt.timedelta(days=d1)
    return (f'{DIAS[d0]} {a.day} a {DIAS[d1]} {b.day} {MESES[b.month - 1]}' if a.month == b.month
            else f'{DIAS[d0]} {a.day} {MESES[a.month - 1]} a {DIAS[d1]} {b.day} {MESES[b.month - 1]}')


def analizar(src, finde):
    a = leer_tareas(src, g, finde); r = evaluar(a, g, finde)
    t_ = lambda w, G, p, ci: (a.get((w, G, p)) or [None] * 3)[ci]
    # product care por persona y semanas partidas
    pc = collections.Counter({nice(p): 0 for p in ORDEN}); reparto = collections.defaultdict(collections.Counter)
    for (G, p), c in r['cnt'].items():
        pc[nice(p)] += c['PRODUCT CARE']; reparto[nice(p)].update(c)
    sem_pc, partidas = 0, []
    huecos = []
    for w in range(len(SEM)):
        for G, ge in g['grupos_semana'](w).items():
            for p in ge:
                ts = [t_(w, G, p, c) for c in (0, 1)]
                if 'PRODUCT CARE' not in ts: continue
                sem_pc += 1
                for ci, d in enumerate(CICLOS):
                    if ge[p] & set(d) and ts[ci] != 'PRODUCT CARE':
                        pr = {q: ds & set(d) for q, ds in ge.items() if ds & set(d)}
                        n = max(sum(1 for q in pr if dd in pr[q]) for dd in d)
                        motivo = ('se queda en blanco: es uno de los huecos del punto 5' if not ts[ci] else
                                  f'ese ciclo solo coinciden {n}: varios y carga, sin product care' if n <= 2 else
                                  'ese ciclo no va entero' if not ge[p] >= set(d) & set().union(*pr.values()) else
                                  'para no dejar una tarea sin hacer')
                        partidas.append((w, ci, G, nice(p), (ts[ci] or 'en blanco').lower(), motivo))
            # huecos: alguien visible en blanco y una tarea importante sin hacer
            for ci, d in enumerate(CICLOS):
                pr = {q: ds & set(d) for q, ds in ge.items() if ds & set(d)}
                if len(pr) < 2: continue
                act = set().union(*pr.values())
                pr = {q: ds for q, ds in pr.items() if not (finde and g['descolgado'](w, q, ds, act))}
                if len(pr) < 2: continue
                n = max(sum(1 for q in pr if dd in pr[q]) for dd in d)
                lst = g['tareas_para'](n, len(pr))
                hechas = {t_(w, G, q, ci) for q in pr}
                uno = {q: (ci == 0 or finde) and len(pr[q]) == 1 and len(act) > 1 for q in pr}
                imp = [t for t in lst if t in IMP]
                if 'PRODUCT CARE' in imp and 'PRODUCT CARE' in hechas: imp.remove('PRODUCT CARE'); imp.insert(0, 'PRODUCT CARE')
                imp = imp[:sum(1 for q in pr if not uno[q])]   # las que caben con quien va el ciclo entero
                falta = [t for t in imp if t in ('VARIOS', 'CARGA', 'ENCAJADO') and t not in hechas]
                blancos = [q for q in pr if not t_(w, G, q, ci)]
                if not falta or not blancos: continue
                def semana(q): return {t_(w, gg, q, c) for gg in GR for c in range(3)} - {None}
                se = any(not (uno[q] and u in IMP) and u not in semana(q) for u in falta for q in blancos)
                q = blancos[0]
                razon = ('va un solo día y la tarea que falta es importante' if uno[q] else
                         f'ya hizo {"/".join(x.lower() for x in falta if x in semana(q))} esa semana'
                         if any(x in semana(q) for x in falta) else
                         'la hizo en su ciclo anterior y ningún cambio con los compañeros lo evita')
                huecos.append((w, ci, G, ', '.join(nice(x) for x in blancos), ', '.join(x.lower() for x in falta),
                               'sí' if se else 'no', razon))
    tot_st, sin_pc = 0, []
    for w in range(len(SEM)):
        for G, ge in g['grupos_semana'](w).items():
            mx = max((sum(1 for q in ge if dd in (ge[q] & set(d))) for d in CICLOS for dd in d), default=0)
            if mx < 2: continue
            tot_st += 1
            if not any('PRODUCT CARE' in (a.get((w, G, q)) or [None] * 3)[:2] for q in ge):
                sin_pc.append((w, G, [nice(q) for q in g['candidatos_pc'](ge)]))
    return dict(r=r, pc=pc, reparto=reparto, sem_pc=sem_pc, partidas=partidas, huecos=huecos, tot_st=tot_st, sin_pc=sin_pc)


A = analizar(SRC_A, False); F = analizar(SRC_F, True)

ss = getSampleStyleSheet()
H1 = ParagraphStyle('h1', parent=ss['Heading1'], fontSize=15, textColor=colors.HexColor('#1F3864'), spaceAfter=4)
H2 = ParagraphStyle('h2', parent=ss['Heading2'], fontSize=11.5, textColor=colors.HexColor('#2E5597'), spaceBefore=8, spaceAfter=3)
BD = ParagraphStyle('b', parent=ss['BodyText'], fontSize=8.8, leading=11.2, spaceAfter=3)
SM = ParagraphStyle('sm', parent=BD, fontSize=7.4, leading=9.2, textColor=colors.HexColor('#333333'))
TC = ParagraphStyle('tc', parent=BD, fontSize=7, leading=8.4, spaceAfter=0)
VERDE, ROJO = colors.HexColor('#E2EFDA'), colors.HexColor('#FCE4D6')
P = lambda x, st=BD: Paragraph(x, st)


def tbl(data, widths, hl=(), fs=7.6, pad=1.4, left=1):
    t = Table(data, colWidths=widths, repeatRows=1)
    st = [('FONT', (0, 0), (-1, -1), 'Helvetica', fs), ('FONT', (0, 0), (-1, 0), 'Helvetica-Bold', fs),
          ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#DCE6F1')), ('GRID', (0, 0), (-1, -1), 0.25, colors.HexColor('#B0B0B0')),
          ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'), ('ALIGN', (left, 1), (-1, -1), 'CENTER'),
          ('TOPPADDING', (0, 0), (-1, -1), pad), ('BOTTOMPADDING', (0, 0), (-1, -1), pad)]
    for c, r_, col in hl: st.append(('BACKGROUND', (c, r_), (c, r_), col))
    t.setStyle(TableStyle(st)); return t


s = [P('Rotación de tareas 2027 — fórmula nueva del product care', H1)]
s.append(P('Rotación hecha <b>por pasos</b> sobre lo que se ve en la hoja CALENDARIO, en las dos versiones: '
           '<b>anual</b> (sin tareas de finde) y <b>con finde</b> (con la tarea del sábado y domingo en la columna K).'))

s.append(P('1. Cómo está hecha', H2))
s.append(P('<b>Fórmula de tareas según cuántos coinciden en el ciclo:</b> 2 → varios y carga · 3 → varios, carga y product care · '
           '4 → + encajado · 5 → + encajado 2 · 6 (Juanma 3 h con la tarde) → + RFID.'))
s.append(P('<b>Product care:</b> lo lleva quien trabaja los 5 días; si no hay nadie, alguien de 4 días con al menos 2 en cada ciclo. '
           'Nunca dos semanas seguidas, ni cambiando de turno. Quien lo lleva lo mantiene toda la semana. Se reparte entre las 15 personas, '
           'da igual el turno, con 5 días de diferencia como mucho.'))
s.append(P('<b>Pasos:</b> 1) product care de todos y rueda de Juanma y Chema; 2) rueda de la noche fija (Armando, Rubén S, Juanma V); '
           '3) rueda de la tarde fija (Michel, Alfredo, Irene, Sofía); 4) Bea y Denia, con una rueda que las sigue de mañana a tarde '
           '(se colocan antes que los fijos para que no se queden sin tarea); 5) Esther y David, Lorena y Diego, por parejas, '
           'y las semanas en que un fijo cambia de turno.'))
s.append(P('<b>Reglas de la rueda:</b> orden varios → carga → encajado; no se repite la tarea del ciclo anterior (el product care corta la cadena, '
           'y la tarea del finde no cuenta); no se repite tarea dentro de la misma semana; quien va un solo día al ciclo no lleva tarea importante '
           '(en la anual solo en el ciclo 1; con finde en los dos) y, si no cabe otra, se queda en blanco antes que repetir.'))

s.append(P('2. Resumen', H2))
rA, rF = A['r'], F['r']
filas = [
    ('Repite la tarea de su ciclo anterior', len(rA['reps']), len(rF['reps'])),
    ('Repite tarea dentro de la misma semana', rA['same'], rF['same']),
    ('Va 1 día al ciclo y lleva tarea importante', rA['uno'], rF['uno']),
    ('Tarea a alguien que no se ve en el calendario', len(rA['sin_ver']), len(rF['sin_ver'])),
    ('Product care dos semanas seguidas', len(rA['pc_seg']), len(rF['pc_seg'])),
    ('Semanas-turno con product care (1 persona por turno y semana)', f"{A['tot_st'] - len(A['sin_pc'])} de {A['tot_st']}",
     f"{F['tot_st'] - len(F['sin_pc'])} de {F['tot_st']}"),
    ('Semanas con el product care partido', len(A['partidas']), len(F['partidas'])),
    ('Product care: días de quien menos / quien más', f"{min(A['pc'].values())} / {max(A['pc'].values())}",
     f"{min(F['pc'].values())} / {max(F['pc'].values())}"),
    ('Product care: diferencia entre quien más y quien menos', max(A['pc'].values()) - min(A['pc'].values()),
     max(F['pc'].values()) - min(F['pc'].values())),
    ('Ciclos con alguien en blanco y una tarea sin hacer', len(A['huecos']), len(F['huecos'])),
    ('   … de ellos, se podrían tapar repitiendo', sum(h[5] == 'sí' for h in A['huecos']), sum(h[5] == 'sí' for h in F['huecos'])),
    ('Tareas de fin de semana', rA['finde'], rF['finde']),
]
s.append(tbl([['', 'Anual', 'Con finde']] + [[P(a, TC), str(b), str(c)] for a, b, c in filas], [10 * cm, 3.2 * cm, 3.2 * cm]))

def sinpc_txt(X):
    return '; '.join(f"semana del {SEM[w][1].day} {MESES[SEM[w][1].month - 1]} en {G.lower()} (solo podía {', '.join(c)}, que lo hace la semana de al lado)"
                     for w, G, c in X['sin_pc'])
s.append(P(f"<b>Cobertura:</b> cada semana hay una sola persona con product care en cada turno. Lo tienen todas las semanas salvo "
           f"{len(A['sin_pc'])}: {sinpc_txt(A)}. Cubrirlas obligaría a hacer dos semanas seguidas. En las semanas con festivo o cierre "
           "lo lleva quien trabaja todos los días que se abren.", BD))
s.append(P('<b>Antes y ahora</b> (fórmula anterior: con 3 se hacía encajado y el product care quedaba absorbido):', BD))
s.append(tbl([['', 'Anual antes', 'Anual ahora', 'Con finde antes', 'Con finde ahora'],
              ['Semanas con el product care partido', '44', str(len(A['partidas'])), '60', str(len(F['partidas']))],
              ['Días de product care por persona', '31–34', f"{min(A['pc'].values())}–{max(A['pc'].values())}",
               '29–32', f"{min(F['pc'].values())}–{max(F['pc'].values())}"],
              ['Semanas-turno sin product care', '7', str(len(A['sin_pc'])), '7', str(len(F['sin_pc']))],
              ['Ciclos con una tarea sin hacer', '7', str(len(A['huecos'])), '28', str(len(F['huecos']))],
              ['Repeticiones', '0', str(len(rA['reps'])), '0', str(len(rF['reps']))]],
             [6.2 * cm, 2.6 * cm, 2.6 * cm, 2.6 * cm, 2.6 * cm], hl=[(2, 1, VERDE), (4, 1, VERDE), (2, 3, VERDE), (4, 3, VERDE), (2, 4, ROJO)] + ([(4, 4, ROJO)] if len(F['huecos']) > 28 else [])))
s.append(P('Verde: mejora; rojo: empeora. Hay más semanas con product care, así que cada persona hace unos 12 días más al año y baja el encajado.', SM))

s.append(P('3. Reparto del año por persona (todos sus turnos juntos)', H2))
s.append(P('Porcentaje de sus días con cada tarea. Cada celda: <b>anual / con finde</b> (en la de finde cuentan también sábados y domingos).', SM))
cols = [('Varios', ['VARIOS']), ('Carga', ['CARGA']), ('Encajado', ['ENCAJADO']), ('Enc. 2 / RFID', ['ENCAJADO 2', 'RFID']),
        ('Product care', ['PRODUCT CARE'])]
data = [['Persona', 'Días'] + [c for c, _ in cols] + ['PC (días)']]
for p in ORDEN:
    n = nice(p); ca, cf = A['reparto'][n], F['reparto'][n]
    ta, tf = sum(ca.values()), sum(cf.values())
    fila = [n, f'{ta} / {tf}']
    for _, ks in cols:
        fila.append(f"{100 * sum(ca[k] for k in ks) / max(ta, 1):.0f} / {100 * sum(cf[k] for k in ks) / max(tf, 1):.0f}")
    fila.append(f"{A['pc'][n]} / {F['pc'][n]}")
    data.append(fila)
s.append(tbl(data, [2.8 * cm, 2.0 * cm] + [2.1 * cm] * 5 + [2.0 * cm], fs=7.2, pad=1.1))


def lista_partidas(X, titulo):
    out = [P(titulo, BD)]
    data = [['Semana (ciclo)', 'Turno', 'Persona', 'Hace', 'Por qué']]
    for w, ci, G, n, t, m in sorted(X['partidas']):
        data.append([fecha(w, ci), G.capitalize(), n, t, P(m, TC)])
    out.append(tbl(data, [4.2 * cm, 1.7 * cm, 2.2 * cm, 1.9 * cm, 7.4 * cm], fs=7, pad=1, left=1))
    return out


s.append(P('4. Semanas en que el product care se parte', H2))
s.append(P('Quien lleva el product care hace otra tarea en uno de los dos ciclos de la semana. Casi siempre es porque ese jueves y viernes '
           'solo coinciden 2 personas y, según la fórmula, toca varios y carga.', SM))
s += lista_partidas(A, f"<b>Anual ({len(A['partidas'])})</b>")
s += lista_partidas(F, f"<b>Con finde ({len(F['partidas'])})</b>")


def lista_huecos(X, titulo):
    out = [P(titulo, BD)]
    data = [['Semana (ciclo)', 'Turno', 'En blanco', 'Falta', '¿Repitiendo?', 'Por qué']]
    for w, ci, G, b, f, se, razon in sorted(X['huecos']):
        data.append([fecha(w, ci), G.capitalize(), P(b, TC), f, se, P(razon, TC)])
    hl = [(4, i, VERDE if row[4] == 'sí' else ROJO) for i, row in enumerate(data[1:], 1)]
    out.append(tbl(data, [4.0 * cm, 1.6 * cm, 2.4 * cm, 1.8 * cm, 1.8 * cm, 5.8 * cm], hl=hl, fs=7, pad=1))
    return out


s.append(P('5. Ciclos con alguien en blanco y una tarea sin hacer', H2))
s.append(P('Como nadie repite, en algunos ciclos la tarea que falta no la puede coger nadie sin repetir. «¿Repitiendo?»: sí = se taparía '
           'dándosela a esa persona aunque repita la de su ciclo anterior (nunca dentro de la misma semana); no = ni así, porque va un día '
           'y la tarea es importante o porque ya la hizo esa semana. Ese día la tarea la cubre el equipo.', SM))
s += lista_huecos(A, f"<b>Anual ({len(A['huecos'])})</b>")
s += lista_huecos(F, f"<b>Con finde ({len(F['huecos'])})</b>")

s.append(P('6. Conclusión', H2))
nsa = sum(h[5] == 'sí' for h in A['huecos']); nsf = sum(h[5] == 'sí' for h in F['huecos'])
s.append(P(f"<b>Mejora:</b> hay product care en {A['tot_st'] - len(A['sin_pc'])} de las {A['tot_st']} semanas-turno (antes faltaban 7); el product care deja de partirse (de 44 a {len(A['partidas'])} semanas en la anual y de 60 a {len(F['partidas'])} con finde), "
           f"sigue igualado entre las 15 personas ({max(A['pc'].values()) - min(A['pc'].values())} y {max(F['pc'].values()) - min(F['pc'].values())} "
           "días de diferencia) y nadie repite tarea en todo el año."))
s.append(P(f"<b>Empeora:</b> cada persona hace más product care (unos 12 días más al año) y menos encajado; en la anual hay "
           f"{len(A['huecos'])} ciclos con una tarea sin hacer (antes 7); con finde se quedan en {len(F['huecos'])} (antes 28)."))
s.append(P(f"<b>Pendiente de decidir:</b> si los huecos que se pueden tapar repitiendo ({nsa} en la anual, {nsf} con finde) se rellenan "
           "o se dejan en blanco, y con qué versión nos quedamos: anual o con finde."))

doc = SimpleDocTemplate(OUT, pagesize=A4, leftMargin=1.5 * cm, rightMargin=1.5 * cm, topMargin=1.3 * cm, bottomMargin=1.3 * cm,
                        title='Rotación de tareas 2027 — fórmula nueva del product care')
doc.build(s)
print('ok', OUT, 'partidas', len(A['partidas']), len(F['partidas']), 'huecos', len(A['huecos']), len(F['huecos']))
