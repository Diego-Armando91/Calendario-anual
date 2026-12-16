"""Dibuja unas semanas de la rotación de tareas (PNG) para revisarlas.
  python ver_semanas_tareas.py ../data/Calendario_2027_PUNTEAR.xlsx salida.png 2027-01-04 2027-03-01 ..."""
import sys, runpy, io, contextlib, datetime as dt
import matplotlib; matplotlib.use('Agg'); import matplotlib.pyplot as plt
from matplotlib.patches import Rectangle
SRC, OUT = sys.argv[1], sys.argv[2]; LUNES = [dt.date.fromisoformat(x) for x in sys.argv[3:]]
sys.argv = ['x', SRC, '/tmp/claude-0/-home-user-calendario-anual/1533c88d-5ea5-5a26-9626-1013b74ca0e7/scratchpad/_rot.xlsx', '80']
with contextlib.redirect_stdout(io.StringIO()): g = runpy.run_path('rotacion_tareas.py')
asig, SEM, G, trabajo, nice = g['asig'], g['SEM'], g['grupos_semana'], g['trabajo'], g['nice']
COL = {'VARIOS': '#FFE699', 'CARGA': '#9DC3E6', 'ENCAJADO': '#A9D18E', 'PRODUCT CARE': '#F4B183', 'ENCAJADO 2': '#C9E7B8', 'RFID': '#D9C3E9'}
TC = {'MAÑANA': '#FCE4D6', 'TARDE': '#E4DFEC', 'NOCHE': '#DDEBF7'}
n = len(LUNES); cols = 2; rows = (n + 1) // 2
fig, axes = plt.subplots(rows, cols, figsize=(17, 7.2 * rows)); axes = axes.flatten() if n > 1 else [axes]
DIAS = ['L', 'M', 'X', 'J', 'V', 'S', 'D']
for ax, lunes in zip(axes, LUNES):
    w = [i for i, (_, l) in enumerate(SEM) if l == lunes][0]; Gw = G(w)
    ax.set_xlim(0, 12); ax.axis('off'); y = 0
    ax.text(0, y, f'Semana del {lunes.day:02d}/{lunes.month:02d}', fontsize=15, fontweight='bold', va='top'); y += 1.2
    hdr = ['Persona', 'Ciclo 1 (L-X)', 'Ciclo 2 (J-V)'] + [f"{DIAS[k]} {(lunes + dt.timedelta(k)).day}" for k in range(7)]
    xs = [0, 2.2, 4.2] + [6.2 + k * 0.83 for k in range(7)]; ws = [2.2, 2.0, 2.0] + [0.83] * 7
    for x, wd, h in zip(xs, ws, hdr):
        ax.add_patch(Rectangle((x, y), wd, 0.8, facecolor='#1F3864')); ax.text(x + wd / 2, y + 0.4, h, color='white', ha='center', va='center', fontsize=9, fontweight='bold')
    y += 0.8
    for grupo in ('MAÑANA', 'TARDE', 'NOCHE'):
        ax.add_patch(Rectangle((0, y), 12, 0.65, facecolor=TC[grupo])); ax.text(0.1, y + 0.33, grupo, fontsize=10, fontweight='bold', va='center'); y += 0.65
        gente = Gw.get(grupo, {})
        # también los de solo fin de semana (sin tarea)
        finde = [p for p, d in trabajo[w].items() if p not in gente and any(k >= 5 and g['GRUPO'].get(c) == grupo for k, c in d.items())]
        for p in sorted(gente) + sorted(finde):
            t = asig.get((w, grupo, p), [None, None])
            ax.text(0.1, y + 0.4, nice(p), fontsize=9.5, va='center')
            for ci, x in ((0, 2.2), (1, 4.2)):
                if t[ci]:
                    ax.add_patch(Rectangle((x + 0.05, y + 0.07), 1.9, 0.66, facecolor=COL[t[ci]], edgecolor='#888', lw=0.5))
                    ax.text(x + 1.0, y + 0.4, t[ci].capitalize(), ha='center', va='center', fontsize=9)
            for k in range(7):
                c = trabajo[w].get(p, {}).get(k)
                if c and g['GRUPO'].get(c) == grupo:
                    ax.add_patch(Rectangle((xs[3 + k] + 0.05, y + 0.07), 0.73, 0.66, facecolor='#BFBFBF')); ax.text(xs[3 + k] + 0.41, y + 0.4, c, ha='center', va='center', fontsize=8)
            ax.plot([0, 12], [y + 0.8, y + 0.8], color='#DDDDDD', lw=0.5); y += 0.8
    ax.set_ylim(y + 0.3, -0.3)
for ax in axes[n:]: ax.axis('off')
plt.tight_layout(); plt.savefig(OUT, dpi=110, facecolor='white'); print('ok', OUT)
