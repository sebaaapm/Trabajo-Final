# Ejecutar en la carpeta que contiene el Excel correspondiente.
# Dependencias: pip install openpyxl matplotlib
# El código exporta el gráfico en PNG y SVG, y la tabla 02_enlaces_bancada_mocion.xlsx.
#
# Mapa de actores bipartito: bancada -> moción que firmó -> votación del 17/02 (H18).
# Entrada: hojas «Matriz firmas», «Siete mociones» y «Suscripciones» de 02_excel_mapa_de_actores.xlsx.
# Nodos, enlaces y grosores se calculan a partir de la matriz; el script no transcribe firmas.
# Antes de dibujar, comprueba que la matriz cuadre con la agenda y con la hoja «Suscripciones».
from pathlib import Path
import math
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.patches import Circle, FancyBboxPatch, PathPatch, Polygon
from matplotlib.path import Path as MPath
from matplotlib.lines import Line2D
from openpyxl import load_workbook

out = Path(__file__).resolve().parent
wb = load_workbook(out / '02_excel_mapa_de_actores.xlsx', read_only=True, data_only=True)

# --- Matriz de firmas: una fila por congresista, una columna por moción (1 = figura como proponente)
records = wb['Matriz firmas'].values
headers = next(records)
idx = [i for i, h in enumerate(headers) if str(h).replace('.0', '').isdigit()]
mociones = [str(headers[i]).replace('.0', '') for i in idx]
firmas = {}          # (bancada, moción) -> número de firmantes
miembros = {}        # bancada -> congresistas
for r in records:
    if not r[0]:
        continue
    nombre, bancada = r[1], r[2]
    miembros.setdefault(bancada, []).append(nombre)
    for i, m in zip(idx, mociones):
        v = int(r[i] or 0)
        if v not in (0, 1):
            raise ValueError(f'Firma no binaria: {nombre}, {m}')
        if v:
            firmas[(bancada, m)] = firmas.get((bancada, m), 0) + 1

# --- Datos de cada moción: fecha, autor y número de firmantes según la agenda
info = {}
rec = wb['Siete mociones'].values
h = next(rec)
for r in rec:
    if not r[0]:
        continue
    d = dict(zip(h, r))
    m = str(d['Moción']).replace('.0', '')
    info[m] = dict(fecha=d['Fecha de presentación'], autor=d['Autor según sustentación'],
                   n=int(d['Firmantes según agenda del 17/02']))
# --- Suscripciones: una fila por firma, con la página del registro y la fuente
sus = {}
rec = wb['Suscripciones'].values
h = next(rec)
for r in rec:
    if not r[0]:
        continue
    d = dict(zip(h, r))
    clave = (d['Bancada'], str(d['Moción']).replace('.0', ''))
    e = sus.setdefault(clave, {'nombres': [], 'paginas': set(), 'fuente': d['Fuente']})
    e['nombres'].append(d['Congresista'])
    if d['Página actas'] is not None:
        e['paginas'].add(int(float(d['Página actas'])))
wb.close()

# Control: la matriz debe reproducir el número de firmantes que registra la agenda.
for m in mociones:
    suma = sum(c for (g, mm), c in firmas.items() if mm == m)
    assert suma == info[m]['n'], f'La moción {m} suma {suma} en la matriz y {info[m]["n"]} en la agenda'

etiquetas = {'BDP': 'Bloque Democrático Popular', 'JP–VP–BM': 'JP–Voces del Pueblo–Bloque Magisterial',
             'PL': 'Perú Libre', 'AP': 'Acción Popular', 'AvP': 'Avanza País', 'BS': 'Bancada Socialista',
             'NA': 'No agrupados', 'PP': 'Podemos Perú', 'RP': 'Renovación Popular', 'HD': 'Honor y Democracia'}
presencia = {g: {m for (gg, m) in firmas if gg == g} for g in miembros}
en_todas = [g for g in miembros if len(presencia[g]) == len(mociones) and g != 'NA']
# Orden: primero quienes estuvieron en más mociones; los no agrupados al final de su grupo
orden = sorted(miembros, key=lambda g: (-len(presencia[g]), g == 'NA', -len(miembros[g]), etiquetas[g]))

# --- Geometría (coordenadas del eje)
ink, muted, azul, gris, verde, verde_osc = '#152e42', '#54697a', '#287aa6', '#74828e', '#127a80', '#235E46'
fig = plt.figure(figsize=(14, 9.6), facecolor='white')
plt.rcParams['svg.fonttype'] = 'none'
plt.rcParams['font.family'] = 'DejaVu Sans'
ax = fig.add_axes([0.02, 0.215, 0.96, 0.60])
ax.set_xlim(0, 14)
ax.set_ylim(0, 10)
ax.axis('off')

xg, xm, xc = 3.95, 7.75, 12.05          # columnas: bancadas, mociones, decisión
bw, bh = 3.10, 0.92                      # caja de moción
ytop, ybot = 9.35, 0.65
yg = {g: ytop - k * (ytop - ybot) / (len(orden) - 1) for k, g in enumerate(orden)}
ym = {m: 9.05 - k * (9.05 - 0.95) / (len(mociones) - 1) for k, m in enumerate(mociones)}
pulg_x = (0.96 * 14) / 14                 # pulgadas por unidad del eje x
radio_pt = {g: 7.2 * math.sqrt(len(miembros[g])) for g in miembros}          # radio en puntos (área ∝ firmantes)
radio = {g: radio_pt[g] / 72 / pulg_x for g in miembros}                     # radio en unidades x

def curva(x0, y0, x1, y1, lw, color, alpha, z=1):
    dx = (x1 - x0) * 0.48
    p = MPath([(x0, y0), (x0 + dx, y0), (x1 - dx, y1), (x1, y1)],
              [MPath.MOVETO, MPath.CURVE4, MPath.CURVE4, MPath.CURVE4])
    ax.add_patch(PathPatch(p, facecolor='none', edgecolor=color, lw=lw, alpha=alpha, zorder=z, capstyle='round'))

def punta(x, y, color, s=0.13):
    ax.add_patch(Polygon([(x, y), (x - s * 1.3, y + s * 0.7), (x - s * 1.3, y - s * 0.7)],
                         closed=True, facecolor=color, edgecolor='none', zorder=6))

# Enlaces bancada -> moción (grosor = número de firmantes de esa bancada en la moción)
for (g, m), c in sorted(firmas.items(), key=lambda kv: kv[1]):
    if g in en_todas:
        col, a = verde, .80
    elif g == 'NA':
        col, a = gris, .55
    else:
        col, a = '#516f85', .38
    curva(xg + radio[g], yg[g], xm - bw / 2 - 0.16, ym[m], 0.55 + 0.72 * c, col, a)

# Nodos de bancada
for g in orden:
    n = len(miembros[g])
    col = gris if g == 'NA' else azul
    ax.scatter([xg], [yg[g]], s=(2 * radio_pt[g]) ** 2, color=col, edgecolors='white', linewidths=1.6, zorder=5)
    ax.text(xg, yg[g], str(n), ha='center', va='center', color='white', fontweight='bold',
            fontsize=11 if n >= 3 else 9, zorder=6)
    ax.text(xg - radio[g] - 0.14, yg[g] + 0.09, etiquetas[g], ha='right', va='center', fontsize=10.6,
            color=ink, fontweight='bold' if g in en_todas else 'normal')
    ax.text(xg - radio[g] - 0.14, yg[g] - 0.21, f'{len(presencia[g])} de {len(mociones)} mociones',
            ha='right', va='center', fontsize=8.8, color=verde if g in en_todas else muted)

# Cajas de moción
for m in mociones:
    x0, y0 = xm - bw / 2, ym[m] - bh / 2
    ax.add_patch(FancyBboxPatch((x0, y0), bw, bh, boxstyle='round,pad=0.02,rounding_size=0.08',
                                facecolor='white', edgecolor='#9fb0bd', lw=1.1, zorder=7))
    punta(x0 - 0.02, ym[m], '#516f85')
    ax.text(xm, ym[m] + 0.17, f'{m} · {info[m]["fecha"]}', ha='center', va='center', fontsize=10.6,
            fontweight='bold', color=ink, zorder=8)
    ax.text(xm, ym[m] - 0.19, f'{info[m]["autor"]} · {info[m]["n"]} firmantes', ha='center', va='center',
            fontsize=9.0, color=muted, zorder=8)

# Decisión: las siete mociones se votaron acumuladas el 17/02 (H18)
ch, cw = 2.7, 2.75
ax.add_patch(FancyBboxPatch((xc - cw / 2, 5.0 - ch / 2), cw, ch, boxstyle='round,pad=0.03,rounding_size=0.12',
                            facecolor='#E4EEE9', edgecolor=verde_osc, lw=1.6, zorder=7))
llegadas = {m: 5.0 + ch * 0.36 - k * (ch * 0.72) / (len(mociones) - 1) for k, m in enumerate(mociones)}
for m in mociones:
    curva(xm + bw / 2 + 0.03, ym[m], xc - cw / 2 - 0.15, llegadas[m], 1.5, verde_osc, .75, z=2)
    punta(xc - cw / 2 - 0.02, llegadas[m], verde_osc, s=0.11)
ax.text(xc, 5.0 + 0.85, 'H18 · 17 feb.', ha='center', va='center', fontsize=11, fontweight='bold', color=verde_osc, zorder=8)
ax.text(xc, 5.0 + 0.40, 'Censura aprobada', ha='center', va='center', fontsize=13, fontweight='bold', color=ink, zorder=8)
ax.text(xc, 5.0 - 0.10, '75 a favor · 24 en contra', ha='center', va='center', fontsize=10.2, color=ink, zorder=8)
ax.text(xc, 5.0 - 0.45, '3 abstenciones', ha='center', va='center', fontsize=10.2, color=ink, zorder=8)
ax.text(xc, 5.0 - 0.88, 'mociones acumuladas y\nvotadas en conjunto', ha='center', va='center', fontsize=8.8,
        color=muted, zorder=8, linespacing=1.15)

# Encabezados de columna
for x, t in [(xg - 1.2, 'BANCADAS · firmantes únicos'), (xm, 'MOCIONES · fecha de presentación'), (xc, 'DECISIÓN')]:
    ax.text(x, 9.95, t, ha='center', va='center', fontsize=9.6, fontweight='bold', color=muted)

# Títulos (los datos del subtítulo se calculan)
rp_en_suya = firmas.get(('RP', '21256'), 0)
fig.text(.03, .965, 'MAPA DE ACTORES  /  MOCIONES DEL 21 AL 27 DE ENERO DE 2026  ·  FIRMANTES SEGÚN EL REGISTRO DEL 17/02/2026',
         fontsize=10.5, color=verde, fontweight='bold')
fig.text(.03, .918, f'Las siete mociones sumaron firmantes de {len([g for g in miembros if g != "NA"])} bancadas y '
         f'{len(miembros.get("NA", []))} no agrupados', fontsize=21, fontweight='bold', color=ink)
assert en_todas == ['AP', 'BDP'] and rp_en_suya == len(miembros['RP'])
fig.text(.03, .878, 'Acción Popular y el Bloque Democrático Popular tienen firmantes en las siete. '
         f'Los {len(miembros["RP"])} firmantes de Renovación Popular están en la 21256, que presentó su bancada.',
         fontsize=11.6, color=muted)
fig.text(.03, .845, f'{sum(len(v) for v in miembros.values())} congresistas  ·  {sum(firmas.values())} firmas  ·  '
         f'{len(firmas)} enlaces bancada–moción', fontsize=11.6, color=ink, fontweight='bold')

# Leyenda
fig.add_artist(Line2D([.03, .97], [.195, .195], transform=fig.transFigure, color='#d5dfe5', lw=1))
fig.text(.03, .168, 'NODOS', fontsize=9.5, color=muted, fontweight='bold')
fig.text(.03, .140, 'Círculo = bancada (área = firmantes únicos; gris = no agrupados).', fontsize=10, color=ink)
fig.text(.03, .114, 'Caja = moción (número, fecha de presentación, autor y firmantes).', fontsize=10, color=ink)
fig.text(.47, .168, 'ENLACES', fontsize=9.5, color=muted, fontweight='bold')
fig.text(.47, .140, 'Línea = la bancada tiene al menos un firmante en la moción; grosor = número de firmantes:',
         fontsize=10, color=ink)
for k, (c, lab) in enumerate([(1, '1'), (5, '5'), (10, '10')]):
    x0 = .47 + k * .085
    fig.add_artist(Line2D([x0, x0 + .035], [.115, .115], transform=fig.transFigure, color='#516f85', alpha=.6,
                          lw=0.55 + 0.72 * c, solid_capstyle='round'))
    fig.text(x0 + .041, .115, lab, va='center', fontsize=9.5, color=ink)
fig.add_artist(Line2D([.735, .77], [.115, .115], transform=fig.transFigure, color=verde, lw=2.2))
fig.text(.776, .115, 'firmantes en las siete', va='center', fontsize=9.5, color=ink)
fig.add_artist(Line2D([.735, .77], [.087, .087], transform=fig.transFigure, color=verde_osc, lw=1.5))
fig.text(.776, .087, 'votación conjunta (H18)', va='center', fontsize=9.5, color=ink)
fig.text(.03, .052, 'Fuente: Congreso de la República, Agenda del Pleno del 17/02/2026 (pp. 2–4) y Temas tratados de la sesión del 17/02/2026 (pp. 2–5); '
         'votación: Centro de Noticias del Congreso (17/02/2026). Elaboración propia.', fontsize=8.6, color=muted)
fig.text(.03, .028, 'Una línea indica que al menos un integrante de la bancada figura entre los proponentes de la moción; no implica respaldo de toda la bancada '
         'ni coordinación entre bancadas.', fontsize=8.6, color=muted)

fig.savefig(out / '02_figura_mapa_de_actores.png', dpi=230)
fig.savefig(out / '02_editable_mapa_de_actores.svg')
plt.close(fig)
print('Congresistas:', sum(len(v) for v in miembros.values()), '| Firmas:', sum(firmas.values()),
      '| Enlaces bancada–moción:', len(firmas), '| En las siete:', en_todas)

# --- Tabla de respaldo de los enlaces dibujados (una fila por línea bancada -> moción)
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
for clave, c in firmas.items():
    assert clave in sus and len(sus[clave]['nombres']) == c, f'Matriz y Suscripciones no coinciden en {clave}'
assert set(sus) == set(firmas), 'Hay enlaces en Suscripciones que no están en la matriz (o al revés)'
tabla = Workbook()
hoja = tabla.active
hoja.title = 'Enlaces bancada-moción'
hoja.append(['ID', 'Bancada', 'Moción', 'Fecha de presentación', 'Firmantes de la bancada', 'Congresistas',
             'Página (Temas tratados 17/02)', 'Fuente', 'Elemento de la figura'])
k = 0
for m in mociones:
    for g in orden:
        if (g, m) not in firmas:
            continue
        k += 1
        e = sus[(g, m)]
        hoja.append([f'BM{k:02d}', etiquetas[g], int(m), info[m]['fecha'], firmas[(g, m)],
                     '; '.join(sorted(e['nombres'])), ', '.join(str(p) for p in sorted(e['paginas'])),
                     e['fuente'], f'Figura 2: línea {etiquetas[g]} → {m}'])
for celda in hoja[1]:
    celda.font = Font(bold=True)
for col, ancho in zip('ABCDEFGHI', [7, 34, 9, 12, 12, 60, 14, 70, 48]):
    hoja.column_dimensions[col].width = ancho
for fila in hoja.iter_rows(min_row=2):
    fila[5].alignment = Alignment(wrap_text=True, vertical='top')
hoja.freeze_panes = 'A2'
tabla.save(out / '02_enlaces_bancada_mocion.xlsx')
print('Tabla de enlaces:', k, 'filas')
