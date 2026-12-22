"""Gráficos. Cada función dibuja sobre los ejes que recibe, sea en la ventana o en el PDF."""

import matplotlib
import numpy as np
from matplotlib.colors import LinearSegmentedColormap
from matplotlib.ticker import MaxNLocator

TINTA, SUAVE, LINEA = "#1a2b3b", "#5b6c7b", "#dfe6ec"
ACTUAL, ANTERIOR = "#1c6296", "#b4c3d0"
CALOR = LinearSegmentedColormap.from_list("calor", ["#eef4f8", "#8fbcdb", "#1c6296", "#0b3252"])
MESES = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
DIAS = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]

matplotlib.rcParams.update({
    "font.family": ["Segoe UI", "Inter", "DejaVu Sans"], "font.size": 10.5, "text.color": TINTA,
    "axes.edgecolor": LINEA, "axes.labelcolor": SUAVE, "axes.titlesize": 13, "axes.titleweight": "bold",
    "axes.titlelocation": "left", "axes.titlepad": 14, "xtick.color": SUAVE, "ytick.color": SUAVE,
    "axes.spines.top": False, "axes.spines.right": False, "axes.axisbelow": True, "grid.color": LINEA,
    "legend.frameon": False, "text.parse_math": False})
matplotlib.set_loglevel("error")  # no todas las computadoras tienen las tres fuentes


def _preparar(ax, titulo, eje="y"):
    ax.set_title(titulo)
    ax.grid(axis=eje, linewidth=1)
    ax.tick_params(length=0)
    ax.spines["left" if eje == "y" else "bottom"].set_visible(False)
    (ax.yaxis if eje == "y" else ax.xaxis).set_major_locator(MaxNLocator(integer=True, nbins=6))


def meses(ax, tabla, titulo="Visitas por mes"):
    """Barras por mes. La última columna de la tabla es el año principal."""
    _preparar(ax, titulo)
    anios, ancho = list(tabla.columns), 0.76 / len(tabla.columns)
    for i, anio in enumerate(anios):
        principal = i == len(anios) - 1
        x = np.arange(12) + (i - (len(anios) - 1) / 2) * ancho
        barras = ax.bar(x, tabla[anio], ancho * 0.94, color=ACTUAL if principal else ANTERIOR, label=str(anio))
        if principal:
            ax.bar_label(barras, [v or "" for v in tabla[anio]], fontsize=9.5, padding=2)
    ax.set_xticks(range(12), MESES)
    if len(anios) > 1:
        ax.legend(loc="lower right", bbox_to_anchor=(1, 1), ncols=2)


def semanas(ax, tabla, hasta=53, titulo="Visitas por semana"):
    """Líneas por semana. La del año principal termina en la última semana con datos."""
    _preparar(ax, titulo)
    for i, anio in enumerate(tabla.columns):
        principal = i == len(tabla.columns) - 1
        serie = tabla[anio].loc[:hasta] if principal else tabla[anio].loc[:52]
        ax.plot(serie.index, serie, color=ACTUAL if principal else ANTERIOR, linewidth=2.4 if principal else 1.8, label=str(anio))
    ax.set_xticks([1, 5, 9, 14, 18, 22, 27, 31, 35, 40, 44, 48], MESES)
    ax.set_xlim(0.5, 53)
    ax.set_ylim(bottom=0)
    if len(tabla.columns) > 1:
        ax.legend(loc="lower right", bbox_to_anchor=(1, 1), ncols=2)


def ranking(ax, serie, titulo, maximo=10):
    """Barras de mayor a menor. Resalta las que juntas llegan al 80 % del total."""
    _preparar(ax, titulo, eje="x")
    cuenta = serie.value_counts()
    visibles, total = cuenta.head(maximo)[::-1], cuenta.sum()
    antes = (cuenta.cumsum().shift(fill_value=0) / total).head(maximo)[::-1]
    barras = ax.barh(visibles.index, visibles, 0.68, color=[ACTUAL if a < 0.8 else ANTERIOR for a in antes])
    ax.bar_label(barras, [f"{v}  ({v / total:.0%})" for v in visibles], padding=5, fontsize=10)
    ax.set_xlim(0, visibles.max() * 1.2)
    ax.tick_params(axis="y", labelcolor=TINTA)
    ax.grid(visible=False)
    ax.set_xticks([])


def calor(ax, datos, titulo="Visitas por día y hora"):
    """Cuántas visitas hubo en cada hora de cada día de la semana."""
    ax.set_title(titulo)
    con_hora = datos.dropna(subset=["hora"])
    if con_hora.empty:
        ax.set_axis_off()
        ax.text(0.5, 0.5, "El Excel no trae horas para estas visitas", ha="center", transform=ax.transAxes, color=SUAVE)
        return
    horas = range(int(con_hora["hora"].min()), int(con_hora["hora"].max()) + 1)
    cuadro = con_hora.groupby(["dia_semana", "hora"]).size().unstack(fill_value=0)
    cuadro = cuadro.reindex(index=range(7), columns=horas, fill_value=0)
    ax.imshow(cuadro, cmap=CALOR, aspect="auto", vmin=0)
    limite = cuadro.to_numpy().max() * 0.45
    for (fila, columna), valor in np.ndenumerate(cuadro.to_numpy()):
        if valor:
            ax.text(columna, fila, valor, ha="center", va="center", fontsize=9.5, color="white" if valor > limite else TINTA)
    ax.set_xticks(range(len(horas)), [f"{h}:00" for h in horas])
    ax.set_yticks(range(7), DIAS)
    ax.set_xticks(np.arange(-0.5, len(horas)), minor=True)
    ax.set_yticks(np.arange(-0.5, 7), minor=True)
    ax.grid(which="minor", color="white", linewidth=2)
    ax.tick_params(which="both", length=0)
    ax.spines[:].set_visible(False)


def duracion(ax, datos, titulo="Duración por tipo de visita, en minutos"):
    """La caja reúne la mitad central de las visitas y la línea marca la mediana."""
    con_dato = datos.dropna(subset=["duracion"])
    if con_dato.empty:
        ax.set_title(titulo)
        ax.set_axis_off()
        ax.text(0.5, 0.5, "El Excel no trae la duración de estas visitas", ha="center", transform=ax.transAxes, color=SUAVE)
        return
    _preparar(ax, titulo, eje="x")
    orden = con_dato.groupby("tipo")["duracion"].median().sort_values().index
    grupos = [con_dato.loc[con_dato["tipo"] == t, "duracion"] for t in orden]
    ax.boxplot(grupos, orientation="horizontal", tick_labels=orden, widths=0.5, showfliers=False, patch_artist=True,
               boxprops={"facecolor": "#cfe0ed", "edgecolor": ACTUAL}, medianprops={"color": ACTUAL, "linewidth": 2.5},
               whiskerprops={"color": ACTUAL}, capprops={"color": ACTUAL})
    ax.tick_params(axis="y", labelcolor=TINTA)
    ax.set_xlim(left=0)


def puntos(ax, datos, titulo="Vista previa de la capa"):
    """Ubicación de las visitas. Los puntos muy alejados no se dibujan: aplastarían al resto."""
    ax.set_title(titulo)
    ubicadas = datos.dropna(subset=["lat", "lon"])
    cerca = ubicadas[((ubicadas[["lat", "lon"]] - ubicadas[["lat", "lon"]].median()).abs() <= 3).all(axis=1)]
    ax.tick_params(length=0)
    if cerca.empty:
        ax.set_axis_off()
        ax.text(0.5, 0.5, "No hay visitas con coordenadas", ha="center", transform=ax.transAxes, color=SUAVE)
        return
    ax.scatter(cerca["lon"], cerca["lat"], s=26, color=ACTUAL, alpha=0.55, linewidths=0)
    ax.grid(linewidth=1)
    ax.spines[:].set_visible(False)
    ax.set_aspect(1 / np.cos(np.radians(cerca["lat"].median())))  # un grado de longitud mide menos lejos del ecuador
    ax.set_xlabel("Longitud")
    ax.set_ylabel("Latitud")
    ax.ticklabel_format(useOffset=False)
    ax.locator_params(nbins=6)
