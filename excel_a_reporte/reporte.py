"""Reporte PDF que compara un año con el anterior."""

import textwrap
from datetime import date

from matplotlib.backends.backend_pdf import PdfPages
from matplotlib.figure import Figure

from . import graficos
from .graficos import DIAS, SUAVE

HOJA = (11.69, 8.27)  # A4 horizontal, en pulgadas


def resumir(datos, anio, anterior):
    """Cifras principales. Los dos años se comparan hasta el mismo día."""
    actuales = datos[datos["anio"] == anio]
    corte = actuales["fecha"].max()
    previas = datos[(datos["anio"] == anterior) & (datos["fecha"].dt.day_of_year <= corte.day_of_year)]
    return {
        "total": len(actuales), "previas": len(previas), "corte": corte,
        "cambio": (len(actuales) - len(previas)) / len(previas) if len(previas) else None,
        "por_semana": len(actuales) / max(1, corte.day_of_year / 7),
        "zona": actuales["zona"].mode().iloc[0],
        "dia": DIAS[int(actuales["dia_semana"].mode().iloc[0])],
        "hora": int(actuales["hora"].mode().iloc[0]) if actuales["hora"].notna().any() else None,
        "sin_ubicar": int(actuales["lat"].isna().sum() + (actuales["lon"].isna() & actuales["lat"].notna()).sum())}


def con_signo(proporcion):
    return f"{proporcion:+.0%}".replace("-", "−").replace("%", " %")


class Reporte:
    def __init__(self, ruta, titulo):
        self.pdf = PdfPages(ruta, metadata={"Title": titulo, "Creator": "Excel a reporte"})
        self.titulo = titulo
        self.pagina = 0

    def hoja(self, titulo, texto=""):
        self.pagina += 1
        figura = Figure(figsize=HOJA)
        figura.text(0.055, 0.915, titulo, fontsize=21, fontweight="bold")
        figura.text(0.055, 0.905, "\n".join(textwrap.wrap(texto, 125)), fontsize=11.5, color=SUAVE, va="top", linespacing=1.5)
        figura.text(0.055, 0.03, self.titulo, fontsize=9, color=SUAVE)
        figura.text(0.945, 0.03, str(self.pagina), fontsize=9, color=SUAVE, ha="right")
        return figura

    def guardar(self, figura):
        self.pdf.savefig(figura)


def crear(base, anio, anterior, ruta, avisos=()):
    anios = [anterior, anio]
    datos = base.visitas(anios=anios)
    actuales = datos[datos["anio"] == anio]
    if actuales.empty:
        raise ValueError(f"No hay visitas en {anio}.")
    r = resumir(datos, anio, anterior)
    informe = Reporte(ruta, f"Visitas {anio} comparadas con {anterior}")

    comparacion = (f"{con_signo(r['cambio'])} frente a las {r['previas']} de {anterior} en las mismas fechas."
                   if r["cambio"] is not None else f"No hay visitas de {anterior} para comparar.")
    hoja = informe.hoja(f"{r['total']} visitas en {anio}", f"{comparacion} Datos hasta el {r['corte']:%d/%m/%Y}.")
    hora = f"{r['hora']}:00" if r["hora"] is not None else "Sin dato"
    cifras = [(f"{r['por_semana']:.1f}".replace(".", ","), "visitas por semana"), (r["zona"], "zona con más visitas"),
              (r["dia"], "día con más visitas"), (hora, "hora más frecuente")]
    for i, (valor, nombre) in enumerate(cifras):
        hoja.text(0.055 + i * 0.225, 0.765, valor, fontsize=19, fontweight="bold")
        hoja.text(0.055 + i * 0.225, 0.732, nombre, fontsize=10.5, color=SUAVE)
    graficos.meses(hoja.add_axes((0.055, 0.11, 0.89, 0.53)), base.por_periodo("mes", anios))
    informe.guardar(hoja)

    hoja = informe.hoja("Cómo avanzó el año", "Cada punto es una semana de siete días contada desde el 1 de enero.")
    semana = (r["corte"].day_of_year - 1) // 7 + 1
    graficos.semanas(hoja.add_axes((0.055, 0.12, 0.89, 0.66)), base.por_periodo("semana", anios), hasta=semana)
    informe.guardar(hoja)

    hoja = informe.hoja("Dónde y para qué", "Las barras oscuras son las que juntas llegan al 80 % de las visitas.")
    graficos.ranking(hoja.add_axes((0.12, 0.50, 0.34, 0.30)), actuales["zona"], "Zonas")
    graficos.ranking(hoja.add_axes((0.12, 0.10, 0.34, 0.30)), actuales["tipo"], "Tipos de visita")
    graficos.ranking(hoja.add_axes((0.63, 0.10, 0.31, 0.70)), actuales["barrio"], "Barrios")
    informe.guardar(hoja)

    hoja = informe.hoja("Cuándo y cuánto tardan", f"Todas las visitas de {anio}.")
    graficos.calor(hoja.add_axes((0.10, 0.46, 0.845, 0.34)), actuales)
    graficos.duracion(hoja.add_axes((0.14, 0.09, 0.805, 0.25)), actuales)
    informe.guardar(hoja)

    hoja = informe.hoja("Calidad de los datos", "Lo que se descartó o no se pudo leer. Los números son las filas del Excel.")
    lineas = [*avisos, f"{r['sin_ubicar']} visitas de {anio} no tienen coordenadas válidas y no salen en el mapa."]
    y = 0.80
    for linea in lineas:
        partes = textwrap.wrap(linea, 118)
        hoja.text(0.055, y, "\n".join(partes), fontsize=12, va="top", linespacing=1.55)
        y -= 0.034 * len(partes) + 0.026
    hoja.text(0.055, 0.075, f"Generado el {date.today():%d/%m/%Y}.", fontsize=10, color=SUAVE)
    informe.guardar(hoja)
    informe.pdf.close()
