"""Punto de entrada: sin argumentos abre la ventana; con un Excel puede trabajar solo."""

import argparse
import sys
from pathlib import Path


def main(argumentos=None):
    p = argparse.ArgumentParser(prog="excel_a_reporte", description=__doc__)
    p.add_argument("excel", nargs="?", help="archivo .xlsx con las visitas")
    p.add_argument("--pdf", metavar="RUTA", help="guarda el reporte sin abrir la ventana")
    p.add_argument("--mapa", metavar="RUTA", help="guarda la capa GeoJSON sin abrir la ventana")
    p.add_argument("--anio", type=int, help="año del reporte (por defecto, el más reciente)")
    p.add_argument("--comparar", type=int, help="año con el que se compara (por defecto, el anterior)")
    p.add_argument("--ejemplo", metavar="RUTA", help="crea un Excel inventado para probar")
    a = p.parse_args(argumentos)

    if a.ejemplo:
        from .ejemplo import crear
        print(f"Creado {a.ejemplo} con {crear(a.ejemplo)} filas inventadas.")
        return 0
    if (a.pdf or a.mapa) and not a.excel:
        p.error("indica el Excel que se debe leer")

    from .base import Base
    base = Base()
    if not (a.pdf or a.mapa):
        from .ventana import abrir
        abrir(base, a.excel)
        return 0

    from . import limpieza, mapa, reporte
    try:
        datos, avisos = limpieza.leer_excel(a.excel)
        base.guardar(datos)
        anio = a.anio or base.anios()[0]
        print(f"{len(datos)} visitas leídas de {Path(a.excel).name}.", *avisos, sep="\n- ")
        if a.pdf:
            reporte.crear(base, anio, a.comparar or anio - 1, a.pdf, avisos)
            print(f"Reporte: {a.pdf}")
        if a.mapa:
            puntos, sin_ubicar = mapa.exportar(base.visitas(anios=[anio]), a.mapa)
            print(f"Mapa: {a.mapa} ({puntos} puntos, {sin_ubicar} visitas sin coordenadas)")
    except (ValueError, OSError) as error:
        print(f"Error: {error}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
