"""Exporta las visitas con coordenadas a GeoJSON, que QGIS abre directamente."""

import json

CAMPOS = ("zona", "barrio", "tipo", "tecnico", "duracion", "hora")


def exportar(datos, ruta):
    """Guarda la capa y devuelve cuántos puntos tiene y cuántas visitas quedaron sin ubicar."""
    ubicadas = datos.dropna(subset=["lat", "lon"])
    puntos = []
    for visita in ubicadas.to_dict("records"):
        propiedades = {"fila": visita["fila"], "fecha": f"{visita['fecha']:%Y-%m-%d}"}
        propiedades |= {c: None if visita[c] != visita[c] else visita[c] for c in CAMPOS}  # NaN no es JSON válido
        puntos.append({"type": "Feature", "properties": propiedades,
                       "geometry": {"type": "Point", "coordinates": [visita["lon"], visita["lat"]]}})
    with open(ruta, "w", encoding="utf-8") as archivo:
        json.dump({"type": "FeatureCollection", "features": puntos}, archivo, ensure_ascii=False, allow_nan=False)
    return len(puntos), len(datos) - len(ubicadas)
