"""Guarda la tabla limpia en una base de datos y responde las consultas.

Usa SQLite si no se indica otra cosa. Con la variable BASE_DATOS guarda en SQL
Server o en cualquier base compatible con SQLAlchemy.
"""

import os
from pathlib import Path

import pandas as pd
from sqlalchemy import Date, Float, Integer, Unicode, bindparam, create_engine, text

TIPOS = {"fila": Integer, "fecha": Date, "hora": Integer, "zona": Unicode(120), "barrio": Unicode(120),
         "tipo": Unicode(120), "tecnico": Unicode(120), "duracion": Float, "lat": Float, "lon": Float,
         "anio": Integer, "mes": Integer, "semana": Integer, "dia_semana": Integer}


class Base:
    def __init__(self, direccion=None):
        direccion = direccion or os.environ.get("BASE_DATOS")
        if not direccion:
            carpeta = Path.home() / "Excel a reporte"
            carpeta.mkdir(exist_ok=True)
            direccion = f"sqlite:///{carpeta / 'visitas.db'}"
        self.motor = create_engine(direccion)

    def guardar(self, datos):
        """Reemplaza lo guardado: el Excel siempre es la versión que manda."""
        with self.motor.begin() as conexion:  # todo o nada
            datos.to_sql("visitas", conexion, if_exists="replace", index=False, dtype=TIPOS, chunksize=1000)

    def consultar(self, sql, **valores):
        listas = [bindparam(k, expanding=True) for k, v in valores.items() if isinstance(v, list)]
        with self.motor.connect() as conexion:
            return pd.read_sql(text(sql).bindparams(*listas), conexion, params=valores)

    def anios(self):
        return self.consultar("SELECT DISTINCT anio FROM visitas ORDER BY anio DESC")["anio"].tolist()

    def zonas(self):
        return self.consultar("SELECT DISTINCT zona FROM visitas ORDER BY zona")["zona"].tolist()

    def visitas(self, anios=None, zonas=None, desde=None, hasta=None):
        """Visitas que cumplen los filtros. Sin filtros, todas."""
        condiciones, valores = [], {}
        for condicion, nombre, valor in (("anio IN :anios", "anios", anios), ("zona IN :zonas", "zonas", zonas),
                                         ("fecha >= :desde", "desde", desde), ("fecha <= :hasta", "hasta", hasta)):
            if valor:
                condiciones.append(condicion)
                valores[nombre] = valor if isinstance(valor, list) else str(valor)
        donde = " WHERE " + " AND ".join(condiciones) if condiciones else ""
        datos = self.consultar(f"SELECT * FROM visitas{donde} ORDER BY fecha, fila", **valores)
        return datos.assign(fecha=pd.to_datetime(datos["fecha"]))

    def por_periodo(self, periodo, anios):
        """Visitas por mes o por semana, con una columna por año."""
        if periodo not in ("mes", "semana"):
            raise ValueError(periodo)
        cuenta = self.consultar(f"SELECT anio, {periodo}, COUNT(*) AS total FROM visitas "
                                f"WHERE anio IN :anios GROUP BY anio, {periodo}", anios=anios)
        tabla = cuenta.pivot(index=periodo, columns="anio", values="total").reindex(columns=anios)
        return tabla.reindex(range(1, 13 if periodo == "mes" else 54)).fillna(0).astype(int)
