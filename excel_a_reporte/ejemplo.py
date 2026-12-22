"""Crea un Excel inventado, con los errores típicos de un archivo llenado a mano."""

import random
from datetime import date, time, timedelta

from openpyxl import Workbook

ZONAS = {  # forma de escribirla, peso, centro y barrios
    "Norte": (0.32, -31.372, -64.195, ["Los Aromos", "Villa Norte", "El Mirador"]),
    "Centro": (0.27, -31.416, -64.184, ["Plaza Mayor", "La Estación", "El Mercado"]),
    "Sur": (0.20, -31.462, -64.179, ["Los Talas", "San Telmo"]),
    "Este": (0.13, -31.411, -64.128, ["Las Flores", "Puente Alto"]),
    "Oeste": (0.08, -31.418, -64.247, ["Los Boulevares"]),
}
TIPOS = {"Instalación": (0.28, 95), "Mantenimiento": (0.34, 60), "Reparación": (0.26, 75), "Inspección": (0.12, 35)}
TECNICOS = ["Carla Benítez", "Omar Funes", "Lucía Sosa", "Iván Paz"]


def sexagesimal(valor, positivo, negativo):
    grados, resto = divmod(abs(valor), 1)
    minutos, resto = divmod(resto * 60, 1)
    return f"{int(grados)}°{int(minutos)}'{resto * 60:.1f}\"{negativo if valor < 0 else positivo}"


def crear(ruta, hoy=None, semilla=11):
    azar, hoy = random.Random(semilla), hoy or date.today()
    libro = Workbook()
    hoja = libro.active
    hoja.title = "Visitas"
    hoja.append(["FECHA ", "Hora", "Zona", "Barrio", "Tipo de visita", "Técnico", "Duración (min)", "LATITUD", "Longitud"])

    dia = date(hoy.year - 1, 1, 1)
    while dia <= hoy:
        ritmo = 1.05 + 0.35 * (dia.year == hoy.year) + 0.5 * (dia.month in (6, 7, 11, 12))
        ritmo *= (1.15, 1.2, 1.1, 1, 1.05, 0.45, 0.05)[dia.weekday()]
        for _ in range(int(ritmo) + (azar.random() < ritmo % 1)):
            hoja.append(visita(azar, dia))
        dia += timedelta(days=1)
    for fila in list(hoja.iter_rows(min_row=40, max_row=42, values_only=True)):
        hoja.append(fila)  # tres visitas copiadas dos veces
    hoja.append(["pendiente", "10:00", "Norte", None, "Reparación"])
    libro.save(ruta)
    return hoja.max_row - 1


def visita(azar, dia):
    zona = azar.choices(list(ZONAS), [z[0] for z in ZONAS.values()])[0]
    _, lat, lon, barrios = ZONAS[zona]
    tipo = azar.choices(list(TIPOS), [t[0] for t in TIPOS.values()])[0]
    lat, lon = azar.gauss(lat, 0.012), azar.gauss(lon, 0.012)
    hora = min(18, max(8, int(azar.choice([azar.gauss(10, 1.2), azar.gauss(15.2, 1.4)]))))
    minuto = azar.choice([0, 10, 15, 30, 45])

    fecha = azar.choices([dia, f"{dia:%d/%m/%Y}", f"{dia:%Y-%m-%d}"], [8, 2, 1])[0]
    horas = azar.choices([time(hora, minuto), f"{hora}:{minuto:02d}", f"{hora}H{minuto:02d}", "mañana"], [60, 25, 14, 1])[0]
    if azar.random() < 0.12:
        lat = lon = None
    elif azar.random() < 0.3:
        lat, lon = sexagesimal(lat, "N", "S"), sexagesimal(lon, "E", "O")
    else:
        lat, lon = round(lat, 6), round(lon if azar.random() > 0.004 else -lon, 6)  # a veces falta el signo
    return [fecha, horas, azar.choices([zona, zona.upper(), f" {zona.lower()} "], [8, 2, 1])[0], azar.choice(barrios),
            azar.choice([tipo, tipo.upper(), tipo]), azar.choice(TECNICOS),
            max(10, round(azar.gauss(TIPOS[tipo][1], 18) / 5) * 5) if azar.random() > 0.05 else None, lat, lon]
