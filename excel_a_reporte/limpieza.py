"""Lee un Excel llenado a mano y lo deja en orden.

Nada se corrige en silencio: cada fila descartada y cada dato que no se pudo
entender queda en la lista de avisos, con el número de fila del Excel.
"""

import math
import re
import unicodedata
from datetime import date, datetime, time, timedelta

import pandas as pd

# Cómo puede llamarse cada columna. El primero es el nombre que se muestra.
COLUMNAS = {
    "fecha": ("Fecha", "Fecha visita", "Día"),
    "hora": ("Hora", "Hora visita", "Hora inicio"),
    "zona": ("Zona", "Distrito", "Región"),
    "barrio": ("Barrio", "Sector", "Localidad"),
    "tipo": ("Tipo de visita", "Tipo", "Motivo"),
    "tecnico": ("Técnico", "Responsable", "Encargado"),
    "duracion": ("Duración", "Duración min", "Minutos"),
    "lat": ("Latitud", "Lat"),
    "lon": ("Longitud", "Long", "Lon"),
}
OBLIGATORIAS = ("fecha", "zona")
MESES = {"ene": 1, "feb": 2, "mar": 3, "abr": 4, "may": 5, "jun": 6,
         "jul": 7, "ago": 8, "sep": 9, "oct": 10, "nov": 11, "dic": 12}


def simple(texto):
    """Sin acentos, signos ni mayúsculas, para comparar textos."""
    descompuesto = unicodedata.normalize("NFD", str(texto).lower())
    limpio = "".join(c if c.isalnum() else " " for c in descompuesto if not unicodedata.combining(c))
    return " ".join(limpio.split())


def vacio(valor):
    return valor is None or (isinstance(valor, float) and math.isnan(valor)) or str(valor).strip() in ("", "-", "NaT")


# Fechas y horas

def leer_fecha(valor):
    """Entiende fechas de Excel, 2026-03-05, 05/03/2026, 5-mar-26 y «5 de marzo de 2026»."""
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    if isinstance(valor, int | float):  # Excel cuenta los días desde el 30/12/1899
        return date(1899, 12, 30) + timedelta(days=int(valor)) if 20000 < valor < 80000 else None
    partes = [p for p in simple(valor).split() if p not in ("de", "del", "00")]
    if len(partes) < 3:
        return None
    if len(partes[0]) == 4:
        partes[:3] = partes[2::-1]
    dia, mes, anio = partes[:3]
    mes = MESES.get(mes[:3], mes)
    try:
        anio = int(anio)
        return date(anio + 2000 if anio < 100 else anio, int(mes), int(dia))
    except ValueError:
        return None


def leer_hora(valor):
    """Devuelve la hora del día, de 0 a 23. Entiende 14:30, 14H30, 2:30 pm, 1430 y 14."""
    if isinstance(valor, datetime | time):
        return valor.hour
    if isinstance(valor, float) and 0 <= valor < 1:  # Excel guarda la hora como fracción del día
        return int(valor * 24 + 1e-6)
    texto = str(valor).lower().strip()
    numeros = re.findall(r"\d+", re.sub(r"\.0$", "", texto))
    if not numeros:
        return None
    hora = int(numeros[0])
    if len(numeros) == 1 and len(numeros[0]) >= 3:  # 1430
        hora = int(numeros[0][:-2])
    letras = re.sub(r"[^a-z]", "", texto)
    if "pm" in letras and hora < 12:
        hora += 12
    elif "am" in letras and hora == 12:
        hora = 0
    minutos = int(numeros[1]) if len(numeros) > 1 else int(numeros[0][-2:]) if len(numeros[0]) >= 3 else 0
    return hora if hora <= 23 and minutos <= 59 else None


# Coordenadas

NEGATIVOS = {"s", "sur", "w", "o", "oeste"}
POSITIVOS = {"", "n", "norte", "e", "este"}


def leer_coordenada(valor, limite):
    """Pasa a grados decimales. Entiende -0.9528, 0,9528 S y 0°57'10.1"S.

    El signo puede venir como número negativo o como hemisferio. «limite» es 90
    para la latitud y 180 para la longitud.
    """
    texto = str(valor).strip().lower()
    letras = re.sub(r"[^a-z]", "", texto)
    if letras not in NEGATIVOS | POSITIVOS:
        return None
    partes = [float(p.replace(",", ".")) for p in re.findall(r"\d+(?:[.,]\d+)?", texto)]
    if not 1 <= len(partes) <= 3 or any(p > 60 for p in partes[1:]):
        return None
    grados = sum(p / 60 ** i for i, p in enumerate(partes))
    if grados > limite:
        return None
    negativo = letras in NEGATIVOS or re.match(r"[-−–]", texto)
    return round(-grados if negativo else grados, 6)


# Tabla completa

def encontrar_columnas(encabezados):
    """Dice en qué posición está cada campo: {"fecha": 0, "zona": 2}."""
    posiciones = {simple(e): i for i, e in enumerate(encabezados) if not vacio(e)}
    encontradas = {}
    for campo, nombres in COLUMNAS.items():
        nombre = next((n for n in map(simple, nombres) if n in posiciones), None)
        if nombre:
            encontradas[campo] = posiciones[nombre]
    return encontradas


def nombrar_filas(filas, maximo=8):
    """«fila 4» o «filas 4, 9, 15 y 3 más»."""
    visibles = ", ".join(map(str, filas[:maximo]))
    resto = f" y {len(filas) - maximo} más" if len(filas) > maximo else ""
    return f"fila{'s' if len(filas) > 1 else ''} {visibles}{resto}"


def unificar(textos):
    """Junta «NORTE», « norte » y «Nórte» en la forma más usada, con mayúscula inicial."""
    claves = textos.map(simple)
    formas = {}
    for clave, grupo in textos.groupby(claves):
        prolijas = grupo.str.split().str.join(" ")
        mezcladas = prolijas[~prolijas.str.isupper() & ~prolijas.str.islower()]
        elegida = (mezcladas if len(mezcladas) else prolijas).mode().iloc[0]
        formas[clave] = elegida if len(mezcladas) else elegida.capitalize()
    return claves.map(formas)


def leer_excel(ruta):
    """Devuelve la tabla limpia y los avisos. Lanza ValueError si el archivo no sirve."""
    try:
        hoja = pd.read_excel(ruta, header=None, dtype=object)
    except Exception as error:
        raise ValueError("No se pudo abrir el archivo. Debe ser un Excel .xlsx y no estar dañado.") from error
    hoja.index += 1  # así el índice es el número de fila que se ve en Excel

    # Los títulos no siempre están en la primera fila: se busca la que más se les parece.
    candidatas = {n: encontrar_columnas(fila) for n, fila in hoja.head(15).iterrows()}
    titulos = max(candidatas, key=lambda n: len(candidatas[n]), default=None)
    columnas = candidatas.get(titulos, {})
    faltan = [COLUMNAS[c][0] for c in OBLIGATORIAS if c not in columnas]
    if faltan:
        raise ValueError(f"Al Excel le falta la columna {' y '.join(faltan)}. Revisa los títulos de la primera hoja.")
    datos = hoja.loc[titulos + 1:, list(columnas.values())]
    return limpiar(datos.set_axis(list(columnas), axis=1))


def limpiar(cruda):
    """Recibe una fila por visita, con el número de fila del Excel como índice."""
    avisos = []
    datos = cruda.reindex(columns=list(COLUMNAS)).astype(object)
    datos = datos[~datos.map(vacio).all(axis=1)]

    def convertir(campo, funcion, que):
        """Convierte una columna y avisa qué filas tenían algo escrito que no se entendió."""
        original = datos[campo]
        nueva = original.map(lambda v: None if vacio(v) else funcion(v))
        malas = original.index[nueva.isna() & ~original.map(vacio)]
        if len(malas):
            ejemplo = str(original[malas[0]]).strip()
            avisos.append(f"{que} que no se entiende, como «{ejemplo}»: {nombrar_filas(list(malas))}.")
        return nueva

    datos["fecha"] = pd.to_datetime(datos["fecha"].map(lambda v: None if vacio(v) else leer_fecha(v)))
    datos["hora"] = convertir("hora", leer_hora, "Hora").astype("Int64")
    datos["lat"] = convertir("lat", lambda v: leer_coordenada(v, 90), "Latitud").astype(float)
    datos["lon"] = convertir("lon", lambda v: leer_coordenada(v, 180), "Longitud").astype(float)
    datos["duracion"] = pd.to_numeric(convertir("duracion", leer_numero, "Duración"))

    for campo in ("zona", "barrio", "tipo", "tecnico"):
        escrito = datos[campo].map(lambda v: "" if vacio(v) else str(v))
        datos[campo] = unificar(escrito).replace("", "Sin dato")

    datos = descartar(datos, datos["fecha"].isna(), "no se entiende la fecha", avisos)
    datos = descartar(datos, datos.duplicated(), "es una copia exacta de otra", avisos)
    if datos.empty:
        raise ValueError("El Excel no tiene ninguna fila con una fecha válida.")
    avisar_puntos_lejanos(datos, avisos)

    datos["anio"] = datos["fecha"].dt.year
    datos["mes"] = datos["fecha"].dt.month
    # Semanas de siete días contadas desde el 1 de enero. La numeración ISO
    # pondría los últimos días de diciembre en la semana 1 del año siguiente.
    datos["semana"] = (datos["fecha"].dt.day_of_year - 1) // 7 + 1
    datos["dia_semana"] = datos["fecha"].dt.day_of_week
    return datos.rename_axis("fila").reset_index(), avisos


def leer_numero(valor):
    encontrado = re.search(r"\d+(?:[.,]\d+)?", str(valor))
    return float(encontrado[0].replace(",", ".")) if encontrado else None


def descartar(datos, cuales, motivo, avisos):
    if cuales.any():
        avisos.append(f"Fuera del reporte porque {motivo}: {nombrar_filas(list(datos.index[cuales]))}.")
    return datos[~cuales].copy()


def avisar_puntos_lejanos(datos, avisos, grados=3):
    """Un signo olvidado manda el punto a otro continente. Se avisa, pero no se cambia."""
    lejos = pd.Series(False, index=datos.index)
    for eje in ("lat", "lon"):
        lejos |= (datos[eje] - datos[eje].median()).abs() > grados
    if lejos.any():
        avisos.append("Coordenadas muy lejos del resto, quizá por un signo o un hemisferio olvidado: "
                      f"{nombrar_filas(list(datos.index[lejos]))}.")
