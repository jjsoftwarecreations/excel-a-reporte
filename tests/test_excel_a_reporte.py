"""Pruebas de la limpieza, la base, el reporte, el mapa y la ventana."""

import json
import os
import time
from datetime import date, datetime
from datetime import time as hora

import pandas as pd
import pytest
from openpyxl import Workbook

from excel_a_reporte import __main__, ejemplo, limpieza, mapa, reporte
from excel_a_reporte.base import Base

TITULOS = ["Fecha", "Hora", "Zona", "Barrio", "Tipo de visita", "Técnico", "Duración", "Latitud", "Longitud"]


def excel(ruta, filas, titulos=TITULOS, antes=()):
    libro = Workbook()
    for fila in [*antes, titulos, *filas]:
        libro.active.append(fila)
    libro.save(ruta)
    return ruta


@pytest.fixture(params=["sqlite", "sqlserver"])
def base(request, tmp_path):
    """Las consultas se prueban en los dos motores. SQL Server solo si está disponible."""
    if request.param == "sqlite":
        return Base(f"sqlite:///{tmp_path / 'prueba.db'}")
    direccion = os.environ.get("BASE_DATOS_PRUEBAS")
    if not direccion:
        pytest.skip("define BASE_DATOS_PRUEBAS para probar también con SQL Server")
    return Base(direccion)


@pytest.fixture
def cargada(base, tmp_path):
    ejemplo.crear(tmp_path / "e.xlsx", hoy=date(2026, 6, 30))
    datos, base.avisos = limpieza.leer_excel(tmp_path / "e.xlsx")
    base.guardar(datos)
    return base


# Lectura de cada tipo de dato

@pytest.mark.parametrize("valor, esperado", [
    (datetime(2026, 3, 5, 14, 0), date(2026, 3, 5)), (date(2026, 3, 5), date(2026, 3, 5)), (46086, date(2026, 3, 5)),
    ("2026-03-05", date(2026, 3, 5)), ("05/03/2026", date(2026, 3, 5)), ("5-3-26", date(2026, 3, 5)),
    ("5-mar-26", date(2026, 3, 5)), ("5 de marzo de 2026", date(2026, 3, 5)), ("2026-03-05 00:00:00", date(2026, 3, 5)),
    ("31/02/2026", None), ("pendiente", None), ("marzo 2026", None), (12, None)])
def test_fechas(valor, esperado):
    assert limpieza.leer_fecha(valor) == esperado


@pytest.mark.parametrize("valor, esperado", [
    (hora(14, 30), 14), (0.604166, 14), (0.375, 9), ("14:30", 14), ("14H30", 14), ("2:30 pm", 14), ("2:30 p. m.", 14),
    ("12:15 am", 0), ("12:15 PM", 12), ("1430", 14), (1430, 14), ("930", 9), ("9", 9), (9.0, 9), ("25:00", None), ("10:75", None),
    ("mañana", None)])
def test_horas(valor, esperado):
    assert limpieza.leer_hora(valor) == esperado


@pytest.mark.parametrize("texto, esperado", [
    ("-0.9528", -0.9528), (-31.4167, -31.4167), ("−31,4167", -31.4167), ("31.4167 S", -31.4167), ("0°57'10\"S", -0.952778),
    ("0° 57' 10.1\" S", -0.952806), ("S 0 57 10", -0.952778), ("80°43'O", -80.716667), ("80.5 Oeste", -80.5),
    ("12º30’ N", 12.5), ("64°11'60.0\"W", -64.2), ("95 S", None), ("10°75'S", None), ("frente al parque", None),
    ("1 2 3 4", None)])
def test_coordenadas(texto, esperado):
    assert limpieza.leer_coordenada(texto, 90 if "95" in str(texto) else 180) == esperado


# Limpieza del archivo

def test_acepta_otros_nombres_otro_orden_y_un_titulo_arriba(tmp_path):
    ruta = excel(tmp_path / "a.xlsx", [["norte", "05/03/2026", "9:00"], ["Sur", "06/03/2026", "malo"]],
                 titulos=["DISTRITO ", "fecha  visita", "HORA INICIO"], antes=[["Visitas del trimestre"], [None]])
    datos, avisos = limpieza.leer_excel(ruta)
    assert datos[["fila", "zona", "hora"]].iloc[0].tolist() == [4, "Norte", 9]
    assert avisos == ["Hora que no se entiende, como «malo»: fila 5."]


def test_junta_las_formas_de_escribir_un_nombre():
    textos = pd.Series(["San Telmo", "SAN TELMO", " san  telmo ", "san telmo", "ESTACIÓN", "estacion", "Este", "Oeste"])
    assert limpieza.unificar(textos).tolist() == ["San Telmo"] * 4 + ["Estación"] * 2 + ["Este", "Oeste"]


def test_explica_que_descarto_y_por_que(tmp_path):
    buena = ["05/03/2026", "9:00", "Norte", "Centro", "Revisión", "Ana", 30, -31.4, -64.2]
    mas = [[f"{d:02d}/04/2026", *buena[1:]] for d in range(1, 6)]
    sin_fecha, sin_signo = ["sin fecha", *buena[1:]], ["07/03/2026", *buena[1:8], 64.2]
    ruta = excel(tmp_path / "a.xlsx", [buena, buena, sin_fecha, [None] * 9, sin_signo, *mas])
    datos, avisos = limpieza.leer_excel(ruta)
    assert datos["fila"].tolist() == [2, 6, 7, 8, 9, 10, 11]
    assert avisos == [
        "Fuera del reporte porque no se entiende la fecha: fila 4.",
        "Fuera del reporte porque es una copia exacta de otra: fila 3.",
        "Coordenadas muy lejos del resto, quizá por un signo o un hemisferio olvidado: fila 6."]
    assert limpieza.nombrar_filas(list(range(2, 12))) == "filas 2, 3, 4, 5, 6, 7, 8, 9 y 2 más"


@pytest.mark.parametrize("titulos, filas, mensaje", [
    (["Hora", "Zona"], [["9:00", "Norte"]], "le falta la columna Fecha"),
    (["Nombre", "Valor"], [["a", 1]], "Fecha y Zona"),
    (["Fecha", "Zona"], [["nunca", "Norte"]], "ninguna fila con una fecha")])
def test_archivos_que_no_sirven(tmp_path, titulos, filas, mensaje):
    with pytest.raises(ValueError, match=mensaje):
        limpieza.leer_excel(excel(tmp_path / "a.xlsx", filas, titulos))


def test_archivo_que_no_es_excel(tmp_path):
    (tmp_path / "a.xlsx").write_text("hola")
    with pytest.raises(ValueError, match="No se pudo abrir"):
        limpieza.leer_excel(tmp_path / "a.xlsx")


# Base de datos

def test_guarda_consulta_y_filtra(cargada):
    assert cargada.anios() == [2026, 2025]
    assert cargada.zonas() == ["Centro", "Este", "Norte", "Oeste", "Sur"]
    todas = cargada.visitas()
    algunas = cargada.visitas(anios=[2026], zonas=["Norte", "Sur"], desde=date(2026, 2, 1), hasta=date(2026, 3, 31))
    esperadas = todas[(todas["anio"] == 2026) & todas["zona"].isin(["Norte", "Sur"]) & todas["mes"].isin([2, 3])]
    assert 0 < len(algunas) == len(esperadas) < len(todas)


def test_los_totales_por_periodo_cuadran(cargada):
    todas = cargada.visitas()
    for periodo, largo in (("mes", 12), ("semana", 53)):
        tabla = cargada.por_periodo(periodo, [2025, 2026])
        assert len(tabla) == largo and tabla.to_numpy().sum() == len(todas)
    assert cargada.por_periodo("mes", [2026]).loc[7:, 2026].sum() == 0


def test_volver_a_cargar_reemplaza(cargada):
    antes = len(cargada.visitas())
    cargada.guardar(cargada.visitas().head(10))
    assert len(cargada.visitas()) == 10 < antes


def test_el_fin_de_diciembre_no_cae_en_la_semana_1(tmp_path):
    ruta = excel(tmp_path / "a.xlsx", [["31/12/2025", "Norte"], ["01/01/2026", "Norte"]], ["Fecha", "Zona"])
    datos, _ = limpieza.leer_excel(ruta)
    assert datos["semana"].tolist() == [53, 1]


# Resultados

def test_compara_hasta_el_mismo_dia():
    fechas = pd.to_datetime(["2025-01-10", "2025-02-10", "2025-12-01", "2026-01-05", "2026-01-20", "2026-02-10"])
    datos = pd.DataFrame({"fecha": fechas, "anio": fechas.year}).assign(zona="Norte", dia_semana=1, hora=9, lat=1.0, lon=None)
    r = reporte.resumir(datos, 2026, 2025)
    assert (r["total"], r["previas"], r["cambio"], r["sin_ubicar"]) == (3, 2, 0.5, 3)


def test_reporte_pdf(cargada, tmp_path):
    ruta = tmp_path / "r.pdf"
    reporte.crear(cargada, 2026, 2025, ruta, ["Un aviso con signos raros: $5 al 100 % y $x_1$."])
    contenido = ruta.read_bytes()
    assert contenido.startswith(b"%PDF") and contenido.count(b"/Type /Page\n") + contenido.count(b"/Type /Page ") == 5
    reporte.crear(cargada, 2025, 2024, ruta)  # sin año anterior también funciona
    with pytest.raises(ValueError, match="No hay visitas en 2030"):
        reporte.crear(cargada, 2030, 2029, ruta)


def test_mapa_geojson(cargada, tmp_path):
    datos = cargada.visitas(anios=[2026])
    puntos, sin_ubicar = mapa.exportar(datos, tmp_path / "m.geojson")
    capa = json.loads((tmp_path / "m.geojson").read_text(encoding="utf-8"))
    assert puntos + sin_ubicar == len(datos) and len(capa["features"]) == puntos and sin_ubicar > 0
    longitud, latitud = capa["features"][0]["geometry"]["coordinates"]
    assert -65 < longitud < -63 and -32 < latitud < -31
    assert set(capa["features"][0]["properties"]) == {"fila", "fecha", *mapa.CAMPOS}


def test_linea_de_comandos(tmp_path, monkeypatch, capsys):
    monkeypatch.setenv("BASE_DATOS", f"sqlite:///{tmp_path / 'c.db'}")
    monkeypatch.chdir(tmp_path)
    assert __main__.main(["--ejemplo", "e.xlsx"]) == 0
    assert __main__.main(["e.xlsx", "--pdf", "r.pdf", "--mapa", "m.geojson"]) == 0
    assert (tmp_path / "r.pdf").exists() and "visitas leídas" in capsys.readouterr().out
    assert __main__.main(["no_existe.xlsx", "--pdf", "r.pdf"]) == 1
    assert "No se pudo abrir" in capsys.readouterr().err


# Ventana

def test_ventana_completa(tmp_path, monkeypatch):
    tk = pytest.importorskip("tkinter")
    from excel_a_reporte import ventana
    try:
        raiz = ventana.crear_raiz()
    except tk.TclError:
        pytest.skip("no hay pantalla")
    mensajes = []
    for tipo in ("showinfo", "showerror"):
        monkeypatch.setattr(ventana.messagebox, tipo, lambda titulo, texto: mensajes.append((titulo, texto)))
    monkeypatch.setattr(ventana.filedialog, "asksaveasfilename", lambda initialfile, **_: str(tmp_path / initialfile))

    def esperar(condicion):
        limite = time.time() + 20
        while not condicion() and time.time() < limite:
            raiz.update()
            time.sleep(0.02)
        assert condicion()

    try:
        v = ventana.Ventana(raiz, Base(f"sqlite:///{tmp_path / 'v.db'}"))
        v.abrir(str(tmp_path / "no_existe.xlsx"))
        esperar(lambda: mensajes)
        assert mensajes.pop()[0] == "No se cargó el Excel"

        ejemplo.crear(tmp_path / "mis visitas.xlsx", hoy=date(2026, 6, 30))
        v.abrir(str(tmp_path / "mis visitas.xlsx"))
        esperar(v.anio.get)
        assert v.anios() == (2025, 2026) and "visitas cargadas" in v.zona.cget("text")

        todas = len(v.del_mapa())
        v.lista_zonas.selection_set(0)
        v.mes_hasta.set("Mar")
        v.dibujar_mapa()
        assert 0 < len(v.del_mapa()) < todas
        v.guardar_mapa()
        v.guardar_pdf()
        assert [titulo for titulo, _ in mensajes] == ["Listo", "Listo"]
        assert (tmp_path / "Visitas 2026.pdf").exists() and (tmp_path / "Visitas 2026.geojson").exists()
    finally:
        raiz.destroy()
