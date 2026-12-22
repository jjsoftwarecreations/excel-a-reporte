# Excel a reporte

[![pruebas](https://github.com/jjsoftwarecreations/excel-a-reporte/actions/workflows/pruebas.yml/badge.svg)](https://github.com/jjsoftwarecreations/excel-a-reporte/actions/workflows/pruebas.yml)

Programa de escritorio que toma un Excel llenado a mano, lo ordena y lo convierte en gráficos, un reporte PDF y un mapa para QGIS.

**Turns messy, hand-filled spreadsheets into charts, a PDF report and a map.** [More in English](#in-english)

![Demostración: un Excel llenado a mano se convierte en gráficos, mapa y reporte PDF](docs/demo.gif)

## El problema que resuelve

Cuando varias personas llenan el mismo Excel, cada una escribe a su manera: `14:30`, `14H30` y `2:30 pm`; `Norte`, `NORTE` y ` norte `; `-31.4167` y `31°25'0"S`. Con datos así, cualquier conteo sale mal.

El programa entiende esas formas, las unifica y avisa lo que no pudo leer, con el número de fila para corregirlo en el Excel.

## Qué hace

- Reconoce las columnas aunque cambien de orden o de nombre, y aunque haya un título arriba.
- Lee fechas, horas y coordenadas escritas de distintas maneras.
- Aparta las filas repetidas o sin fecha y dice cuáles son.
- Advierte las coordenadas que cayeron muy lejos, casi siempre por un signo olvidado.
- Compara un año con otro hasta el mismo día, para que un año incompleto no parezca una caída.
- Guarda el resultado en SQLite o en SQL Server.

![Cuatro páginas del reporte PDF](docs/reporte.png)

[Ver el reporte completo en PDF](docs/reporte-de-ejemplo.pdf)

![Vista previa del mapa, con filtros por zona y por mes](docs/mapa.png)

## Pruébalo

En Windows, con Python 3.11 o superior instalado, abre `ejecutar.bat` y arrastra `ejemplos/visitas.xlsx` a la ventana.

En cualquier sistema:

```bash
git clone https://github.com/jjsoftwarecreations/excel-a-reporte
cd excel-a-reporte
pip install .
python -m excel_a_reporte
```

También funciona sin ventana, por ejemplo para generar el reporte cada lunes:

```bash
python -m excel_a_reporte ejemplos/visitas.xlsx --pdf reporte.pdf --mapa visitas.geojson
```

### Guardar en SQL Server

Instala el conector con `pip install ".[sqlserver]"` y define la conexión:

```powershell
$env:BASE_DATOS = "mssql+pyodbc://localhost/Visitas?driver=ODBC+Driver+17+for+SQL+Server&trusted_connection=yes"
```

Sin esa variable se usa un archivo SQLite dentro de tu carpeta personal, en `Excel a reporte`. Cada Excel que cargas reemplaza la tabla `visitas`.

## Columnas del Excel

Solo **Fecha** y **Zona** son obligatorias.

| Columna | Otros nombres que reconoce |
|---|---|
| Fecha | Fecha visita, Día |
| Hora | Hora visita, Hora inicio |
| Zona | Distrito, Región |
| Barrio | Sector, Localidad |
| Tipo de visita | Tipo, Motivo |
| Técnico | Responsable, Encargado |
| Duración | Duración (min), Minutos |
| Latitud y Longitud | Lat, Long, Lon |

## Cómo está organizado

```
excel_a_reporte/limpieza.py   Lee el Excel y lo ordena
excel_a_reporte/base.py       Guarda y consulta
excel_a_reporte/graficos.py   Gráficos de la ventana y del PDF
excel_a_reporte/reporte.py    Reporte PDF
excel_a_reporte/mapa.py       Capa GeoJSON para QGIS
excel_a_reporte/ventana.py    Ventana
excel_a_reporte/ejemplo.py    Crea el Excel inventado
```

## Pruebas

```bash
pip install -e ".[dev]"
pytest
```

Cubren más de cuarenta formas de escribir fechas, horas y coordenadas, además del reporte, el mapa y la ventana. En GitHub corren en Windows y en Linux, y las consultas también se prueban contra un SQL Server real.

## In English

Desktop tool that turns a messy, hand-filled spreadsheet into charts, a PDF report and a map layer for QGIS. It understands mixed date, time and coordinate formats, merges spelling variants, and lists every row it could not read. Built with Python, pandas, matplotlib and SQLAlchemy (SQLite or SQL Server). All sample data is made up.

---

© 2026 JJ Software Creations. Código publicado como muestra de trabajo. Todos los derechos reservados.
