"""Ventana del programa: arrastrar el Excel, ver los gráficos y guardar los resultados."""

import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure

from . import graficos, limpieza, mapa, reporte
from .graficos import ACTUAL, MESES, SUAVE, TINTA

LADO, LADO_CLARO, FONDO, BORDE = "#17324d", "#24476a", "#f3f6f8", "#c3d0db"
LETRA = "Segoe UI"
VACIO = "Arrastra aquí tu Excel\no haz clic para buscarlo"


def crear_raiz():
    """Usa la ventana que acepta archivos arrastrados, si está disponible."""
    try:
        from tkinterdnd2 import TkinterDnD
        return TkinterDnD.Tk()
    except (ImportError, RuntimeError):
        return tk.Tk()


class Ventana:
    def __init__(self, raiz, base):
        self.raiz, self.base = raiz, base
        self.avisos, self.cola = [], queue.Queue()
        self.anio, self.anterior = tk.StringVar(), tk.StringVar()
        raiz.title("Excel a reporte")
        raiz.geometry("1240x780")
        raiz.minsize(980, 640)
        raiz.configure(bg=FONDO)
        self._estilos()
        self._panel_izquierdo()
        self._panel_derecho()
        raiz.after(80, self._revisar_cola)

    # Armado

    def _estilos(self):
        estilo = ttk.Style(self.raiz)
        estilo.theme_use("clam")
        borde = {"bordercolor": BORDE, "lightcolor": "white", "darkcolor": "white"}
        estilo.configure(".", font=(LETRA, 11), background=FONDO, foreground=TINTA, **borde)
        estilo.configure("TNotebook", tabmargins=(0, 0, 0, 0))
        estilo.configure("TNotebook.Tab", padding=(16, 8), background=FONDO, lightcolor=FONDO)
        estilo.map("TNotebook.Tab", background=[("selected", "white")], foreground=[("selected", ACTUAL)],
                   padding=[("selected", (16, 8))], expand=[("selected", (0, 0, 0, 0))], lightcolor=[("selected", "white")])
        estilo.configure("Hoja.TFrame", background="white")
        estilo.configure("Hoja.TLabel", background="white")
        estilo.configure("TButton", padding=(14, 8), background="white", foreground=ACTUAL)
        estilo.configure("Principal.TButton", background=ACTUAL, foreground="white", bordercolor=ACTUAL, lightcolor=ACTUAL,
                         darkcolor=ACTUAL)
        apagado = [("disabled", "#b4c3d0"), ("active", "#2577b3")]
        estilo.map("Principal.TButton", background=apagado, bordercolor=apagado, lightcolor=apagado, darkcolor=apagado,
                   foreground=[("disabled", "white")])
        estilo.configure("TCombobox", padding=5, arrowsize=14)
        estilo.map("TCombobox", fieldbackground=[("readonly", "white"), ("disabled", FONDO)], background=[("readonly", "white")],
                   selectbackground=[("readonly", "white")], selectforeground=[("readonly", TINTA)])

    def _panel_izquierdo(self):
        lado = tk.Frame(self.raiz, bg=LADO, width=310)
        lado.pack(side="left", fill="y")
        lado.pack_propagate(False)
        titulo = tk.Label(lado, text="Excel a reporte", bg=LADO, fg="white", font=(LETRA, 16, "bold"))
        titulo.pack(anchor="w", padx=22, pady=(24, 18))

        self.zona = tk.Label(lado, text=VACIO, bg=LADO_CLARO, fg="white", font=(LETRA, 11), height=6, wraplength=240,
                             cursor="hand2", takefocus=True)
        self.zona.pack(fill="x", padx=22)
        for evento in ("<Button-1>", "<Return>", "<space>"):
            self.zona.bind(evento, lambda _: self.buscar())
        if hasattr(self.zona, "drop_target_register"):
            self.zona.drop_target_register("DND_Files")
            self.zona.dnd_bind("<<Drop>>", lambda e: self.abrir(self.raiz.tk.splitlist(e.data)[0]))

        self.titulo_avisos = tk.Label(lado, bg=LADO, fg="white", font=(LETRA, 12, "bold"))
        self.titulo_avisos.pack(anchor="w", padx=22, pady=(26, 6))
        self.texto_avisos = tk.Text(lado, bg=LADO, fg="#c9d8e6", font=(LETRA, 10), wrap="word", bd=0, highlightthickness=0,
                                    spacing3=9, state="disabled", width=10)
        self.texto_avisos.pack(fill="both", expand=True, padx=22, pady=(0, 18))

    def _panel_derecho(self):
        derecha = ttk.Frame(self.raiz, padding=(22, 18))
        derecha.pack(side="left", fill="both", expand=True)
        barra = ttk.Frame(derecha)
        barra.pack(fill="x", pady=(0, 14))
        ttk.Label(barra, text="Año").pack(side="left", padx=(0, 8))
        self.lista_anio = ttk.Combobox(barra, textvariable=self.anio, state="disabled", width=7)
        self.lista_anio.pack(side="left")
        ttk.Label(barra, text="comparado con").pack(side="left", padx=8)
        self.lista_anterior = ttk.Combobox(barra, textvariable=self.anterior, state="disabled", width=7)
        self.lista_anterior.pack(side="left")
        for lista in (self.lista_anio, self.lista_anterior):
            lista.bind("<<ComboboxSelected>>", lambda _: self.dibujar())
        self.boton_pdf = ttk.Button(barra, text="Guardar reporte PDF", style="Principal.TButton", state="disabled",
                                    command=self.guardar_pdf)
        self.boton_pdf.pack(side="right")

        self.pestanas = ttk.Notebook(derecha)
        self.pestanas.pack(fill="both", expand=True)
        self.lienzos = {}
        for nombre in ("Meses", "Semanas", "Zonas y tipos", "Días y horas", "Mapa"):
            hoja = ttk.Frame(self.pestanas, style="Hoja.TFrame", padding=10)
            self.pestanas.add(hoja, text=nombre)
            if nombre == "Mapa":
                self._filtros_del_mapa(hoja)
            figura = Figure(figsize=(8, 5), dpi=96, layout="constrained")
            lienzo = FigureCanvasTkAgg(figura, master=hoja)
            lienzo.get_tk_widget().pack(fill="both", expand=True)
            self.lienzos[nombre] = lienzo
        self._mensaje("Aquí verás los gráficos cuando cargues un Excel")

    def _filtros_del_mapa(self, hoja):
        lado = ttk.Frame(hoja, style="Hoja.TFrame", padding=(6, 6, 16, 6))
        lado.pack(side="left", fill="y")
        ttk.Label(lado, text="Zonas", style="Hoja.TLabel").pack(anchor="w")
        self.lista_zonas = tk.Listbox(lado, selectmode="multiple", exportselection=False, height=9, width=20, bd=0,
                                      font=(LETRA, 11), highlightthickness=1, highlightbackground=BORDE,
                                      selectbackground=ACTUAL, selectforeground="white", activestyle="none")
        self.lista_zonas.pack(pady=(4, 2))
        ttk.Label(lado, text="Sin elegir, salen todas", style="Hoja.TLabel", foreground=SUAVE, font=(LETRA, 10)).pack(anchor="w")
        self.mes_desde, self.mes_hasta = tk.StringVar(value=MESES[0]), tk.StringVar(value=MESES[-1])
        for nombre, variable in (("Desde", self.mes_desde), ("Hasta", self.mes_hasta)):
            ttk.Label(lado, text=nombre, style="Hoja.TLabel").pack(anchor="w", pady=(14, 4))
            lista = ttk.Combobox(lado, textvariable=variable, values=MESES, state="readonly", width=8)
            lista.pack(anchor="w")
            lista.bind("<<ComboboxSelected>>", lambda _: self.dibujar_mapa())
        self.lista_zonas.bind("<<ListboxSelect>>", lambda _: self.dibujar_mapa())
        self.boton_mapa = ttk.Button(lado, text="Guardar capa QGIS", state="disabled", command=self.guardar_mapa)
        self.boton_mapa.pack(anchor="w", pady=(24, 0))

    # Carga del Excel

    def buscar(self):
        ruta = filedialog.askopenfilename(title="Elige el Excel", filetypes=[("Excel", "*.xlsx")])
        if ruta:
            self.abrir(ruta)

    def abrir(self, ruta):
        """Lee el archivo en otro hilo para que la ventana no se congele."""
        self.zona.configure(text=f"Leyendo {Path(ruta).name}…")

        def trabajar():
            try:
                datos, avisos = limpieza.leer_excel(ruta)
                self.base.guardar(datos)
                self.cola.put((Path(ruta).name, len(datos), avisos))
            except Exception as error:  # cualquier fallo debe verse en la ventana
                self.cola.put(error)
        threading.Thread(target=trabajar, daemon=True).start()

    def _revisar_cola(self):
        try:
            resultado = self.cola.get_nowait()
        except queue.Empty:
            pass
        else:
            if isinstance(resultado, Exception):
                self.zona.configure(text=VACIO)
                messagebox.showerror("No se cargó el Excel", str(resultado))
            else:
                self.mostrar(*resultado)
        self.raiz.after(80, self._revisar_cola)

    def mostrar(self, nombre, cantidad, avisos):
        self.avisos = avisos
        self.zona.configure(text=f"{nombre}\n{cantidad} visitas cargadas\n\nArrastra otro para reemplazarlo")
        self.titulo_avisos.configure(text="Revisa en tu Excel" if avisos else "Todo se leyó bien")
        self.texto_avisos.configure(state="normal")
        self.texto_avisos.delete("1.0", "end")
        self.texto_avisos.insert("1.0", "\n".join(avisos))
        self.texto_avisos.configure(state="disabled")

        anios = self.base.anios()
        for lista in (self.lista_anio, self.lista_anterior):
            lista.configure(values=anios, state="readonly")
        self.anio.set(anios[0])
        self.anterior.set(anios[1] if len(anios) > 1 else anios[0] - 1)
        self.lista_zonas.delete(0, "end")
        self.lista_zonas.insert("end", *self.base.zonas())
        for boton in (self.boton_pdf, self.boton_mapa):
            boton.configure(state="normal")
        self.dibujar()

    # Gráficos

    def _mensaje(self, texto):
        for lienzo in self.lienzos.values():
            lienzo.figure.clear()
            lienzo.figure.text(0.5, 0.5, texto, ha="center", color=SUAVE, fontsize=12)
            lienzo.draw_idle()

    def _dibujar_en(self, nombre, *funciones):
        figura = self.lienzos[nombre].figure
        figura.clear()
        for ax, funcion in zip(figura.subplots(len(funciones), 1, squeeze=False)[:, 0], funciones, strict=True):
            funcion(ax)
        self.lienzos[nombre].draw_idle()

    def anios(self):
        return int(self.anterior.get()), int(self.anio.get())

    def dibujar(self):
        anterior, anio = self.anios()
        anios = [anio] if anterior == anio else [anterior, anio]
        datos = self.base.visitas(anios=[anio])
        ultima = (datos["fecha"].max().day_of_year - 1) // 7 + 1
        self._dibujar_en("Meses", lambda ax: graficos.meses(ax, self.base.por_periodo("mes", anios)))
        self._dibujar_en("Semanas", lambda ax: graficos.semanas(ax, self.base.por_periodo("semana", anios), hasta=ultima))
        self._dibujar_en("Zonas y tipos", lambda ax: graficos.ranking(ax, datos["zona"], f"Zonas en {anio}"),
                         lambda ax: graficos.ranking(ax, datos["tipo"], f"Tipos de visita en {anio}"))
        self._dibujar_en("Días y horas", lambda ax: graficos.calor(ax, datos), lambda ax: graficos.duracion(ax, datos))
        self.dibujar_mapa()

    def del_mapa(self):
        """Visitas del año elegido que cumplen los filtros de la pestaña Mapa."""
        datos = self.base.visitas(anios=[int(self.anio.get())],
                                  zonas=[self.lista_zonas.get(i) for i in self.lista_zonas.curselection()])
        desde, hasta = (MESES.index(v.get()) + 1 for v in (self.mes_desde, self.mes_hasta))
        return datos[datos["mes"].between(desde, hasta)]

    def dibujar_mapa(self):
        if self.anio.get():
            datos = self.del_mapa()
            self._dibujar_en("Mapa", lambda ax: graficos.puntos(ax, datos))

    # Resultados

    def guardar_pdf(self):
        anterior, anio = self.anios()
        if anterior == anio:
            messagebox.showinfo("Elige dos años", "El reporte compara dos años distintos.")
            return
        self._guardar(f"Visitas {anio}.pdf", "PDF", lambda ruta: reporte.crear(self.base, anio, anterior, ruta, self.avisos))

    def guardar_mapa(self):
        def crear(ruta):
            puntos, sin_ubicar = mapa.exportar(self.del_mapa(), ruta)
            return f"\n\n{puntos} puntos. {sin_ubicar} visitas no tienen coordenadas y quedaron fuera."
        self._guardar(f"Visitas {self.anio.get()}.geojson", "GeoJSON", crear)

    def _guardar(self, nombre, tipo, crear):
        extension = Path(nombre).suffix
        ruta = filedialog.asksaveasfilename(title="Guardar", initialfile=nombre, defaultextension=extension,
                                            filetypes=[(tipo, "*" + extension)])
        if not ruta:
            return
        try:
            detalle = crear(ruta) or ""
        except (OSError, ValueError) as error:
            messagebox.showerror("No se guardó", f"{error}\n\nSi el archivo está abierto, ciérralo e inténtalo otra vez.")
        else:
            messagebox.showinfo("Listo", f"Guardado en:\n{ruta}{detalle}")


def abrir(base, ruta=None):
    raiz = crear_raiz()
    ventana = Ventana(raiz, base)
    if ruta:
        ventana.abrir(ruta)
    raiz.mainloop()
