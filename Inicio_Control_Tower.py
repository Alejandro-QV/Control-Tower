
import os
import sys
import subprocess
import tkinter as tk
from tkinter import messagebox, scrolledtext
from pathlib import Path
from datetime import datetime

from openpyxl import load_workbook


if getattr(sys, "frozen", False):
    CARPETA = Path(sys.executable).resolve().parent
    ARCHIVO_TTII = CARPETA / "MODULOS" / "TTII" / "Reporte_TTII.exe"
    ARCHIVO_TTNN = CARPETA / "MODULOS" / "TTNN" / "Reporte_TTNN.exe"
else:
    CARPETA = Path(__file__).resolve().parent
    ARCHIVO_TTII = CARPETA / "MODULOS" / "TTII" / "Automatizacion_Reporte_TTII.py"
    ARCHIVO_TTNN = CARPETA / "MODULOS" / "TTNN" / "Automatizacion_Reporte_TTNN.py"

CARPETA_REPORTES = CARPETA / "REPORTES"
CARPETA_TTII = CARPETA_REPORTES / "TTII"
CARPETA_TTNN = CARPETA_REPORTES / "CLASIFICADOS"

CARPETA_LOGS = CARPETA / "LOGS"
ARCHIVO_LOG = CARPETA_LOGS / "control_tower.log"

COLOR_FONDO = "#0B1120"
COLOR_PANEL = "#111C30"
COLOR_TARJETA = "#17243A"
COLOR_BORDE = "#263A56"
COLOR_TEXTO = "#F1F5F9"
COLOR_SECUNDARIO = "#91A4BC"
COLOR_AZUL = "#2389FF"
COLOR_VERDE = "#12B886"
COLOR_ROJO = "#F87171"
COLOR_BOTON = "#203653"


class ControlTower:

    def __init__(self, root):

        self.root = root

        self.procesos = {
            "TTII": None,
            "TTNN": None
        }

        self.datos = {
            "TTII": {
                "archivo": None,
                "fecha": None,
                "registros": 0
            },
            "TTNN": {
                "archivo": None,
                "fecha": None,
                "registros": 0
            }
        }

        self.ultimo_log = 0

        self.root.title(
            "CONTROL TOWER | Logistics Automation System"
        )

        self.root.geometry("1200x850")
        self.root.minsize(1050, 760)
        self.root.configure(bg=COLOR_FONDO)

        CARPETA_LOGS.mkdir(
            parents=True,
            exist_ok=True
        )

        self.construir_interfaz()
        self.actualizar_dashboard()
        self.actualizar_consola()

        self.registrar_log(
            "CONTROL TOWER iniciado correctamente."
        )

        self.root.after(
            1000,
            self.verificar_procesos
        )

        self.root.after(
            30000,
            self.actualizacion_automatica
        )

        self.root.after(
            1000,
            self.actualizar_consola
        )

    def construir_interfaz(self):

        principal = tk.Frame(
            self.root,
            bg=COLOR_FONDO
        )

        principal.pack(
            fill="both",
            expand=True,
            padx=28,
            pady=20
        )

        principal.grid_columnconfigure(
            0,
            weight=1
        )

        principal.grid_rowconfigure(
            5,
            weight=1
        )

        encabezado = tk.Frame(
            principal,
            bg=COLOR_FONDO
        )

        encabezado.grid(
            row=0,
            column=0,
            sticky="ew",
            pady=(0, 15)
        )

        bloque_titulo = tk.Frame(
            encabezado,
            bg=COLOR_FONDO
        )

        bloque_titulo.pack(
            side="left",
            anchor="w"
        )

        tk.Label(
            bloque_titulo,
            text="CONTROL TOWER",
            font=("Segoe UI", 26, "bold"),
            fg=COLOR_TEXTO,
            bg=COLOR_FONDO
        ).pack(anchor="w")

        tk.Label(
            bloque_titulo,
            text="LOGISTICS AUTOMATION SYSTEM",
            font=("Segoe UI", 9, "bold"),
            fg=COLOR_AZUL,
            bg=COLOR_FONDO
        ).pack(anchor="w")

        bloque_estado = tk.Frame(
            encabezado,
            bg=COLOR_FONDO
        )

        bloque_estado.pack(
            side="right",
            anchor="e"
        )

        self.lbl_estado_sistema = tk.Label(
            bloque_estado,
            text="● SISTEMA OPERATIVO",
            font=("Segoe UI", 9, "bold"),
            fg=COLOR_VERDE,
            bg=COLOR_FONDO
        )

        self.lbl_estado_sistema.pack(anchor="e")

        self.lbl_actualizacion = tk.Label(
            bloque_estado,
            text="Actualizando información...",
            font=("Segoe UI", 8),
            fg=COLOR_SECUNDARIO,
            bg=COLOR_FONDO
        )

        self.lbl_actualizacion.pack(
            anchor="e",
            pady=(5, 0)
        )

        tk.Frame(
            principal,
            bg=COLOR_BORDE,
            height=2
        ).grid(
            row=1,
            column=0,
            sticky="ew",
            pady=(0, 15)
        )

        titulo_modulos = tk.Frame(
            principal,
            bg=COLOR_FONDO
        )

        titulo_modulos.grid(
            row=2,
            column=0,
            sticky="ew",
            pady=(0, 9)
        )

        tk.Label(
            titulo_modulos,
            text="MÓDULOS DE AUTOMATIZACIÓN",
            font=("Segoe UI", 13, "bold"),
            fg=COLOR_TEXTO,
            bg=COLOR_FONDO
        ).pack(anchor="w")

        tk.Label(
            titulo_modulos,
            text="Selecciona el proceso que deseas ejecutar",
            font=("Segoe UI", 9),
            fg=COLOR_SECUNDARIO,
            bg=COLOR_FONDO
        ).pack(
            anchor="w",
            pady=(3, 0)
        )

        self.construir_modulos(principal)

        titulo_resumen = tk.Frame(
            principal,
            bg=COLOR_FONDO
        )

        titulo_resumen.grid(
            row=4,
            column=0,
            sticky="ew",
            pady=(16, 9)
        )

        tk.Label(
            titulo_resumen,
            text="RESUMEN OPERATIVO",
            font=("Segoe UI", 13, "bold"),
            fg=COLOR_TEXTO,
            bg=COLOR_FONDO
        ).pack(anchor="w")

        tk.Label(
            titulo_resumen,
            text="Indicadores de los últimos reportes generados",
            font=("Segoe UI", 9),
            fg=COLOR_SECUNDARIO,
            bg=COLOR_FONDO
        ).pack(
            anchor="w",
            pady=(3, 0)
        )

        contenido_inferior = tk.Frame(
            principal,
            bg=COLOR_FONDO
        )

        contenido_inferior.grid(
            row=5,
            column=0,
            sticky="nsew"
        )

        contenido_inferior.grid_columnconfigure(
            0,
            weight=1
        )

        contenido_inferior.grid_rowconfigure(
            1,
            weight=1
        )

        self.construir_kpis(contenido_inferior)
        self.construir_grafica(contenido_inferior)
        self.construir_consola(contenido_inferior)

        pie = tk.Frame(
            principal,
            bg=COLOR_FONDO
        )

        pie.grid(
            row=6,
            column=0,
            sticky="ew",
            pady=(12, 0)
        )

        tk.Label(
            pie,
            text="CONTROL TOWER  |  SUPPLY CHAIN AUTOMATION",
            font=("Segoe UI", 8, "bold"),
            fg=COLOR_SECUNDARIO,
            bg=COLOR_FONDO
        ).pack(side="left")

        tk.Button(
            pie,
            text="ABRIR CARPETA DE REPORTES",
            command=self.abrir_carpeta_reportes,
            font=("Segoe UI", 8, "bold"),
            fg=COLOR_SECUNDARIO,
            bg=COLOR_FONDO,
            activebackground=COLOR_PANEL,
            activeforeground=COLOR_TEXTO,
            relief="flat",
            cursor="hand2",
            bd=0
        ).pack(side="right")

    def construir_modulos(self, padre):

        contenedor = tk.Frame(
            padre,
            bg=COLOR_FONDO
        )

        contenedor.grid(
            row=3,
            column=0,
            sticky="ew"
        )

        contenedor.grid_columnconfigure(
            0,
            weight=1
        )

        contenedor.grid_columnconfigure(
            1,
            weight=1
        )

        self.etiquetas_modulo = {}
        self.botones_modulo = {}

        self.crear_tarjeta_modulo(
            contenedor,
            0,
            "01",
            "REPORTE TTII",
            "TRASLADOS INTERNOS",
            "Automatización y generación del reporte de traslados internos.",
            COLOR_VERDE,
            self.abrir_ttii,
            "TTII"
        )

        self.crear_tarjeta_modulo(
            contenedor,
            1,
            "02",
            "REPORTE TTNN",
            "TRASLADOS NACIONALES",
            "Descarga SAP, cruce RECO y clasificación de pendientes.",
            COLOR_AZUL,
            self.abrir_ttnn,
            "TTNN"
        )

    def crear_tarjeta_modulo(
        self,
        padre,
        columna,
        numero,
        titulo,
        subtitulo,
        descripcion,
        color,
        comando,
        modulo
    ):

        tarjeta = tk.Frame(
            padre,
            bg=COLOR_TARJETA,
            highlightbackground=COLOR_BORDE,
            highlightthickness=1
        )

        tarjeta.grid(
            row=0,
            column=columna,
            sticky="nsew",
            padx=(0, 7) if columna == 0 else (7, 0)
        )

        contenido = tk.Frame(
            tarjeta,
            bg=COLOR_TARJETA
        )

        contenido.pack(
            fill="both",
            expand=True,
            padx=17,
            pady=13
        )

        superior = tk.Frame(
            contenido,
            bg=COLOR_TARJETA
        )

        superior.pack(fill="x")

        tk.Label(
            superior,
            text=f"{numero}  {titulo}",
            font=("Segoe UI", 14, "bold"),
            fg=COLOR_TEXTO,
            bg=COLOR_TARJETA
        ).pack(side="left")

        tk.Label(
            superior,
            text=subtitulo,
            font=("Segoe UI", 8, "bold"),
            fg=color,
            bg=COLOR_TARJETA
        ).pack(side="right")

        tk.Label(
            contenido,
            text=descripcion,
            font=("Segoe UI", 9),
            fg=COLOR_SECUNDARIO,
            bg=COLOR_TARJETA,
            wraplength=470,
            justify="left"
        ).pack(
            anchor="w",
            pady=(7, 5)
        )

        self.etiquetas_modulo[modulo] = tk.Label(
            contenido,
            text="Sin reporte detectado",
            font=("Segoe UI", 8),
            fg=COLOR_SECUNDARIO,
            bg=COLOR_TARJETA
        )

        self.etiquetas_modulo[modulo].pack(
            anchor="w"
        )

        boton = tk.Button(
            contenido,
            text="EJECUTAR MÓDULO  →",
            command=comando,
            font=("Segoe UI", 9, "bold"),
            fg=COLOR_TEXTO,
            bg=COLOR_BOTON,
            activebackground=color,
            activeforeground="#FFFFFF",
            relief="flat",
            cursor="hand2",
            padx=12,
            pady=9,
            bd=0
        )

        boton.pack(
            fill="x",
            pady=(9, 0)
        )

        boton.bind(
            "<Enter>",
            lambda evento, b=boton, c=color:
                b.config(bg=c)
                if b["state"] == "normal" else None
        )

        boton.bind(
            "<Leave>",
            lambda evento, b=boton:
                b.config(bg=COLOR_BOTON)
                if b["state"] == "normal" else None
        )

        self.botones_modulo[modulo] = boton

    def construir_kpis(self, padre):

        contenedor = tk.Frame(
            padre,
            bg=COLOR_FONDO
        )

        contenedor.grid(
            row=0,
            column=0,
            sticky="ew",
            pady=(0, 12)
        )

        for columna in range(3):
            contenedor.grid_columnconfigure(
                columna,
                weight=1
            )

        self.kpi_reportes = self.crear_kpi(
            contenedor,
            0,
            "REPORTES DISPONIBLES",
            "0",
            COLOR_AZUL
        )

        self.kpi_ttii = self.crear_kpi(
            contenedor,
            1,
            "REGISTROS TTII",
            "0",
            COLOR_VERDE
        )

        self.kpi_ttnn = self.crear_kpi(
            contenedor,
            2,
            "REGISTROS TTNN",
            "0",
            COLOR_AZUL
        )

    def crear_kpi(
        self,
        padre,
        columna,
        titulo,
        valor,
        color
    ):

        tarjeta = tk.Frame(
            padre,
            bg=COLOR_TARJETA,
            highlightbackground=COLOR_BORDE,
            highlightthickness=1
        )

        tarjeta.grid(
            row=0,
            column=columna,
            sticky="nsew",
            padx=(0, 7) if columna == 0 else (7, 0) if columna == 2 else 7
        )

        tk.Label(
            tarjeta,
            text=titulo,
            font=("Segoe UI", 8, "bold"),
            fg=COLOR_SECUNDARIO,
            bg=COLOR_TARJETA
        ).pack(
            anchor="w",
            padx=15,
            pady=(10, 3)
        )

        etiqueta = tk.Label(
            tarjeta,
            text=valor,
            font=("Segoe UI", 21, "bold"),
            fg=color,
            bg=COLOR_TARJETA
        )

        etiqueta.pack(
            anchor="w",
            padx=15,
            pady=(0, 9)
        )

        return etiqueta

    def construir_grafica(self, padre):

        tarjeta = tk.Frame(
            padre,
            bg=COLOR_PANEL,
            highlightbackground=COLOR_BORDE,
            highlightthickness=1
        )

        tarjeta.grid(
            row=1,
            column=0,
            sticky="nsew",
            pady=(0, 12)
        )

        tarjeta.grid_columnconfigure(
            0,
            weight=1
        )

        tarjeta.grid_rowconfigure(
            1,
            weight=1
        )

        tk.Label(
            tarjeta,
            text="REGISTROS POR MÓDULO",
            font=("Segoe UI", 9, "bold"),
            fg=COLOR_TEXTO,
            bg=COLOR_PANEL
        ).grid(
            row=0,
            column=0,
            sticky="w",
            padx=15,
            pady=(10, 0)
        )

        self.canvas_grafica = tk.Canvas(
            tarjeta,
            bg=COLOR_PANEL,
            highlightthickness=0,
            height=150
        )

        self.canvas_grafica.grid(
            row=1,
            column=0,
            sticky="nsew",
            padx=10,
            pady=5
        )

        self.canvas_grafica.bind(
            "<Configure>",
            lambda evento: self.dibujar_grafica()
        )

    def construir_consola(self, padre):

        tarjeta = tk.Frame(
            padre,
            bg=COLOR_PANEL,
            highlightbackground=COLOR_BORDE,
            highlightthickness=1,
            height=125
        )

        tarjeta.grid(
            row=2,
            column=0,
            sticky="ew"
        )

        tarjeta.grid_propagate(False)

        cabecera = tk.Frame(
            tarjeta,
            bg=COLOR_PANEL
        )

        cabecera.pack(
            fill="x",
            padx=13,
            pady=(8, 4)
        )

        tk.Label(
            cabecera,
            text="REGISTRO DE ACTIVIDAD",
            font=("Segoe UI", 8, "bold"),
            fg=COLOR_TEXTO,
            bg=COLOR_PANEL
        ).pack(side="left")

        tk.Label(
            cabecera,
            text="SYSTEM LOG",
            font=("Segoe UI", 8, "bold"),
            fg=COLOR_VERDE,
            bg=COLOR_PANEL
        ).pack(side="right")

        self.consola = scrolledtext.ScrolledText(
            tarjeta,
            bg="#080F19",
            fg="#C7D5E5",
            insertbackground=COLOR_TEXTO,
            selectbackground="#24415D",
            font=("Cascadia Code", 8),
            relief="flat",
            borderwidth=0,
            wrap="word",
            padx=9,
            pady=5,
            state="disabled"
        )

        self.consola.pack(
            fill="both",
            expand=True,
            padx=9,
            pady=(0, 8)
        )

    def registrar_log(self, mensaje):

        CARPETA_LOGS.mkdir(
            parents=True,
            exist_ok=True
        )

        fecha = datetime.now().strftime(
            "%H:%M:%S"
        )

        with open(
            ARCHIVO_LOG,
            "a",
            encoding="utf-8"
        ) as archivo:

            archivo.write(
                f"[{fecha}] {mensaje}\n"
            )

    def actualizar_consola(self):

        try:

            if ARCHIVO_LOG.exists():

                with open(
                    ARCHIVO_LOG,
                    "r",
                    encoding="utf-8",
                    errors="replace"
                ) as archivo:

                    archivo.seek(
                        self.ultimo_log
                    )

                    nuevas_lineas = archivo.readlines()

                    self.ultimo_log = archivo.tell()

                if nuevas_lineas:

                    self.consola.configure(
                        state="normal"
                    )

                    for linea in nuevas_lineas:

                        linea = linea.rstrip("\r\n")

                        if linea:
                            self.consola.insert(
                                "end",
                                linea + "\n"
                            )

                    self.consola.see("end")

                    self.consola.configure(
                        state="disabled"
                    )

        except OSError:
            pass

        self.root.after(
            1000,
            self.actualizar_consola
        )

    def contar_registros_excel(self, archivo):

        libro = load_workbook(
            archivo,
            read_only=True,
            data_only=True
        )

        try:

            if "Datos TTII" in libro.sheetnames:
                hoja = libro["Datos TTII"]

            elif "VL06F Clasificado" in libro.sheetnames:
                hoja = libro["VL06F Clasificado"]

            else:
                hoja = libro[libro.sheetnames[0]]

            cantidad = 0

            for indice, fila in enumerate(
                hoja.iter_rows(values_only=True)
            ):

                if indice == 0:
                    continue

                if any(
                    valor is not None and str(valor).strip()
                    for valor in fila
                ):
                    cantidad += 1

            return cantidad

        finally:
            libro.close()

    def obtener_ultimo_reporte(
        self,
        carpeta,
        patron_final=False
    ):

        if not carpeta.exists():
            return None

        archivos = []

        for archivo in carpeta.glob("*.xlsx"):

            if archivo.name.startswith("~$"):
                continue

            if (
                patron_final
                and not archivo.stem.endswith("_FINAL")
            ):
                continue

            try:

                if archivo.stat().st_size > 0:
                    archivos.append(archivo)

            except OSError:
                continue

        if not archivos:
            return None

        return max(
            archivos,
            key=lambda archivo: archivo.stat().st_mtime
        )

    def actualizar_dashboard(self):

        configuracion = {
            "TTII": (CARPETA_TTII, True),
            "TTNN": (CARPETA_TTNN, False)
        }

        disponibles = 0

        for modulo, (carpeta, solo_final) in configuracion.items():

            archivo = self.obtener_ultimo_reporte(
                carpeta,
                solo_final
            )

            if archivo is None:

                self.datos[modulo] = {
                    "archivo": None,
                    "fecha": None,
                    "registros": 0
                }

                self.etiquetas_modulo[modulo].config(
                    text="Sin reporte detectado"
                )

                continue

            try:

                registros = self.contar_registros_excel(
                    archivo
                )

                fecha = datetime.fromtimestamp(
                    archivo.stat().st_mtime
                )

                self.datos[modulo] = {
                    "archivo": archivo,
                    "fecha": fecha,
                    "registros": registros
                }

                disponibles += 1

                self.etiquetas_modulo[modulo].config(
                    text=(
                        f"Último reporte: {archivo.name}  |  "
                        f"{fecha:%d/%m/%Y %H:%M}"
                    )
                )

            except Exception as error:

                self.etiquetas_modulo[modulo].config(
                    text=f"No se pudo leer el reporte: {error}"
                )

        self.kpi_reportes.config(
            text=str(disponibles)
        )

        self.kpi_ttii.config(
            text=f"{self.datos['TTII']['registros']:,}"
        )

        self.kpi_ttnn.config(
            text=f"{self.datos['TTNN']['registros']:,}"
        )

        self.lbl_actualizacion.config(
            text=(
                f"Última actualización: "
                f"{datetime.now():%d/%m/%Y %H:%M:%S}"
            )
        )

        self.dibujar_grafica()

    def dibujar_grafica(self):

        if not hasattr(self, "canvas_grafica"):
            return

        canvas = self.canvas_grafica
        canvas.delete("all")

        ancho = max(
            canvas.winfo_width(),
            400
        )

        alto = max(
            canvas.winfo_height(),
            120
        )

        valores = [
            (
                "TTII",
                self.datos["TTII"]["registros"],
                COLOR_VERDE
            ),
            (
                "TTNN",
                self.datos["TTNN"]["registros"],
                COLOR_AZUL
            )
        ]

        maximo = max(
            [valor for _, valor, _ in valores] + [1]
        )

        margen_izq = 55
        margen_der = 25
        margen_sup = 12
        margen_inf = 25

        area_alto = alto - margen_sup - margen_inf
        area_ancho = ancho - margen_izq - margen_der

        for division in range(5):

            y = (
                margen_sup
                + area_alto * division / 4
            )

            valor_eje = maximo * (4 - division) / 4

            canvas.create_line(
                margen_izq,
                y,
                ancho - margen_der,
                y,
                fill=COLOR_BORDE
            )

            canvas.create_text(
                margen_izq - 8,
                y,
                text=f"{int(valor_eje):,}",
                fill=COLOR_SECUNDARIO,
                anchor="e",
                font=("Segoe UI", 7)
            )

        posiciones = [
            margen_izq + area_ancho * 0.30,
            margen_izq + area_ancho * 0.70
        ]

        ancho_barra = min(
            90,
            area_ancho * 0.20
        )

        for indice, (nombre, valor, color) in enumerate(valores):

            x = posiciones[indice]

            altura = (
                valor / maximo
            ) * area_alto if valor else 0

            y1 = (
                margen_sup
                + area_alto
                - altura
            )

            canvas.create_rectangle(
                x - ancho_barra / 2,
                y1,
                x + ancho_barra / 2,
                margen_sup + area_alto,
                fill=color,
                outline=""
            )

            canvas.create_text(
                x,
                max(y1 - 10, 8),
                text=f"{valor:,}",
                fill=COLOR_TEXTO,
                font=("Segoe UI", 8, "bold")
            )

            canvas.create_text(
                x,
                alto - 10,
                text=nombre,
                fill=COLOR_SECUNDARIO,
                font=("Segoe UI", 8, "bold")
            )

        
    
    def ejecutar_modulo(self, modulo, archivo):

        if not archivo.is_file():

            messagebox.showerror(
                "Archivo no encontrado",
                f"No se encontró el módulo {modulo}:\n{archivo}"
            )

            return

        proceso_actual = self.procesos[modulo]

        if (
            proceso_actual is not None
            and proceso_actual.poll() is None
        ):

            messagebox.showinfo(
                "Módulo activo",
                f"El módulo {modulo} ya se encuentra ejecutándose."
            )

            return

        try:

            if getattr(sys, "frozen", False):
                comando = [str(archivo)]
            else:
                pythonw = Path(sys.executable).with_name("pythonw.exe")

                if not pythonw.is_file():
                    raise FileNotFoundError(
                        f"No se encontró pythonw.exe:\n{pythonw}"
                    )

                comando = [str(pythonw), str(archivo)]

            proceso = subprocess.Popen(
                comando,
                cwd=str(CARPETA),
                creationflags=subprocess.CREATE_NO_WINDOW
            )

            self.procesos[modulo] = proceso

            self.botones_modulo[modulo].config(
                state="disabled",
                text="MÓDULO EN EJECUCIÓN",
                bg="#405365"
            )

            self.lbl_estado_sistema.config(
                text=f"● MÓDULO {modulo} EN EJECUCIÓN",
                fg="#F59E0B"
            )

            self.registrar_log(
                f"Se inició el módulo {modulo}."
            )

        except Exception as error:

            self.registrar_log(
                f"ERROR al iniciar {modulo}: {error}"
            )

            messagebox.showerror(
                "Error de ejecución",
                str(error)
            )



    def verificar_procesos(self):

        activo = False

        for modulo, proceso in self.procesos.items():

            if proceso is None:
                continue

            codigo = proceso.poll()

            if codigo is None:
                activo = True
                continue

            self.procesos[modulo] = None

            self.botones_modulo[modulo].config(
                state="normal",
                text="EJECUTAR MÓDULO  →",
                bg=COLOR_BOTON
            )

            if codigo == 0:

                self.registrar_log(
                    f"El módulo {modulo} finalizó correctamente."
                )

            else:

                self.registrar_log(
                    f"El módulo {modulo} terminó con código {codigo}."
                )

            self.actualizar_dashboard()

        if activo:

            self.lbl_estado_sistema.config(
                text="● AUTOMATIZACIÓN EN EJECUCIÓN",
                fg="#F59E0B"
            )

        else:

            self.lbl_estado_sistema.config(
                text="● SISTEMA OPERATIVO",
                fg=COLOR_VERDE
            )

        self.root.after(
            1000,
            self.verificar_procesos
        )

    def actualizacion_automatica(self):

        self.actualizar_dashboard()

        self.root.after(
            30000,
            self.actualizacion_automatica
        )

    def abrir_ttii(self):

        self.ejecutar_modulo(
            "TTII",
            ARCHIVO_TTII
        )

    def abrir_ttnn(self):

        self.ejecutar_modulo(
            "TTNN",
            ARCHIVO_TTNN
        )

    def abrir_carpeta_reportes(self):

        CARPETA_REPORTES.mkdir(
            parents=True,
            exist_ok=True
        )

        os.startfile(
            str(CARPETA_REPORTES)
        )


if __name__ == "__main__":

    root = tk.Tk()

    aplicacion = ControlTower(root)

    root.mainloop()
