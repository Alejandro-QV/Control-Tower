import os
import sys
import time
import shutil
import threading
import traceback
import zipfile
import tkinter as tk
import queue
from pathlib import Path
from datetime import datetime

try:
    import win32com.client
    from pywinauto import Desktop
    import pandas as pd
    import openpyxl
    import pythoncom

except ImportError:
    import subprocess

    subprocess.check_call([
        sys.executable,
        "-m",
        "pip",
        "install",
        "pywin32",
        "pywinauto",
        "pandas",
        "openpyxl"
    ])

    import win32com.client
    from pywinauto import Desktop
    import pandas as pd
    import openpyxl
    import pythoncom


CARPETA = Path(__file__).resolve().parent
CARPETA_PRINCIPAL = CARPETA.parent.parent
CARPETA_TEMP = Path(r"C:\TEMP")
DIRECTORIOS_EXPORTACION = tuple(dict.fromkeys(
    ruta
    for ruta in (
        CARPETA_TEMP,
        Path.home() / "Downloads",
        Path.home() / "Descargas",
        Path.home() / "OneDrive" / "Downloads",
        Path.home() / "OneDrive" / "Descargas",
        Path(os.environ.get("USERPROFILE", str(Path.home()))) / "Downloads",
        Path(os.environ.get("USERPROFILE", str(Path.home()))) / "Descargas",
        Path(os.environ.get("OneDrive", "")) / "Downloads"
            if os.environ.get("OneDrive") else None,
        Path(os.environ.get("OneDrive", "")) / "Descargas"
            if os.environ.get("OneDrive") else None
    )
    if ruta is not None
))
CARPETA_REPORTES = CARPETA_PRINCIPAL / "REPORTES" / "TTII"
CARPETA_LOGS = CARPETA_PRINCIPAL / "LOGS"

LAYOUT = "/INTERNO"

INTERVALO = 0.2
TIMEOUT = 30
TIMEOUT_EXPORTACION = 180
TIMEOUT_PERMISO = 60

ID_VARIANTES = (
    "wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell"
)

ID_LAYOUT = (
    "wnd[1]/usr/subSUB_CONFIGURATION:"
    "SAPLSALV_CUL_LAYOUT_CHOOSE:0500/"
    "cntlD500_CONTAINER/shellcont/shell"
)

ID_FILTRO = (
    "wnd[2]/usr/ssub%_SUBSCREEN_FREESEL:"
    "SAPLSSEL:1105/ctxt%%DYN001-LOW"
)

ID_RESULTADOS = (
    "wnd[0]/usr/cntlGRID1/shellcont/shell"
)

COLA_LOGS = queue.Queue()


def enviar_progreso(porcentaje, etapa):
    COLA_LOGS.put((
        "PROGRESS",
        max(0, min(100, int(porcentaje))),
        etapa
    ))


def imprimir(mensaje):
    hora = datetime.now().strftime("%H:%M:%S")
    texto = f"[{hora}] {mensaje}"
    print(texto, flush=True)
    COLA_LOGS.put(("LOG", texto))


def esperar_sap_libre(sesion, timeout=TIMEOUT):
    inicio = time.monotonic()
    libre_desde = None

    while time.monotonic() - inicio < timeout:
        try:
            if not sesion.Busy:
                if libre_desde is None:
                    libre_desde = time.monotonic()

                if time.monotonic() - libre_desde >= 0.35:
                    return
            else:
                libre_desde = None

        except Exception:
            libre_desde = None

        time.sleep(INTERVALO)

    raise TimeoutError(
        "SAP no terminó la operación dentro del tiempo esperado."
    )


def esperar_control(sesion, identificador, timeout=TIMEOUT):
    inicio = time.monotonic()

    while time.monotonic() - inicio < timeout:
        try:
            if not sesion.Busy:
                return sesion.findById(identificador)
        except Exception:
            pass

        time.sleep(INTERVALO)

    raise TimeoutError(
        f"No apareció el control SAP: {identificador}"
    )


def esperar_tabla(grid, timeout=TIMEOUT):
    inicio = time.monotonic()
    anterior = None
    estable_desde = None

    while time.monotonic() - inicio < timeout:
        try:
            cantidad = grid.RowCount

            if cantidad > 0 and cantidad == anterior:
                if estable_desde is None:
                    estable_desde = time.monotonic()

                if time.monotonic() - estable_desde >= 0.4:
                    return
            else:
                anterior = cantidad
                estable_desde = None

        except Exception:
            anterior = None
            estable_desde = None

        time.sleep(INTERVALO)

    raise TimeoutError("La tabla SAP no terminó de cargar.")


def leer_filas(grid):
    columnas = [
        str(columna)
        for columna in grid.ColumnOrder
    ]

    filas = []

    for numero in range(grid.RowCount):
        valores = {}

        for columna in columnas:
            try:
                valores[columna] = str(
                    grid.GetCellValue(numero, columna)
                ).strip()
            except Exception:
                valores[columna] = ""

        filas.append(valores)

    return filas


def buscar_fila(grid, valor):
    valor = valor.strip().upper()

    for indice, fila in enumerate(leer_filas(grid)):
        contenido = [
            dato.upper()
            for dato in fila.values()
        ]

        if valor in contenido:
            return indice

    return None


def obtener_ids_sesiones(conexion, timeout=TIMEOUT):
    inicio = time.monotonic()
    ultimo_error = None

    while time.monotonic() - inicio < timeout:
        try:
            cantidad = conexion.Children.Count
            identificadores = set()

            for indice in range(cantidad):
                sesion = conexion.Children(indice)
                identificadores.add(sesion.Id)

            if len(identificadores) == cantidad:
                return identificadores

        except Exception as error:
            ultimo_error = error

        time.sleep(INTERVALO)

    raise RuntimeError(
        "SAP todavía no permite leer correctamente sus sesiones. "
        f"Último error: {ultimo_error}"
    )


def obtener_sesion_nueva(conexion):
    imprimir("Leyendo sesiones existentes.")

    ids_anteriores = obtener_ids_sesiones(conexion)

    imprimir(f"Sesiones SAP existentes: {len(ids_anteriores)}")
    imprimir("Solicitando una nueva sesión SAP.")

    conexion.Children(0).CreateSession()

    inicio = time.monotonic()
    ultimo_error = None

    while time.monotonic() - inicio < TIMEOUT:
        try:
            cantidad = conexion.Children.Count

            for indice in range(cantidad):
                sesion = conexion.Children(indice)

                if sesion.Id not in ids_anteriores:
                    esperar_sap_libre(sesion)
                    imprimir("Nueva sesión SAP creada correctamente.")
                    return sesion

        except Exception as error:
            ultimo_error = error

        time.sleep(INTERVALO)

    raise TimeoutError(
        "No se pudo identificar la nueva sesión SAP. "
        f"Último error: {ultimo_error}"
    )


def abrir_reporte_ttii(sesion):
    imprimir("Maximizando ventana SAP.")

    sesion.findById("wnd[0]").maximize()

    imprimir("Ingresando al nodo F00006.")

    sesion.findById(
        "wnd[0]/usr/cntlIMAGE_CONTAINER/"
        "shellcont/shell/shellcont[0]/shell"
    ).doubleClickNode("F00006")

    esperar_sap_libre(sesion)

    imprimir("Nodo de consulta abierto.")


def ejecutar_variante(sesion):
    imprimir("Abriendo catálogo de variantes.")

    sesion.findById(
        "wnd[0]/tbar[1]/btn[17]"
    ).press()

    esperar_sap_libre(sesion)

    esperar_control(
        sesion,
        "wnd[1]/tbar[0]/btn[6]"
    ).press()

    grid = esperar_control(
        sesion,
        ID_VARIANTES
    )

    esperar_tabla(grid)

    imprimir("Seleccionando variante de consulta.")

    if grid.RowCount <= 3:
        raise RuntimeError(
            "El catálogo de variantes no contiene la fila 3 "
            "indicada en la grabación VBS."
        )

    grid.setCurrentCell(3, "TEXT")
    grid.selectedRows = "3"
    grid.doubleClickCurrentCell()

    esperar_sap_libre(sesion)

    imprimir("Ejecutando variante.")

    sesion.findById(
        "wnd[0]/tbar[1]/btn[8]"
    ).press()

    esperar_sap_libre(sesion)

    imprimir("Consulta ejecutada correctamente.")


def seleccionar_layout(sesion):
    imprimir("Abriendo Vista de posición.")

    sesion.findById(
        "wnd[0]/tbar[1]/btn[18]"
    ).press()

    esperar_sap_libre(sesion)

    imprimir("Abriendo configuración de layout.")

    sesion.findById(
        "wnd[0]/tbar[1]/btn[33]"
    ).press()

    grid = esperar_control(
        sesion,
        ID_LAYOUT
    )

    esperar_tabla(grid)

    imprimir("Aplicando filtro de layout /INTERNO.")

    grid.currentCellRow = -1
    grid.selectColumn("VARIANT")
    grid.selectedRows = ""
    grid.contextMenu()
    grid.selectContextMenuItem("&FILTER")

    campo = esperar_control(
        sesion,
        ID_FILTRO
    )

    campo.text = LAYOUT
    campo.caretPosition = len(LAYOUT)

    sesion.findById(
        "wnd[2]/tbar[0]/btn[0]"
    ).press()

    esperar_sap_libre(sesion)

    grid = esperar_control(
        sesion,
        ID_LAYOUT
    )

    esperar_tabla(grid)

    fila = buscar_fila(grid, LAYOUT)

    if fila is None:
        raise RuntimeError(
            "No se encontró el layout /INTERNO en el catálogo de SAP."
        )

    imprimir("Layout /INTERNO encontrado.")

    grid.setCurrentCell(fila, "TEXT")
    grid.selectedRows = str(fila)
    grid.clickCurrentCell()

    esperar_sap_libre(sesion)

    imprimir("Layout aplicado correctamente.")


def permitir_exportacion_sap(timeout=TIMEOUT_PERMISO):
    imprimir("Buscando el permiso de seguridad de SAP.")

    escritorio = Desktop(backend="uia")
    inicio = time.monotonic()
    ventanas_detectadas = set()

    while time.monotonic() - inicio < timeout:
        try:
            ventanas = escritorio.windows()

            for ventana in ventanas:
                try:
                    titulo = ventana.window_text().strip()

                    if titulo:
                        ventanas_detectadas.add(titulo)

                    controles = ventana.descendants()

                    boton_permitir = None
                    recordar_decision = False

                    for control in controles:
                        try:
                            nombre = (
                                control.element_info.name or ""
                            ).strip()

                            tipo = control.element_info.control_type

                            if (
                                nombre == "Recordar mi decisión"
                                and tipo == "CheckBox"
                            ):
                                recordar_decision = True

                            if (
                                nombre == "Permitir"
                                and tipo == "Button"
                            ):
                                boton_permitir = control

                        except Exception:
                            continue

                    if boton_permitir and recordar_decision:
                        imprimir(
                            f"Diálogo de seguridad localizado: {titulo}"
                        )

                        imprimir("Concediendo permiso de exportación.")

                        boton_permitir.click()

                        imprimir("Permiso de exportación concedido.")
                        return

                except Exception:
                    continue

        except Exception:
            pass

        time.sleep(INTERVALO)

    imprimir("Ventanas detectadas durante la búsqueda:")

    for titulo in sorted(ventanas_detectadas):
        imprimir(f"- {titulo}")

    raise TimeoutError(
        "No se encontró el botón Permitir junto con "
        "la casilla Recordar mi decisión."
    )


def obtener_archivos_temporales():
    archivos = {}
    extensiones = {".xlsx", ".xlsm", ".xls"}

    for directorio in DIRECTORIOS_EXPORTACION:

        if not directorio.is_dir():
            continue

        try:
            candidatos = directorio.glob("EXPORT_*")
        except OSError:
            continue

        for archivo in candidatos:

            try:
                if (
                    not archivo.is_file()
                    or archivo.name.startswith("~$")
                    or archivo.suffix.lower() not in extensiones
                ):
                    continue

                ruta = str(archivo.resolve())
                estadisticas = archivo.stat()

                archivos[ruta] = (
                    estadisticas.st_mtime,
                    estadisticas.st_size
                )

            except OSError:
                continue

    return archivos


def describir_directorios_exportacion():
    return " | ".join(
        str(ruta)
        for ruta in DIRECTORIOS_EXPORTACION
    )


def esperar_archivo_exportado(archivos_anteriores):
    imprimir("Esperando el Excel definitivo exportado por SAP.")

    inicio = time.monotonic()
    candidato = None
    ultimo_tamano = None
    estable_desde = None

    while time.monotonic() - inicio < TIMEOUT_EXPORTACION:

        archivos_actuales = obtener_archivos_temporales()
        nuevos = []

        for ruta, datos in archivos_actuales.items():
            if ruta not in archivos_anteriores:
                nuevos.append((ruta, datos))
            elif archivos_anteriores[ruta] != datos:
                nuevos.append((ruta, datos))

        if nuevos:
            nuevos.sort(
                key=lambda elemento: elemento[1][0],
                reverse=True
            )

            ruta, datos = nuevos[0]
            archivo = Path(ruta)
            tamano = datos[1]

            if tamano <= 0:
                candidato = None
                ultimo_tamano = None
                estable_desde = None
                time.sleep(0.5)
                continue

            if candidato != ruta or ultimo_tamano != tamano:
                candidato = ruta
                ultimo_tamano = tamano
                estable_desde = time.monotonic()

                imprimir(
                    f"Archivo detectado: {archivo.name} "
                    f"({tamano:,} bytes)"
                )

            elif time.monotonic() - estable_desde >= 2:

                try:
                    with zipfile.ZipFile(archivo, "r") as excel:
                        resultado = excel.testzip()

                        if resultado is not None:
                            raise RuntimeError(
                                f"Excel dañado: {resultado}"
                            )

                    imprimir("Excel validado correctamente.")
                    return archivo

                except (
                    PermissionError,
                    OSError,
                    zipfile.BadZipFile
                ):
                    imprimir(
                        "El archivo todavía se está generando. Esperando."
                    )

        else:
            candidato = None
            ultimo_tamano = None
            estable_desde = None

        time.sleep(0.5)

    raise TimeoutError(
        "No se detectó un Excel definitivo, estable y válido. "
        "Se revisaron estas carpetas: "
        f"{describir_directorios_exportacion()}."
    )


def exportar_excel(sesion):
    imprimir("Preparando exportación a Excel.")

    grid = esperar_control(
        sesion,
        ID_RESULTADOS
    )

    esperar_tabla(grid)

    archivos_anteriores = obtener_archivos_temporales()

    grid.contextMenu()
    grid.selectContextMenuItem("&XXL")

    imprimir("Seleccionando formato Excel.")

    esperar_control(
        sesion,
        "wnd[1]/tbar[0]/btn[20]"
    ).press()

    esperar_sap_libre(sesion)

    imprimir("Preparando confirmación de exportación.")

    boton_confirmar = esperar_control(
        sesion,
        "wnd[1]/tbar[0]/btn[11]"
    )

    resultado_permiso = {"error": None}

    def vigilar_permiso():
        try:
            permitir_exportacion_sap()
        except Exception as error:
            resultado_permiso["error"] = error

    vigilante = threading.Thread(
        target=vigilar_permiso,
        name="VigilantePermisoSAP",
        daemon=True
    )

    imprimir("Iniciando vigilancia de seguridad.")

    vigilante.start()
    time.sleep(0.3)

    boton_confirmar.press()

    vigilante.join(timeout=TIMEOUT_PERMISO + 2)

    if vigilante.is_alive():
        raise TimeoutError(
            "La vigilancia del permiso SAP no terminó."
        )

    if resultado_permiso["error"] is not None:
        raise resultado_permiso["error"]

    esperar_sap_libre(sesion)

    imprimir("Exportación procesada por SAP.")

    return esperar_archivo_exportado(archivos_anteriores)


def guardar_reporte(archivo_origen):
    CARPETA_REPORTES.mkdir(
        parents=True,
        exist_ok=True
    )

    fecha = datetime.now().strftime("%d-%m-%Y")
    hora = datetime.now().strftime("%H-%M-%S")

    destino = CARPETA_REPORTES / (
        f"TTII_{fecha}_{hora}.xlsx"
    )

    imprimir("Copiando reporte definitivo.")

    shutil.copy2(archivo_origen, destino)

    if not destino.exists():
        raise RuntimeError(
            "El reporte no existe después de la copia."
        )

    if destino.stat().st_size == 0:
        destino.unlink(missing_ok=True)

        raise RuntimeError(
            "El reporte copiado está vacío."
        )

    try:
        with zipfile.ZipFile(destino, "r") as excel:
            resultado = excel.testzip()

            if resultado is not None:
                raise RuntimeError(
                    f"El archivo Excel está dañado: {resultado}"
                )

    except (zipfile.BadZipFile, OSError):
        destino.unlink(missing_ok=True)

        raise RuntimeError(
            "El archivo copiado no es un Excel válido."
        )

    imprimir("Reporte TTII guardado y validado.")
    imprimir(f"Archivo: {destino.name}")
    imprimir(f"Tamaño: {destino.stat().st_size:,} bytes")
    imprimir(f"Ruta: {destino}")

    return destino


def convertir_peso(valor):
    if pd.isna(valor):
        return 0.0

    valor = str(valor).strip()

    if not valor:
        return 0.0

    valor = valor.replace(" ", "")

    if "," in valor and "." in valor:
        if valor.rfind(",") > valor.rfind("."):
            valor = valor.replace(".", "")
            valor = valor.replace(",", ".")
        else:
            valor = valor.replace(",", "")

    elif "," in valor:
        valor = valor.replace(",", ".")

    try:
        return float(valor)

    except (ValueError, TypeError):
        return 0.0


def crear_reporte_final_ttii(ruta_archivo):
    ruta_archivo = Path(ruta_archivo).resolve()

    if not ruta_archivo.exists():
        raise FileNotFoundError(
            f"No se encontró el archivo descargado: {ruta_archivo}"
        )

    imprimir("Iniciando procesamiento del reporte TTII.")

    df = pd.read_excel(
        ruta_archivo,
        dtype=str
    )

    columnas_requeridas = [
        "Centro",
        "Destinatario mcía.",
        "Peso total"
    ]

    faltantes = [
        columna
        for columna in columnas_requeridas
        if columna not in df.columns
    ]

    if faltantes:
        raise ValueError(
            f"Faltan columnas necesarias en SAP: {faltantes}"
        )

    imprimir("Validando columnas de la descarga SAP.")

    df["Centro"] = (
        df["Centro"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    df["Destinatario mcía."] = (
        df["Destinatario mcía."]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    df["Peso total"] = df["Peso total"].apply(convertir_peso)

    df = df[
        (df["Centro"] != "")
        & (df["Destinatario mcía."] != "")
    ].copy()

    if df.empty:
        raise ValueError(
            "No existen registros válidos para generar el reporte TTII."
        )

    imprimir(f"Registros válidos encontrados: {len(df)}")

    df["Centro → Destino"] = (
        df["Centro"] + " → " + df["Destinatario mcía."]
    )

    df["Peso TN"] = df["Peso total"] / 1000

    df = df.drop(
        columns=[
            "Centro",
            "Destinatario mcía."
        ]
    )

    ruta_final = ruta_archivo.with_name(
        f"{ruta_archivo.stem}_FINAL.xlsx"
    )

    imprimir("Generando hoja de datos TTII.")

    with pd.ExcelWriter(
        ruta_final,
        engine="openpyxl"
    ) as writer:

        df.to_excel(
            writer,
            sheet_name="Datos TTII",
            index=False
        )

        hoja = writer.sheets["Datos TTII"]

        hoja.freeze_panes = "A2"
        hoja.auto_filter.ref = hoja.dimensions

        for columna in hoja.columns:
            ancho = max(
                len(str(celda.value or ""))
                for celda in columna
            )

            hoja.column_dimensions[
                columna[0].column_letter
            ].width = min(ancho + 3, 35)

        for celda in hoja[1]:
            celda.font = openpyxl.styles.Font(
                bold=True,
                color="FFFFFF"
            )

            celda.fill = openpyxl.styles.PatternFill(
                fill_type="solid",
                fgColor="1F4E78"
            )

        columna_peso = None

        for celda in hoja[1]:
            if celda.value == "Peso TN":
                columna_peso = celda.column_letter
                break

        if columna_peso:
            for fila in range(2, hoja.max_row + 1):
                hoja[f"{columna_peso}{fila}"].number_format = (
                    '#,##0.000;[Red]-#,##0.000;-'
                )

    pythoncom.CoInitialize()

    excel = None
    libro_excel = None

    try:
        imprimir("Abriendo Excel para crear el cuadro general.")

        excel = win32com.client.DispatchEx(
            "Excel.Application"
        )

        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False
        excel.EnableEvents = False

        libro_excel = excel.Workbooks.Open(
            str(ruta_final),
            UpdateLinks=0,
            ReadOnly=False
        )

        hoja_datos = libro_excel.Worksheets("Datos TTII")

        hoja_cuadro = libro_excel.Worksheets.Add(
            After=hoja_datos
        )

        hoja_cuadro.Name = "Cuadro General"

        ultima_fila = hoja_datos.Cells(
            hoja_datos.Rows.Count,
            1
        ).End(-4162).Row

        ultima_columna = hoja_datos.Cells(
            1,
            hoja_datos.Columns.Count
        ).End(-4159).Column

        if ultima_fila < 2:
            raise ValueError(
                "No existen datos para crear el cuadro general."
            )

        rango_datos = hoja_datos.Range(
            hoja_datos.Cells(1, 1),
            hoja_datos.Cells(ultima_fila, ultima_columna)
        )

        imprimir("Preparando tabla de origen.")

        tabla_origen = hoja_datos.ListObjects.Add(
            1,
            rango_datos,
            None,
            1
        )

        tabla_origen.Name = "TablaTTII"
        tabla_origen.TableStyle = "TableStyleMedium2"

        hoja_cuadro.Range("A1").Value = (
            "REPORTE GENERAL DE TRASLADOS INTERNOS"
        )

        hoja_cuadro.Range("A1").Font.Bold = True
        hoja_cuadro.Range("A1").Font.Size = 16

        hoja_cuadro.Range("A2").Value = (
            "Sumatoria de peso por Centro y Destino - Por consolidación"
        )

        imprimir("Creando tabla dinámica.")

        cache = libro_excel.PivotCaches().Create(
            SourceType=1,
            SourceData="TablaTTII",
            Version=6
        )

        cache.RefreshOnFileOpen = True

        tabla_dinamica = cache.CreatePivotTable(
            TableDestination=hoja_cuadro.Range("A4"),
            TableName="TablaDinamicaTTII"
        )

        tabla_dinamica.ManualUpdate = True

        campo_ruta = tabla_dinamica.PivotFields(
            "Centro → Destino"
        )

        campo_ruta.Orientation = 1
        campo_ruta.Position = 1

        tabla_dinamica.AddDataField(
            tabla_dinamica.PivotFields("Peso TN"),
            "Por consolidación",
            -4157
        )

        tabla_dinamica.AddDataField(
            tabla_dinamica.PivotFields("Peso TN"),
            "Total general",
            -4157
        )

        tabla_dinamica.RowAxisLayout(1)

        tabla_dinamica.RowGrand = True
        tabla_dinamica.ColumnGrand = False

        tabla_dinamica.DisplayErrorString = True
        tabla_dinamica.ErrorString = "-"

        tabla_dinamica.DisplayNullString = True
        tabla_dinamica.NullString = "-"

        tabla_dinamica.TableStyle2 = "PivotStyleMedium9"

        tabla_dinamica.ManualUpdate = False
        tabla_dinamica.RefreshTable()

        hoja_cuadro.Columns.AutoFit()

        hoja_cuadro.Columns("A:A").ColumnWidth = 25
        hoja_cuadro.Columns("B:C").ColumnWidth = 20
        hoja_cuadro.Rows(1).RowHeight = 27

        hoja_cuadro.Range("A1").Select()

        libro_excel.Save()

        imprimir("Cuadro general creado correctamente.")

        imprimir(
            "Columnas: Centro → Destino, "
            "Por consolidación y Total general."
        )

        imprimir(
            f"Peso total procesado: {df['Peso TN'].sum():,.3f} TN"
        )

        imprimir(f"Archivo final: {ruta_final}")

        return ruta_final

    except Exception as error:
        raise RuntimeError(
            f"No se pudo generar el reporte final TTII: {error}"
        ) from error

    finally:
        if libro_excel is not None:
            try:
                libro_excel.Close(SaveChanges=True)
            except Exception:
                pass

        if excel is not None:
            try:
                excel.ScreenUpdating = True
                excel.EnableEvents = True
                excel.Quit()
            except Exception:
                pass

        pythoncom.CoUninitialize()


def ejecutar_proceso_ttii():
    inicio = time.monotonic()

    imprimir("=" * 60)
    imprimir("CONTROL TOWER | AUTOMATIZACIÓN TTII")
    imprimir("=" * 60)

    enviar_progreso(2, "Preparando automatización")

    imprimir(
        "Carpetas de búsqueda de exportaciones: "
        f"{describir_directorios_exportacion()}"
    )

    imprimir("Conectando con SAP GUI.")
    enviar_progreso(5, "Conectando con SAP")

    sap_gui = win32com.client.GetObject("SAPGUI")
    aplicacion = sap_gui.GetScriptingEngine

    if aplicacion.Children.Count == 0:
        raise RuntimeError(
            "No hay conexiones SAP abiertas."
        )

    imprimir("Obteniendo conexión SAP.")

    conexion = aplicacion.Children(0)

    imprimir("Creando una nueva sesión SAP.")
    enviar_progreso(10, "Creando sesión SAP")

    sesion = obtener_sesion_nueva(conexion)

    imprimir(f"Nueva sesión identificada: {sesion.Id}")

    enviar_progreso(15, "Abriendo consulta TTII")
    abrir_reporte_ttii(sesion)

    enviar_progreso(25, "Ejecutando variante")
    ejecutar_variante(sesion)

    enviar_progreso(35, "Aplicando layout")
    seleccionar_layout(sesion)

    enviar_progreso(45, "Preparando exportación")
    archivo_exportado = exportar_excel(sesion)

    enviar_progreso(65, "Guardando descarga SAP")
    reporte_descargado = guardar_reporte(archivo_exportado)

    imprimir("=" * 60)
    imprimir("DESCARGA SAP COMPLETADA")
    imprimir("=" * 60)

    enviar_progreso(72, "Procesando datos TTII")

    reporte_final = crear_reporte_final_ttii(
        reporte_descargado
    )

    enviar_progreso(95, "Validando reporte final")

    if not reporte_final.exists() or reporte_final.stat().st_size == 0:
        raise RuntimeError(
            "El reporte final no existe o está vacío."
        )

    try:
        with zipfile.ZipFile(reporte_final, "r") as excel:
            resultado = excel.testzip()

            if resultado is not None:
                raise RuntimeError(
                    f"El reporte final está dañado: {resultado}"
                )

    except (zipfile.BadZipFile, OSError) as error:
        raise RuntimeError(
            f"No se pudo validar el Excel final: {error}"
        )

    duracion = time.monotonic() - inicio

    imprimir("=" * 60)
    imprimir("PROCESO TTII COMPLETADO")
    imprimir("=" * 60)
    imprimir(f"Layout aplicado: {LAYOUT}")
    imprimir(f"Descarga original: {reporte_descargado.name}")
    imprimir(f"Reporte final: {reporte_final.name}")
    imprimir(f"Tamaño final: {reporte_final.stat().st_size:,} bytes")
    imprimir(f"Duración: {duracion:.2f} segundos")
    imprimir(f"Ubicación: {reporte_final}")
    imprimir("Sesiones SAP de trabajo: intactas")
    imprimir("=" * 60)

    enviar_progreso(100, "Reporte generado correctamente")

    return reporte_final, duracion


class InterfazTTII:

    def __init__(self, root):
        self.root = root
        self.proceso_activo = False
        self.inicio = None
        self.reporte_actual = None
        self.rutas = []
        self.total_tn = 0.0
        self.registros = 0
        self.progreso = 0
        self.etapa_actual = "Sistema listo"

        self.fondo = "#0B1120"
        self.panel = "#111C30"
        self.tarjeta = "#17243A"
        self.borde = "#263A56"
        self.texto = "#F1F5F9"
        self.secundario = "#91A4BC"
        self.verde = "#12B886"
        self.azul = "#2389FF"
        self.rojo = "#F87171"

        self.root.title("CONTROL TOWER | Reporte TTII")
        self.root.geometry("1080x820")
        self.root.minsize(900, 700)
        self.root.configure(bg=self.fondo)

        self.construir_interfaz()
        self.cargar_ultimo_reporte()
        self.actualizar_reloj()
        self.procesar_mensajes()
        self.animar_progreso()

        self.root.protocol(
            "WM_DELETE_WINDOW",
            self.cerrar_ventana
        )

    def construir_interfaz(self):
        principal = tk.Frame(
            self.root,
            bg=self.fondo
        )

        principal.pack(
            fill="both",
            expand=True,
            padx=32,
            pady=25
        )

        encabezado = tk.Frame(
            principal,
            bg=self.fondo
        )

        encabezado.pack(fill="x")

        titulo = tk.Frame(
            encabezado,
            bg=self.fondo
        )

        titulo.pack(side="left")

        tk.Label(
            titulo,
            text="REPORTE TTII",
            font=("Segoe UI", 25, "bold"),
            fg=self.texto,
            bg=self.fondo
        ).pack(anchor="w")

        tk.Label(
            titulo,
            text="TRASLADOS INTERNOS | CONTROL TOWER",
            font=("Segoe UI", 9, "bold"),
            fg=self.verde,
            bg=self.fondo
        ).pack(anchor="w", pady=(3, 0))

        self.estado = tk.Label(
            encabezado,
            text="● SISTEMA LISTO",
            font=("Segoe UI", 9, "bold"),
            fg=self.verde,
            bg=self.fondo
        )

        self.estado.pack(side="right")

        tk.Frame(
            principal,
            bg=self.borde,
            height=2
        ).pack(fill="x", pady=(18, 20))

        resumen = tk.Frame(
            principal,
            bg=self.fondo
        )

        resumen.pack(fill="x")

        for i in range(3):
            resumen.columnconfigure(i, weight=1)

        self.kpi_registros = self.crear_kpi(
            resumen,
            0,
            "REGISTROS PROCESADOS",
            "0",
            self.verde
        )

        self.kpi_toneladas = self.crear_kpi(
            resumen,
            1,
            "TONELADAS PROCESADAS",
            "0.000 TN",
            self.azul
        )

        self.kpi_tiempo = self.crear_kpi(
            resumen,
            2,
            "TIEMPO DE EJECUCIÓN",
            "00:00:00",
            self.verde
        )

        progreso_panel = tk.Frame(
            principal,
            bg=self.panel,
            highlightbackground=self.borde,
            highlightthickness=1
        )

        progreso_panel.pack(
            fill="x",
            pady=(18, 15)
        )

        tk.Label(
            progreso_panel,
            text="PROGRESO DE AUTOMATIZACIÓN",
            font=("Segoe UI", 10, "bold"),
            fg=self.texto,
            bg=self.panel
        ).pack(
            anchor="w",
            padx=18,
            pady=(14, 3)
        )

        contenido_progreso = tk.Frame(
            progreso_panel,
            bg=self.panel
        )

        contenido_progreso.pack(
            fill="x",
            padx=18,
            pady=(0, 14)
        )

        self.canvas_progreso = tk.Canvas(
            contenido_progreso,
            width=105,
            height=105,
            bg=self.panel,
            highlightthickness=0
        )

        self.canvas_progreso.pack(side="left")

        info_progreso = tk.Frame(
            contenido_progreso,
            bg=self.panel
        )

        info_progreso.pack(
            side="left",
            fill="both",
            expand=True,
            padx=(18, 0)
        )

        self.lbl_porcentaje = tk.Label(
            info_progreso,
            text="0%",
            font=("Segoe UI", 24, "bold"),
            fg=self.verde,
            bg=self.panel
        )

        self.lbl_porcentaje.pack(
            anchor="w",
            pady=(12, 2)
        )

        self.lbl_etapa = tk.Label(
            info_progreso,
            text="Sistema listo para iniciar",
            font=("Segoe UI", 9),
            fg=self.secundario,
            bg=self.panel
        )

        self.lbl_etapa.pack(anchor="w")

        self.dibujar_progreso()

        grafica_panel = tk.Frame(
            principal,
            bg=self.panel,
            highlightbackground=self.borde,
            highlightthickness=1
        )

        grafica_panel.pack(
            fill="both",
            expand=True,
            pady=(0, 15)
        )

        cabecera = tk.Frame(
            grafica_panel,
            bg=self.panel
        )

        cabecera.pack(
            fill="x",
            padx=18,
            pady=(15, 7)
        )

        tk.Label(
            cabecera,
            text="TONELADAS POR CENTRO → DESTINO",
            font=("Segoe UI", 11, "bold"),
            fg=self.texto,
            bg=self.panel
        ).pack(side="left")

        tk.Label(
            cabecera,
            text="TOP 8 RUTAS",
            font=("Segoe UI", 8, "bold"),
            fg=self.verde,
            bg=self.panel
        ).pack(side="right")

        self.canvas = tk.Canvas(
            grafica_panel,
            bg=self.panel,
            highlightthickness=0,
            height=260
        )

        self.canvas.pack(
            fill="both",
            expand=True,
            padx=15,
            pady=(0, 12)
        )

        self.canvas.bind(
            "<Configure>",
            lambda evento: self.dibujar_grafica()
        )

        controles = tk.Frame(
            principal,
            bg=self.fondo
        )

        controles.pack(fill="x")

        self.boton_generar = tk.Button(
            controles,
            text="GENERAR REPORTE TTII",
            command=self.iniciar_automatizacion,
            font=("Segoe UI", 10, "bold"),
            fg="#FFFFFF",
            bg=self.verde,
            activebackground="#0E9F75",
            activeforeground="#FFFFFF",
            relief="flat",
            cursor="hand2",
            padx=18,
            pady=12,
            bd=0
        )

        self.boton_generar.pack(side="left")

        self.boton_abrir = tk.Button(
            controles,
            text="ABRIR REPORTE FINAL",
            command=self.abrir_reporte_final,
            font=("Segoe UI", 9, "bold"),
            fg="#FFFFFF",
            bg=self.azul,
            activebackground="#176BCC",
            activeforeground="#FFFFFF",
            relief="flat",
            cursor="hand2",
            padx=15,
            pady=12,
            bd=0,
            state="disabled"
        )

        self.boton_abrir.pack(
            side="left",
            padx=(10, 0)
        )

        self.lbl_archivo = tk.Label(
            controles,
            text="Sin reporte cargado",
            font=("Segoe UI", 8),
            fg=self.secundario,
            bg=self.fondo
        )

        self.lbl_archivo.pack(
            side="left",
            padx=12
        )

        tk.Label(
            principal,
            text="REGISTRO DE ACTIVIDAD",
            font=("Segoe UI", 8, "bold"),
            fg=self.secundario,
            bg=self.fondo
        ).pack(
            anchor="w",
            pady=(14, 5)
        )

        self.log_texto = tk.Text(
            principal,
            height=7,
            bg="#080E19",
            fg="#B8C7D9",
            insertbackground=self.texto,
            relief="flat",
            font=("Consolas", 8),
            wrap="word",
            state="disabled"
        )

        self.log_texto.pack(fill="x")

        pie = tk.Frame(
            principal,
            bg=self.fondo
        )

        pie.pack(
            fill="x",
            pady=(10, 0)
        )

        tk.Label(
            pie,
            text="CLASIFICACIÓN TTII: POR CONSOLIDACIÓN",
            font=("Segoe UI", 8, "bold"),
            fg=self.secundario,
            bg=self.fondo
        ).pack(side="left")

        tk.Label(
            pie,
            text="SAP GUI  |  EXCEL AUTOMATION",
            font=("Segoe UI", 8, "bold"),
            fg=self.secundario,
            bg=self.fondo
        ).pack(side="right")

    def crear_kpi(self, padre, columna, titulo, valor, color):
        tarjeta = tk.Frame(
            padre,
            bg=self.tarjeta,
            highlightbackground=self.borde,
            highlightthickness=1
        )

        tarjeta.grid(
            row=0,
            column=columna,
            sticky="nsew",
            padx=6
        )

        tk.Label(
            tarjeta,
            text=titulo,
            font=("Segoe UI", 8, "bold"),
            fg=self.secundario,
            bg=self.tarjeta
        ).pack(
            anchor="w",
            padx=15,
            pady=(12, 4)
        )

        etiqueta = tk.Label(
            tarjeta,
            text=valor,
            font=("Segoe UI", 21, "bold"),
            fg=color,
            bg=self.tarjeta
        )

        etiqueta.pack(
            anchor="w",
            padx=15,
            pady=(0, 12)
        )

        return etiqueta

    def dibujar_progreso(self):
        canvas = self.canvas_progreso
        canvas.delete("all")

        canvas.create_oval(
            8, 8, 97, 97,
            outline=self.borde,
            width=8
        )

        angulo = -360 * self.progreso / 100

        if self.progreso > 0:
            canvas.create_arc(
                8, 8, 97, 97,
                start=90,
                extent=angulo,
                style="arc",
                outline=self.verde,
                width=8
            )

        canvas.create_text(
            52,
            52,
            text=f"{self.progreso}%",
            fill=self.texto,
            font=("Segoe UI", 13, "bold")
        )

    def animar_progreso(self):
        self.dibujar_progreso()

        self.lbl_porcentaje.config(
            text=f"{self.progreso}%"
        )

        self.lbl_etapa.config(
            text=self.etapa_actual
        )

        self.root.after(
            200,
            self.animar_progreso
        )

    def establecer_progreso(self, porcentaje, etapa):
        self.progreso = max(
            0,
            min(100, int(porcentaje))
        )

        self.etapa_actual = etapa

    def obtener_ultimo_reporte(self):
        if not CARPETA_REPORTES.exists():
            return None

        archivos = [
            archivo
            for archivo in CARPETA_REPORTES.glob("*_FINAL.xlsx")
            if not archivo.name.startswith("~$")
        ]

        if not archivos:
            return None

        return max(
            archivos,
            key=lambda archivo: archivo.stat().st_mtime
        )

    def cargar_ultimo_reporte(self, ruta=None):
        archivo = (
            Path(ruta)
            if ruta
            else self.obtener_ultimo_reporte()
        )

        if archivo is None or not archivo.exists():
            self.reporte_actual = None

            self.lbl_archivo.config(
                text="Sin reporte final detectado"
            )

            self.boton_abrir.config(state="disabled")
            self.dibujar_grafica()
            return

        try:
            df = pd.read_excel(
                archivo,
                sheet_name="Datos TTII"
            )

            requeridas = [
                "Centro → Destino",
                "Peso TN"
            ]

            if not all(
                columna in df.columns
                for columna in requeridas
            ):
                raise ValueError(
                    "El Excel no contiene las columnas esperadas."
                )

            df["Peso TN"] = pd.to_numeric(
                df["Peso TN"],
                errors="coerce"
            ).fillna(0)

            df = df[
                df["Centro → Destino"].notna()
                & (
                    df["Centro → Destino"]
                    .astype(str)
                    .str.strip() != ""
                )
            ]

            acumulado = (
                df.groupby("Centro → Destino")["Peso TN"]
                .sum()
                .sort_values(ascending=False)
            )

            self.rutas = list(
                acumulado.head(8).items()
            )

            self.registros = len(df)
            self.total_tn = float(df["Peso TN"].sum())
            self.reporte_actual = archivo

            self.kpi_registros.config(
                text=f"{self.registros:,}"
            )

            self.kpi_toneladas.config(
                text=f"{self.total_tn:,.3f} TN"
            )

            fecha = datetime.fromtimestamp(
                archivo.stat().st_mtime
            ).strftime("%d/%m/%Y %H:%M")

            self.lbl_archivo.config(
                text=f"{archivo.name} | {fecha}"
            )

            self.boton_abrir.config(
                state="normal"
            )

            self.dibujar_grafica()

        except Exception as error:
            self.reporte_actual = None

            self.boton_abrir.config(
                state="disabled"
            )

            self.agregar_log(
                f"Error leyendo el reporte: {error}"
            )

    def abrir_reporte_final(self):
        if self.proceso_activo:
            return

        archivo = self.reporte_actual

        if archivo is None or not archivo.exists():
            self.boton_abrir.config(
                state="disabled"
            )

            self.agregar_log(
                "No existe un reporte final disponible para abrir."
            )

            return

        try:
            os.startfile(str(archivo))

            self.agregar_log(
                f"Abriendo reporte final: {archivo.name}"
            )

        except Exception as error:
            self.agregar_log(
                f"No se pudo abrir el reporte: {error}"
            )

    def dibujar_grafica(self):
        if not hasattr(self, "canvas"):
            return

        canvas = self.canvas
        canvas.delete("all")

        ancho = max(
            canvas.winfo_width(),
            500
        )

        alto = max(
            canvas.winfo_height(),
            220
        )

        if not self.rutas:
            canvas.create_text(
                ancho / 2,
                alto / 2,
                text="AÚN NO HAY DATOS PARA MOSTRAR",
                fill=self.secundario,
                font=("Segoe UI", 11, "bold")
            )

            return

        maximo = max(
            peso for _, peso in self.rutas
        ) or 1

        margen_izq = min(
            270,
            ancho * 0.36
        )

        margen_der = 90
        margen_sup = 15

        espacio = max(
            25,
            (alto - 30) / len(self.rutas)
        )

        largo_maximo = (
            ancho - margen_izq - margen_der
        )

        for indice, (ruta, peso) in enumerate(self.rutas):
            y = margen_sup + indice * espacio + 7

            canvas.create_text(
                margen_izq - 12,
                y + 7,
                text=str(ruta)[:34],
                fill=self.texto,
                anchor="e",
                font=("Segoe UI", 8)
            )

            largo = max(
                2,
                (peso / maximo) * largo_maximo
            )

            canvas.create_rectangle(
                margen_izq,
                y,
                margen_izq + largo,
                y + 15,
                fill=self.verde,
                outline=""
            )

            canvas.create_text(
                min(
                    margen_izq + largo + 8,
                    ancho - 5
                ),
                y + 7,
                text=f"{peso:,.3f} TN",
                fill=self.secundario,
                anchor="w",
                font=("Segoe UI", 8, "bold")
            )

    def agregar_log(self, mensaje):
        self.log_texto.config(
            state="normal"
        )

        self.log_texto.insert(
            "end",
            f"{mensaje}\n"
        )

        self.log_texto.see("end")

        self.log_texto.config(
            state="disabled"
        )

    def iniciar_automatizacion(self):
        if self.proceso_activo:
            return

        self.proceso_activo = True
        self.inicio = time.monotonic()

        self.progreso = 0
        self.etapa_actual = "Iniciando automatización"

        self.boton_generar.config(
            state="disabled",
            text="GENERANDO REPORTE..."
        )

        self.boton_abrir.config(
            state="disabled"
        )

        self.estado.config(
            text="● AUTOMATIZACIÓN EN CURSO",
            fg=self.azul
        )

        self.agregar_log(
            f"[{datetime.now():%H:%M:%S}] "
            "Iniciando automatización TTII."
        )

        while not COLA_LOGS.empty():
            try:
                COLA_LOGS.get_nowait()
            except queue.Empty:
                break

        threading.Thread(
            target=self.ejecutar_en_segundo_plano,
            daemon=True
        ).start()

    def ejecutar_en_segundo_plano(self):
        pythoncom.CoInitialize()

        try:
            reporte, duracion = ejecutar_proceso_ttii()

            COLA_LOGS.put((
                "SUCCESS",
                str(reporte),
                duracion
            ))

        except Exception:
            error = traceback.format_exc()

            for linea in error.splitlines():
                imprimir(linea)

            COLA_LOGS.put((
                "ERROR",
                "La automatización no pudo completarse."
            ))

        finally:
            pythoncom.CoUninitialize()

    def procesar_mensajes(self):
        try:
            while True:
                mensaje = COLA_LOGS.get_nowait()
                tipo = mensaje[0]

                if tipo == "LOG":
                    self.agregar_log(mensaje[1])

                elif tipo == "PROGRESS":
                    self.establecer_progreso(
                        mensaje[1],
                        mensaje[2]
                    )

                elif tipo == "SUCCESS":
                    self.proceso_activo = False

                    self.boton_generar.config(
                        state="normal",
                        text="GENERAR REPORTE TTII"
                    )

                    self.estado.config(
                        text="● REPORTE GENERADO",
                        fg=self.verde
                    )

                    self.kpi_tiempo.config(
                        text=self.formatear_tiempo(
                            mensaje[2]
                        )
                    )

                    self.cargar_ultimo_reporte(
                        mensaje[1]
                    )

                    self.establecer_progreso(
                        100,
                        "Reporte generado correctamente"
                    )

                    self.agregar_log(
                        "REPORTE TTII GENERADO CORRECTAMENTE."
                    )

                elif tipo == "ERROR":
                    self.proceso_activo = False

                    self.boton_generar.config(
                        state="normal",
                        text="REINTENTAR GENERACIÓN"
                    )

                    self.boton_abrir.config(
                        state="disabled"
                    )

                    self.estado.config(
                        text="● ERROR EN AUTOMATIZACIÓN",
                        fg=self.rojo
                    )

                    self.establecer_progreso(
                        self.progreso,
                        "Proceso detenido por error"
                    )

                    self.agregar_log(mensaje[1])

        except queue.Empty:
            pass

        self.root.after(
            150,
            self.procesar_mensajes
        )

    def formatear_tiempo(self, segundos):
        segundos = int(segundos)

        horas = segundos // 3600
        minutos = (segundos % 3600) // 60
        segundos = segundos % 60

        return (
            f"{horas:02d}:"
            f"{minutos:02d}:"
            f"{segundos:02d}"
        )

    def actualizar_reloj(self):
        if self.proceso_activo and self.inicio is not None:
            duracion = time.monotonic() - self.inicio

            self.kpi_tiempo.config(
                text=self.formatear_tiempo(duracion)
            )

        self.root.after(
            1000,
            self.actualizar_reloj
        )

    def cerrar_ventana(self):
        if self.proceso_activo:
            self.agregar_log(
                "La automatización continúa ejecutándose en segundo plano."
            )

        self.root.destroy()


def iniciar_aplicacion():
    CARPETA_REPORTES.mkdir(
        parents=True,
        exist_ok=True
    )

    CARPETA_LOGS.mkdir(
        parents=True,
        exist_ok=True
    )

    root = tk.Tk()
    InterfazTTII(root)
    root.mainloop()


if __name__ == "__main__":
    try:
        iniciar_aplicacion()

    except Exception:
        error = traceback.format_exc()

        try:
            CARPETA_LOGS.mkdir(
                parents=True,
                exist_ok=True
            )

            archivo_log = CARPETA_LOGS / "ERROR_TTII.log"

            with open(
                archivo_log,
                "a",
                encoding="utf-8"
            ) as archivo:

                archivo.write(
                    f"\n[{datetime.now()}]\n{error}\n"
                )

        except Exception:
            pass