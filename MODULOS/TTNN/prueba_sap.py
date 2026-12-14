
import time
import threading
import win32com.client
from pywinauto import Desktop


VARIANTE = "REPORTERECO"
DESCRIPCION_VARIANTE = "ReporteEWM/IM"
LAYOUT = "/NACIONAL"
DESCRIPCION_LAYOUT = "TRASLADO NACIONAL TMS"

INTERVALO = 0.2
TIMEOUT = 30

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
        "SAP no terminó la operación a tiempo."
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

    raise TimeoutError(
        "La tabla SAP no terminó de cargar."
    )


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


def buscar_fila(grid, valor, descripcion=None):
    valor = valor.strip().upper()

    if descripcion:
        descripcion = descripcion.strip().upper()

    for indice, fila in enumerate(leer_filas(grid)):
        contenido = [
            dato.upper()
            for dato in fila.values()
        ]

        if valor not in contenido:
            continue

        if descripcion and not any(
            descripcion in dato
            for dato in contenido
        ):
            continue

        return indice

    return None


def seleccionar_fila(grid, fila, columna=None):
    grid.currentCellRow = fila
    grid.selectedRows = str(fila)

    if columna:
        grid.currentCellColumn = columna
        grid.clickCurrentCell()
    else:
        grid.doubleClickCurrentCell()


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
        "SAP todavía no permite leer correctamente "
        f"sus sesiones. Último error: {ultimo_error}"
    )


def obtener_sesion_nueva(conexion):
    print("Leyendo sesiones existentes...")

    ids_anteriores = obtener_ids_sesiones(conexion)

    print(f"Sesiones detectadas: {len(ids_anteriores)}")
    print("Solicitando una sesión SAP nueva...")

    conexion.Children(0).CreateSession()

    inicio = time.monotonic()
    ultimo_error = None

    while time.monotonic() - inicio < TIMEOUT:
        try:
            cantidad = conexion.Children.Count

            for indice in range(cantidad):
                sesion = conexion.Children(indice)
                identificador = sesion.Id

                if identificador not in ids_anteriores:
                    print("Nueva sesión identificada.")
                    return sesion

        except Exception as error:
            ultimo_error = error

        time.sleep(INTERVALO)

    raise TimeoutError(
        "No se pudo identificar la nueva sesión SAP. "
        f"Último error: {ultimo_error}"
    )



def _normalizar_nombre_control(nombre):
    import unicodedata

    nombre = str(nombre or "").strip().casefold()
    nombre = unicodedata.normalize("NFD", nombre)
    nombre = "".join(
        caracter
        for caracter in nombre
        if unicodedata.category(caracter) != "Mn"
    )
    return " ".join(nombre.split())


def _obtener_controles_ventana(ventana):
    try:
        return ventana.descendants()
    except Exception:
        return []


def _marcar_recordar_decision(control):
    """
    Marca la casilla solo si está desmarcada.
    La casilla es opcional para autorizar la exportación.
    """
    try:
        estado = control.get_toggle_state()
        if estado == 0:
            control.click()
            return True
        if estado == 1:
            return True
    except Exception:
        pass

    try:
        estado = control.get_check_state()
        if estado == 0:
            control.click()
            return True
        if estado == 1:
            return True
    except Exception:
        pass

    # Si el proveedor UI Automation no expone el estado,
    # se intenta marcar mediante interacción directa.
    try:
        control.click_input()
        return True
    except Exception:
        try:
            control.click()
            return True
        except Exception:
            return False


def permitir_exportacion_sap(timeout=60):
    print("Buscando el permiso de seguridad de SAP...")

    inicio = time.monotonic()
    ventanas_detectadas = set()
    controles_detectados = set()
    ultimo_error = None

    # SAP GUI puede exponer el mismo diálogo de forma distinta
    # según la versión de Windows/SAP GUI y el proveedor de accesibilidad.
    escritorios = []

    for backend in ("uia", "win32"):
        try:
            escritorios.append((backend, Desktop(backend=backend)))
        except Exception as error:
            ultimo_error = error

    while time.monotonic() - inicio < timeout:
        for backend, escritorio in escritorios:
            try:
                ventanas = escritorio.windows()
            except Exception as error:
                ultimo_error = error
                continue

            for ventana in ventanas:
                try:
                    titulo = ventana.window_text().strip()
                    titulo_normalizado = _normalizar_nombre_control(titulo)

                    if titulo:
                        ventanas_detectadas.add(f"[{backend}] {titulo}")

                    if (
                        "seguridad sap gui" not in titulo_normalizado
                        and "sap gui security" not in titulo_normalizado
                    ):
                        continue

                    controles = _obtener_controles_ventana(ventana)
                    boton_permitir = None
                    casilla_recordar = None

                    for control in controles:
                        try:
                            nombre = (
                                control.element_info.name or ""
                            ).strip()

                            tipo = (
                                control.element_info.control_type or ""
                            ).strip()

                            # Windows puede devolver los textos con '&'
                            # para indicar teclas de acceso rápido y el
                            # backend win32 puede no informar control_type.
                            nombre_normalizado = _normalizar_nombre_control(
                                nombre.replace("&", "")
                            )
                            tipo_normalizado = _normalizar_nombre_control(
                                tipo
                            )

                            try:
                                clase = str(control.class_name() or "")
                            except Exception:
                                clase = ""

                            try:
                                texto_ventana = str(control.window_text() or "")
                            except Exception:
                                texto_ventana = ""

                            texto_normalizado = _normalizar_nombre_control(
                                texto_ventana.replace("&", "")
                            )
                            clase_normalizada = _normalizar_nombre_control(
                                clase
                            )

                            if nombre or tipo or clase or texto_ventana:
                                controles_detectados.add(
                                    f"{backend}: tipo={tipo} | "
                                    f"clase={clase} | "
                                    f"nombre={nombre} | texto={texto_ventana}"
                                )

                            nombres = {
                                nombre_normalizado,
                                texto_normalizado,
                            }

                            es_control_boton = (
                                tipo_normalizado == "button"
                                or "button" in tipo_normalizado
                                or clase_normalizada == "button"
                            )

                            es_control_casilla = (
                                tipo_normalizado in (
                                    "checkbox",
                                    "check box",
                                )
                                or "checkbox" in tipo_normalizado
                                or (
                                    clase_normalizada == "button"
                                    and any(
                                        "recordar mi decision" in valor
                                        or "remember my decision" in valor
                                        for valor in nombres
                                    )
                                )
                            )

                            if any(
                                valor in ("permitir", "allow")
                                for valor in nombres
                            ) and (
                                es_control_boton
                                or backend == "win32"
                            ):
                                boton_permitir = control

                            if any(
                                "recordar mi decision" in valor
                                or "remember my decision" in valor
                                for valor in nombres
                            ) and (
                                es_control_casilla
                                or backend == "win32"
                            ):
                                casilla_recordar = control

                        except Exception:
                            continue

                    # La casilla NO debe ser un requisito para continuar.
                    # El permiso se concede pulsando el botón Permitir.
                    if boton_permitir is None:
                        continue

                    print(
                        "Diálogo de seguridad localizado "
                        f"mediante {backend}: {titulo}"
                    )

                    if casilla_recordar is not None:
                        print("Casilla 'Recordar mi decisión' localizada.")
                        if _marcar_recordar_decision(casilla_recordar):
                            print("Preferencia de autorización marcada.")
                        else:
                            print(
                                "No se pudo marcar la preferencia; "
                                "se continuará con el permiso puntual."
                            )
                    else:
                        print(
                            "La casilla de recordar no fue expuesta "
                            "por el proveedor de accesibilidad."
                        )

                    print("Pulsando Permitir...")

                    try:
                        boton_permitir.click()
                    except Exception:
                        boton_permitir.click_input()

                    print("Permiso de exportación concedido.")
                    return

                except Exception as error:
                    ultimo_error = error
                    continue

        time.sleep(INTERVALO)

    print("\\nVentanas detectadas durante la búsqueda:")
    for titulo in sorted(ventanas_detectadas):
        print(f"- {titulo}")

    if controles_detectados:
        print("\\nControles detectados en las ventanas:")
        for control in sorted(controles_detectados):
            print(f"- {control}")

    raise TimeoutError(
        "No se encontró un botón de autorización 'Permitir' "
        "en la ventana Seguridad SAP GUI. "
        f"Último error: {ultimo_error}"
    )


def ejecutar_variante(sesion):
    print("Abriendo catálogo de variantes...")

    sesion.findById(
        "wnd[0]/tbar[1]/btn[17]"
    ).press()

    esperar_control(
        sesion,
        "wnd[1]/tbar[0]/btn[6]"
    ).press()

    grid = esperar_control(
        sesion,
        ID_VARIANTES
    )

    esperar_tabla(grid)

    print(f"Buscando variante {VARIANTE}...")

    fila = buscar_fila(
        grid,
        VARIANTE,
        DESCRIPCION_VARIANTE
    )

    if fila is None:
        raise RuntimeError(
            "No se encontró REPORTERECO con la descripción "
            "ReporteEWM/IM."
        )

    seleccionar_fila(grid, fila)
    esperar_sap_libre(sesion)

    print("Ejecutando variante...")

    sesion.findById(
        "wnd[0]/tbar[1]/btn[8]"
    ).press()

    esperar_sap_libre(sesion)


def seleccionar_layout(sesion):
    print("Abriendo Vista de posición...")

    sesion.findById(
        "wnd[0]/tbar[1]/btn[18]"
    ).press()

    esperar_sap_libre(sesion)

    print("Abriendo configuración de layout...")

    sesion.findById(
        "wnd[0]/tbar[1]/btn[33]"
    ).press()

    grid = esperar_control(
        sesion,
        ID_LAYOUT
    )

    esperar_tabla(grid)

    print("Aplicando filtro /NACIONAL...")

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

    fila = buscar_fila(
        grid,
        LAYOUT,
        DESCRIPCION_LAYOUT
    )

    if fila is None:
        raise RuntimeError(
            "No se encontró /NACIONAL con la descripción "
            "TRASLADO NACIONAL TMS."
        )

    print("Layout correcto encontrado.")

    seleccionar_fila(
        grid,
        fila,
        "TEXT"
    )

    esperar_sap_libre(sesion)


def exportar_excel(sesion):
    print("Preparando exportación a Excel...")

    grid = esperar_control(
        sesion,
        ID_RESULTADOS
    )

    esperar_tabla(grid)

    grid.contextMenu()
    grid.selectContextMenuItem("&XXL")

    print("Seleccionando formato Excel...")

    esperar_control(
        sesion,
        "wnd[1]/tbar[0]/btn[20]"
    ).press()

    esperar_sap_libre(sesion)

    print("Preparando confirmación y vigilancia del permiso...")

    boton_confirmar = esperar_control(
        sesion,
        "wnd[1]/tbar[0]/btn[11]"
    )

    resultado_permiso = {"error": None}

    def vigilar_permiso():
        try:
            permitir_exportacion_sap(timeout=60)
        except Exception as error:
            resultado_permiso["error"] = error

    vigilante = threading.Thread(
        target=vigilar_permiso,
        name="VigilantePermisoSAP",
        daemon=True
    )

    print("Vigilancia iniciada. Confirmando exportación...")

    vigilante.start()

    time.sleep(0.3)

    boton_confirmar.press()

    vigilante.join(timeout=61)

    if vigilante.is_alive():
        raise TimeoutError(
            "La vigilancia del permiso SAP no terminó."
        )

    if resultado_permiso["error"] is not None:
        raise resultado_permiso["error"]

    esperar_sap_libre(sesion)

    print("Exportación procesada por SAP.")


def main():
    print("Conectando con SAP GUI...")

    sap_gui = win32com.client.GetObject("SAPGUI")
    aplicacion = sap_gui.GetScriptingEngine

    print("Obteniendo conexión SAP...")

    if aplicacion.Children.Count == 0:
        raise RuntimeError(
            "No hay conexiones SAP abiertas."
        )

    conexion = aplicacion.Children(0)

    print("Creando una nueva sesión...")

    sesion = obtener_sesion_nueva(conexion)

    print(f"Nueva sesión: {sesion.Id}")

    print("Abriendo VL06F...")

    sesion.StartTransaction("VL06F")

    esperar_sap_libre(sesion)

    sesion.findById("wnd[0]").maximize()

    ejecutar_variante(sesion)
    seleccionar_layout(sesion)
    exportar_excel(sesion)

    print("\n" + "=" * 42)
    print("PROCESO COMPLETADO")
    print("=" * 42)
    print("Variante: REPORTERECO")
    print("Layout: /NACIONAL")
    print("Exportación: Excel")
    print("Autorización: procesada")
    print("Sesiones de trabajo: intactas")
    print("=" * 42)


if __name__ == "__main__":
    try:
        main()

    except Exception as error:
        print("\nERROR:")
        print(error)

    input("\nPresiona ENTER para cerrar...")
