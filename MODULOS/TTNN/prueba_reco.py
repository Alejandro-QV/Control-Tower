
import time
import threading
from datetime import datetime, timedelta

import win32com.client
import win32gui
import win32con


INTERVALO = 0.2
TIMEOUT = 60

ID_VARIANTES = "wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell"
ID_FECHA = "wnd[0]/usr/ctxtS_FATEN-LOW"
ID_FECHA_FIN = "wnd[0]/usr/ctxtS_FATEN-HIGH"
ID_RESULTADOS = "wnd[0]/usr/shell"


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


def obtener_dialogo_seguridad():
    ventana = win32gui.FindWindow(
        "#32770",
        "Seguridad SAP GUI"
    )

    if ventana and win32gui.IsWindowVisible(ventana):
        return ventana

    return None


def obtener_boton_permitir(ventana):
    boton = None

    def buscar(hwnd, _):
        nonlocal boton

        try:
            if (
                win32gui.GetClassName(hwnd) == "Button"
                and win32gui.GetWindowText(hwnd).strip() == "&Allow"
                and win32gui.IsWindowEnabled(hwnd)
                and win32gui.IsWindowVisible(hwnd)
            ):
                boton = hwnd

        except Exception:
            pass

    win32gui.EnumChildWindows(
        ventana,
        buscar,
        None
    )

    return boton


def esperar_cierre_dialogo(timeout=5):
    inicio = time.monotonic()
    ausente_desde = None

    while time.monotonic() - inicio < timeout:
        ventana_actual = obtener_dialogo_seguridad()

        if ventana_actual is None:
            if ausente_desde is None:
                ausente_desde = time.monotonic()

            if time.monotonic() - ausente_desde >= 1.5:
                return True

        else:
            ausente_desde = None

        time.sleep(INTERVALO)

    return False


def permitir_exportacion_sap(timeout=60):
    print("Buscando el diálogo de seguridad de SAP...")

    inicio = time.monotonic()

    while time.monotonic() - inicio < timeout:

        ventana = obtener_dialogo_seguridad()

        if ventana is None:
            time.sleep(INTERVALO)
            continue

        boton = obtener_boton_permitir(ventana)

        if boton is None:
            time.sleep(INTERVALO)
            continue

        padre = win32gui.GetParent(boton)
        control_id = win32gui.GetDlgCtrlID(boton)

        print("Diálogo de seguridad localizado.")
        print(f"Ventana: {ventana}")
        print(f"Botón Permitir: {boton}")
        print(f"ID del control: {control_id}")

        print("Intentando autorización mediante BM_CLICK...")

        win32gui.SendMessage(
            boton,
            win32con.BM_CLICK,
            0,
            0
        )

        if esperar_cierre_dialogo(timeout=3):
            print("Autorización confirmada.")
            print("Diálogo de seguridad cerrado.")
            return

        print("El diálogo continúa abierto.")
        print("Intentando autorización mediante WM_COMMAND...")

        ventana_actual = obtener_dialogo_seguridad()

        if ventana_actual is None:
            if esperar_cierre_dialogo(timeout=3):
                print("Autorización confirmada.")
                return
            continue

        boton_actual = obtener_boton_permitir(ventana_actual)

        if boton_actual is None:
            time.sleep(INTERVALO)
            continue

        padre_actual = win32gui.GetParent(boton_actual)
        control_id_actual = win32gui.GetDlgCtrlID(boton_actual)

        win32gui.SendMessage(
            padre_actual,
            win32con.WM_COMMAND,
            control_id_actual,
            boton_actual
        )

        if esperar_cierre_dialogo(timeout=5):
            print("Autorización confirmada.")
            print("Diálogo de seguridad cerrado.")
            return

        raise TimeoutError(
            "SAP mantiene abierto el diálogo de seguridad. "
            "Los dos mecanismos de autorización fallaron."
        )

    raise TimeoutError(
        "No apareció el diálogo de seguridad de SAP "
        "con el botón Permitir."
    )


def ejecutar_reco(sesion):
    sesion.findById("wnd[0]").maximize()

    print("Abriendo la transacción ZP2MR016...")

    sesion.findById(
        "wnd[0]/tbar[0]/okcd"
    ).text = "/nZP2MR016"

    sesion.findById("wnd[0]").sendVKey(0)
    esperar_sap_libre(sesion)

    print("Abriendo el selector de variantes...")

    sesion.findById(
        "wnd[0]/tbar[1]/btn[17]"
    ).press()

    esperar_control(
        sesion,
        "wnd[1]/tbar[0]/btn[6]"
    ).press()

    esperar_sap_libre(sesion)

    tabla = esperar_control(
        sesion,
        ID_VARIANTES
    )

    tabla.setCurrentCell(1, "TEXT")
    tabla.selectedRows = "1"
    tabla.doubleClickCurrentCell()

    esperar_sap_libre(sesion)

    fecha_actual = datetime.now().date()
    fecha_inicio = fecha_actual - timedelta(days=1)

    fecha_inicio_texto = fecha_inicio.strftime("%d.%m.%Y")
    fecha_fin_texto = fecha_actual.strftime("%d.%m.%Y")

    print("Configurando rango de fechas RECO...")
    print(f"Fecha inicial: {fecha_inicio_texto}")
    print(f"Fecha final: {fecha_fin_texto}")

    campo_fecha_inicio = esperar_control(
        sesion,
        ID_FECHA
    )

    campo_fecha_inicio.text = fecha_inicio_texto
    campo_fecha_inicio.caretPosition = len(fecha_inicio_texto)

    campo_fecha_fin = esperar_control(
        sesion,
        ID_FECHA_FIN
    )

    campo_fecha_fin.text = fecha_fin_texto
    campo_fecha_fin.caretPosition = len(fecha_fin_texto)

    print("Rango de fechas ingresado correctamente.")

    print("Ejecutando la consulta RECO...")

    sesion.findById(
        "wnd[0]/tbar[1]/btn[8]"
    ).press()

    esperar_sap_libre(sesion)

    print("Iniciando exportación a Excel...")

    tabla_resultados = esperar_control(
        sesion,
        ID_RESULTADOS
    )

    tabla_resultados.contextMenu()
    tabla_resultados.selectContextMenuItem("&XXL")

    esperar_sap_libre(sesion)

    print("Seleccionando formato Excel...")

    esperar_control(
        sesion,
        "wnd[1]/tbar[0]/btn[20]"
    ).press()

    esperar_sap_libre(sesion)

    print(
        "Preparando confirmación y vigilancia del permiso..."
    )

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

    print(
        "Vigilancia iniciada. Confirmando exportación..."
    )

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

    print("Permiso concedido. Esperando la exportación...")

    esperar_sap_libre(sesion, timeout=TIMEOUT)

    time.sleep(2)

    print("SAP terminó la operación de exportación.")
    print("Exportación RECO completada.")


def main():
    print("Conectando con SAP GUI...")

    sap_gui = win32com.client.GetObject("SAPGUI")
    aplicacion = sap_gui.GetScriptingEngine

    if aplicacion.Children.Count == 0:
        raise RuntimeError(
            "No hay conexiones SAP abiertas."
        )

    conexion = aplicacion.Children(0)

    sesion = obtener_sesion_nueva(conexion)

    print(f"Nueva sesión: {sesion.Id}")

    ejecutar_reco(sesion)

    fecha_actual = datetime.now().date()
    fecha_inicio = fecha_actual - timedelta(days=1)

    print("\n" + "=" * 42)
    print("PROCESO RECO COMPLETADO")
    print("=" * 42)
    print("Transacción: ZP2MR016")
    print(f"Fecha inicial: {fecha_inicio.strftime('%d.%m.%Y')}")
    print(f"Fecha final: {fecha_actual.strftime('%d.%m.%Y')}")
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
