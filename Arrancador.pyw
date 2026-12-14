
import sys
import subprocess
import tkinter as tk
from tkinter import messagebox
from pathlib import Path
from datetime import datetime

if getattr(sys, "frozen", False):
    CARPETA = Path(sys.executable).resolve().parent
    ARCHIVO_CONTROL_TOWER = CARPETA / "Inicio_Control_Tower.exe"
else:
    CARPETA = Path(__file__).resolve().parent
    ARCHIVO_CONTROL_TOWER = CARPETA / "Inicio_Control_Tower.py"

CARPETA_LOGS = CARPETA / "LOGS"
ARCHIVO_LOG = CARPETA_LOGS / "error_arranque.log"


def registrar_error(error):
    CARPETA_LOGS.mkdir(parents=True, exist_ok=True)

    with open(ARCHIVO_LOG, "a", encoding="utf-8") as archivo:
        archivo.write(
            f"\n[{datetime.now():%d/%m/%Y %H:%M:%S}]\n{error}\n"
        )


def iniciar():
    try:
        if not ARCHIVO_CONTROL_TOWER.is_file():
            raise FileNotFoundError(
                f"No se encontró el archivo:\n{ARCHIVO_CONTROL_TOWER}"
            )

        CARPETA_LOGS.mkdir(parents=True, exist_ok=True)

        if getattr(sys, "frozen", False):
            comando = [str(ARCHIVO_CONTROL_TOWER)]
        else:
            pythonw = Path(sys.executable).with_name("pythonw.exe")

            if not pythonw.is_file():
                raise FileNotFoundError(
                    f"No se encontró pythonw.exe:\n{pythonw}"
                )

            comando = [str(pythonw), str(ARCHIVO_CONTROL_TOWER)]

        subprocess.Popen(
            comando,
            cwd=str(CARPETA),
            creationflags=subprocess.CREATE_NO_WINDOW
        )

    except Exception as error:
        registrar_error(error)

        ventana = tk.Tk()
        ventana.withdraw()

        messagebox.showerror(
            "CONTROL TOWER | Error de arranque",
            f"No se pudo iniciar el sistema.\n\n{error}\n\n"
            f"Registro:\n{ARCHIVO_LOG}"
        )

        ventana.destroy()


if __name__ == "__main__":
    iniciar()
