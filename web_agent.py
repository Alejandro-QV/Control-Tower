from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path
import json
import os
import subprocess
import sys
from datetime import datetime

ROOT = Path(__file__).resolve().parent
HOST = "127.0.0.1"
PORT = 8765
ALLOWED_ORIGINS = {
    "https://alejandro-qv.github.io",
    "http://localhost:8000",
    "http://127.0.0.1:8000",
}
MODULES = {
    "TTII": ROOT / "MODULOS" / "TTII" / "Automatizacion_Reporte_TTII.py",
    "TTNN": ROOT / "MODULOS" / "TTNN" / "Automatizacion_Reporte_TTNN.py",
}
processes = {"TTII": None, "TTNN": None}
LOG_DIR = ROOT / "LOGS"
LOG_DIR.mkdir(exist_ok=True)
AGENT_LOG = LOG_DIR / "web_agent.log"

def log(message):
    line = f"[{datetime.now():%Y-%m-%d %H:%M:%S}] {message}"
    with AGENT_LOG.open("a", encoding="utf-8") as f:
        f.write(line + "\n")

def process_state():
    data = {}
    for name, proc in processes.items():
        running = proc is not None and proc.poll() is None
        data[name] = {"running": running, "pid": proc.pid if running else None}
    return data

class Handler(BaseHTTPRequestHandler):
    def headers(self, status=200):
        origin = self.headers_in.get("Origin", "")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        if origin in ALLOWED_ORIGINS:
            self.send_header("Access-Control-Allow-Origin", origin)
            self.send_header("Vary", "Origin")
            self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
            self.send_header("Access-Control-Allow-Headers", "Content-Type")
            self.send_header("Access-Control-Allow-Private-Network", "true")
        self.end_headers()

    def send_json(self, payload, status=200):
        self.headers(status)
        self.wfile.write(json.dumps(payload, ensure_ascii=False).encode("utf-8"))

    def do_OPTIONS(self):
        self.headers(204)

    def do_GET(self):
        if self.path == "/api/health":
            return self.send_json({"ok": True, "service": "Control Tower Local Agent"})
        if self.path == "/api/status":
            logs = []
            if AGENT_LOG.exists():
                logs = AGENT_LOG.read_text(encoding="utf-8", errors="replace").splitlines()[-12:]
            return self.send_json({"ok": True, "processes": process_state(), "logs": logs})
        return self.send_json({"error": "Ruta no encontrada"}, 404)

    def do_POST(self):
        origin = self.headers_in.get("Origin", "")
        if origin not in ALLOWED_ORIGINS:
            return self.send_json({"error": "Origen no autorizado"}, 403)
        if self.path != "/api/run":
            return self.send_json({"error": "Ruta no encontrada"}, 404)
        try:
            length = int(self.headers_in.get("Content-Length", "0"))
            if length < 1 or length > 2048:
                return self.send_json({"error": "Solicitud inválida"}, 400)
            payload = json.loads(self.rfile.read(length).decode("utf-8"))
            module = payload.get("module")
            if module not in MODULES:
                return self.send_json({"error": "Módulo no válido"}, 400)
            script = MODULES[module]
            if not script.is_file():
                return self.send_json({"error": f"No se encontró el archivo del módulo: {script}"}, 404)
            current = processes[module]
            if current is not None and current.poll() is None:
                return self.send_json({"error": f"{module} ya está en ejecución", "pid": current.pid}, 409)
            log(f"Solicitud de ejecución recibida: {module}")
            output = LOG_DIR / f"web_{module.lower()}.log"
            stream = output.open("a", encoding="utf-8")
            flags = getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
            processes[module] = subprocess.Popen(
                [sys.executable, str(script)],
                cwd=str(ROOT),
                stdout=stream,
                stderr=subprocess.STDOUT,
                creationflags=flags,
                close_fds=True
            )
            log(f"{module} iniciado. PID={processes[module].pid}")
            return self.send_json({"ok": True, "module": module, "pid": processes[module].pid})
        except Exception as exc:
            log(f"Error al iniciar módulo: {exc}")
            return self.send_json({"error": str(exc)}, 500)

    def log_message(self, fmt, *args):
        log(fmt % args)

    @property
    def headers_in(self):
        return self.headers

if __name__ == "__main__":
    log("Agente web iniciado en http://127.0.0.1:8765")
    print("CONTROL TOWER - AGENTE WEB")
    print("Servicio local: http://127.0.0.1:8765")
    print("Deja esta ventana abierta mientras usas la web.")
    HTTPServer((HOST, PORT), Handler).serve_forever()
