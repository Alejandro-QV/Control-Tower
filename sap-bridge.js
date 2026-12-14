(() => {
  "use strict";
  const BASE = "http://127.0.0.1:8765";
  const $ = id => document.getElementById(id);
  const log = message => {
    const el = $("logs");
    if (el) {
      el.textContent += (el.textContent ? "\n" : "") + "[" + new Date().toLocaleTimeString("es-PE") + "] " + message;
      el.scrollTop = el.scrollHeight;
    }
  };
  async function get(path) {
    const controller = new AbortController();
    const timeout = setTimeout(() => controller.abort(), 3500);
    try {
      const response = await fetch(BASE + path, {method:"GET",mode:"cors",cache:"no-store",credentials:"omit",signal:controller.signal});
      if (!response.ok) throw new Error("HTTP " + response.status);
      return await response.json();
    } finally { clearTimeout(timeout); }
  }
  function showStatus(ok, text) {
    $("connection").className = "connection " + (ok ? "ok" : "bad");
    $("connectionText").textContent = text;
    $("kpiAgent").textContent = ok ? "Puente activo" : "Sin conexión";
  }
  async function checkBridge() {
    const button = $("connect"); button.disabled = true;
    try {
      const health = await get("/health");
      if (!health.ok || health.service !== "ControlTowerBridge") throw new Error("Respuesta local no válida.");
      const result = await get("/sap/sessions");
      const sap = result.sap || {};
      showStatus(true, sap.connected ? "SAP GUI conectado" : "Puente activo · SAP sin sesión");
      $("kpiRows").textContent = "—";
      $("kpiEntities").textContent = String(sap.sessions || 0);
      $("sessionInfo").textContent = sap.message + " Conexiones: " + (sap.connections || 0) + " · Sesiones: " + (sap.sessions || 0) + ".";
      log("Puente local verificado. " + sap.message);
      $("moduleNotice").textContent = "Conexión local validada. La ejecución de TTII y TTNN se habilitará después de integrar sus rutinas SAP al puente.";
    } catch (error) {
      showStatus(false, "Puente local no detectado");
      $("sessionInfo").textContent = "No se pudo contactar con 127.0.0.1:8765. Comprueba que se haya realizado la configuración inicial y que el puente esté ejecutándose.";
      log("No se pudo conectar con el puente local: " + (error.name === "AbortError" ? "tiempo de espera agotado" : error.message));
    } finally { button.disabled = false; }
  }
  document.addEventListener("DOMContentLoaded", () => {
    $("connect").addEventListener("click", checkBridge);
    $("clearLogs").addEventListener("click", () => $("logs").textContent = "");
    checkBridge();
  });
})();