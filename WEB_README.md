# Control Tower Web

Interfaz web de Control Tower publicada con GitHub Pages.

## Arquitectura
- `index.html`: panel web.
- `web_agent.py`: agente local para Windows. Escucha únicamente en `127.0.0.1:8765`.
- `INICIAR_SERVICIO_WEB.bat`: inicia el agente y abre la web.
- Los módulos TTII y TTNN siguen ejecutándose localmente, porque automatizan SAP GUI y Excel mediante Windows COM/pywin32.

## Puesta en marcha
1. Descarga o actualiza este repositorio en un equipo Windows con SAP GUI y Python configurados.
2. Ejecuta `INICIAR_SERVICIO_WEB.bat`.
3. Mantén abierta la ventana del agente local.
4. Abre `https://alejandro-qv.github.io/Control-Tower/`.
5. Espera a que el indicador muestre **Agente local conectado** y ejecuta TTII o TTNN.

El agente no recibe ni guarda credenciales SAP. La web solo envía la orden para iniciar uno de los dos scripts existentes en el propio equipo.

## Publicación
El workflow `.github/workflows/pages.yml` publica `index.html` en GitHub Pages en cada cambio relevante de la rama `main`. En Settings → Pages, selecciona **GitHub Actions** como origen si aún no está configurado.
