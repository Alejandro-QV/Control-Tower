# Control Tower Web

Interfaz web publicada en GitHub Pages:
https://alejandro-qv.github.io/Control-Tower/

## Arquitectura
- `index.html`: interfaz pública.
- `web_agent.py`: agente local de Windows; escucha únicamente en `127.0.0.1:8765`.
- `INICIAR_SERVICIO_WEB.bat`: inicia el agente y abre la interfaz web.
- Los módulos TTII y TTNN se ejecutan en el equipo de cada usuario porque automatizan SAP GUI mediante Windows COM / SAP GUI Scripting y utilizan Excel local.

## Uso por cada persona
1. Descargar/clonar el repositorio en su equipo Windows con SAP GUI instalado.
2. Ejecutar una vez `INICIAR_CONTROL_TOWER.bat` para preparar Python y las dependencias requeridas.
3. Abrir SAP GUI e iniciar su sesión habitual.
4. Ejecutar `INICIAR_SERVICIO_WEB.bat`.
5. Mantener abierta la ventana del agente y utilizar la web pública.

## Qué necesita cada usuario
- Windows.
- SAP GUI instalado y acceso autorizado al sistema SAP.
- Preparación local inicial del proyecto (incluye Python y dependencias).
- El agente local activo mientras ejecuta TTII o TTNN.

## Importante
GitHub Pages solo publica la interfaz; no ejecuta SAP GUI ni los módulos Python. No existe una forma segura de que una página web controle directamente SAP GUI sin un componente local o sin trasladar la automatización a otra máquina. Con esta arquitectura no se paga un servidor: cada usuario ejecuta el proceso en su propio equipo y con su propia sesión SAP.

El agente no recibe ni almacena credenciales SAP. Solo acepta órdenes para iniciar los módulos permitidos y se enlaza a localhost.
