# RELEVO — MONCAR RMH (raíz: dashboard + router de proyectos)
_Actualizado: 2026-12-02 10:45 · Rama: b2b-login (repo raíz) · remitos-app y moncar-erp en main_
Backlog completo: C:/Users/franc/Cerebro/wiki/proyectos/moncar-rmh/moncar-rmh-pendientes.md

## Para arrancar la próxima sesión
Cotización llaves 2027: preguntarle a Franco si ya les mandó los PDF a FENGSU y WISDOM TOOL (los Excel ya los mandó, pero ellos no veían
las fotos) y si llegaron las cotizaciones; si llegaron, cargarlas en "Comparación de costos por proveedor".

## Objetivo de la última sesión
Archivo para que FENGSU y WISDOM TOOL coticen PEDIDO LLAVES 2027 (solo total, con fotos) + llaves no encontradas en Wisdom Tool
en la Comparación — cumplido.

## Estado del repo
- Rama b2b-login, sin commitear (de sesiones anteriores, esta no los tocó): `.gitignore`, `CLAUDE.md`,
  `moncar-web/pagina-web/extraer_imagenes_rmh.py`, `.claude/launch.json`, `logos/`, `moncar-web/propuesta/`.
- Nuevo y sin commitear: `cotizaciones-llaves-2027/` (Excel y PDF por proveedor + `fotos-para-comparacion/`).
- Último commit: c9f18a4 Relevo de la sesión 2026-12-01 (códigos de proveedor en pedido llaves 2027).

## Decisiones pendientes (Franco)
- Comparación filas 28-53: tocar "Permitir acceso" (fotos #REF!) y pegar a mano las fotos de RM 025, 612, 642 y 799.
- Qué hacer con `cotizaciones-llaves-2027/`, `moncar-web/propuesta/` y `logos/` (versionar o ignorar).
- Códigos de proveedor de RM 103 y RM 718; transferir PEDIDO LLAVES 2027 a contacto.carbonkey.

## Comandos útiles
- Regenerar los archivos de cotización: scripts en el scratchpad de la sesión (no versionados); la receta está en el Cerebro,
  `wiki/conceptos/excel-fotos-para-proveedores.md` (openpyxl + TwoCellAnchor; PDF con Edge headless desde PowerShell).

## Trampas / no hacer
- No usar "fotos dentro de la celda" (richData) en Excel: Google Sheets las muestra como #VALUE!.
- El conector de Google está logueado con la cuenta **personal**; la de MONCAR es `contacto.carbonkey@gmail.com`.
- Las fotos `=IMAGE()` dependen de `www.moncar-rmh.com.ar/imagenes/`: no renombrar ni borrar esas imágenes.
- No leer ni mostrar PINes/claves de `.env.local`.

## Historial
- 2026-12-02: Excel + PDF para que FENGSU y WISDOM TOOL coticen PEDIDO LLAVES 2027; 24 RM no encontrados en Wisdom Tool en la Comparación.
- 2026-12-01 (2): PEDIDO LLAVES 2027 vs orden de compra RMH del ERP (hoja Juli) y códigos de proveedor en Pedido total.
- 2026-12-01: remitos-app Visitas por vendedor (+ Franco) y Agenda de cobros y recordatorios con ERP 0052, en producción.
- 2026-11-20: carpeta logos/ y ficha completa del producto en el ERP (0048, producción); decidido el stock en remitos-app solo admin.
- 2026-11-19: planilla Google Sheets PEDIDO LLAVES 2027 (hoja por familiar + Pedido total bloqueada, fotos de la web).
