# RELEVO — MONCAR RMH (raíz: dashboard + router de proyectos)
_Actualizado: 2026-12-03 · Rama: b2b-login (repo raíz) · remitos-app y moncar-erp en main_
Backlog completo: C:/Users/franc/Cerebro/wiki/proyectos/moncar-rmh/moncar-rmh-pendientes.md

## Para arrancar la próxima sesión
Cotización llaves 2027: preguntarle a Franco qué proveedor eligió (FENGSU US$ 5.840 sin MOQ vs WISDOM US$ 5.083 sin MOQ /
≈ US$ 20.644 con su MOQ) y si corrigió las cantidades en rojo (RM 023, 036, 714). Con el proveedor elegido, regenerar su
Excel+PDF con `cotizaciones-llaves-2027/exportar_proveedor.py`.

## Objetivo de la última sesión
Cargar las cotizaciones de FENGSU y WISDOM TOOL en PEDIDO LLAVES 2027 (FOB, LM, MOQ, pzs/caja, comparación, notas) + hoja
por proveedor exportable con fotos — cumplido.

## Estado del repo
- Rama b2b-login, sin commitear (de sesiones anteriores): `.gitignore`, `CLAUDE.md`,
  `moncar-web/pagina-web/extraer_imagenes_rmh.py`, `.claude/launch.json`, `logos/`, `moncar-web/propuesta/`.
- Sin commitear: `cotizaciones-llaves-2027/` (Excel/PDF por proveedor "- COTIZADO", `exportar_proveedor.py`,
  `fotos-proveedores/RM_413.jpeg` recortada, `fotos-para-comparacion/`).
- Último commit: afbab64 Relevo de la sesión 2026-12-02 (cotización llaves 2027).

## Decisiones pendientes (Franco)
- Elegir proveedor (el pedido va a uno solo); negociar MOQ con WISDOM; confirmar códigos propuestos por FENGSU
  (RM 103 FS043B-18, RM 111 WG-DC00035, RM 718 WG-KLD04-4); cotizar RM 402/417/799.
- Qué hacer con `cotizaciones-llaves-2027/`, `moncar-web/propuesta/` y `logos/` (versionar o ignorar).
- Transferir PEDIDO LLAVES 2027 a contacto.carbonkey.

## Comandos útiles
- Excel+PDF de un proveedor: leer su hoja (A4:I46) con el conector de Sheets, armar el JSON (proveedor, titulo, subtitulo,
  encabezados, filas, total) y correr desde PowerShell: `python cotizaciones-llaves-2027/exportar_proveedor.py datos.json`.

## Trampas / no hacer
- No tocar las cantidades de las hojas familiares ni nada que arme el pedido sin que Franco lo pida.
- Planilla: el separador de fórmulas es `;`. Las fotos de Pedido total col D son en parte `=IMAGE` y en parte pegadas o
  flotando; una referencia (`='Pedido total'!D28`) muestra una foto en celda, pero no una flotante.
- Subir una foto a Sheets: el diálogo es un iframe inaccesible; copiar la imagen al portapapeles con PowerShell, Ctrl+V y
  menú de la imagen → "Colocar imagen en celda seleccionada".
- El conector de Google está logueado con la cuenta **personal**; la de MONCAR es `contacto.carbonkey@gmail.com`.
- No leer ni mostrar PINes/claves de `.env.local`.

## Historial
- 2026-12-03: cotizaciones FENGSU y WISDOM TOOL cargadas en PEDIDO LLAVES 2027 + hojas por proveedor y Excel/PDF; fotos 413/505/717.
- 2026-12-02: Excel + PDF para que FENGSU y WISDOM TOOL coticen PEDIDO LLAVES 2027; 24 RM no encontrados en Wisdom Tool en la Comparación.
- 2026-12-01 (2): PEDIDO LLAVES 2027 vs orden de compra RMH del ERP (hoja Juli) y códigos de proveedor en Pedido total.
- 2026-12-01: remitos-app Visitas por vendedor (+ Franco) y Agenda de cobros y recordatorios con ERP 0052, en producción.
- 2026-11-20: carpeta logos/ y ficha completa del producto en el ERP (0048, producción); decidido el stock en remitos-app solo admin.
