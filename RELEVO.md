# RELEVO — MONCAR RMH (raíz: dashboard + router de proyectos)
_Actualizado: 2026-12-01 23:59 · Rama: b2b-login (repo raíz) · remitos-app y moncar-erp en main_
Backlog completo: C:/Users/franc/Cerebro/wiki/proyectos/moncar-rmh/moncar-rmh-pendientes.md

## Para arrancar la próxima sesión
PEDIDO LLAVES 2027: Pedido total ya tiene en la columna A el código del último proveedor (36 de 43). Preguntarle a Franco
si consiguió los de **RM 103** y **RM 718** (son los únicos pedidos sin código) y si quiere también los LM del proveedor nuevo.

## Objetivo de la última sesión
Comparar la hoja Juli con la orden de compra RMH del ERP y cargar el código de proveedor en Pedido total — cumplido
(faltan 7 códigos que no están en ningún archivo de importaciones: RM 025, 103, 403, 404, 612, 642, 799).

## Estado del repo
- Repo raíz (rama b2b-login), sin commitear, de sesiones anteriores (esta no los tocó): `.gitignore`, `CLAUDE.md`,
  `moncar-web/pagina-web/extraer_imagenes_rmh.py`, `.claude/launch.json`, `logos/`, `moncar-web/propuesta/`.
- Esta sesión no tocó código: solo la planilla de Google (Pedido total, columna A).

## Decisiones pendientes (Franco)
- Códigos de proveedor de RM 103 (30 u.) y RM 718 (20 u.); confirmar los 5 que cambiaron en la imp. 9 (RM 106, 111, 414, 417, 420).
- ¿Agregar columna con los códigos LM del proveedor nuevo (solo hay para 19 RM)?
- Transferir la propiedad de PEDIDO LLAVES 2027 a contacto.carbonkey (Compartir → Transferir propiedad) y aceptarla.
- Qué hacer con `moncar-web/propuesta/` y `logos/` (versionar o ignorar).

## Comandos útiles
- Orden de compra RMH del ERP con datos reales: `npm run vista-local` en `moncar-erp/` (localhost:3199) y en la consola
  `rpCompraFilas(rpCalc('RMH'))` (cantidad sugerida = `rpCant('RMH', fila)`).
- Excel de Drive: .xlsx se leen con `read_file_content`; .xls se bajan con `download_file_content` y se leen con xlrd.

## Trampas / no hacer
- El conector de Google está logueado con la cuenta **personal**; la de MONCAR es `contacto.carbonkey@gmail.com`.
- Las fotos `=IMAGE()` de PEDIDO LLAVES 2027 dependen de `www.moncar-rmh.com.ar/imagenes/`: no renombrar ni borrar esas imágenes.
- `impotación 09.25 segunda parte.xlsx` (imp. 9) tiene la columna de código chino corrida: no usarla como fuente.
- No leer ni mostrar PINes/claves de `.env.local`.

## Historial
- 2026-12-01 (2): PEDIDO LLAVES 2027 vs orden de compra RMH del ERP (hoja Juli) y códigos de proveedor en Pedido total.
- 2026-12-01: remitos-app Visitas por vendedor (+ Franco) y Agenda de cobros y recordatorios con ERP 0052, en producción.
- 2026-11-20: carpeta logos/ y ficha completa del producto en el ERP (0048, producción); decidido el stock en remitos-app solo admin.
- 2026-11-19: planilla Google Sheets PEDIDO LLAVES 2027 (hoja por familiar + Pedido total bloqueada, fotos de la web).
- 2026-11-17: Visitas de Andi: inicio con resumen, zona con sugerencias, ficha con contacto y notas, navegación (producción).
