# RELEVO — MONCAR RMH (raíz: dashboard + router de proyectos)
_Actualizado: 2026-12-17 17:31 · Rama: catalogo-juli (repo raíz, igual a dev) · sitio/ en main_
Backlog completo: C:/Users/franc/Cerebro/wiki/proyectos/moncar-rmh/moncar-rmh-pendientes.md

## Para arrancar la próxima sesión
Preguntarle a Franco si pasó Vercel a Pro (la web ya se manda a clientes) y si Juli tiene algún ajuste del catálogo.
Cotización llaves 2027 sigue esperando que Franco elija proveedor (FENGSU vs WISDOM, ver pendientes).

## Objetivo de la última sesión
Web moncar-rmh.com.ar como catálogo solo para mirar, para que Juli la mande a clientes: sin precios ni pedido,
"Consultar" → WhatsApp de Juli (+54 9 11 6021-1009), sin email — cumplido y publicado.

## Estado del repo
- Rama `catalogo-juli` (repo raíz): mismo commit que `dev` (e9f10a3). `sitio/` (moncar-rmh-web): `main` 0abfd1b, en producción.
- Sin commitear (de sesiones anteriores, no tocados): `.gitignore`, `CLAUDE.md`, `moncar-web/pagina-web/extraer_imagenes_rmh.py`,
  `.claude/launch.json`, `MEEG_*.png`, `cotizaciones-llaves-2027/`, `logos/`, `moncar-web/propuesta/`.
  Nuevo sin commitear: `moncar-web/.claude/launch.json` (servidor `pagina-web` en el puerto 8090 para ver `sitio/` en local).
- Último commit de código: e9f10a3 Web: modo catálogo para Juli.

## Decisiones pendientes (Franco)
- Pasar Vercel a Pro (USD 20/mes) ahora que la web se usa con clientes.
- Qué hacer con los archivos sin commitear de arriba (versionar o ignorar).

## Comandos útiles
- Regenerar la web (modo catálogo, default): `python moncar-web/pagina-web/generar_sitio_drive.py`; con precios y carrito: `--con-pedido`.
  Publicar: desde `moncar-web/pagina-web/sitio/` commit + push a `main` (Vercel publica solo).
- Ver el sitio en vivo con curl: seguir redirecciones (`curl -sL`), el dominio redirige a `www`.

## Trampas / no hacer
- Los relevos de 2026-11 a 2026-12-03 están commiteados en `b2b-login`, no en `dev`: `dev` y `b2b-login` divergen (15 commits).
- `b2b-login` (web con login) sigue sin publicar: no mezclarla con `main` del sitio sin que Franco lo pida.
- El preview de Vercel pide login con la cuenta de MONCAR; no se puede ver desde el navegador de Claude.
- No leer ni mostrar PINes/claves de `.env.local`.

## Historial
- 2026-12-17: web en modo catálogo para Juli (sin precios ni pedido, Consultar → WhatsApp de Juli), publicada en moncar-rmh.com.ar.
- 2026-12-03: cotizaciones FENGSU y WISDOM TOOL cargadas en PEDIDO LLAVES 2027 + hojas por proveedor y Excel/PDF; fotos 413/505/717.
- 2026-12-02: Excel + PDF para que FENGSU y WISDOM TOOL coticen PEDIDO LLAVES 2027; 24 RM no encontrados en Wisdom Tool en la Comparación.
- 2026-12-01 (2): PEDIDO LLAVES 2027 vs orden de compra RMH del ERP (hoja Juli) y códigos de proveedor en Pedido total.
- 2026-12-01: remitos-app Visitas por vendedor (+ Franco) y Agenda de cobros y recordatorios con ERP 0052, en producción.
