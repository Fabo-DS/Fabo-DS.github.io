# Avisos diarios de finanzas con Power Automate

La plataforma es una página estática: sólo hace cosas cuando alguien la tiene abierta. Para que el correo de
vencimientos salga aunque nadie entre ese día, lo manda un **flujo programado de Power Automate** que corre todos
los días a las 8:00 (hora de Chile) con la cuenta de Valeria, así los correos salen desde su buzón.

**La guía paso a paso, con expresiones listas para copiar, está en
[`avisos-power-automate.html`](avisos-power-automate.html)**
(publicada en <https://documentos.abscontrol.cl/finanzas/avisos-power-automate.html>; también se abre desde
Finanzas > Avisos y acceso).

## Qué hace

- Lee `ConfigFinanzas` y `FacturasCC` de `/sites/Administracion` y `Cotizaciones` de `/sites/Cotizaciones`.
- Arma el mismo correo que `correoResumen(avisosDelDia(...))` de `finanzas/datos.js`: mismo asunto, mismas filas
  y mismo cuerpo que muestra la app en "Correo de hoy". Si no hay nada que avisar, no envía.
- Reglas (`tocaAviso`, `pendientes`, `avisosDelDia`):

| Qué | Cuándo se avisa |
| --- | --- |
| Factura emitida con saldo, vencida | El día siguiente al vencimiento y luego cada `RepetirCadaDias` días (1, 8, 15… con 7) |
| Factura emitida con saldo, por vencer | Cuando faltan exactamente `DiasAntes` días |
| Oferta Enviada o En negociación con la validez vencida | Igual que una factura vencida |
| Factura «por revisar» (`Avisar = No`, vencidas emitidas antes de 2026) | Nunca |

  También respeta `AvisarFacturas`, `AvisarCotizaciones` y `CopiarJefe` de `ConfigFinanzas`.

- No guarda qué se avisó: la regla de días hace que cada factura salga sólo los días que le toca. Por eso el botón
  "Enviar ahora desde mi correo" de la app es sólo un respaldo para el día en que el flujo no corrió; si se usa el
  mismo día que el flujo, el correo llega dos veces.

## Columnas que usa el flujo

Todas son de texto y las escribe la app (`facturaACampos`, `configACampos`, `cotACampos`):

- `FacturasCC`: `Estado`, `Saldo`, `FechaVencimiento` (aaaa-mm-dd), `Folio`, `Centro`, `Cliente`, `EstadoPago`,
  `JefeProyecto`, `Avisar`.
- `ConfigFinanzas`: `Destinatarios` (separados por `;`), `DiasAntes`, `RepetirCadaDias`, `AvisarFacturas`,
  `AvisarCotizaciones`, `CopiarJefe`.
- `Cotizaciones`: `Estado`, `Numero`, `Title`, `Cliente`, `Moneda`, `Total` (neto), `FechaEmision`, `FechaVencimiento`.

## Si se cambian las reglas o el correo

Al cambiar `tocaAviso`, `avisosDelDia`, `correoResumen` o esas columnas, hay que actualizar las expresiones de
`avisos-power-automate.html` y avisar a quien administra el flujo para que las vuelva a pegar.

## Botón "Enviar ahora desde mi correo"

Usa Microsoft Graph con el permiso delegado `Mail.Send` de la app de Entra ID (ver `docs/REGISTRO-ENTRA-ID.md`) y
la URI de redirección `/finanzas/`. Envía desde el buzón de quien está conectado.
