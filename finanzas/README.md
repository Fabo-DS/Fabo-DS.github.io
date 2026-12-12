# Finanzas

Facturas emitidas a clientes por cada centro de costo, pagos confirmados a mano y avisos de vencimiento por correo.
Página: `/finanzas/` (demo sin SharePoint: `/finanzas/?demo=1`; como persona de finanzas: `?demo=1&como=ana`).

## Qué hace

- **Resumen:** por cobrar, vencido, cobrado en los últimos 30 días y por emitir; antigüedad de lo vencido
  (al día, 1–30, 31–60, 61–90, más de 90 días); lo que requiere atención (facturas vencidas o por vencer y ofertas
  enviadas con la validez vencida); centros de costo sin facturas preparadas.
- **Facturas:** filtros por cobrar, vencidas, por emitir, pagadas y todas; búsqueda; por centro; Exportar a Excel.
  Cada fila se puede **emitir** (folio, fecha, plazo, neto en pesos, IVA y PDF) o **registrar pago**.
- **Ficha de un centro** (`#/cc/<id>`): facturado y cobrado contra lo adjudicado, por cobrar, vencido y la **caja
  del proyecto** (cobrado − gastado), los estados de pago de la oferta y sus facturas. Desde Centros de costo, la ficha
  muestra el acceso "Facturación y cobro" sólo a quien puede entrar a Finanzas.
- **Avisos y acceso:** destinatarios del correo, días antes de vencer, cada cuánto se repite lo vencido, qué se
  avisa, copiar al jefe de proyecto; quién entra a Finanzas (sólo lo cambia un administrador); vista del **correo de
  hoy** y botón para enviarlo a mano desde el correo propio.

## Reglas (Ignacio, 2026-12-02)

- **Facturas por Estados de Pago:** "Preparar facturas" crea una factura *Por emitir* por cada estado de pago de la
  oferta ganada (hitos con Pago % > 0), con su monto neto sobre lo adjudicado en la moneda del centro. Si la oferta no
  tiene estados de pago, una sola factura por el proyecto completo. También se agregan facturas a mano.
- **En pesos:** la factura del SII va en pesos. Al emitir, el neto se propone con el valor del día de emisión
  (UF o dólar del Banco Central, vía mindicador.cl, como en Centros de costo) y se corrige si la factura dice otra cosa.
  Plazo por defecto 30 días (Ley 21.131), IVA 19 %.
- **Pagos confirmados a mano:** el administrador o finanzas registra cada abono al verlo en el banco (fecha, monto,
  medio, referencia, comprobante, y la casilla "Verifiqué el abono"). Queda quién lo confirmó. Admite abonos parciales.
- **Estado calculado:** saldo cero = Pagada; con abono = Pago parcial; con saldo después del vencimiento = **Vencida
  (automática)**. Anulada, con su motivo (nota de crédito). La app guarda el estado en la lista para el flujo.
- **Avisos por correo** desde la cuenta de finanzas con un flujo diario de Power Automate:
  ver la guía [`avisos-power-automate.html`](avisos-power-automate.html) (resumen técnico en [`AVISOS-POWER-AUTOMATE.md`](AVISOS-POWER-AUTOMATE.md)).
- **Acceso (Ignacio, 2026-12-11):** **sólo** los correos de `ConfigFinanzas.Acceso` (hoy Ignacio y Fabián); los
  demás administradores no ven Finanzas ni la «Facturación y cobro» de los centros de costo. Con la lista vacía entran
  los administradores, para configurarla. Al proteger Finanzas en SharePoint (Gestión de usuarios), las listas y las
  carpetas de facturas y pagos quedan sólo para el grupo «Finanzas Usuarios» (= esa lista), sin el grupo de
  administradores. Los propietarios del sitio de administración siempre conservan acceso en SharePoint.

## Histórico de facturas (Ignacio, 2026-12-10)

Pestaña **Importar histórico** (`#/importar`): carga la planilla Excel de facturas emitidas que se usaba antes
(alternativa B: histórico completo en las mismas listas). El archivo se lee en el navegador y **no se modifica**.

- Cada fila entra a `FacturasCC` con `Origen = Histórico`, sin centro de costo (se puede asignar después desde la
  factura) y con el cliente de la cartera (`/clientes/`) que calza con la razón social; el RUT del Excel no se usa.
  Si tiene fecha de recepción del pago, se crea su pago en `PagosCC` (medio «Carga histórica»).
- El estado no se copia: se calcula con las fechas. Las vencidas se concilian a mano: las emitidas **desde 2026** son
  deuda a cobrar y entran al correo diario; las **anteriores** quedan **por revisar** (columna `Avisar = No`, sin
  aviso ni en «Requiere atención») mientras finanzas busca esos pagos. Se ven en el filtro «Por revisar» y en el
  Resumen; al desmarcar «Por revisar» en la factura vuelve a avisarse.
- **Sin fecha de corte** (Ignacio): se carga todo lo que trae la planilla y se puede volver a importar a diario
  mientras se siga usando. No duplica (folio único): agrega las facturas nuevas y, a las del histórico que aún no tienen
  pagos en Finanzas, el pago anotado después en el Excel. Antes de cargar se ve el cuadre contra la columna de estado
  del Excel, los folios que faltan en la secuencia y cada fila con sus avisos y errores (fechas escritas como texto,
  pago antes de la emisión, año mal escrito); las fechas con problemas se corrigen ahí mismo.
- **Retención del mandante:** el % que el mandante retiene según sus condiciones («monto con retención» en el Excel).
  No vence con la factura: el saldo exigible es total − pagado − retención y la retención queda «por cobrar» aparte
  hasta que su devolución se registre como pago. También se puede poner en facturas nuevas (% del neto).
- **Centros de costo:** al importar, cada factura trae el centro sugerido por la OC del centro o por el número de la
  cotización ganada escrito en la planilla («7026P», «6926VPE_…»); se puede cambiar fila por fila. Las que quedan sin
  centro se asignan después con **Asignar centros** (Facturas): búsqueda por OC, cliente o detalle, marcar y asignar,
  o «Aplicar sugerencias». Al asignarlas cuentan en la facturación y la caja de ese centro.
- Supuesto: «monto total» del Excel incluye IVA (factura tipo 33); neto = total / 1,19.
- El Resumen agrega deuda por cliente, facturado por mes, días promedio de cobro y retenciones por cobrar
  (lo que mostraba el dashboard del Excel).

## Datos (sitio de administración)

| Lista | Qué guarda |
| --- | --- |
| `FacturasCC` | Una fila por factura o estado de pago por emitir. Columnas de texto `CentroId`, `Centro`, `Cliente`, `EstadoPago`, `Porcentaje`, `Folio`, `FechaEmision`, `PlazoDias`, `FechaVencimiento`, `Moneda`, `NetoCentro`, `Neto`, `IVA`, `Total`, `Pagado`, `Saldo` (exigible, sin la retención), `Estado`, `PDF`, `JefeProyecto`, `Origen` (App o Histórico), `OC`, `Retencion` (por cobrar); el resto en `Datos`. |
| `PagosCC` | Cada pago: `FacturaId`, `Factura` (folio), `CentroId`, `Centro`, `Fecha`, `Monto`, `Medio`, `Referencia`, `Comprobante`, `ConfirmadoPor`, `Datos`. |
| `ConfigFinanzas` | Una fila: `Destinatarios`, `Acceso` (correos separados por `;`), `DiasAntes`, `RepetirCadaDias`, `AvisarFacturas`, `AvisarCotizaciones`, `CopiarJefe`, `Datos`. |

Se crean con **Crear listas** (un administrador, propietario del sitio). PDF de facturas y comprobantes:
biblioteca del sitio de administración, `Centros de costo/<CC - nombre>/Facturas emitidas/` y `/Pagos/`.
Configuración: `/config/finanzas.js` (nombres de listas, plazo, medios de pago; sin correos de personas).

**Permisos recomendados:** en `/sites/Administracion`, cortar la herencia de `FacturasCC`, `PagosCC` y
`ConfigFinanzas` y dar edición sólo a las personas del acceso de Finanzas, y lectura a la cuenta del flujo.

Pruebas: `node --test finanzas/tests/*.mjs`
