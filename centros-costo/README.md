# Centros de costo

App de la plataforma para seguir los proyectos ganados: gastos, utilidad y vínculos a sus carpetas y cotizaciones.
Página: `/centros-costo/` (demo sin SharePoint: `/centros-costo/?demo=1`).

Los centros de costo nacen en **Cotizaciones** al marcar una oferta como Ganada (`CC-<N° oferta>`, ver `/cotizaciones/README.md`).

## Qué hace

- **Lista** de centros en curso, cerrados o todos, con cotizado, adjudicado, gastado (barra de consumo), utilidad y margen;
  filtros por cliente, jefe de proyecto y búsqueda; **Exportar a Excel**.
- **Ficha** de cada centro: accesos a la carpeta del proyecto (o botón para crearla), la cotización, el Word enviado y la
  gestión documental del proyecto; utilidad; gasto por categoría contra el presupuesto de la oferta; lista de gastos.
- **Gastos**: fecha, categoría (Equipos, Materiales, Mano de obra, Subcontratos, Viáticos y traslados, Otros), descripción,
  proveedor, documento, moneda, monto y respaldo opcional (se sube al sitio de administración, `Centros de costo/<CC - nombre>/Gastos/`). Se corrigen o eliminan con un clic.
- **Leer boleta o factura** (al agregar un gasto): *Sacar foto* (abre la cámara del celular) o *Subir PDF, foto o XML*.
  Se leen en el navegador, sin servidor: el **XML** del SII da datos exactos; un **PDF** electrónico se lee por su texto
  (pdf.js); una **foto** o PDF escaneado se lee con OCR (Tesseract.js, español; la primera vez baja ~10 MB).
  Prellena fecha, documento (tipo y folio), proveedor y RUT, y separa los **ítems**: cada uno con su categoría
  (adivinada por palabras clave) y monto, editables; por defecto se guarda **un gasto por ítem** con el mismo respaldo.
  Facturas se registran en **neto** (el IVA es crédito fiscal); boletas **con IVA**. Muestra si la suma de ítems cuadra
  con el documento y avisa si el mismo documento (RUT + tipo + folio) ya está registrado. Todo se revisa antes de guardar.
  Código: `lector.js` (parte pura, con pruebas) y `lector-archivos.js` (PDF, OCR, XML).
- **Cerrar proyecto** deja la ficha sin nuevos gastos (se puede reabrir). **Editar datos**: jefe, OC, monto adjudicado y fecha de inicio.

## Reglas (Ignacio, 2026-12-01)

- **Utilidad = adjudicado − gastado**, en la moneda en que se cotizó el centro. Margen = utilidad / adjudicado:
  verde desde `centrosCosto.margenAviso` (15 %), amarillo bajo eso, rojo con pérdida.
- **Moneda**: un gasto se ingresa en pesos, UF, dólares o euros y se pasa a la moneda del centro con el valor del día del gasto.
  Siempre se muestra la equivalencia en pesos: cada gasto guarda sus pesos, y los totales se muestran también en pesos al valor de hoy.
- **Tipo de cambio**: valores del Banco Central de Chile (UF y dólar observado). La API del Banco Central pide usuario y clave y
  no acepta llamadas desde el navegador, así que se leen de [mindicador.cl](https://mindicador.cl), que republica esas series.
  Si un día no hay dato (fin de semana, feriado) se usa el último publicado. El valor se puede corregir a mano en el gasto.
  La fuente se cambia en `/config/cotizaciones.js` (`centrosCosto.tipoCambio.fuente`).
- **Acceso**: por ahora todos los usuarios de la plataforma ven la utilidad y registran gastos (los permisos del sitio
  Cotizaciones en SharePoint siguen mandando).

## Datos (sitio de administración)

Desde el 2026-12-01 `CentrosCosto`, `GastosCC` y las facturas están en `/sites/Administracion` (regla de `CLAUDE.md`:
los datos de dinero van en el sitio más privado). Si quedan datos en `/sites/Cotizaciones`, un administrador ve el aviso
**Copiar a Administración**: crea las listas, copia centros y gastos (los ids cambian; los gastos y el enlace de cada
cotización ganada se actualizan), copia las facturas y no borra nada en el sitio anterior. Se puede repetir sin duplicar.
Quien registre gastos necesita acceso a esas listas en el sitio de administración.

| Lista | Qué guarda |
| --- | --- |
| `CentrosCosto` | La de Cotizaciones. Esta app usa además `Estado` (Activo / Cerrado) y `fechaCierre` (en `Datos`). |
| `Cotizaciones` | Sólo lectura: el cotizado (neto de la revisión ganada) y el enlace al Word. |
| `GastosCC` | Nueva. Columnas de texto `CentroId`, `Centro`, `Fecha`, `Categoria`, `Proveedor`, `Documento`, `Moneda`, `Monto`, `MontoCLP`, `MontoCentro`, `Respaldo`, `RegistradoPor`; el resto (valores de cambio, quién registró, RUT del proveedor, datos del documento leído y su ítem) en `Datos`. Se crea con el botón **Crear lista** la primera vez. |

Pruebas: `node --test centros-costo/tests/*.mjs`
