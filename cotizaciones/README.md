# Cotizaciones

App de la plataforma para crear ofertas técnico-económicas y hacerles seguimiento. Página: `/cotizaciones/`
(demo sin SharePoint: `/cotizaciones/?demo=1`, y `&como=ana.perez` para entrar como ingeniero con un cliente asignado).

## Datos (SharePoint, sitio Cotizaciones: `/sites/Cotizaciones`, ver `/config/cotizaciones.js`)

| Lista | Qué guarda |
| --- | --- |
| `Clientes` | Nombre, iniciales (las del código de documentos), RUT, dirección; `Datos` (JSON: giro, ciudad, contactos con cargo, teléfono y correo) y `Logo` (imagen reducida). |
| `PlantillasCotizacion` | Bases: secciones obligatorias u opcionales, ítems de precio (Servicios, Materiales o Equipos, opcionales), hitos, moneda, validez, IVA. |
| `Cotizaciones` | Número, revisión, cliente, estado, moneda, total neto, responsable, fechas; el resto en `Datos` (JSON). |
| `CotizacionesEquipo` | Quién puede cotizar, sus clientes asignados (ids separados por `;`) y su teléfono para el Word. Se edita en **Gestión de usuarios**. |
| `CentrosCosto` | **En el sitio de administración** (`/sites/Administracion`, regla de CLAUDE.md). Centro de costo de cada oferta ganada (`CC-7026VP`): monto adjudicado, OC del cliente, jefe de proyecto, fecha de inicio, presupuesto por categoría y el proyecto creado en Control documental. |

Cada Word que se descarga también se guarda en la biblioteca de documentos del sitio, en
`Ofertas/<Cliente>/<N° RevX - Proyecto>/`, y la cotización guarda el enlace.

Las listas se crean con el botón **Crear listas** la primera vez que entra un administrador de la plataforma.
Si una lista ya existía (creada a mano o con una versión anterior), al entrar la app le agrega las columnas que
le falten; sin permiso para crearlas, avisa cuáles faltan y guarda igual el resto (todo va también en `Datos`).

## Número de oferta

Correlativo del año (dos dígitos o más) + dos dígitos del año de emisión + letras del tipo de proyecto, pegado:
**7026VP** es la oferta 70 del 2026, de venta de suministro (V) y programación (P). Tipos: V venta de suministro,
P programación, M montaje y electricidad, E ingeniería y asesoría (uno o varios, siempre en ese orden).
El correlativo vuelve a 1 cada año; `numeracion.inicial` en `/config/cotizaciones.js` fija desde dónde parte un año
(2026 parte en 70, porque la N°6926 fue la 69). El correlativo se toma al guardar, leyendo la lista de nuevo.
Una nueva revisión mantiene el número. Las ofertas antiguas con otro formato conservan su número.

## Registro y centro de costo

La pestaña **Registro** muestra una fila por oferta (su última revisión) con emisión, vencimiento, vigencia
(verde, amarillo a 7 días o menos, rojo vencida), monto neto, estado y centro de costo, con totales por moneda,
filtros por año, tipo, estado y cliente, y **Exportar a Excel**.

Al marcar una oferta como **Ganada** se ofrece crear su centro de costo `CC-<N°>` con el presupuesto inicial por
categoría (desde los ítems) y, si se marca, el proyecto en Control documental: carpeta
`Proyectos/<CC-N° - Proyecto>` en la biblioteca del sitio Cotizaciones (`proyectos.carpeta`), registrada en la lista
Proyectos de la plataforma con el código `<N°>` (ej. `7026VP`) y las iniciales del cliente.

### Cotizaciones antiguas ya ganadas

Botón **Cargar antigua ganada** (arriba, junto a *Nueva cotización*): para ofertas enviadas y ganadas antes de usar la app.
Se ingresa el N° tal como se envió (6925, 7026VP…; no se renumera), revisión, cliente, proyecto, tipo, fecha de emisión y
en que se ganó, responsable, el monto adjudicado neto por categoría (Servicios, Materiales, Equipos: es el presupuesto
inicial del centro) y la OC del cliente. El archivo original (PDF o Word, opcional) se sube a la misma carpeta
`Ofertas/<Cliente>/<N° RevX - Proyecto>/` y queda enlazado; del nombre del archivo se completan N°, revisión y proyecto
(`N°6926 Rev.1 - Proyecto.pdf`). La cotización queda **Ganada** con la etiqueta *Antigua* en el registro y enseguida
se abre **Crear centro de costo** (con la OC y la fecha de inicio ya puestas). Con el centro creado, las facturas del
histórico en Finanzas se asocian con **Asignar centros** (por OC o n° de cotización).
Si el N° sigue la regla del año (ej. 7526VP), cuenta para el correlativo siguiente. Avisa si ese N° y revisión ya existen.

Los gastos y la utilidad de cada centro se llevan en la app **Centros de costo** (`/centros-costo/`, ver su README);
el código del centro en el registro y en la cotización lleva a su ficha.

## Acceso

Se asigna en **Gestión de usuarios** (sección Cotizaciones del usuario):

- **Administrador**: siempre entra; ve y edita todas, también las privadas.
- **Jefe de proyecto** con acceso: ve las de sus clientes asignados (ninguno marcado = todos), las edita y crea clientes y plantillas.
- **Ingeniero** con acceso: debe tener al menos un cliente; ve sólo las de esos clientes y las suyas, y edita sólo las suyas.
- **Sin acceso** (o Visita): no ve la aplicación ni el ícono en el inicio.

Las cotizaciones que crea un jefe o un administrador nacen **privadas**: sólo las ven quien la preparó y los administradores. Se puede desmarcar.

## Word con el formato Absolute

`plantilla-absolute.docx` sale de la oferta real N°6926 (estilos, encabezado con logo, pie, portada,
índice, tablas "Detalle de servicios" y "Vista general de pago", recepción de OC). `word.js` la rellena
en el navegador. Se puede editar en Word mientras se mantengan los marcadores:

- Portada y encabezado (título centrado): `{{NUMERO}}` `{{REV}}` `{{FECHA}}` `{{PROYECTO}}` `{{ATENCION}}` `{{PREPARADA}}` `{{APROBADA}}` `{{LOGO_CLIENTE}}`
- Secciones: bloque `{{#SECCIONES}}` … `{{/SECCIONES}}` con los párrafos muestra `{{S.TITULO}}` `{{S.TEXTO}}` `{{S.VINETA}}` `{{S.SUBTITULO}}`
- Hitos: bloque `{{#HITOS}}` … `{{/HITOS}}` (se quita si no hay hitos; tabla con el mismo formato que el detalle de servicios y fila de plazo total `{{DURACION}}`), fila `{{H.N}}` `{{H.NOMBRE}}` `{{H.INICIO}}` `{{H.DURACION}}` `{{H.PAGO}}`
- Detalle de servicios: fila `{{I.N}}` `{{I.DESC}}` `{{I.PU}}` `{{I.CANT}}` `{{I.TOTAL}}`, `{{TOTAL_NETO}}`, `{{OBSERVACIONES}}`
- Vista general: `{{V.SERV}}` `{{V.MAT}}` `{{V.EQ}}` `{{V.TOTAL}}` `{{VALIDEZ}}` `{{DURACION}}` `{{CONDICIONES}}` `{{PAGO}}` `{{IVA_TXT}}`
- Recepción de OC: `{{EMP_RAZON}}` `{{EMP_RUT}}` `{{EMP_DIR}}` `{{EMP_GIRO}}` `{{TELEFONOS}}` `{{CORREOS}}`

En el texto de las secciones: línea en blanco = párrafo nuevo, `- ` = viñeta, `## ` = subtítulo,
`{cliente}` y `{proyecto}` se reemplazan.

### Tipos de sección

Cada sección es de **texto**, **con tabla** o **con imágenes** (se elige al agregarla o en el selector de la sección).
Las dos últimas también llevan texto, que va antes.

- Tabla: celdas editables, agregar o quitar filas y columnas, columna N° automática (opcional) y título de la
  tabla (si queda vacío, el de la sección). En el Word sale con el formato de las tablas Absolute de la plantilla
  (barra celeste, título en negrita, encabezados en mayúsculas, Arial 10, bordes negros); las filas vacías no salen.
- Imágenes: se achican a 1800 px y se suben a la biblioteca del sitio Cotizaciones, carpeta `Ofertas/Imagenes/AAAA-MM/`
  (`carpetaImagenes`), no a una lista; la sección guarda sólo la referencia. Cada imagen tiene título opcional (va
  debajo, en cursiva), ancho de 3 a 16 cm y borde negro delgado (1/2 pt, activado por defecto).

## Vista preliminar

Los editores de cotización y de plantilla muestran a la derecha cómo queda el Word (`vista-previa.js`).
Genera el mismo .docx que se descarga y lo dibuja con [docx-preview](https://github.com/VolodymyrBaydalka/docxjs)
(jsDelivr, versión fija), así que sigue los cambios de `plantilla-absolute.docx`. Se actualiza poco después
de cada cambio; en una plantilla usa un cliente y proyecto de ejemplo. El botón **Vista previa** la oculta o
muestra (se recuerda en el navegador); en pantallas angostas se abre a pantalla completa. Los saltos de página
son aproximados: el índice y la paginación exacta se ven en Word.

Pruebas: `node --test cotizaciones/tests/*.mjs`

## Corrector ortográfico

En el editor de cotizaciones y de plantillas, las palabras que no están en el diccionario español (Chile) se
subrayan en rojo ondulado, como en Word. Clic derecho (PC) o tocar la palabra (celular) muestra sugerencias,
**Omitir todo** y **Agregar al diccionario** (se guarda en ese equipo). El botón **Ortografía** (o F7) muestra
cuántas hay y las recorre una por una; al descargar el Word, si quedan faltas, avisa antes.
No revisa palabras en MAYÚSCULAS (siglas), con números, correos ni enlaces, ni los nombres de clientes, contactos
y equipo. Código en `/compartido/ortografia/` (diccionario Hunspell es-CL de LibreOffice con nspell, en un Web Worker).

## Calculadoras flotantes (utilidad e importaciones)

Botón **Calculadoras** abajo a la derecha (`calculadoras.js`, cálculos puros en `calculos-precio.js`). Ventana que se
arrastra por su barra, se minimiza y recuerda su lugar y los últimos valores en el equipo (localStorage). Son
simuladores: no guardan montos en SharePoint (si algún día lo hacen, en `/sites/Administracion`).

- **Utilidad**: costo unitario + gastos generales %; se fija margen sobre venta, recargo sobre costo o precio y los
  otros dos se calculan. Muestra utilidad, IVA y total. Con una cotización abierta, pasa el precio a un ítem nuevo o
  existente, convirtiendo a la moneda de la oferta con el valor del día (UF/USD/EUR, Banco Central vía mindicador.cl).
- **Importación**: FOB + flete + seguro (presunto 2 % de FOB + flete sin póliza) = CIF; arancel 6 % (editable, 0 % con
  TLC); IVA 19 % sobre CIF + arancel, mostrado aparte porque es crédito fiscal; gastos locales en pesos. Da el costo
  puesto en bodega y el unitario, que se puede llevar a la calculadora de utilidad.
