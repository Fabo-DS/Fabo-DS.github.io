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

Cada Word que se descarga también se guarda en la biblioteca de documentos del sitio, en
`Ofertas/<Cliente>/<N° RevX - Proyecto>/`, y la cotización guarda el enlace.

Las listas se crean con el botón **Crear listas** la primera vez que entra un administrador de la plataforma.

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

- Portada y encabezado: `{{NUMERO}}` `{{REV}}` `{{FECHA}}` `{{PROYECTO}}` `{{ATENCION}}` `{{PREPARADA}}` `{{APROBADA}}` `{{LOGO_CLIENTE}}`
- Secciones: bloque `{{#SECCIONES}}` … `{{/SECCIONES}}` con los párrafos muestra `{{S.TITULO}}` `{{S.TEXTO}}` `{{S.VINETA}}` `{{S.SUBTITULO}}`
- Hitos: bloque `{{#HITOS}}` … `{{/HITOS}}` (se quita si no hay hitos), fila `{{H.N}}` `{{H.NOMBRE}}` `{{H.INICIO}}` `{{H.DURACION}}` `{{H.PAGO}}`
- Detalle de servicios: fila `{{I.N}}` `{{I.DESC}}` `{{I.PU}}` `{{I.CANT}}` `{{I.TOTAL}}`, `{{TOTAL_NETO}}`, `{{OBSERVACIONES}}`
- Vista general: `{{V.SERV}}` `{{V.MAT}}` `{{V.EQ}}` `{{V.TOTAL}}` `{{VALIDEZ}}` `{{DURACION}}` `{{CONDICIONES}}` `{{PAGO}}` `{{IVA_TXT}}`
- Recepción de OC: `{{EMP_RAZON}}` `{{EMP_RUT}}` `{{EMP_DIR}}` `{{EMP_GIRO}}` `{{TELEFONOS}}` `{{CORREOS}}`

En el texto de las secciones: línea en blanco = párrafo nuevo, `- ` = viñeta, `## ` = subtítulo,
`{cliente}` y `{proyecto}` se reemplazan.

## Vista preliminar

Los editores de cotización y de plantilla muestran a la derecha cómo queda el Word (`vista-previa.js`).
Genera el mismo .docx que se descarga y lo dibuja con [docx-preview](https://github.com/VolodymyrBaydalka/docxjs)
(jsDelivr, versión fija), así que sigue los cambios de `plantilla-absolute.docx`. Se actualiza poco después
de cada cambio; en una plantilla usa un cliente y proyecto de ejemplo. El botón **Vista previa** la oculta o
muestra (se recuerda en el navegador); en pantallas angostas se abre a pantalla completa. Los saltos de página
son aproximados: el índice y la paginación exacta se ven en Word.

Pruebas: `node --test cotizaciones/tests/*.mjs`
