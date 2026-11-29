# Control documental (v1)

Página estática en `/control-documental/` para llevar el ciclo de vida de los documentos
controlados de la biblioteca de SharePoint: **Borrador → En revisión (revisores, luego aprobador) → Aprobado → Obsoleto**.
Usa Microsoft Graph con el token del usuario (sin servidor propio), igual que `/sharepoint/` y `/visor-pdf/`.

- **Demo sin tenant:** `/control-documental/?demo=1`. El selector "Actuar como" cambia entre autora, revisores y aprobador.
- **Enlace directo a una ficha:** `/control-documental/#doc=<driveItemId>`.
- **Pruebas de la lógica:** `node --test control-documental/tests/*.test.mjs`.

## Qué hace

| Función | Detalle |
|---|---|
| Lista | Pestañas por estado con contador, "Pendientes para mí", búsqueda y filtros por proyecto, disciplina y tipo. En el celular la tabla pasa a tarjetas. |
| Ficha | Estado, revisión (A/0/1…) y versión técnica de SharePoint, pasos del flujo, revisores con quién ya aceptó, metadatos, descargar, ver PDF en `/visor-pdf/`. |
| Flujo | Enviar a revisión (con motivo) → cada revisor acepta o rechaza → el aprobador aprueba o rechaza. Rechazar exige comentario y devuelve a Borrador. Aprobar sube la revisión y pone la fecha. Desde Aprobado: nueva revisión u obsoleto. |
| Historial | Línea de tiempo con quién hizo qué, cuándo y con qué comentario, más las versiones de SharePoint. |
| Codificación | Alta con código `ABS-PROYECTO-DISC-TIPO-0001`: sugiere el siguiente número libre, valida el formato y avisa si el código ya existe. |

## Configuración en SharePoint (`config.js`)

Por defecto, sitio `abscontrolcl.sharepoint.com/sites/Tovaku`, biblioteca **Documentos compartidos** (confirmado; en Graph puede aparecer como "Documentos" y se aceptan ambos nombres). Columnas: estas columnas (nombre interno entre paréntesis):

| Columna | Tipo |
|---|---|
| Código (`Codigo`) | Texto, único e indexado |
| Título (`Title`) | estándar |
| Revisión (`Revision`) | Texto |
| Estado (`Estado`) | Elección: Borrador, En revisión, Aprobado, Obsoleto |
| Proyecto (`Proyecto`), Disciplina (`Disciplina`), Tipo de documento (`TipoDocumento`) | Elección con los códigos de `coding` |
| Revisor (`Revisor`), Aprobador (`Aprobador`) | **Texto** con correos separados por `;` |
| Fecha de aprobación (`FechaAprobacion`) | Fecha |
| Motivo de la revisión (`MotivoRevision`) | Texto multilínea |

Lista **HistorialDocumental** (opcional; sin ella sólo se ve el historial de versiones) con columnas de texto
`DocumentoId` (indexada), `Accion`, `EstadoAnterior`, `EstadoNuevo`, `Revision`, `UsuarioCorreo` y `Comentario` (multilínea).

## Carpeta por proyecto

Cada proyecto tiene su carpeta raíz en la biblioteca y los documentos nuevos se suben ahí (Graph crea las carpetas que falten).
La lista de proyectos sale de `/config/proyectos.js` (`window.ABSOLUTE_PROYECTOS = [{ codigo, nombre, carpeta, sitio?, biblioteca? }]`),
compartida con el explorador. Si ese archivo no existe, se usa `CONFIG.coding.projects`. Si un proyecto indica `sitio` y `biblioteca`, se leen y se suben sus documentos ahí. Sólo se listan los archivos dentro de la carpeta de algún proyecto (o que ya tienen Código), para no mezclar otros archivos de una biblioteca compartida. Sin ese archivo se usa el proyecto `1.- PROYECTO` de `config.js`; su código `PROYECTO` es un supuesto.

## Supuestos a confirmar

- **Regla de codificación**, proyectos, disciplinas y tipos: tomados del ejemplo del diseño (`ABS-PRY01-MEC-PL-0001`). Se cambian en `CONFIG.coding`.
- **Revisión numérica** (vacía → 0 → 1 → 2). Para letras: `revisionScheme: "letras"`.
- **Revisores y Aprobador como texto con correos**, no como columna Persona: escribir una columna Persona desde una página estática exige resolver ids del sitio. Los correos son además lo que recibe la acción de aprobación de Power Automate.
- **Aprobación desde la app (`approvalMode: "app"`)**: en esta v1 los botones de la página cambian el Estado directamente. El diseño final delega las aprobaciones a Power Automate; con `approvalMode: "powerAutomate"` la página sólo envía a revisión y muestra el avance. Graph tampoco publica la versión principal con "aprobación de contenido": eso lo hará el flujo.
- Los botones que ve cada persona son una ayuda; quien de verdad puede editar o aprobar lo deciden los permisos de SharePoint.
