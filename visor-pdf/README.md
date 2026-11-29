# Visor PDF con comentarios (v1)

Página estática en `/visor-pdf/` (GitHub Pages). Muestra PDF con PDF.js y permite
dejar comentarios anclados a un punto de una página. Los comentarios se guardan
en una lista de SharePoint, una fila por comentario, ligada al documento.

## Cómo se usa

- **Abrir PDF**: archivo local, arrastrar y soltar, o **SharePoint…** (explorador de la biblioteca).
- **+ Comentario** y clic en la página: deja un marcador numerado.
- En el panel: **Resolver / Reabrir**, **Editar**, **Eliminar**, filtro Abiertos/Resueltos.
- Enlace directo a un documento de SharePoint: `/visor-pdf/?drive=<driveId>&item=<itemId>`
  (pensado para que el control documental abra el visor desde su listado).
- `/visor-pdf/?file=<url>` abre un PDF público por URL.

## Modos

| Modo | Cuándo | Dónde se guardan los comentarios |
|---|---|---|
| local | sin `clientId` configurado o sin sesión | `localStorage` del navegador (solo para probar) |
| SharePoint | con sesión de Microsoft 365 | lista `ComentariosPDF` del sitio configurado |

## Configuración

1. `config.js`: sitio (`siteHostname`, `sitePath`), biblioteca y nombre de la lista.
   Los valores actuales son **supuestos** (`absolute.sharepoint.com/sites/Documentacion`).
2. Autenticación: si existe `/config/auth.js` (config compartida de la plataforma,
   `window.ABSOLUTE_AUTH_CONFIG`) se usa su `clientId`/`tenantId`. Si la página ya tiene
   `window.AbsoluteAuth`, el visor reutiliza ese login. Si no, usa MSAL (redirección,
   caché en `localStorage`, compartida con las demás páginas del sitio).
3. En el registro de la app de Entra ID (tipo SPA):
   - Redirect URI: `https://fabo-ds.github.io/visor-pdf/`
   - Permisos delegados de Microsoft Graph: `Sites.ReadWrite.All`
     y `Sites.Manage.All` (solo para crear la lista desde el visor; se puede crear a mano).

## Lista de SharePoint `ComentariosPDF`

El visor ofrece **Crear lista** si no existe. Columnas (nombres internos):

| Columna | Tipo | Uso |
|---|---|---|
| Title | texto | primeros 80 caracteres del comentario |
| DocumentoId | texto, indexada | `sp:<driveId>:<itemId>` (o `local:` / `url:`) |
| DocumentoNombre | texto | nombre del archivo |
| Pagina | número | página (desde 1) |
| PosX, PosY | número | posición relativa 0–1 en la página |
| Comentario | texto multilínea | texto completo |
| Estado | opción | Abierto / Resuelto |

Autor y fecha salen de los campos estándar *Creado por* / *Creado*.

## Pendiente (v2)

- Respuestas a un comentario (hilos) y menciones.
- Resaltado de texto/áreas, no solo marcadores.
- Ligar comentarios a la **versión** del documento (hoy se ligan al archivo).
- Permisos por documento (hoy cualquiera con acceso a la lista ve todos los comentarios).
