# Explorador de biblioteca SharePoint (v1)

Página estática (`/sharepoint/explorador.html`) que navega una biblioteca de documentos de SharePoint con Microsoft Graph.

**Funciones:** navegar carpetas con ruta (breadcrumb, enlazable por `#`), listar archivos con columnas *Versión*, *Estado* y *Revisor*, ordenar, filtrar por texto y por estado, subir (botón o arrastrar; >4 MB en fragmentos de 5 MiB), descargar, crear carpeta, abrir en SharePoint y abrir PDFs en el visor con comentarios (`/visor-pdf/?drive=…&item=…`). Se adapta a móvil.

**Demo sin tenant:** `explorador.html?demo=1` usa datos simulados en memoria.

## Puesta en marcha

1. Registro de app en Entra ID como *Single-page application* (lo documenta la base de login `/plataforma/`). Redirect URI: `https://fabo-ds.github.io/sharepoint/explorador.html`.
2. Permisos delegados de Graph: `Files.ReadWrite.All`, `Sites.ReadWrite.All` (requieren consentimiento de administrador).
3. `clientId`/`tenantId` se leen de `/config/auth.js` (`window.ABSOLUTE_AUTH_CONFIG`, compartido con `/plataforma/`); `config.js` sólo es respaldo.
4. Ajustar en `config.js` los valores marcados **[SUPUESTO]**: `siteHostname`, `sitePath`, `libraryName` y los nombres internos de las columnas `Estado` y `Revisor`.

## Autenticación

Si la página tiene `window.AbsoluteAuth` (`getAccount`, `login`, `logout`, `getToken(scopes)`) lo usa. Si no, carga `@azure/msal-browser@5.29.0` desde CDN con caché en `localStorage`, para compartir la sesión iniciada en `/plataforma/` (mismo origen y clientId). Usa redirección, no popups.

## Supuestos a validar con el tenant real

- `children?$expand=listItem($expand=fields)` devuelve las columnas personalizadas en una sola llamada.
- La versión sale de `_UIVersionString`.
- Las columnas de persona llegan como `LookupValue` o sólo como `<Columna>LookupId`; en el segundo caso se resuelve el nombre en la lista oculta *User Information List* del sitio.
- Colores de estado: "Aprobado/Vigente/Emitido" verde, "En revisión/Pendiente" ámbar, "Rechazado/Obsoleto/Anulado" rojo, el resto gris.

## Archivos

- `explorador.html`, `styles.css`, `app.js`: interfaz.
- `graph.js`: cliente Graph (`GraphLibrary`) y simulador (`MockLibrary`).
- `auth.js`: adaptador de autenticación.
- `config.js`: configuración.

## Pendiente

- Contador de comentarios por PDF leyendo la lista "ComentariosPDF" (DocumentoId = `sp:<driveId>:<itemId>`).
