# Plataforma de documentación Absolute

Sitio estático (GitHub Pages, https://documentos.abscontrol.cl) en JavaScript sin framework que trabaja sobre
SharePoint del tenant `abscontrolcl.sharepoint.com` vía Microsoft Graph. Idioma del proyecto: español.

## Regla obligatoria: dónde se guardan los datos de SharePoint

Antes de crear una lista, columna o biblioteca de SharePoint, elige el sitio según el tipo de dato:

| Tipo de dato | Sitio | Configuración |
|---|---|---|
| **Presupuesto, dinero, costos, precios, gastos, utilidad, facturas, pagos o cualquier dato financiero** | **Sitio de Finanzas** (el más privado) | `/config/sitio-finanzas.js` |
| Usuarios, roles, proyectos registrados, solicitudes de borrado, métricas | `/sites/Administracion` | `/config/sitio-admin.js` |
| Documentos de proyectos y lo que necesita la gente de cada proyecto (comentarios PDF, historial documental) | `/sites/Tovaku` | `/config/proyectos.js` |

- **Nunca** crees una lista con datos de dinero en `/sites/Tovaku` (entra mucha gente) ni en
  `/sites/Administracion` (es para usuarios y roles). Esto aplica también a columnas nuevas con montos en
  listas existentes de esos sitios.
- La ruta del sitio de Finanzas se lee siempre de `window.ABSOLUTE_SITIO_FINANZAS` (`/config/sitio-finanzas.js`).
  No la escribas a mano en otro archivo. Si `sitio` es `null`, el código debe mostrar un error claro y no usar
  otro sitio como respaldo.
- Las listas con montos anteriores a esta regla (`Cotizaciones`, `PlantillasCotizacion`, `CentrosCosto`,
  `GastosCC` en `/sites/Cotizaciones`) siguen ahí hasta que el dueño del proyecto decida moverlas. No muevas ni
  copies datos entre sitios sin su confirmación explícita.
- Si no está claro si un dato es financiero, trátalo como financiero.

## Otras convenciones

- Configuración por sitio/app en `/config/*.js` (scripts clásicos que definen `window.ABSOLUTE_*`).
- Al cambiar archivos cacheados, sube la versión del service worker (`sw.js`) y los `?v=` de los HTML.
- No subir secretos ni datos personales reales (nombres, teléfonos) al repo.
