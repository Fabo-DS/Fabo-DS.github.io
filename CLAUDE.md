# Plataforma de documentación Absolute

Sitio estático (GitHub Pages, https://documentos.abscontrol.cl) en JavaScript sin framework que trabaja sobre
SharePoint del tenant `abscontrolcl.sharepoint.com` vía Microsoft Graph. Idioma del proyecto: español.

## Regla obligatoria: dónde se guardan los datos de SharePoint

Antes de crear una lista, columna o biblioteca de SharePoint, elige el sitio según el tipo de dato:

| Tipo de dato | Sitio | Configuración |
|---|---|---|
| **Presupuesto, dinero, costos, precios, gastos, utilidad, facturas, pagos o cualquier dato financiero** | **`/sites/Administracion`** (el más privado) | `/config/sitio-admin.js` |
| Usuarios, roles, proyectos registrados, solicitudes de borrado, métricas | `/sites/Administracion` | `/config/sitio-admin.js` |
| Documentos de proyectos y lo que necesita la gente de cada proyecto (comentarios PDF, historial documental) | `/sites/Tovaku` | `/config/proyectos.js` |
| Cartera de clientes (nombre, RUT, contactos, logo; **sin montos**), lista `Clientes` única para todas las apps | `/sites/Cotizaciones` | `/config/clientes.js` |
| Cartera de proveedores: `Proveedores` (nombre, RUT, rubros, contactos; sin montos) y `ComprasProveedores` (materiales con precios) | `/sites/Administracion` | `/config/proveedores.js` |
| Lo que ven los **clientes invitados**: bitácora e informes de mantención (`ContratosMantencion`, `BitacoraMantencion`, PDF; **sin montos**) | Sitios propios (`/sites/Mantenciones`, uno por cliente), nunca Tovaku ni Administración | `/config/mantenciones.js` |
| Copias de documentos de proyecto compartidos con clientes (sólo lectura, máximo 21 días). El registro `DocumentosCompartidos` va en Administración, sin guardar el enlace | `/sites/DocumentosClientes` (sólo para eso) | `/config/compartidos.js` |

- **Nunca** crees una lista con datos de dinero en `/sites/Tovaku` (entra mucha gente). Esto aplica también a
  columnas nuevas con montos en listas existentes de Tovaku.
- La ruta del sitio de administración se lee siempre de `window.ABSOLUTE_SITIO_ADMIN.sitio`
  (`/config/sitio-admin.js`). No la escribas a mano en otro archivo y no uses Tovaku como respaldo si falla.
- `CentrosCosto` y `GastosCC` (proyectos ganados, gastos) y sus facturas ya están en `/sites/Administracion`
  (`cfg.sitioCentros` en `cotizaciones/datos.js`; se copiaron desde `/sites/Cotizaciones` con el botón de
  Centros de costo). `Cotizaciones` y `PlantillasCotizacion` siguen en `/sites/Cotizaciones` hasta que el dueño
  del proyecto decida moverlas. No muevas ni copies datos entre sitios sin su confirmación explícita.
- Finanzas (`/finanzas/`): `FacturasCC`, `PagosCC` y `ConfigFinanzas` van en `/sites/Administracion`. Los correos de
  personas (destinatarios de avisos, acceso a finanzas) se guardan en `ConfigFinanzas`, no en `/config/finanzas.js`.
- Si no está claro si un dato es financiero, trátalo como financiero.

## Otras convenciones

- Configuración por sitio/app en `/config/*.js` (scripts clásicos que definen `window.ABSOLUTE_*`).
- Al cambiar archivos cacheados, sube la versión del service worker (`sw.js`) y los `?v=` de los HTML.
- No subir secretos ni datos personales reales (nombres, teléfonos) al repo.
