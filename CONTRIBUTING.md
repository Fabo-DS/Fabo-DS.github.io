# Cómo contribuir

## Regla de datos: lo financiero va en el SharePoint de Administración

Cualquier cambio que cree listas, columnas o bibliotecas de SharePoint con **presupuesto, dinero, costos,
precios, gastos, utilidad, facturas, pagos u otros datos financieros** debe crearlas en el sitio
**`/sites/Administracion`**, que es el más privado. La ruta se lee de
[`config/sitio-admin.js`](config/sitio-admin.js) (`window.ABSOLUTE_SITIO_ADMIN.sitio`).

No se permite crear datos financieros en `/sites/Tovaku`, el sitio de documentos de proyectos, con acceso amplio.

`CentrosCosto` y `GastosCC` ya están en `/sites/Administracion`. `Cotizaciones` y `PlantillasCotizacion` siguen
en `/sites/Cotizaciones` hasta que se decida moverlas; no muevas datos entre sitios sin aprobación del dueño del
proyecto.

Si usas Claude u otro asistente, la misma regla está en [`CLAUDE.md`](CLAUDE.md).

## Antes de abrir un pull request

- Indica en la descripción del PR si el cambio crea o modifica listas de SharePoint y en qué sitio.
- Si el cambio toca datos financieros, confirma que usan `window.ABSOLUTE_SITIO_ADMIN.sitio`.
- No incluyas secretos, tokens ni datos personales reales.
