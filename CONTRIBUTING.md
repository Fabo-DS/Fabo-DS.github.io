# Cómo contribuir

## Regla de datos: lo financiero va en el SharePoint de Finanzas

Cualquier cambio que cree listas, columnas o bibliotecas de SharePoint con **presupuesto, dinero, costos,
precios, gastos, utilidad, facturas, pagos u otros datos financieros** debe crearlas en el **sitio de Finanzas**,
que es el más privado. La ruta se configura en [`config/sitio-finanzas.js`](config/sitio-finanzas.js).

No se permite crear datos financieros en:

- `/sites/Tovaku`: sitio de documentos de proyectos, con acceso amplio.
- `/sites/Administracion`: sitio de usuarios, roles y métricas ([`config/sitio-admin.js`](config/sitio-admin.js)).

Las listas con montos que ya existen en `/sites/Cotizaciones` se quedan ahí hasta que se decida moverlas; no
muevas datos entre sitios sin aprobación del dueño del proyecto.

Si usas Claude u otro asistente, la misma regla está en [`CLAUDE.md`](CLAUDE.md).

## Antes de abrir un pull request

- Indica en la descripción del PR si el cambio crea o modifica listas de SharePoint y en qué sitio.
- Si el cambio toca datos financieros, confirma que usan `window.ABSOLUTE_SITIO_FINANZAS`.
- No incluyas secretos, tokens ni datos personales reales.
