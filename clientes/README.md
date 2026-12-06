# Cartera de clientes (`/clientes/`)

Lista única de clientes de la plataforma (pedido de Fabian, 2026-12-06). Aparece en el portal para jefes de proyecto
y administradores.

- **Quién**: jefes de proyecto y administradores ven y modifican; sólo un administrador elimina. Ingenieros y visitas
  no ven la app (los ingenieros con acceso a Cotizaciones siguen viendo ahí sus clientes asignados).
- **Dónde**: la lista `Clientes` que ya usaba Cotizaciones (`/sites/Cotizaciones`, ver `/config/clientes.js`). No es
  dato financiero: no agregar montos, crédito ni condiciones de pago (esos irían en `/sites/Administracion`).
- **Quién la usa**: Cotizaciones (selector, logo y contactos del Word), Centros de costo (enlace a la ficha del
  cliente), Gestión documental › ⚙ Proyectos (selector de cliente; un cliente nuevo creado ahí se agrega a la cartera).
- **Permisos en SharePoint**: Gestión de usuarios › Acceso en SharePoint › *Cartera de clientes* › Proteger. Deja la
  lista con el grupo "Clientes Usuarios" (jefes, Colaborar), "Cotizaciones Usuarios" (Leer) y los administradores.
- Ficha: datos, contactos y sus proyectos, cotizaciones (según los permisos de Cotizaciones) y centros de costo, sin montos.
- Demo: `?demo=1` (`&como=jorge` jefe, `&como=ana` ingeniero sin acceso). Pruebas: `node --test clientes/tests/*.mjs`.
