# Cartera de proveedores (`/proveedores/`)

Proveedores, sus contactos y el historial de los materiales que se les compran (pedido de Fabian, 2026-12-06).
Hermana de la Cartera de clientes (`/clientes/`); aparece en el portal para jefes de proyecto y administradores.

- **Quién**: jefes de proyecto y administradores ven, crean proveedores y registran compras; sólo un administrador
  elimina proveedores. Ingenieros y visitas no ven la app.
- **Dónde** (regla de `CLAUDE.md`): las dos listas van en el sitio de administración (`/config/sitio-admin.js`),
  separadas a propósito:
  - `Proveedores`: nombre, RUT, giro, dirección, ciudad, web, rubros, contactos y notas. **Sin montos.**
  - `ComprasProveedores`: compras registradas aquí (proveedor, fecha, documento, moneda y cada material con cantidad,
    unidad y precio unitario neto). Es dato financiero.
- **Sin duplicar Centros de costo**: lo comprado para un proyecto ganado se registra como gasto en `/centros-costo/`
  (lista `GastosCC`). El historial de cada proveedor junta sus compras con esos gastos, reconocidos por el proveedor
  elegido de la cartera, por RUT o por nombre. En Centros de costo el campo Proveedor sugiere los de la cartera y
  completa el RUT. Aquí se registran las compras sin centro de costo (bodega, oficina, stock).
- **Vistas**: lista con buscador (también por material comprado) y filtro por rubro; *Materiales comprados* (última
  compra, menor precio en pesos y proveedores de cada material); ficha con datos, contactos e historial. Todo se exporta a Excel.
- **Permisos en SharePoint**: Gestión de usuarios › Acceso en SharePoint › *Cartera de proveedores* › Proteger. Deja las
  dos listas con el grupo "Proveedores Usuarios" (jefes, Colaborar) y los administradores (Editar).
- Las listas se crean la primera vez con el botón **Crear las listas** (un administrador).
- Demo: `?demo=1` (`&como=jorge` jefe, `&como=ana` ingeniero sin acceso). Pruebas: `node --test proveedores/tests/*.mjs`.
