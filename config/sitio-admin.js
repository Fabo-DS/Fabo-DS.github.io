/*
 * Sitio SharePoint de ADMINISTRACIÓN: aquí viven las listas con información sensible de la plataforma.
 * Se carga como script clásico, ANTES de /config/roles.js y /config/proyectos.js:
 *   <script src="/config/sitio-admin.js"></script>
 *
 * Pedido de Fabian (2026-12-01): estas listas no deben estar en /sites/Tovaku, porque a ese sitio entra
 * mucha gente y cualquiera podía abrir la lista de usuarios y cambiarse el rol. El sitio de administración
 * es más acotado.
 *
 *   UsuariosPlataforma    usuarios, roles y proyectos asignados
 *   SolicitudesBorrado    solicitudes de borrado de los ingenieros
 *   ActividadDocumentos   registro de documentos subidos, modificados y vistos (métricas)
 *   Proyectos             registro de proyectos (carpeta raíz de cada uno)
 *   DocumentosCompartidos registro de lo compartido con clientes (las copias van en /config/compartidos.js)
 *
 * REGLA DEL PROYECTO (Fabian, 2026-12-01): toda lista o dato NUEVO sobre presupuesto, dinero, costos, precios,
 * gastos, utilidad, facturas o finanzas va en ESTE sitio, nunca en /sites/Tovaku. Ver CLAUDE.md y CONTRIBUTING.md.
 * Aquí van CentrosCosto y GastosCC (y las facturas, carpeta "Centros de costo" de la biblioteca), copiadas desde
 * /sites/Cotizaciones con el botón de Centros de costo. Cotizaciones y PlantillasCotizacion siguen en su sitio.
 * También FacturasCC, PagosCC y ConfigFinanzas (app Finanzas, /config/finanzas.js).
 *
 * Siguen junto a los documentos del proyecto (sitio Tovaku): ComentariosPDF (visor) e HistorialDocumental
 * (control documental), porque los necesita la gente de cada proyecto. Cotizaciones tiene su propio sitio
 * (/config/cotizaciones.js).
 *
 * Para cambiar de sitio basta con cambiar "sitio". En Gestión de usuarios (/usuarios/) el administrador ve
 * el estado de las listas, puede crearlas, copiar los datos del sitio anterior y proteger las listas.
 */
window.ABSOLUTE_SITIO_ADMIN = {
  hostname: "abscontrolcl.sharepoint.com",
  // Confirmado por Fabian (2026-12-01): https://abscontrolcl.sharepoint.com/sites/Administracion
  sitio: "/sites/Administracion",
  // Donde estaban antes las listas. Gestión de usuarios ofrece copiar sus datos al sitio nuevo.
  sitioAnterior: "/sites/Tovaku",
  // Grupos de SharePoint que se crean en el sitio de administración al proteger las listas.
  grupos: {
    usuarios: "Plataforma Usuarios",           // todos los usuarios registrados
    administradores: "Plataforma Administradores", // los usuarios con rol Administrador
    jefes: "Plataforma Jefes",                 // los jefes de proyecto: agregan proyectos a la lista Proyectos
  },
};
