/*
 * Usuarios y roles de la plataforma documental. Lo leen el explorador (/sharepoint/),
 * el control documental (/control-documental/) y el portal (/plataforma/).
 * Se carga como script clásico:  <script src="/config/roles.js"></script>
 *
 * Roles:
 *   Visita            Sólo ve y descarga los documentos de los proyectos que tiene asignados.
 *   Ingeniero         Sube y edita archivos en sus proyectos. Si borra algo, queda como solicitud
 *                     pendiente hasta que el jefe de proyecto la apruebe.
 *   Jefe de proyecto  Lleva sus proyectos: todo lo del ingeniero, borra directamente y aprueba
 *                     o rechaza las solicitudes de borrado.
 *   Administrador     Crea usuarios, asigna roles y proyectos, y crea proyectos. Ve todo.
 *
 * Los usuarios se guardan en la lista de SharePoint "UsuariosPlataforma" y las solicitudes de
 * borrado en "SolicitudesBorrado", las dos en el sitio de ADMINISTRACIÓN (/config/sitio-admin.js),
 * no en el sitio de los proyectos. Se administran desde Gestión de usuarios (/usuarios/).
 */
window.ABSOLUTE_ROLES = {
  // El sitio lo define /config/sitio-admin.js (window.ABSOLUTE_SITIO_ADMIN). Sólo pon aquí "sitio"
  // si quieres que estas listas vivan en otro sitio distinto del de administración.
  listaUsuarios: "UsuariosPlataforma",
  listaSolicitudes: "SolicitudesBorrado",

  // Correos que siempre son administradores, aunque no estén en la lista (sirve para el arranque
  // y para no quedarse fuera si alguien edita mal la lista). Ej.: ["fabian@abscontrol.cl"]
  administradores: [],

  // Rol de quien inicia sesión y no está registrado. Visita sin proyectos = no ve nada.
  rolPorDefecto: "Visita",
};
