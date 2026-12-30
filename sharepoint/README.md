# Explorador de biblioteca SharePoint (v6)

Página estática (`/sharepoint/explorador.html`) que navega una biblioteca de documentos de SharePoint con Microsoft Graph.

**Funciones:** navegar carpetas con ruta (breadcrumb, enlazable por `#`), listar archivos con columnas *Versión*, *Estado* y *Revisor*, ordenar, filtrar por texto y por estado, subir (botón o arrastrar; >4 MB en fragmentos de 5 MiB), descargar, crear carpeta, abrir en SharePoint, **búsqueda en toda la biblioteca** (Enter en el buscador; Esc vuelve), **vista previa rápida** (clic en el nombre; Office, PDF e imágenes vía `driveItem: preview`), **panel de propiedades** (Código, Título, Proyecto, Disciplina, Tipo, Motivo editables; Revisión, Aprobador y Fecha de aprobación de solo lectura), botón **Enviar a revisión** (Borrador → En revisión, que dispara Power Automate), **renombrar** y **eliminar** (a la papelera del sitio), **historial de versiones** (botón 🕘 en la vista previa; descarga de versiones anteriores), **contador de comentarios 💬** por PDF y abrir PDFs en el visor con comentarios (`/visor-pdf/?drive=…&item=…`). Se adapta a móvil.

**Demo sin tenant:** `explorador.html?demo=1` usa datos simulados en memoria.

## Carpeta por proyecto

Arriba a la derecha se elige el proyecto. Cada proyecto apunta a una carpeta raíz de SharePoint y el explorador sólo muestra esa carpeta y sus subcarpetas; la búsqueda, la subida y las carpetas nuevas quedan dentro de ella. El proyecto elegido se guarda en la URL (`?proyecto=PRY01`) y en el navegador. "Toda la biblioteca" no aparece en el selector (`allowWholeLibrary: false`); sólo se usa si todavía no hay proyectos, para que un administrador registre el primero.

### Agregar, editar y quitar proyectos

El botón **⚙ Proyectos** abre la lista de proyectos. Para agregar uno basta con un nombre, un código corto (2 a 20 letras, números, `-` o `_`) y la **URL de la carpeta tal como se copia desde el navegador** al abrirla en SharePoint (sirve la vista `…/Forms/AllItems.aspx?id=…`, la URL directa o un enlace de uso compartido). Al guardar se comprueba que la carpeta exista y que el usuario tenga acceso, y se guardan sus ids de Graph, así que el proyecto puede estar en cualquier sitio o biblioteca del tenant. Quitar un proyecto no toca la carpeta ni sus documentos.

Los proyectos se guardan en la lista de SharePoint **`Proyectos`** del **sitio de administración** `/sites/Administracion` (ver *Sitio de administración* más abajo; el nombre de la lista está en `window.ABSOLUTE_PROYECTOS_LISTA` dentro de `/config/proyectos.js`). Columnas, todas de texto (nombres internos):

| Columna | Contenido |
|---|---|
| `Title` | Nombre del proyecto |
| `Codigo` | Código corto, único |
| `CarpetaUrl` | URL de la carpeta |
| `SitioId`, `BibliotecaId`, `CarpetaId` | Ids de Graph, se rellenan al guardar |

Si la lista no existe, el diálogo ofrece **Crear lista** (requiere ser propietario del sitio). También se puede crear a mano en SharePoint con esas columnas de texto. Para agregar proyectos el usuario necesita permiso de edición en la lista. El módulo `sharepoint/proyectos.js` (`ProjectRegistry`) no depende del explorador y lo puede importar el control documental.

### Cambiar la carpeta de un proyecto

En ⚙ Proyectos, **📁 Cambiar carpeta** abre el formulario con el campo de la URL listo para pegar la carpeta nueva; al guardar se comprueba y el explorador pasa a mostrar esa carpeta. En un proyecto que viene de `/config/proyectos.js` el botón lo guarda en la lista con el mismo código, y desde ahí reemplaza al del archivo.

### Respaldo en archivo

Además de la lista, se leen los proyectos de **`/config/proyectos.js`**, que aparecen como de sólo lectura (si un código está en ambos, gana la lista):

```js
window.ABSOLUTE_PROYECTOS = [
  { codigo: "PRY01", nombre: "Planta de bombeo Norte", carpeta: "Proyectos/PRY01" },
  // sitio y biblioteca son opcionales, por si un proyecto vive en otro sitio:
  { codigo: "PRY03", nombre: "Otro", carpeta: "Documentos PRY03", sitio: "/sites/PRY03", biblioteca: "Documentos" },
];
```

Si la carpeta no existe, el explorador lo dice en vez de mostrar otra cosa.

## Usuarios y roles

Cuatro roles, configurados en `/config/roles.js` (`window.ABSOLUTE_ROLES`) y en el módulo compartido `sharepoint/roles.js` (lo usan también el control documental y el portal):

| Rol | Ve | Sube, edita, renombra, envía a revisión | Borra | Administra |
|---|---|---|---|---|
| **Visita** | sus proyectos | no | no | no |
| **Ingeniero** | sus proyectos | sí | crea una **solicitud de borrado** que espera al jefe de proyecto | no |
| **Jefe de proyecto** | los proyectos que lleva | sí | directo, y **aprueba o rechaza** las solicitudes de sus proyectos (botón 🗑 Solicitudes) | no |
| **Administrador** | todos | sí | directo, y aprueba cualquier solicitud | 👥 Usuarios y ⚙ Proyectos |

- El botón **👥 Usuarios** (sólo administradores; también `explorador.html?usuarios=1` y la tarjeta del portal) agrega, edita y quita usuarios: nombre, correo de Microsoft 365, rol y proyectos asignados.
- Quien inicia sesión y no está en la lista entra como `rolPorDefecto` (Visita) **sin proyectos**, así que no ve nada hasta que el administrador lo registre.
- **Arranque:** mientras no haya ningún administrador registrado, quien entra es *administrador provisional*: en 👥 Usuarios pulsa **Crear listas vacías** y luego **Registrarme como administrador**. Los correos de `administradores` en `/config/roles.js` son administradores siempre.
- No se puede quitar ni degradar al último administrador.
- Al aprobar una solicitud, el archivo se borra **con la sesión del jefe de proyecto** y va a la papelera de reciclaje del sitio (se puede restaurar).
- Demo: `explorador.html?demo=1` trae el selector *Actuar como* con un usuario de cada rol (`&como=<correo>` elige uno al abrir).

Listas (en el **sitio de administración**, `/config/sitio-admin.js`; todas las columnas de texto):

| Lista | Columnas |
|---|---|
| `UsuariosPlataforma` | `Title` (nombre), `Correo`, `Rol` (Visita / Ingeniero / Jefe de proyecto / Administrador), `Proyectos` (códigos separados por `;`) |
| `SolicitudesBorrado` | `Title` (archivo), `Proyecto`, `BibliotecaId`, `ElementoId`, `Ruta`, `EnlaceWeb`, `Solicitante`, `SolicitanteNombre`, `Motivo`, `Estado` (Pendiente / Aprobada / Rechazada), `ResueltoPor`, `FechaResolucion`, `ComentarioResolucion` |
| `ActividadDocumentos` | `Title` (documento), `Usuario` (correo), `Accion` (Subido / Modificado / Visto), `Proyecto`, `ElementoId`, `Fecha` (ISO). La escribe Gestión documental y la lee la página Gestión de usuarios (`/usuarios/`) para las métricas de 7 y 30 días. Se crea desde esa página, botón *Activar registro*. |

### Sitio de administración

Desde 2026-12-01 las listas con información sensible (`UsuariosPlataforma`, `SolicitudesBorrado`, `ActividadDocumentos` y `Proyectos`) viven en **`https://abscontrolcl.sharepoint.com/sites/Administracion`** y no en `/sites/Tovaku`, al que entra mucha gente. Se cambia en un solo lugar: `/config/sitio-admin.js` (`window.ABSOLUTE_SITIO_ADMIN.sitio`). Los documentos, `ComentariosPDF` e `HistorialDocumental` siguen en el sitio de cada proyecto.

En Gestión de usuarios (`/usuarios/`), panel **Sitio de administración** (sólo administradores, que deben ser propietarios de ese sitio):

1. **Copiar datos desde /sites/Tovaku**: crea las listas que falten y copia las filas que aún no estén (se puede repetir sin duplicar). No borra nada en Tovaku; las listas antiguas se borran a mano cuando todo esté revisado. Las solicitudes copiadas toman como fecha la del día de la copia.
2. **Proteger listas**: crea en el sitio los grupos *Plataforma Usuarios* (todos los registrados) y *Plataforma Administradores*, corta la herencia de cada lista y deja: usuarios y proyectos → todos *Leer*, administradores *Editar*; solicitudes → todos *Colaborar sin eliminar*; actividad → todos *Colaborar sin eliminar* pero cada uno sólo ve y edita sus filas (los administradores ven todo). Los propietarios del sitio conservan *Control total*. Al guardar o quitar usuarios, los grupos se actualizan solos.

Así nadie más que los administradores puede editar `UsuariosPlataforma` (antes, cualquiera con edición en Tovaku podía cambiarse el rol), y quien no está registrado ni siquiera puede leerla: entra como Visita sin proyectos. Requiere el permiso delegado **SharePoint › AllSites.FullControl** (el mismo de *Permisos reales por rol*).

### Permisos en SharePoint (la protección real)

La página es estática y usa la sesión de cada persona con Microsoft Graph, así que los roles **ordenan la interfaz** pero no impiden que alguien con permiso de edición en SharePoint borre desde SharePoint u otra app. Para que los roles se cumplan de verdad, hay que reflejarlos en los permisos del sitio (una vez, como propietario):

1. **Nivel de permiso "Colaborar sin eliminar"**: Configuración del sitio › Permisos del sitio › Niveles de permisos › copiar *Colaborar* y desmarcar *Eliminar elementos* y *Eliminar versiones*.
2. **Grupos de SharePoint** por proyecto (o uno general): *Visitas* → Lectura; *Ingenieros* → Colaborar sin eliminar; *Jefes de proyecto* → Editar; *Administradores* → Control total. Si cada proyecto tiene distinta gente, romper la herencia en la carpeta del proyecto y dar esos grupos sólo ahí.
3. **Listas `UsuariosPlataforma`, `SolicitudesBorrado`, `ActividadDocumentos` y `Proyectos`**: las protege el botón *Proteger listas* de `/usuarios/` (ver *Sitio de administración*).

Así, aunque un ingeniero intente borrar fuera de la plataforma, SharePoint se lo impide, y el borrado sólo ocurre cuando el jefe de proyecto aprueba la solicitud. Mantener los grupos al día a mano con lo que dice 👥 Usuarios es el paso pendiente; se puede automatizar con Power Automate (al cambiar un elemento de `UsuariosPlataforma`, agregar o quitar a la persona del grupo correspondiente).

### Acceso en SharePoint por proyecto y por aplicación

Pedido de Fabian (2026-12-03): nadie necesita ser miembro de un sitio completo. En Gestión de usuarios (`/usuarios/`), panel **Acceso en SharePoint** (lógica en `sharepoint/permisos-apps.js`, pruebas `node --test sharepoint/tests/permisos-apps.test.mjs`):

| Aplicación | Sitio | Listas y carpetas con permisos propios | Grupo (quiénes) |
|---|---|---|---|
| Gestión documental | `/sites/Tovaku` | `ComentariosPDF`, `HistorialDocumental` | *Plataforma Usuarios* (todos los registrados) |
| Cotizaciones | `/sites/Cotizaciones` | `Clientes`, `PlantillasCotizacion`, `Cotizaciones`, `CotizacionesEquipo` (Leer), carpeta `Ofertas` | *Cotizaciones Usuarios* (equipo de Cotizaciones) |
| Centros de costo | `/sites/Administracion` | `CentrosCosto`, `GastosCC`, carpeta `Centros de costo` | *Plataforma Usuarios* |
| Finanzas | `/sites/Administracion` | `FacturasCC`, `PagosCC`, `ConfigFinanzas`, y `Centros de costo/<CC>/Facturas emitidas` y `/Pagos` | *Finanzas Usuarios* (acceso de ConfigFinanzas) |

- **Proteger** corta la herencia de esas listas y carpetas y deja el grupo de la aplicación (Colaborar), *Plataforma Administradores* (Editar) y los propietarios del sitio (Control total). Quien no está en el grupo deja de verlas en SharePoint. SharePoint le da a cada miembro "acceso limitado" al sitio, que sólo sirve para llegar a lo suyo.
- Los **proyectos** se protegen como antes, en Gestión documental › ✓ ISO › *Permisos reales* (grupos `<COD> Visitas/Ingenieros/Jefes/Administradores`). El panel muestra cuáles faltan.
- Al **guardar o quitar un usuario** (o cambiar una casilla de la **matriz de acceso** usuarios × proyectos), se ponen al día los grupos de las aplicaciones ya protegidas y de los proyectos que cambian. Al guardar el acceso en Finanzas, el grupo *Finanzas Usuarios* también.
- El panel avisa quién sigue siendo **miembro o visitante de un sitio completo** (esas personas ven todo lo que no está protegido) y enlaza a los permisos del sitio para sacarlas a mano.
- Límite: las carpetas de facturas y pagos de un centro de costo nuevo heredan las del centro hasta que se vuelva a pulsar *Volver a aplicar* en Finanzas.
- La persona igual puede abrir en SharePoint lo que tiene asignado (la plataforma usa sus propios permisos). Para que no pudiera, haría falta un servidor intermedio; se descartó por ahora.

## ISO 9001: carpetas estándar, código de documentos y permisos reales

Cubre la cláusula 7.5 (control de la información documentada). Todo se configura en **`/config/iso.js`** (`window.ABSOLUTE_ISO`); la lógica pura está en `sharepoint/iso.js` y `sharepoint/permisos.js` (pruebas: `node --test sharepoint/tests/iso.test.mjs sharepoint/tests/permisos.test.mjs`).

**Pantalla de carga con casillas (PDF y Word).** Al subir PDF o Word (`codigo.asistente` en `/config/iso.js`) se abre una tabla con una fila por archivo y una casilla por segmento de la *Guía Codificación documental Tovaku*: **Proyecto, Fase, Servicio, WBS, Disciplina, Tipo de documento, Correlativo** (obligatorias, en rojo mientras falten) y **Revisión documento**. El nombre se arma solo: `TO-FS-PC027971-7000-AP-INF-0001.pdf`.
- **Editar todo** pone los mismos valores en los archivos marcados (o en todos); **Eliminar todo** vacía la lista; **Añadir archivos** suma más; ✕ quita uno.
- El **correlativo** se asigna solo: el siguiente libre según los archivos que ya tienen ese prefijo en la biblioteca y sin repetir dentro de la misma carga. Se puede escribir a mano.
- Si el código ya existe ofrece **Usar siguiente correlativo** o **Subir como versión nueva** del existente.
- **Usar los valores de la última carga** (interruptor) parte cada fila con los valores de la carga anterior en ese proyecto (se guardan en el navegador). Proyecto se rellena con el del proyecto abierto (`proyectos` en la opción) y Disciplina con la de la carpeta.
- Al subir se completan las columnas que existan en la biblioteca: `Codigo`, `Cliente`, `Fase`, `Servicio`, `WBS`, `Disciplina`, `TipoDocumento`, `Proyecto` (código del proyecto en la plataforma), `Title` (nombre original) y `Revision`.
- **Proyecto = 2 iniciales del cliente.** Se definen al crear o editar el proyecto (⚙ Proyectos › Cliente): se elige un cliente actual (Tovaku TO, Oxiquim OX, Pucobre PU…) o **＋ Nuevo cliente** con su nombre y 2 letras (se proponen solas). Se guardan en las columnas `Cliente` e `Iniciales` de la lista Proyectos (si faltan, la plataforma las crea al guardar) y la pantalla de carga parte con esas iniciales.
- **Tipos de documento**: los de la guía Tovaku más los del Excel de Absolute (`065-000-335-001-025.xlsx`, sólo la abreviación, grupos "Absolute · …"). La casilla es **libre**: se elige de la lista o se escribe otro código de 2 a 8 letras o números (ej. EEC). **Revisión**: A, B, C, D y 0 a 50.
- Las listas salen del Excel y están en `codigo.segmentos` de `/config/iso.js`; para agregar un WBS, una disciplina o un tipo se edita ahí. Los demás archivos (Excel, imágenes…) siguen con la revisión del nombre de siempre, ahora con las mismas casillas.

**Código en el nombre.** Cada archivo empieza con su código (formato de `codigo.segmentos`; sin segmentos, el antiguo `ABS-<PROYECTO>-<DISC>-<TIPO>-0001 Título.ext`). La revisión va en la columna Revisión y en el historial de versiones, no en el nombre. Al **subir** o **renombrar** dentro de un proyecto se revisa el nombre y, si hay problemas, se abre "Revisar el nombre (ISO 9001)":

| Aviso | Cuándo |
|---|---|
| Sin código / código inválido | El nombre no empieza con un código con el formato y los dígitos configurados |
| Otro proyecto | El código es de un proyecto distinto al de la carpeta |
| Disciplina | La carpeta de la plantilla es de una disciplina (p. ej. `01 Ingeniería/MEC Mecánica`) y el código dice otra |
| Disciplina o tipo desconocido | No está en las listas de `/config/iso.js` |
| Código duplicado | Otro archivo del proyecto ya usa el código (carpeta actual + búsqueda de SharePoint). Ofrece subirlo como **nueva versión** de ese archivo |
| Parece copia | El nombre trae "copia", "Copy of", "(1)", "final", "v2", "rev B"… (`senalesCopia`) |

En el diálogo se corrige el nombre o se pulsa **Asignar siguiente número** (disciplina + tipo → siguiente correlativo libre). Con `codigo.modo: "bloquear"` no se puede subir sin código válido o con código repetido; con `"avisar"` (por defecto) se puede seguir. Al subir con código válido se llenan las columnas `Codigo`, `Proyecto`, `Disciplina` y `TipoDocumento` si existen. La carpeta `05 Documentos externos` (documentos de origen externo, 7.5.3.2) no exige código. La búsqueda de SharePoint tarda unos minutos en indexar archivos recién subidos, así que un duplicado subido hace segundos en otra carpeta puede no detectarse.

**Botón ✓ ISO** (barra de herramientas, dentro de un proyecto):
1. *Estructura estándar de carpetas*: muestra la plantilla con ✓ o "falta"; **Crear carpetas que faltan** (jefe de proyecto o administrador) crea sólo las faltantes, nunca borra ni mueve.
2. *Códigos de los documentos*: recorre todo el proyecto (hasta 5.000 elementos) y lista los archivos sin código, inválidos, códigos repetidos, nombres de copia y documentos en carpeta de otra disciplina.
3. *Permisos reales en SharePoint* (sólo administrador): ver abajo.

### Permisos reales por rol (matriz de acceso)

| Carpeta | Visita | Ingeniero | Jefe de proyecto | Administrador |
|---|---|---|---|---|
| Carpeta del proyecto y las normales | Leer | Colaborar sin eliminar | Editar | Control total |
| `00 Gestión del proyecto` (restringida) | — | — | Editar | Control total |
| `99 Obsoletos` (solo lectura) | Leer | Leer | Editar | Control total |

**Revisar permisos** arma el plan y muestra, carpeta por carpeta, quién **pierde** y quién **gana** acceso; nada cambia hasta **Aplicar permisos**, que:
1. Crea o actualiza 4 grupos de SharePoint en el sitio del proyecto: `<COD> Visitas`, `<COD> Ingenieros`, `<COD> Jefes`, `<COD> Administradores`, con los usuarios de 👥 Usuarios según rol y proyectos.
2. Crea el nivel de permiso *Colaborar sin eliminar* (copia de Colaborar sin eliminar elementos ni versiones) si no existe.
3. Corta la herencia de la carpeta del proyecto y de las carpetas restringidas o de solo lectura, y deja sólo esos grupos + el grupo de propietarios del sitio (Control total, para no quedar fuera).

Después, al guardar o quitar un usuario en 👥 Usuarios, los grupos del proyecto activo se actualizan solos. **Ojo:** quien hoy es miembro del sitio pero no está registrado en 👥 Usuarios deja de ver el proyecto; la vista previa lo muestra antes. Para deshacer: en SharePoint, carpeta › Administrar acceso › *Eliminar permisos únicos*.

Requisitos: Microsoft Graph no puede cortar herencias, así que se usa la API REST de SharePoint con el permiso delegado **SharePoint › AllSites.FullControl** (app de Entra, con consentimiento de administrador), y quien aplica debe ser **propietario del sitio**.

## Puesta en marcha

1. Registro de app en Entra ID como *Single-page application* (lo documenta la base de login `/plataforma/`). Redirect URI: `https://documentos.abscontrol.cl/sharepoint/explorador.html`.
2. Permisos delegados de Graph: `Files.ReadWrite.All`, `Sites.ReadWrite.All` (requieren consentimiento de administrador).
3. `clientId`/`tenantId` se leen de `/config/auth.js` (`window.ABSOLUTE_AUTH_CONFIG`, compartido con `/plataforma/`); `config.js` sólo es respaldo.
4. Ajustar en `config.js` los valores marcados **[SUPUESTO]**: `siteHostname`, `sitePath`, `libraryName` y los nombres internos de las columnas `Estado` y `Revisor`.

## Autenticación

Si la página tiene `window.AbsoluteAuth` (`getAccount`, `login`, `logout`, `getToken(scopes)`) lo usa. Si no, carga `@azure/msal-browser@5.29.0` desde CDN con caché en `localStorage`, para compartir la sesión iniciada en `/plataforma/` (mismo origen y clientId). Usa redirección, no popups.

## Supuestos a validar con el tenant real

- Nombres internos de las columnas del diseño de control documental (`config.properties`): `Codigo`, `Title`, `Revision`, `Proyecto`, `Disciplina`, `TipoDocumento`, `MotivoRevision`, `Aprobador`, `FechaAprobacion`. Las opciones de las columnas de elección se leen de SharePoint.
- "Enviar a revisión" sólo cambia `Estado`; si la biblioteca exige desproteger (check-out), falta hacer el check-in antes.

- `children?$expand=listItem($expand=fields)` devuelve las columnas personalizadas en una sola llamada.
- La versión sale de `_UIVersionString`.
- Las columnas de persona llegan como `LookupValue` o sólo como `<Columna>LookupId`; en el segundo caso se resuelve el nombre en la lista oculta *User Information List* del sitio.
- Colores de estado: "Aprobado/Vigente/Emitido" verde, "En revisión/Pendiente" ámbar, "Rechazado/Obsoleto/Anulado" rojo, el resto gris.

## Archivos

- `explorador.html`, `styles.css`, `app.js`: interfaz.
- `graph.js`: cliente Graph (`GraphLibrary`) y simulador (`MockLibrary`).
- `auth.js`: adaptador de autenticación.
- `config.js`: configuración.
- `roles.js`: roles, permisos y listas de usuarios y solicitudes de borrado (pruebas: `node --test sharepoint/tests/roles.test.mjs`).

## Planos AutoCAD (DWG y DXF)

- **DXF y DWG** se dibujan en el navegador con `/compartido/visor-dxf.js`: rueda o pellizco para acercar
  (sólo el plano, no la página), arrastrar para mover, doble clic/toque para ver todo, capas y fondo
  claro/oscuro. Funciona sin señal con la copia del equipo. Sólo lectura.
- El **DWG** se convierte antes a DXF con LibreDWG en WebAssembly (`/compartido/visor-dwg.js` y
  `/compartido/libredwg/`, unos 8 MB que se bajan la primera vez y quedan en la caché). Si no se puede
  leer, se muestra la vista previa de SharePoint; el botón «Abrir en SharePoint» siempre está.
- **Licencia:** LibreDWG es GPL-3.0 (`/compartido/libredwg/COPYING`), por eso `visor-dwg.js` y
  `visor-dxf.js` quedan bajo GPL-3.0-or-later (decidido por el dueño del proyecto el 2026-12-02).
- EPLAN no tiene visor web: exportar a PDF desde EPLAN y comentarlo en el visor PDF.

## Contador de comentarios

Lee la lista del sitio `ComentariosPDF` (configurable en `config.comments`), contando elementos con `DocumentoId = "sp:<driveId>:<itemId>"`, en lotes `$batch` de 20 PDF. Si la lista no existe, no se muestra nada. Conviene **indexar la columna DocumentoId** en SharePoint; mientras no lo esté se envía `Prefer: HonorNonIndexedQueriesWarningMayFailRandomly`, que falla con listas de más de 5.000 elementos.

## Limitaciones conocidas

- Revisor y Aprobador son columnas de texto con correos separados por `;` (acordado con el control documental), editables en el panel.
- Renombrar y eliminar sólo para archivos, no para carpetas.

- Al abrir una carpeta desde resultados de búsqueda, la ruta muestra `…/Carpeta` (Graph no da los ids de las carpetas padre sin llamadas extra).
- La búsqueda devuelve como máximo 50 resultados.
- Descargar una versión anterior usa `versions/{id}/content`, que redirige a SharePoint. [SUPUESTO] que esa redirección acepta CORS desde el navegador; si no, habrá que abrirla en SharePoint.
- La vista previa de Graph caduca a los pocos minutos; se vuelve a pedir en cada apertura.

## Compartir con cliente

Menú ⋮ de un documento › **Compartir con cliente** (jefe del proyecto y administradores). El cliente ve y descarga la
última versión, sin modificarla, por 21 días como máximo. **Compartidos** (barra superior) muestra lo que está
compartido, con quién y hasta cuándo, y permite cortarlo al instante. Código: `compartir.js`.

- **No se comparte el original.** Se copia a un sitio sólo para esto (`/config/compartidos.js`), así los sitios de los
  proyectos siguen cerrados hacia afuera. Compartir el original además mostraría sus versiones anteriores, porque en
  SharePoint quien puede leer un archivo puede ver su historial.
- **Enlace de personas específicas**: pide iniciar sesión, o un código que llega a ese correo. Reenviado no abre.
- **Vencimiento** aplicado por SharePoint en el enlace, no por la plataforma. El tope de 21 días está en `MAX_DIAS`.
- Tras crear el enlace se leen los permisos reales de la copia; si no son exactamente los pedidos, se borra todo.
- No se comparten carpetas, documentos de carpetas restringidas ni obsoletos, anulados o rechazados.
- **Última versión**: la copia se actualiza al subir una versión desde la plataforma y al abrir Gestión documental (por
  si el cambio se hizo en Word o SharePoint). No hay servidor: un cambio hecho fuera de la plataforma llega al cliente
  cuando alguien del proyecto con acceso al sitio de copias la abre.
- El registro es `DocumentosCompartidos` (sitio de administración). El enlace no se guarda.

**Puesta en marcha (una vez, un administrador de SharePoint):**

1. Crear el sitio de equipo privado `/sites/DocumentosClientes`. Miembros: jefes de proyecto y administradores, y los
   ingenieros si sus versiones nuevas deben llegar de inmediato al cliente. Nunca agregar clientes como miembros.
2. Centro de administración de SharePoint › Sitios activos › ese sitio › Uso compartido: **Invitados nuevos y
   existentes** (no «Cualquier persona»). En Tovaku y Administración: **Sólo personas de la organización**.
3. `/usuarios/` › Sitio de administración: **Crear listas vacías** y luego **Proteger listas**.

[SUPUESTO] Probado con SharePoint simulado, no contra el tenant: falta confirmar con un correo externo.

## Logo y botón Inicio

`/config/marca.js` (compartido por el explorador, el control documental, el visor PDF y el portal) define `window.ABSOLUTE_MARCA = { nombre, logo, inicio }` y pone en la cabecera de cada módulo el logo de la empresa y un botón **⌂ Inicio** que lleva a `/plataforma/`. El logo por ahora se toma del sitio público abscontrol.cl; para usar un archivo propio, súbelo a `/config/` y cambia `logo`. Si el logo no carga, se muestra "ABS".

## Subir nueva versión

Cada archivo tiene **⇪ Nueva versión** (en la fila y en la vista previa) para quienes pueden subir en el proyecto. El archivo elegido se sube encima del existente (`PUT /drives/{id}/items/{id}/content`, o sesión de subida con `conflictBehavior: replace` si es grande), así SharePoint guarda la versión anterior en el historial y crea la siguiente (v1.0 → v2.0) sin cambiar nombre ni columnas. Comentar en el visor no crea versiones: los comentarios viven en la lista `ComentariosPDF`.

- Si el documento está **En revisión**, no se deja subir hasta que se apruebe o rechace.
- Si está **Aprobado** (u otro estado distinto de Borrador), pasa a **Borrador** y hay que enviarlo a revisión de nuevo. Se registra "new_revision" en la lista `HistorialDocumental` del sitio (si existe), para el historial del control documental.
- La **revisión** (Rev 0, 1, 2…) la sube el control documental al aprobar; la versión de SharePoint cuenta cada subida.

### Subir un archivo con el mismo nombre

Si con **⇪ Subir** (o arrastrando) se elige un archivo con el mismo nombre que uno de la carpeta, el explorador pregunta: **Nueva versión** (igual que ⇪ Nueva versión, con las mismas reglas de estado), **Subir como copia** (SharePoint lo guarda como "nombre 1.ext") o **No subir**. Antes se subía siempre como copia renombrada. Si se reemplaza el archivo directamente en SharePoint (subir con el mismo nombre y elegir "Reemplazar"), SharePoint también crea una versión nueva, pero el estado no vuelve a Borrador.

## Árbol de carpetas

A la izquierda hay un árbol con las carpetas del proyecto: ▸/▾ despliega o contrae (las subcarpetas se piden a SharePoint sólo al desplegar) y un clic abre la carpeta en la lista de la derecha. El árbol sigue a la lista (al abrir una carpeta en la tabla, en la ruta o con un enlace `#…`, se despliega hasta ella). Se maneja con el teclado (↑ ↓ → ← Enter). El ancho se ajusta arrastrando el separador (doble clic vuelve al inicial) y el botón **🗂 Carpetas** lo oculta o muestra; ambos se recuerdan en el navegador. En el celular está oculto y el botón lo abre como panel lateral (`sharepoint/tree.js`).

## Celular: tocar y mantener presionado

En pantallas de hasta 720 px los botones de cada archivo se ocultan. Un **toque corto** en la tarjeta abre el documento (vista previa) o la carpeta. **Mantener presionado** medio segundo (o tocar **⋮**) abre un menú desde abajo con todas las acciones: Ver, Comentar en el visor (PDF), Descargar, Subir nueva versión, Propiedades, Historial de versiones, Abrir en SharePoint, Renombrar y Eliminar o Solicitar borrado, según el rol. Si el dedo se desliza, no se abre nada.

**Descargar en el celular.** En el celular y en la app instalada el archivo se baja dentro de la propia página (el enlace temporal de SharePoint abría fuera de la app y fallaba). En iPhone se abre la hoja de compartir, con **Guardar en Archivos**; si la descarga tardó, aparece "Archivo listo" y hay que tocar **Guardar o compartir** (iOS exige un toque reciente). En Android se descarga normalmente. En escritorio no cambia nada.

**Diseño compacto (celular).** Cada fila muestra un icono grande (carpeta amarilla o documento con su extensión), el nombre en una línea y debajo el estado, la versión, el tamaño y la fecha, con **⋯** a la derecha. Arriba están el nombre de la carpeta, la flecha ← para subir y la barra **Ordenar por** (Nombre, Fecha, Tamaño, Estado, Versión; la flecha invierte el orden). El menú de opciones muestra el icono, el nombre, tamaño · fecha, botones grandes (Descargar o Abrir, Compartir, Eliminar) y la lista de acciones con el interruptor **Disponible sin conexión**. **Detalles y propiedades** ocupa la pantalla entera: datos del archivo arriba y luego las propiedades editables.

**Tabla estilo Autodesk Docs.** Columnas: Nombre, Rev., Última actualización, Descripción, Versión (V1, V2…), Estado, Actualizado por (iniciales con color y nombre), 💬 y ⋮. Todas las acciones (ver, sin conexión, comentar, descargar, nueva versión, cambiar nombre, detalles, historial, SharePoint, eliminar) están en el menú **⋮** de cada fila, que en pantalla grande se abre como desplegable; también con clic derecho en la fila. Doble clic abre. La descripción se toma de la primera columna con valor de `CONFIG.columns.description` (`Descripcion`, `_ExtendedDescription`, `Description`) y se edita en Detalles. El indicador 💬 muestra en rojo los comentarios sin resolver del visor (columna `Estado` ≠ "Resuelto" en ComentariosPDF) y en verde ✓ cuando todos están resueltos. En pantallas más angostas se ocultan Rev. y el nombre del editor (queda la inicial); en tablet vertical sólo las columnas principales.

## Notas (Agregar → Nota)

En el menú **Agregar** está **Nota**: una **hoja libre**, como un PDF en el visor (`nota-lienzo.js`):

- **Texto** donde se toca (se apoya en el renglón); el asa lo mueve. Color y tamaño en el botón de color.
- **Lápiz** y **destacador** con color y grosor; **goma** (también el botón lateral del S Pen).
  Al usar un lápiz, el dedo sólo desplaza la hoja (la palma no raya). Sin lápiz, un dedo dibuja y dos desplazan.
- **Espacio**: tocar y arrastrar hacia abajo abre espacio en blanco (todo lo de abajo baja); hacia arriba lo
  cierra sin montar nada. **Más hoja** alarga la hoja. Deshacer/Rehacer (30 pasos) y zoom.
- **Transcribir**: transcripción en vivo de la reunión con el reconocimiento de voz del navegador
  (`/compartido/transcribir.js`, Chrome/Edge y Safari; no en Firefox ni en la app nativa). Cada frase queda con
  su hora; "Pasar a la hoja" la copia como texto. No se guarda audio.

**Se guarda como Word** en la carpeta abierta (`nota-word.js`), con el nombre `NOTA_AAAA-MM-DD_HH-MM_INI título.docx`
(sin revisión del código ISO, como las fotos). En el Word: título, textos como párrafos editables (tamaño, color,
sangría; el destacador sobre un texto queda como resaltado), los dibujos como imagen (con los textos que los
acompañan, para no desarmar el croquis) y la transcripción al final. El Word lleva además la hoja original en una
parte `customXml`: tocar el archivo en el explorador vuelve a abrir la nota como hoja, y guardar sube una versión nueva
del mismo archivo. Si se cambia el Word en Office y después se guarda desde la plataforma, manda la hoja.
Mientras se escribe queda un borrador en el equipo (`localStorage`, por si se corta la señal); sin señal se puede
escribir y se sube al tocar Guardar con señal. No es para datos de dinero (el pie de la nota lo recuerda).
Pruebas: `node --test sharepoint/tests/notas.test.mjs`.

## Recorte de pantalla

En computador, **Agregar → Recorte de pantalla** (`recorte.js`) guarda en la carpeta abierta
`RECORTE_AAAA-MM-DD_HH-MM-SS_PERSONA_PROYECTO.png`. Las iniciales del proyecto son las de su cliente (las del código de
documentos; si no tiene, su código). Como las fotos, no pasa por la revisión ISO y sin señal queda en cola.

- **App de Windows:** se marca la zona directo sobre cualquier pantalla y se guarda al soltar.
- **Navegador:** por seguridad obliga a elegir qué ventana o pantalla compartir, y después se marca la zona.
- **Sin ese cuadro, en el navegador:** Win+Shift+S (recorte de Windows) y Ctrl+V sobre la carpeta.

En celular y tablet la opción no aparece.

Pruebas: `node --test sharepoint/tests/recorte.test.mjs`.
