# Visor PDF con comentarios (v2)

Página estática en `/visor-pdf/` (GitHub Pages). Muestra PDF con PDF.js y permite
dejar comentarios anclados a un punto de una página. Los comentarios se guardan
en una lista de SharePoint, una fila por comentario, ligada al documento.

## Cómo se usa

- **Abrir PDF**: archivo local, arrastrar y soltar, o **SharePoint…** (explorador de la biblioteca).
- **+ Comentario** y clic en la página: deja un marcador numerado; **arrastrar** (ratón o dedo) marca un rectángulo.
- **Zoom**: pellizco con dos dedos (tablet/celular) o Ctrl+rueda / pellizco del trackpad (PC) sobre el documento hacen zoom del PDF centrado en el punto, no de la página. Fuera del documento (barra, cabecera) queda el zoom normal del navegador. Arrastrar con dos dedos desplaza el documento (también junto con el pellizco), con o sin herramienta seleccionada; sin herramienta un dedo también desplaza, con inercia (el visor maneja todos los toques: touch-action none); con dos dedos no se dibuja ni se borra, y un dedo o el lápiz siguen dibujando.
- **Rayar sin comentar** (primer grupo de la barra): **destacador amarillo** (trazo libre ancho y translúcido), **lápiz** (para escribir o subrayar), cada uno en modo **libre** o **recta**. Se guardan al soltar, sin pedir texto; la herramienta queda activa para seguir rayando. No llevan número ni aparecen en la lista: el panel solo dice "Rayado en pág. 1, 3" (clic en el número va a la página). **Goma**: pásala por encima de un destacado o trazo de lápiz y se borra (también clic sobre un trazo sin herramienta activa). **S Pen** (Samsung y lápices con botón lateral o punta de goma): mientras mantienes presionado el botón lateral, el lápiz borra como la goma, con cualquier herramienta; al soltarlo vuelve a la herramienta activa. **Color**: mantén presionado (o clic derecho) el destacador o el lápiz para elegirlo; en el mismo selector se elige el **grosor** con un deslizador (de muy fino a muy ancho, con vista previa) y el modo **Libre / Recta** (vale para destacador y lápiz; el botón muestra "／" en recta). Ambos se recuerdan en el equipo y se guardan en `Trazo` como `{"c":"#rrggbb","w":grosor,"p":[…]}`. Se sincronizan en vivo y, sin conexión, quedan en la cola como los comentarios.
- **Deshacer / Rehacer** (flechas junto a las herramientas; Ctrl+Z, Ctrl+Y o Ctrl+Mayús+Z): guarda las últimas 30 acciones del documento abierto: trazos, destacados, formas, cuadros de texto (crear, editar, borrar), borrados con la goma (una pasada de goma = una acción), comentarios, respuestas, resolver/reabrir y eliminar. Deshacer aplica lo contrario en SharePoint (o en la cola sin señal), así lo guardado coincide con lo que se ve. Un elemento borrado vuelve como nuevo (id nuevo en la lista, autor = quien deshace). El historial se vacía al abrir otro documento o recargar la página.
- **En vivo**: si dos personas tienen el mismo PDF abierto, los comentarios, marcas y cambios de estado de una aparecen en la otra en unos 3 segundos (el visor consulta la lista cada 3 s mientras la pestaña está visible; SharePoint no puede avisar al navegador sin un servidor propio). Entre pestañas del mismo navegador es inmediato. No refresca mientras dibujas o escribes una respuesta.
- Formas para comentar: **rectángulo, círculo/elipse, línea, flecha y trazo libre** (botones junto a *+ Comentario*). Cada forma muestra su número y el nombre de quien comentó, con un color por autor (verde si está resuelto).
- En el panel: **Responder** (hilo), **Resolver / Reabrir**, **Editar**, **Eliminar**, filtro Abiertos/Resueltos.
- Versiones (SharePoint): selector de versión del archivo. Cada comentario guarda la versión en la que se hizo;
  por defecto se ven los de todas las versiones (los de otras versiones, atenuados y con su etiqueta). La casilla "Solo comentarios de esta versión" filtra.
- Enlace directo a un documento de SharePoint: `/visor-pdf/?drive=<driveId>&item=<itemId>`
  (también acepta `?driveId=&itemId=`, y `&version=<id>` para una versión anterior).
- **← Volver a la carpeta** (en lugar de "Salir"): regresa al explorador en la carpeta de donde se abrió el PDF (parámetro `volver=` que pone el explorador). El visor ya no cierra sesión.
- Sin conexión o con la sesión caducada (app móvil): abre la última copia guardada del PDF y sus
  comentarios, en solo lectura. Se guarda en Cache Storage (`visor-pdf-docs-v1`) cada vez que se abre con conexión.
- `/visor-pdf/?file=<url>` abre un PDF público por URL.
- `&embed=1`: modo embebido. Dentro de la vista previa del explorador, las acciones del archivo (abrir en pantalla completa, propiedades, versiones, subir nueva versión, descargar) van en el menú **⋮** al final de la barra; el visor las pide al explorador con `postMessage` (mismo origen). Arriba solo quedan el nombre con su versión en una línea y cerrar. El explorador lo usa en la vista previa (**Ver**) de los PDF, así los comentarios se ven desde el inicio. Oculta la cabecera de navegación y no redirige a iniciar sesión (usa la sesión ya guardada).
- Barra de herramientas compacta con iconos: abrir, SharePoint, páginas, zoom, herramientas de comentario, volver a la carpeta y panel de comentarios (con contador).

## Modos

| Modo | Cuándo | Dónde se guardan los comentarios |
|---|---|---|
| local | sin `clientId` configurado o sin sesión | `localStorage` del navegador (solo para probar) |
| SharePoint | con sesión de Microsoft 365 | lista `ComentariosPDF` del sitio configurado |

## Configuración

1. `config.js`: sitio (`siteHostname`, `sitePath`), biblioteca y nombre de la lista.
   Confirmado: tenant `abscontrolcl.sharepoint.com`, sitio `/sites/Tovaku`, biblioteca por defecto ("Documentos compartidos"); el explorador empieza en la carpeta `1.- PROYECTO` (`startFolder`). La lista `ComentariosPDF` se crea en ese mismo sitio.
2. Autenticación: si existe `/config/auth.js` (config compartida de la plataforma,
   `window.ABSOLUTE_AUTH_CONFIG`) se usa su `clientId`/`tenantId`. Si la página ya tiene
   `window.AbsoluteAuth`, el visor reutiliza ese login. Si no, usa MSAL (redirección,
   caché en `localStorage`, compartida con las demás páginas del sitio).
3. En el registro de la app de Entra ID (tipo SPA):
   - Redirect URI: `https://documentos.abscontrol.cl/visor-pdf/`
   - Permisos delegados de Microsoft Graph: `Sites.ReadWrite.All`
     y `Sites.Manage.All` (solo para crear la lista desde el visor; se puede crear a mano).

## Lista de SharePoint `ComentariosPDF`

El visor ofrece **Crear lista** si no existe. Columnas (nombres internos):

| Columna | Tipo | Uso |
|---|---|---|
| Title | texto | primeros 80 caracteres del comentario |
| DocumentoId | texto, indexada | `sp:<driveId>:<itemId>` (o `local:` / `url:`) |
| DocumentoNombre | texto | nombre del archivo |
| Pagina | número | página (desde 1) |
| PosX, PosY | número | posición relativa 0–1 en la página |
| Comentario | texto multilínea | texto completo |
| Estado | opción | Abierto / Resuelto |
| Ancho, Alto | número | tamaño relativo del área resaltada (vacío = marcador) |
| ComentarioPadreId | texto | id del comentario al que responde (vacío = comentario principal) |
| VersionDocumento | texto | versión del archivo en SharePoint (p. ej. `3.0`) |
| Forma | texto | `highlight` (destacador), `ink` (lápiz), `rect`, `ellipse`, `line`, `arrow` o `pen` (vacío = marcador, o rectángulo si tiene Ancho/Alto) |
| Trazo | texto multilínea | puntos del trazo libre, destacador o lápiz en JSON `[[x,y],…]` (0–1) |

Ancho a VersionDocumento son de la v2; Forma y Trazo, de la v3. En líneas y flechas, Ancho/Alto son el desplazamiento hasta el final (pueden ser negativos). Si la lista se creó con la v1, el visor avisa y ofrece **Añadir columnas**;
mientras tanto los comentarios simples siguen funcionando.

Autor y fecha salen de los campos estándar *Creado por* / *Creado*.

## Pendiente

- Menciones y avisos por correo/Teams.
- Resaltado de texto seleccionado (hoy son áreas rectangulares).
- Crear comentarios sin conexión y sincronizarlos después (hoy sin conexión es solo lectura).
- Permisos por documento (hoy cualquiera con acceso a la lista ve todos los comentarios).
