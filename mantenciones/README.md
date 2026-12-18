# Mantenciones (`/mantenciones/`)

Bitácora técnica e informes mensuales de los servicios de mantención de sistemas de control (PLC, HMI, comunicaciones),
para que **los clientes** los consulten en línea (pedido de Ignacio, 2026-12-15). Los clientes sólo consultan; el equipo
de Absolute registra los meses, sube los PDF e importa la bitácora en Excel.

- **Qué ve el cliente**: un buscador sobre la bitácora (palabras clave, trabajos, áreas, N° de informe o el mes; sin
  distinguir tildes y por comienzo de palabra: `ua` encuentra *OPC UA* y no *guardar*), filtros por año y área, la
  línea de tiempo mes a mes con los trabajos realizados y el botón **Ver informe** (el PDF se abre en la página; en el
  celular se descarga). Pestaña *Historial*: totales (meses, trabajos, informes, áreas), una línea de tiempo con un
  cuadro por mes (más oscuro = más trabajos, punto = informe publicado; al tocarlo lleva a ese mes en la bitácora) y
  los trabajos por área (al tocar un área, la línea de tiempo muestra sólo esa). Pestaña *Informes* con todos los PDF.
- **Quién edita**: ingenieros, jefes de proyecto y administradores registrados en Gestión de usuarios registran meses,
  suben informes e importan la bitácora. Jefes y administradores eliminan. Sólo un administrador crea las listas.
  Quien no está registrado (el cliente invitado) o es Visita, sólo consulta.
- **Dónde** (regla de `CLAUDE.md`): en sitios de SharePoint **propios** (`/config/mantenciones.js`), nunca en Tovaku ni
  en Administración, porque entran invitados de fuera. Aquí no van montos. Por cada sitio:
  - `ContratosMantencion`: código, cliente, servicio, planta.
  - `BitacoraMantencion`: un registro por contrato y mes (`Periodo` = `AAAA-MM`): N° de informe, palabras clave, trabajos
    por área, enlaces y el PDF (en `Datos`, JSON).
  - Biblioteca del sitio: `Informes de mantención/<contrato>/<N° de informe>.pdf`.
  Las listas se crean con el botón **Crear las listas** (un administrador), una vez creado el sitio en SharePoint.

## Acceso de los clientes

Lo que cada uno ve lo decide SharePoint: la app sólo lee los sitios a los que la persona tiene acceso.

1. Invitar al cliente como **invitado** del Microsoft 365 de Absolute, con su correo de empresa.
2. Darle **Lectura** (grupo *Visitantes*) sólo en el sitio de su contrato.
3. Enviarle `https://documentos.abscontrol.cl/plataforma/`. Entra con su correo; el portal le muestra **sólo**
   Mantenciones (las apps con `clientes: true` en `app/src/aplicaciones.js`) porque no está en Gestión de usuarios.

El cliente **no** se registra en Gestión de usuarios: así no necesita leer la lista de usuarios del sitio de
administración. Para que un cliente no vea los contratos de otro, cada cliente va en su propio sitio: se crea el sitio y
se agrega a `sitios` en `/config/mantenciones.js` (el equipo de Absolute ve todos los que puede leer).

**Elegir cliente.** Si la persona puede leer más de un sitio (con sus dos listas creadas), al entrar se abre una
ventana para elegir el cliente; después la app muestra sólo los contratos, meses e informes de ese sitio, y
«Cambiar cliente» (junto al título) vuelve a abrirla. La elección se recuerda en la pestaña (`sessionStorage`) y se
puede fijar con `?sitio=/sites/...`. Con un solo sitio se entra directo. Un contrato nuevo se guarda en el sitio
elegido. Un sitio que no existe, sin permisos o sin las listas no aparece en la ventana.

## Carga

- **Importar bitácora**: lee la planilla (.xlsx) en el navegador. Usa las hojas con la fila de títulos *Fecha*,
  *Palabras claves*, *Número de Informe* y los pares *Área / Descripción* (el último par = *Trabajos realizados*; la
  pre planificación no se importa). Toma el contrato, cliente, servicio y planta del encabezado y ofrece crear el
  contrato. Un mes que ya existe se actualiza (conserva su PDF). Los enlaces relativos de la planilla no se importan.
- **Subir informes**: se eligen varios PDF; cada uno va al mes que tiene su N° de informe (leído del nombre del archivo,
  ej. `042401_INFMAN_021 REV.1.pdf`). Si ningún mes lo tiene, se elige el mes y se crea.
- **Registrar mes**: propone el mes y el N° de informe siguientes.
- **Temas del informe**: al elegir o subir un PDF se leen los títulos de su índice («Contenido»: los subtítulos de
  *Actividades realizadas*, sin introducción ni conclusiones) con PDF.js (`indice.js`). Aparecen en el mes, entran en
  la búsqueda y se pueden corregir en el mes. Si el PDF no tiene índice, se escriben a mano.
- **Palabras clave sugeridas** (`sugerencias.js`): al subir un PDF se analiza su texto en el navegador (sin enviarlo a
  ningún servicio) y se sugieren palabras clave: vocabulario técnico conocido (PLC, HMI, SCADA, redes, software), tags
  de planta (740-HV-007, CV-01) y términos propios que se repiten. Sin los encabezados repetidos en cada página ni las
  que el mes ya tiene. En *Subir informes* se marcan las 5 primeras (se pueden quitar o agregar); en el mes hay chips
  para agregar y el botón *Sugerir palabras clave desde el informe* para un PDF ya subido. El vocabulario se amplía en
  `VOCABULARIO`.

Demo: `?demo=1` (administrador), `&como=ana` (ingeniera), `&como=cliente` (invitado, sólo consulta).
Pruebas: `node --test mantenciones/tests/*.mjs`.

## Crear informe (informe.html)

Arma el informe mensual con fotos y lo emite como PDF en el mes de la bitácora. Sólo para el equipo de Absolute
(los mismos permisos que para registrar meses). Botón **Crear informe** en la cabecera de Mantenciones.

**Formato.** Las actividades nuevas usan la letra, el tamaño y el color de las actividades del Word que se subió como
plantilla: para la frase del área, el título del trabajo, el texto y el pie de foto se copia el formato más usado
en la plantilla (de su estilo y también el puesto a mano), sin contar el texto de las tablas.

1. **Plantilla:** una vez por contrato se sube el Word (.docx) de un informe ya emitido (el más completo). Se
   conservan su portada, logos, encabezado, pie, introducción y "FIN DOCUMENTO"; lo que está bajo
   "Actividades realizadas" (Título 1) se reemplaza. Queda en `<carpeta>/<contrato>/Plantilla/` y en el contrato.
   El Word real no va en el repositorio (trae logos y nombres del cliente); la demostración usa
   `plantilla-demo.js`, con datos inventados.
2. **Por áreas:** primero las áreas del mes (con el nombre que irá en el informe) y dentro de cada una los títulos
   de los trabajos realizados (obligatorios; van al índice). Cada trabajo puede llevar un detalle breve y fotos con
   su pie ("Ilustración N", campo SEQ como lo pone Word), 1 o 2 por fila. Se pueden traer los trabajos del mes desde
   la bitácora. Las fotos se achican a 1600 px (JPEG) antes de subirlas. En el Word los trabajos quedan agrupados
   por área ("Se detallan actividades realizadas en área …") y la lista de áreas de la introducción ("Se contemplan
   las siguientes áreas:") se reemplaza por las del mes.
3. **Guardar borrador:** `Borradores/<AAAA-MM>.json` y las fotos en `Borradores/<AAAA-MM>/`.
4. **Generar Word** (`informe-word.js`): cambia N° de informe, documento anterior (N° − 1), período
   ("ABRIL 2026" → "MAYO 2026", también en la introducción), fecha e iniciales de las filas "Revisión" (portada y
   pie), escribe las actividades y rehace el índice y la tabla de ilustraciones (marcados para que Word ponga los
   números de página al abrirlo). Quita las imágenes de la base que ya no se usan. Se descarga y queda en
   `<contrato>/<N°>.docx`.
5. **Emitir PDF:** Microsoft 365 convierte el Word guardado (`/content?format=pdf`), se sube `<N°>.pdf` y el mes de
   la bitácora queda con el PDF, los títulos como temas, las palabras clave sugeridas y (si no tenía) los trabajos.
   Si alguien ajustó el Word en SharePoint antes, se convierte esa versión.

### Vista previa y revisiones

- **Vista previa:** arma el Word en memoria, lo sube como `Borradores/<AAAA-MM>/vista-previa.docx` y lo muestra como
  PDF convertido por Microsoft 365 (igual que al emitir). En la demostración, o si la conversión falla, se dibuja el
  Word en la página con `docx-preview` (aproximado: la portada con cuadros de texto se ve desordenada).
- **Nueva revisión:** un informe emitido se edita creando la revisión siguiente (REV.1 → REV.2, A → B). Se pide el
  motivo (va en "Observaciones"). El Word nuevo cambia "REV.x" junto al N° (el documento anterior conserva la suya),
  la tabla de revisiones de la portada lleva una fila por revisión (la vigente arriba; las de letra, como la
  revisión interna A, al final) y el pie muestra la vigente. Al emitir, el PDF `<N°> REV.2.pdf` reemplaza el enlace
  del mes; los PDF anteriores quedan en SharePoint.
