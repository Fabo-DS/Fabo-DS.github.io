# App de escritorio Absolute (Windows)

App hecha con [Electron](https://www.electronjs.org) que abre la plataforma en su propia ventana,
sin barra de navegador. Igual que la app Android/iOS (`/app-nativa/`), **no lleva el sitio dentro**:
carga `https://documentos.abscontrol.cl/plataforma/`, así que lo publicado en `main` llega solo.
Sólo hay que reinstalarla si cambia esta carpeta.

Los usuarios la bajan en **https://documentos.abscontrol.cl/descargar-app/** (en un PC la página
muestra Windows; en el celular, Android). El instalador sale de la release **app-windows** del repo
(`/releases/download/app-windows/Absolute-Setup.exe`), que el workflow **App Windows** actualiza en
cada cambio de esta carpeta en `main` (o con Actions → App Windows → Run workflow).

## Qué hace

- **Login Microsoft 365:** el mismo MSAL de la web (redirect) dentro de la ventana. Las páginas de
  Microsoft quedan en la app; SharePoint, Office y enlaces externos se abren en el navegador. En Entra
  no hay que cambiar nada.
- **Sin conexión:** el service worker del sitio funciona igual que en Edge o Chrome. Si el primer
  arranque no tiene red, muestra `sin-conexion.html`.
- **PDF:** el instalador registra la app para `.pdf` ("Abrir con" → Absolute, y se puede dejar como
  predeterminada). El archivo se abre en el visor (`/visor-pdf/?compartido=ID`), que lo lee por
  `preload.js` (`window.AbsoluteEscritorio`, sólo en páginas de la plataforma) a través de
  `/compartido/app-nativa.js`. Si la app ya está abierta, el PDF se abre en esa misma ventana.
- **Recorte de pantalla:** en Gestión documental, Agregar → Recorte de pantalla. Congela
  todas las pantallas (`recorte.html`) y se marca la zona directo encima; al soltar se guarda. Esc cancela y
  «Ocultar Absolute» repite con la app minimizada.
- **Descargas:** cuadro "Guardar como" de Windows, en Descargas.
- **Atajos:** F5 o Ctrl+R recargar, Alt+← / Alt+→ (y botones laterales del mouse) atrás/adelante,
  Ctrl + / Ctrl − / Ctrl 0 zoom, F11 pantalla completa, F12 herramientas de desarrollo.

## Instalación

Instalador de un clic, por usuario (no pide clave de administrador), con acceso directo en el
escritorio y en Inicio. Como el instalador no tiene **firma de editor**, Windows SmartScreen muestra
"Windows protegió su PC" → **Más información** → **Ejecutar de todas formas**, y Edge puede pedir
**Conservar** la descarga. Para quitar ese aviso hay que firmar con un certificado de firma de código
(Azure Trusted Signing u otro proveedor) y agregarlo al workflow.

## Probar en el computador

Requisitos: Node 22 o más nuevo.

```bash
cd app-windows
npm ci
npm start                       # abre la app contra documentos.abscontrol.cl
npm run dist                    # en Windows: genera dist/Absolute-Setup.exe
```

Para probar contra una copia local del sitio: `ABSOLUTE_ORIGEN=http://localhost:8080 npm start`.
