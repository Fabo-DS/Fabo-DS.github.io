// App de escritorio "Absolute" para Windows (Electron).
//
// Igual que la app Android/iOS (/app-nativa/), NO lleva el sitio dentro: abre
// https://documentos.abscontrol.cl/plataforma/ en una ventana propia, sin barra de navegador.
// Todo lo publicado en GitHub Pages llega solo a la app; sólo hay que reinstalarla si cambia
// esta carpeta.
//
//  - Login Microsoft 365: el mismo MSAL de la web (redirect) dentro de la ventana.
//  - Sin conexión: el service worker del sitio funciona igual que en Edge/Chrome.
//  - PDF: el instalador registra la app para .pdf ("Abrir con" → Absolute). El archivo se
//    abre en el visor con /visor-pdf/?compartido=ID y la página lo pide por preload.js.
//  - Recorte de pantalla (Gestión documental): elegir-pantalla.html muestra las pantallas y ventanas.
//  - Descargas: las maneja Electron con el cuadro "Guardar como" de Windows.
const { app, BrowserWindow, ipcMain, shell, Menu, session, desktopCapturer } = require("electron");
const path = require("path");
const fs = require("fs");
const crypto = require("crypto");

// ABSOLUTE_ORIGEN sólo para probar contra una copia local del sitio (p. ej. http://localhost:8080).
const ORIGEN = (process.env.ABSOLUTE_ORIGEN || "https://documentos.abscontrol.cl").replace(/\/$/, "");
const HOST = new URL(ORIGEN).host;
const INICIO = ORIGEN + "/plataforma/";
// Páginas que se abren dentro de la app (el resto va al navegador predeterminado).
const HOSTS_APP = new Set([
  HOST,
  "login.microsoftonline.com",
  "login.microsoft.com",
  "login.live.com",
  "account.live.com",
  "mysignins.microsoft.com",
  "account.activedirectory.windowsazure.com",
  "aka.ms",
]);
const MAX_PDF = 300 * 1024 * 1024;

app.setAppUserModelId("cl.abscontrol.documentos");

// PDF recibidos ("Abrir con"): id → { nombre, ruta }.
const compartidos = new Map();
let ventana = null;

const hostDe = (url) => { try { return new URL(url).host; } catch { return ""; } };
const dentroDeLaApp = (url) => url.startsWith("file:") || HOSTS_APP.has(hostDe(url));

function pdfDeArgumentos(argv) {
  // El primer argumento es el ejecutable; Windows pasa la ruta del archivo al final.
  return argv.slice(1).find((a) => /\.pdf$/i.test(a) && !a.startsWith("--") && fs.existsSync(a)) || null;
}

function urlParaPdf(ruta) {
  const id = crypto.randomUUID();
  compartidos.set(id, { nombre: path.basename(ruta), ruta });
  return `${ORIGEN}/visor-pdf/?compartido=${id}`;
}

function crearVentana(urlInicial) {
  ventana = new BrowserWindow({
    width: 1280,
    height: 820,
    minWidth: 400,
    minHeight: 500,
    show: false,
    backgroundColor: "#f5f7fa",
    icon: path.join(__dirname, "build", "icon.png"),
    title: "Absolute",
    autoHideMenuBar: true,
    webPreferences: {
      preload: path.join(__dirname, "preload.js"),
      contextIsolation: true,
      sandbox: true,
      nodeIntegration: false,
      spellcheck: true,
      additionalArguments: ["--absolute-origen=" + ORIGEN],
    },
  });
  ventana.once("ready-to-show", () => { ventana.maximize(); ventana.show(); });
  ventana.webContents.setUserAgent(ventana.webContents.getUserAgent() + " AbsoluteEscritorio/" + app.getVersion());

  // Navegación: la plataforma y el login de Microsoft quedan en la app; lo demás (SharePoint,
  // Office, enlaces externos) se abre en el navegador predeterminado.
  ventana.webContents.on("will-navigate", (e, url) => {
    if (!dentroDeLaApp(url)) { e.preventDefault(); shell.openExternal(url); }
  });
  ventana.webContents.setWindowOpenHandler(({ url }) => {
    if (hostDe(url) === HOST) {
      return { action: "allow", overrideBrowserWindowOptions: { autoHideMenuBar: true, icon: path.join(__dirname, "build", "icon.png") } };
    }
    if (/^https?:/.test(url)) shell.openExternal(url);
    return { action: "deny" };
  });

  // Sin señal y sin nada guardado (primer arranque): página local con botón Reintentar.
  ventana.webContents.on("did-fail-load", (_e, codigo, _desc, url, principal) => {
    if (principal && codigo !== -3 /* ERR_ABORTED */ && hostDe(url) === HOST) {
      ventana.loadFile(path.join(__dirname, "sin-conexion.html"));
    }
  });

  // Atajos (no hay menú): recargar, zoom, atrás/adelante, pantalla completa, herramientas.
  ventana.webContents.on("before-input-event", (e, i) => {
    if (i.type !== "keyDown") return;
    const wc = ventana.webContents, ctrl = i.control || i.meta, k = i.key;
    let hecho = true;
    if (k === "F5" || (ctrl && k.toLowerCase() === "r")) wc.reload();
    else if (i.alt && k === "ArrowLeft") wc.navigationHistory.canGoBack() && wc.navigationHistory.goBack();
    else if (i.alt && k === "ArrowRight") wc.navigationHistory.canGoForward() && wc.navigationHistory.goForward();
    else if (k === "F11") ventana.setFullScreen(!ventana.isFullScreen());
    else if (ctrl && (k === "+" || k === "=")) wc.setZoomLevel(wc.getZoomLevel() + 0.5);
    else if (ctrl && k === "-") wc.setZoomLevel(wc.getZoomLevel() - 0.5);
    else if (ctrl && k === "0") wc.setZoomLevel(0);
    else if (k === "F12" || (ctrl && i.shift && k.toLowerCase() === "i")) wc.toggleDevTools();
    else hecho = false;
    if (hecho) e.preventDefault();
  });
  // Botones laterales del mouse (atrás / adelante).
  ventana.on("app-command", (_e, cmd) => {
    const h = ventana.webContents.navigationHistory;
    if (cmd === "browser-backward" && h.canGoBack()) h.goBack();
    if (cmd === "browser-forward" && h.canGoForward()) h.goForward();
  });

  ventana.loadURL(urlInicial);
}

// El visor pide el PDF recibido (sólo desde páginas de la plataforma).
ipcMain.handle("leer-compartido", async (e, id) => {
  if (!e.senderFrame || e.senderFrame.origin !== ORIGEN) throw new Error("Origen no permitido");
  const c = compartidos.get(String(id));
  if (!c) throw new Error("El archivo ya no está disponible. Vuelve a abrirlo.");
  const st = await fs.promises.stat(c.ruta);
  if (st.size > MAX_PDF) throw new Error("El archivo es demasiado grande.");
  const datos = await fs.promises.readFile(c.ruta);
  return { nombre: c.nombre, datos: new Uint8Array(datos) };
});

// Recorte de pantalla: Electron no trae el cuadro "Elige qué compartir" de Chrome, así que se muestra
// uno propio con miniaturas. Devuelve la fuente elegida o null si se cierra.
async function elegirPantalla(padre) {
  // Por separado: si falla una (pantallas o ventanas), igual se ofrecen las otras.
  const lista = [];
  for (const tipo of ["screen", "window"]) {
    try { lista.push(...await desktopCapturer.getSources({ types: [tipo], thumbnailSize: { width: 400, height: 250 } })); }
    catch (e) { console.error("Captura de pantalla:", tipo, e); }
  }
  return new Promise((listo) => {
    const w = new BrowserWindow({
      parent: padre || undefined, modal: !!padre, width: 900, height: 620, minWidth: 480, minHeight: 360,
      minimizable: false, maximizable: false, show: false, autoHideMenuBar: true, title: "Recorte de pantalla",
      icon: path.join(__dirname, "build", "icon.png"),
      webPreferences: { preload: path.join(__dirname, "elegir-preload.js"), contextIsolation: true, sandbox: true, nodeIntegration: false },
    });
    let elegida = null;
    let pantallas = 0;
    const total = lista.filter((f) => f.id.startsWith("screen:")).length;
    w.webContents.ipc.handle("fuentes", () => lista.map((f) => {
      const pantalla = f.id.startsWith("screen:");
      return { id: f.id, pantalla, nombre: pantalla ? (total > 1 ? `Pantalla ${++pantallas}` : "Pantalla completa") : f.name, miniatura: f.thumbnail.isEmpty() ? "" : f.thumbnail.toDataURL() };
    }));
    w.webContents.ipc.handle("elegir", (_e, id) => { elegida = lista.find((f) => f.id === id) || null; w.close(); });
    w.once("ready-to-show", () => w.show());
    w.once("closed", () => listo(elegida));
    w.loadFile(path.join(__dirname, "elegir-pantalla.html"));
  });
}

async function atenderCaptura(pedido, responder) {
  let fuente = null;
  try {
    // Sólo imagen y sólo para la plataforma. (Capturar el audio del equipo no está en esta app.)
    if (new URL(pedido.securityOrigin).origin === ORIGEN && pedido.videoRequested && !pedido.audioRequested) fuente = await elegirPantalla(ventana);
  } catch (e) { console.error("Captura de pantalla:", e); }
  // Sin fuente, Electron rechaza el pedido (y avisa con una excepción aquí): la página lo toma como cancelado.
  try { responder(fuente ? { video: fuente } : null); } catch { /* cancelado */ }
}

// Una sola ventana: abrir otro PDF con la app lo manda a la ventana abierta.
if (!app.requestSingleInstanceLock()) {
  app.quit();
} else {
  app.on("second-instance", (_e, argv) => {
    if (!ventana) return;
    if (ventana.isMinimized()) ventana.restore();
    ventana.focus();
    const pdf = pdfDeArgumentos(argv);
    if (pdf) ventana.loadURL(urlParaPdf(pdf));
  });

  app.whenReady().then(() => {
    Menu.setApplicationMenu(null);
    session.defaultSession.setDisplayMediaRequestHandler(atenderCaptura);
    // Las descargas van a la carpeta Descargas con el cuadro "Guardar como".
    session.defaultSession.on("will-download", (_e, item) => {
      item.setSaveDialogOptions({ defaultPath: path.join(app.getPath("downloads"), item.getFilename()) });
    });
    const pdf = pdfDeArgumentos(process.argv);
    crearVentana(pdf ? urlParaPdf(pdf) : INICIO);
  });

  app.on("window-all-closed", () => app.quit());
}
