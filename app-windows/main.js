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
//  - Recorte de pantalla (Gestión documental): recorte.html se pone sobre cada pantalla para marcar la zona.
//  - Descargas: las maneja Electron con el cuadro "Guardar como" de Windows.
const { app, BrowserWindow, ipcMain, shell, Menu, session, desktopCapturer, screen } = require("electron");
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

// Recorte de pantalla: congela todas las pantallas y pone encima de cada una su propia imagen
// (recorte.html), donde se arrastra para marcar la zona; al soltar queda recortada. Devuelve los
// bytes PNG, "ocultar" (repetir con Absolute minimizada) o null si se cancela con Esc.
let recortando = false;
async function capturarPantallas() {
  const pantallas = [];
  // De a una: cada imagen se pide con los píxeles reales de su pantalla.
  for (const [i, d] of screen.getAllDisplays().entries()) {
    const thumbnailSize = { width: Math.round(d.size.width * d.scaleFactor), height: Math.round(d.size.height * d.scaleFactor) };
    const fuentes = await desktopCapturer.getSources({ types: ["screen"], thumbnailSize });
    const f = fuentes.find((x) => x.display_id === String(d.id)) || fuentes[i];
    if (f && !f.thumbnail.isEmpty()) pantallas.push({ d, img: f.thumbnail });
  }
  if (!pantallas.length) throw new Error("no se pudo ver la pantalla");
  return pantallas;
}
function marcarZona(pantallas) {
  return new Promise((listo) => {
    const ventanas = [];
    let fin = false;
    const terminar = (r) => {
      if (fin) return;
      fin = true;
      for (const w of ventanas) if (!w.isDestroyed()) w.destroy();
      listo(r);
    };
    for (const { d, img } of pantallas) {
      const w = new BrowserWindow({
        ...d.bounds, frame: false, show: false, resizable: false, movable: false, minimizable: false, maximizable: false,
        skipTaskbar: true, alwaysOnTop: true, enableLargerThanScreen: true, hasShadow: false, roundedCorners: false, thickFrame: false,
        backgroundColor: "#000", title: "Recorte de pantalla",
        webPreferences: { preload: path.join(__dirname, "recorte-preload.js"), contextIsolation: true, sandbox: true, nodeIntegration: false },
      });
      ventanas.push(w);
      w.setAlwaysOnTop(true, "screen-saver");
      const ipc = w.webContents.ipc;
      ipc.handle("imagen", () => new Uint8Array(img.toJPEG(92))); // sólo para mostrar; el recorte sale de la original
      ipc.on("lista", () => { if (fin) return; w.setBounds(d.bounds); w.show(); if (w === ventanas[0]) w.focus(); });
      ipc.on("cancelar", () => terminar(null));
      ipc.on("ocultar", () => terminar("ocultar"));
      ipc.on("zona", (_e, z) => { // fracciones 0..1 de la pantalla
        const { width: W, height: H } = img.getSize(), x = Math.round(z.x * W), y = Math.round(z.y * H);
        const width = Math.min(W - x, Math.round(z.w * W)), height = Math.min(H - y, Math.round(z.h * H));
        if (width > 0 && height > 0) terminar(new Uint8Array(img.crop({ x, y, width, height }).toPNG()));
      });
      w.on("closed", () => terminar(null));
      w.webContents.on("render-process-gone", () => terminar(null));
      w.loadFile(path.join(__dirname, "recorte.html"));
    }
  });
}
ipcMain.handle("recortar", async (e) => {
  if (!e.senderFrame || e.senderFrame.origin !== ORIGEN) throw new Error("Origen no permitido");
  if (recortando) return null;
  recortando = true;
  const propia = BrowserWindow.fromWebContents(e.sender);
  let oculta = false;
  try {
    for (;;) {
      const r = await marcarZona(await capturarPantallas());
      if (r !== "ocultar") return r;
      propia.minimize(); oculta = true;
      await new Promise((ok) => setTimeout(ok, 450)); // animación de minimizar
    }
  } finally {
    recortando = false;
    if (oculta) propia.restore();
    propia.focus();
  }
});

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
    // Las descargas van a la carpeta Descargas con el cuadro "Guardar como".
    session.defaultSession.on("will-download", (_e, item) => {
      item.setSaveDialogOptions({ defaultPath: path.join(app.getPath("downloads"), item.getFilename()) });
    });
    const pdf = pdfDeArgumentos(process.argv);
    crearVentana(pdf ? urlParaPdf(pdf) : INICIO);
  });

  app.on("window-all-closed", () => app.quit());
}
