// Puente de recorte.html (ver "recortar" en main.js).
const { contextBridge, ipcRenderer } = require("electron");
contextBridge.exposeInMainWorld("recorte", {
  imagen: () => ipcRenderer.invoke("imagen"),
  lista: () => ipcRenderer.send("lista"),
  zona: (z) => ipcRenderer.send("zona", { x: +z.x, y: +z.y, w: +z.w, h: +z.h }),
  ocultar: () => ipcRenderer.send("ocultar"),
  cancelar: () => ipcRenderer.send("cancelar"),
});
