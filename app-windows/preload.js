// Puente mínimo entre la plataforma web y la app de escritorio (ver main.js).
// Sólo se expone en las páginas de https://documentos.abscontrol.cl; lo usa
// /compartido/app-nativa.js para leer un PDF abierto con "Abrir con" → Absolute.
const { contextBridge, ipcRenderer } = require("electron");

const arg = process.argv.find((a) => a.startsWith("--absolute-origen="));
const ORIGEN = arg ? arg.slice("--absolute-origen=".length) : "https://documentos.abscontrol.cl";

if (location.origin === ORIGEN) {
  contextBridge.exposeInMainWorld("AbsoluteEscritorio", {
    plataforma: "windows",
    recortar: () => ipcRenderer.invoke("recortar"), // PNG de la zona marcada en cualquier pantalla, o null
    leerCompartido: (id) => ipcRenderer.invoke("leer-compartido", String(id)),
  });
}
