// Puente de elegir-pantalla.html (recorte de pantalla): pide la lista y devuelve la elegida (ver main.js).
const { contextBridge, ipcRenderer } = require("electron");
contextBridge.exposeInMainWorld("fuentes", {
  lista: () => ipcRenderer.invoke("fuentes"),
  elegir: (id) => ipcRenderer.invoke("elegir", String(id)),
});
