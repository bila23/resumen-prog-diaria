const { contextBridge, ipcRenderer } = require("electron");

contextBridge.exposeInMainWorld("api", {
  getSettings: () => ipcRenderer.invoke("settings:get"),
  saveSettings: (patch) => ipcRenderer.invoke("settings:save", patch),
  elegirCarpeta: () => ipcRenderer.invoke("carpeta:elegir"),
  abrirArchivo: (p) => ipcRenderer.invoke("archivo:abrir", p),
  mostrarArchivo: (p) => ipcRenderer.invoke("archivo:mostrar", p),
  probarConexion: (cred) => ipcRenderer.invoke("ut:probar", cred),
  catalogoInfo: () => ipcRenderer.invoke("catalogo:info"),
  catalogoActualizar: (args) => ipcRenderer.invoke("catalogo:actualizar", args),
  catalogoImportar: () => ipcRenderer.invoke("catalogo:importar"),
  generar: (params) => ipcRenderer.invoke("resumen:generar", params),
  onProgreso: (cb) => {
    ipcRenderer.removeAllListeners("progreso");
    ipcRenderer.on("progreso", (_e, data) => cb(data));
  },
});
