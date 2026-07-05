/**
 * Proceso principal de Electron.
 *
 * La generación completa (Oracle UT → cálculos → Excel/PPT) corre aquí,
 * en el proceso main; la interfaz solo envía parámetros y recibe progreso.
 */
const { app, BrowserWindow, ipcMain, dialog, shell } = require("electron");
const path = require("path");
const fs = require("fs");

const { getResumen } = require("./src/core/resumenService");
const { generarXLS } = require("./src/core/generarXLS");
const { generarPPT } = require("./src/core/generarPPT");
const oracle = require("./src/core/oracle");
const recursos = require("./src/core/recursos");

let win = null;

function createWindow() {
  win = new BrowserWindow({
    width: 1060,
    height: 720,
    minWidth: 920,
    minHeight: 640,
    title: "Resumen Programación Diaria",
    backgroundColor: "#0A2240",
    show: false,
    webPreferences: {
      preload: path.join(__dirname, "preload.js"),
      contextIsolation: true,
      nodeIntegration: false,
    },
  });
  win.removeMenu?.();
  win.loadFile(path.join(__dirname, "src/ui/index.html"));
  win.once("ready-to-show", () => win.show());
}

app.whenReady().then(() => {
  createWindow();
  app.on("activate", () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on("window-all-closed", () => {
  if (process.platform !== "darwin") app.quit();
});

// ─── Configuración persistente (sin credenciales de la UT) ───────────────────

function settingsPath() {
  return path.join(app.getPath("userData"), "settings.json");
}

function loadSettings() {
  try {
    return JSON.parse(fs.readFileSync(settingsPath(), "utf8"));
  } catch {
    return {};
  }
}

function saveSettings(patch) {
  const s = { ...loadSettings(), ...patch };
  delete s.password; // nunca persistir la contraseña de la UT
  fs.writeFileSync(settingsPath(), JSON.stringify(s, null, 1));
  return s;
}

// ─── IPC ──────────────────────────────────────────────────────────────────────

ipcMain.handle("settings:get", () => {
  const s = loadSettings();
  return {
    usuario: s.usuario || "",
    carpeta: s.carpeta || app.getPath("downloads"),
    connectString: s.connectString || oracle.CONNECT_STRING_DEFAULT,
    mongoUrl: s.mongoUrl || "",
  };
});

ipcMain.handle("settings:save", (_e, patch) => saveSettings(patch));

ipcMain.handle("carpeta:elegir", async () => {
  const r = await dialog.showOpenDialog(win, {
    title: "Elegir carpeta de destino",
    properties: ["openDirectory", "createDirectory"],
  });
  return r.canceled ? null : r.filePaths[0];
});

ipcMain.handle("archivo:abrir", (_e, p) => shell.openPath(p));
ipcMain.handle("archivo:mostrar", (_e, p) => shell.showItemInFolder(p));

ipcMain.handle("ut:probar", async (_e, { usuario, password, connectString }) => {
  try {
    await oracle.probarConexion({ user: usuario, password, connectString });
    return { ok: true };
  } catch (err) {
    return { ok: false, error: oracle.mensajeAmigable(err) };
  }
});

ipcMain.handle("catalogo:info", () => {
  const c = recursos.cargarCatalogo(app.getPath("userData"));
  return { count: c.count, origen: c.origen, actualizado: c.actualizado };
});

ipcMain.handle("catalogo:actualizar", async (_e, { mongoUrl }) => {
  try {
    const count = await recursos.actualizarDesdeMongo(mongoUrl, app.getPath("userData"));
    return { ok: true, count };
  } catch (err) {
    return { ok: false, error: String(err.message || err) };
  }
});

ipcMain.handle("catalogo:importar", async () => {
  const r = await dialog.showOpenDialog(win, {
    title: "Importar catálogo de recursos (.json)",
    filters: [{ name: "JSON", extensions: ["json"] }],
    properties: ["openFile"],
  });
  if (r.canceled) return { ok: false, cancelado: true };
  try {
    const count = recursos.importarArchivo(r.filePaths[0], app.getPath("userData"));
    return { ok: true, count };
  } catch (err) {
    return { ok: false, error: String(err.message || err) };
  }
});

// ─── Generación ───────────────────────────────────────────────────────────────

function progreso(etapa, detalle = "") {
  if (win && !win.isDestroyed()) win.webContents.send("progreso", { etapa, detalle });
}

ipcMain.handle("resumen:generar", async (_e, params) => {
  const { fecha, usuario, password, carpeta, genXls, genPpt } = params;
  const cred = {
    user: usuario,
    password,
    connectString: params.connectString || undefined,
  };

  try {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(fecha)) throw new Error("Fecha inválida.");
    if (!fs.existsSync(carpeta)) throw new Error("La carpeta de destino no existe.");

    const catalogo = recursos.cargarCatalogo(app.getPath("userData"));

    progreso("conexion");
    const data = await getResumen(fecha, cred, catalogo.map, (etapa) => progreso(etapa));
    if (!data) {
      return {
        ok: false,
        sinDatos: true,
        error:
          `La UT aún no tiene la programación diaria (núm. 2) para el ${fecha}. ` +
          "Normalmente está disponible en horas de la tarde del día anterior.",
      };
    }

    const archivos = [];

    if (genXls) {
      progreso("xlsx");
      const xlsBuffer = await generarXLS(fecha, data);
      const pXls = rutaDisponible(path.join(carpeta, `Resumen_ProgDiaria_${fecha}.xlsx`));
      fs.writeFileSync(pXls, xlsBuffer);
      archivos.push({ tipo: "excel", path: pXls, nombre: path.basename(pXls) });
    }

    if (genPpt) {
      progreso("pptx");
      const pptBuffer = await generarPPT(fecha, data);
      const pPpt = rutaDisponible(path.join(carpeta, `Resumen_ProgDiaria_${fecha}.pptx`));
      fs.writeFileSync(pPpt, pptBuffer);
      archivos.push({ tipo: "powerpoint", path: pPpt, nombre: path.basename(pPpt) });
    }

    progreso("listo");

    const avisos = [];
    if (catalogo.count === 0) {
      avisos.push(
        "No hay catálogo de recursos cargado: parte de la generación puede salir " +
          "como 'Sin clasificar'. Actualícelo o impórtelo desde Opciones avanzadas."
      );
    }
    if (!data.clima || data.clima.length === 0) {
      avisos.push("No se obtuvo el clima del MARN: el PPT se generó sin la lámina de clima.");
    }

    return { ok: true, archivos, avisos };
  } catch (err) {
    return { ok: false, error: oracle.mensajeAmigable(err) };
  }
});

/** Si el archivo ya existe, agrega sufijo (2), (3)… para no sobrescribir */
function rutaDisponible(p) {
  if (!fs.existsSync(p)) return p;
  const ext = path.extname(p);
  const base = p.slice(0, -ext.length);
  for (let i = 2; i < 100; i++) {
    const candidato = `${base} (${i})${ext}`;
    if (!fs.existsSync(candidato)) return candidato;
  }
  return p;
}
