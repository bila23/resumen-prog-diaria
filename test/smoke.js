/**
 * Prueba de humo: arranca la app real (main.js), espera a que la ventana
 * cargue, captura la pantalla y cierra. Ejecutar: npx electron test/smoke.js
 */
const { app, BrowserWindow } = require("electron");
const fs = require("fs");
const path = require("path");

require("../main.js");

app.whenReady().then(() => {
  setTimeout(async () => {
    try {
      const win = BrowserWindow.getAllWindows()[0];
      if (!win) throw new Error("No se creó la ventana");
      const image = await win.webContents.capturePage();
      const out = process.env.SMOKE_OUT || path.join(__dirname, "out", "smoke.png");
      fs.mkdirSync(path.dirname(out), { recursive: true });
      fs.writeFileSync(out, image.toPNG());
      console.log("✓ Captura guardada en", out);
      app.exit(0);
    } catch (e) {
      console.error("✗ Smoke falló:", e.message);
      app.exit(1);
    }
  }, 2500);
});
