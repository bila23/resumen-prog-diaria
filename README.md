# Resumen Programación Diaria — App de escritorio

Aplicación de escritorio (Windows y macOS) que genera el **Excel** y el **PowerPoint**
del Resumen Ejecutivo de Programación Diaria, con la **misma lógica del job** del
servidor (habana → `services/util/progDiariaResumenService.js`). Sirve como respaldo
cuando el servidor está caído y el correo diario no se envió.

## Qué pide al usuario

- **Día a generar** (por defecto: mañana, igual que el job).
- **Usuario y contraseña de la UT** (Oracle) — no van fijos en el código y **no se guardan**.
- Carpeta de destino (se recuerda entre sesiones).

## Cómo funciona sin el servidor

| Dato | En el servidor | En esta app |
|---|---|---|
| Despacho, CMO, niveles, caudales, mantenimientos | Oracle UT | Oracle UT directo (driver *thin*, sin instalar cliente) |
| Catálogo de recursos (clasificación de equipos) | MongoDB | Snapshot local (ver abajo) |
| Clima en centrales | MongoDB (descargado del MARN) | API pública del MARN directo |
| Envío de correo | nodemailer | No aplica — guarda los archivos localmente |

### Catálogo de recursos

La clasificación equipo → tipo de recurso/empresa vive en MongoDB (colección `recurso`).
La app usa un snapshot local, en este orden:

1. El actualizado por el usuario (botón **Opciones avanzadas → Actualizar desde MongoDB**
   o **Importar .json**).
2. El incluido dentro de la app al empaquetar.

**Antes de empaquetar**, generar el snapshot desde la red de la oficina:

```bash
MONGO_URL="mongodb://<usuario>:<clave>@192.168.1.59:27017/COMERC?authSource=admin" npm run export-catalogo
```

Si se empaqueta sin catálogo, la app funciona igual pero los equipos no hidroeléctricos
pueden salir como «Sin clasificar» (la app lo advierte).

## Desarrollo

```bash
npm install
npm start                # abre la app
npm run test:generadores # genera Excel+PPT con datos ficticios en test/out/
```

## Empaquetar para distribuir

```bash
npm run dist:win   # → dist/ResumenProgDiaria-1.0.0.exe   (portable, doble clic, sin instalar)
npm run dist:mac   # → dist/*.dmg y *.zip                 (universal: Intel + Apple Silicon)
```

- **Windows:** entregar el `.exe` portable. El usuario le da doble clic y ya —
  no requiere instalación ni permisos de administrador.
- **macOS:** entregar el `.dmg` (arrastrar a Aplicaciones) o el `.zip`. Como la app
  no está firmada con certificado de Apple, la **primera vez** el usuario debe abrirla
  con clic derecho → **Abrir** (o ejecutar `xattr -cr "/Applications/Resumen Programación Diaria.app"`).
  Solo se hace una vez.

No se necesita instalar Oracle Client, Node.js ni nada más en las máquinas de los
usuarios: el driver de Oracle va en modo *thin* (JavaScript puro) dentro de la app.

**Requisitos para empaquetar en macOS:** Xcode Command Line Tools
(`xcode-select --install`). El build de Windows se genera desde esta misma Mac.

> ⚠️ **No cambiar `productName` a un nombre con tildes.** Un ejecutable de macOS
> con caracteres acentuados (NFD) hace que Electron crashee al arrancar (SIGTRAP).
> Por eso `productName` es `Resumen Programacion Diaria` (ASCII) y el nombre
> visible con tilde se define aparte en `mac.extendInfo.CFBundleDisplayName`.

## Estructura

```
main.js                     Proceso principal Electron (orquesta la generación, IPC)
preload.js                  Puente seguro UI ↔ main
src/core/oracle.js          Conexión UT (credenciales por parámetro, nunca persistidas)
src/core/resumenService.js  Lógica del resumen — réplica exacta del servidor
src/core/generarXLS.js      Excel desde template GPO-RSGC004 (copia del servidor)
src/core/generarPPT.js      PowerPoint con pptxgenjs (copia del servidor)
src/core/recursos.js        Snapshot del catálogo de recursos
src/core/clima.js           Clima MARN/SNET vía API pública
src/ui/                     Interfaz (HTML/CSS/JS)
assets/                     Template Excel + imágenes PPT + snapshot del catálogo
scripts/exportCatalogo.js   Exporta la colección `recurso` al snapshot
```

## Mantener sincronizado con el servidor

Si en habana cambian `progDiariaResumenService.js`, `progDiariaResumenXLS.js` o
`progDiariaResumenPPT.js`, copiar los cambios a `src/core/` (los generadores son
copias literales; el servicio solo cambia en cómo recibe credenciales, catálogo y clima).
