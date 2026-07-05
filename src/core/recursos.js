/**
 * Catálogo de recursos (clasificación equipo → tipo de recurso / empresa).
 *
 * En el servidor esta información vive en MongoDB (colección `recurso`).
 * Como esta app debe funcionar aunque el servidor esté caído, se usa un
 * snapshot local en este orden de prioridad:
 *
 *   1. `recursos.json` en la carpeta de datos del usuario (actualizado
 *      desde MongoDB con el botón de la app, o importado manualmente).
 *   2. `recursos.json` incluido dentro de la aplicación (generado al
 *      momento de empaquetar con `npm run export-catalogo`).
 *
 * El catálogo cambia muy poco (es la lista de plantas del mercado), por lo
 * que un snapshot es suficiente para el uso normal.
 */
const fs = require("fs");
const path = require("path");

const BUNDLED_PATH = path.join(__dirname, "../../assets/data/recursos.json");

function leerArchivo(file) {
  const raw = JSON.parse(fs.readFileSync(file, "utf8"));
  const lista = Array.isArray(raw) ? raw : raw.recursos || [];
  return { lista, actualizado: Array.isArray(raw) ? null : raw.actualizado || null };
}

function rutaUsuario(userDataPath) {
  return path.join(userDataPath, "recursos.json");
}

/**
 * Carga el snapshot y devuelve el mapa { equipo(minúsculas) → doc } que
 * espera la lógica del resumen, junto con metadatos para mostrar en la UI.
 */
function cargarCatalogo(userDataPath) {
  const candidatos = [
    { file: rutaUsuario(userDataPath), origen: "actualizado por el usuario" },
    { file: BUNDLED_PATH, origen: "incluido en la aplicación" },
  ];
  for (const c of candidatos) {
    try {
      if (!fs.existsSync(c.file)) continue;
      const { lista, actualizado } = leerArchivo(c.file);
      if (!lista.length) continue;
      const map = {};
      for (const r of lista) {
        if (r.equipo) map[String(r.equipo).toLowerCase()] = r;
      }
      return { map, count: lista.length, origen: c.origen, actualizado };
    } catch {
      /* archivo corrupto → probar siguiente */
    }
  }
  return { map: {}, count: 0, origen: "sin catálogo", actualizado: null };
}

/**
 * Descarga el catálogo desde MongoDB (cuando el servidor está disponible)
 * y lo guarda como snapshot del usuario.
 */
async function actualizarDesdeMongo(mongoUrl, userDataPath) {
  const { MongoClient } = require("mongodb");
  const client = new MongoClient(mongoUrl, { serverSelectionTimeoutMS: 8000 });
  try {
    await client.connect();
    const docs = await client.db().collection("recurso").find({}).toArray();
    if (!docs.length) throw new Error("La colección 'recurso' está vacía.");
    const lista = docs.map((d) => ({
      codpm: d.codpm,
      operador: d.operador,
      subestacion: d.subestacion,
      equipo: d.equipo,
      recurso: d.recurso,
    }));
    guardarSnapshot(lista, userDataPath);
    return lista.length;
  } finally {
    await client.close();
  }
}

/** Importa un catálogo desde un archivo .json elegido por el usuario */
function importarArchivo(file, userDataPath) {
  const { lista } = leerArchivo(file);
  if (!lista.length || !lista.some((r) => r.equipo)) {
    throw new Error("El archivo no tiene el formato esperado (lista de recursos con campo 'equipo').");
  }
  guardarSnapshot(lista, userDataPath);
  return lista.length;
}

function guardarSnapshot(lista, userDataPath) {
  fs.writeFileSync(
    rutaUsuario(userDataPath),
    JSON.stringify({ actualizado: new Date().toISOString(), recursos: lista }, null, 1)
  );
}

module.exports = { cargarCatalogo, actualizarDesdeMongo, importarArchivo };
