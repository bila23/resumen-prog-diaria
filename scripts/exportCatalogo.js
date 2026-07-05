/**
 * Exporta la colección `recurso` de MongoDB al snapshot que se incluye
 * dentro de la aplicación (assets/data/recursos.json).
 *
 * Ejecutar ANTES de empaquetar, desde la red de la oficina:
 *
 *   MONGO_URL="mongodb://usuario:clave@192.168.1.59:27017/COMERC?authSource=admin" npm run export-catalogo
 *
 * (En Windows: set MONGO_URL=... && npm run export-catalogo)
 */
const fs = require("fs");
const path = require("path");
const { MongoClient } = require("mongodb");

const MONGO_URL = process.env.MONGO_URL;
if (!MONGO_URL) {
  console.error("Falta la variable de entorno MONGO_URL.");
  process.exit(1);
}

const DESTINO = path.join(__dirname, "../assets/data/recursos.json");

(async () => {
  const client = new MongoClient(MONGO_URL, { serverSelectionTimeoutMS: 10000 });
  await client.connect();
  const docs = await client.db().collection("recurso").find({}).toArray();
  await client.close();

  if (!docs.length) {
    console.error("La colección 'recurso' está vacía — no se sobrescribe el snapshot.");
    process.exit(1);
  }

  const lista = docs.map((d) => ({
    codpm: d.codpm,
    operador: d.operador,
    subestacion: d.subestacion,
    equipo: d.equipo,
    recurso: d.recurso,
  }));

  fs.writeFileSync(
    DESTINO,
    JSON.stringify({ actualizado: new Date().toISOString(), recursos: lista }, null, 1)
  );
  console.log(`✓ Snapshot guardado: ${lista.length} equipos → ${DESTINO}`);
})().catch((e) => {
  console.error("Error:", e.message);
  process.exit(1);
});
