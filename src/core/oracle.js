/**
 * Conexión a la base de datos de la UT (Oracle).
 *
 * Usa node-oracledb v6 en modo "thin" (JavaScript puro): no requiere
 * instalar Oracle Instant Client en la máquina del usuario y funciona
 * igual en Windows x64, macOS Intel y macOS Apple Silicon.
 *
 * Las credenciales NUNCA se guardan: se reciben por parámetro en cada
 * consulta y viven solo en memoria mientras la app genera el resumen.
 */
const oracledb = require("oracledb");

const CONNECT_STRING_DEFAULT = "190.242.123.218/costos";

async function getConnection(cred) {
  return oracledb.getConnection({
    user: cred.user,
    password: cred.password,
    connectString: cred.connectString || CONNECT_STRING_DEFAULT,
  });
}

/**
 * Ejecuta una consulta y devuelve las filas como arreglos.
 * Abre y cierra la conexión en cada llamada (la UT permite máximo
 * 2 sesiones simultáneas por usuario, así que nunca dejamos ninguna abierta).
 */
async function getQuery(query, cred) {
  let connection = null;
  try {
    connection = await getConnection(cred);
    const result = await connection.execute(query);
    return result.rows;
  } finally {
    if (connection) {
      try {
        await connection.close();
      } catch {
        /* la conexión ya estaba cerrada */
      }
    }
  }
}

async function probarConexion(cred) {
  await getQuery("SELECT 1 FROM DUAL", cred);
  return true;
}

/** Traduce errores comunes de Oracle a mensajes entendibles para el usuario */
function mensajeAmigable(err) {
  const msg = String((err && err.message) || err);
  if (msg.includes("ORA-01017"))
    return "Usuario o contraseña de la UT incorrectos (ORA-01017).";
  if (msg.includes("ORA-28000"))
    return "La cuenta de la UT está bloqueada (ORA-28000). Contacte a la UT.";
  if (msg.includes("NJS-510") || msg.includes("NJS-501") || msg.includes("ETIMEDOUT") || msg.includes("ECONNREFUSED") || msg.includes("ENOTFOUND"))
    return "No se pudo conectar al servidor de la UT. Verifique su conexión de red (VPN/red institucional).";
  if (msg.includes("ORA-12514") || msg.includes("ORA-12154"))
    return "El servicio de base de datos de la UT no está disponible (revise el servidor/servicio configurado).";
  return msg;
}

module.exports = { getQuery, probarConexion, mensajeAmigable, CONNECT_STRING_DEFAULT };
