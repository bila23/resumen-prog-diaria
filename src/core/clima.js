/**
 * Clima en centrales hidroeléctricas — fuente MARN/SNET.
 *
 * A diferencia del servidor (que guarda estos datos en MongoDB), esta app
 * consulta directamente la API pública del MARN, por lo que funciona sin
 * ninguna dependencia del servidor interno:
 *
 *   - Fechas de hoy en adelante → pronóstico de modelos numéricos.
 *   - Fechas pasadas            → mediciones de estaciones.
 *
 * Si la API no responde, el resumen se genera sin la lámina de clima
 * (mismo comportamiento tolerante del servidor).
 */

const BASE_PRONOSTICO = "https://srt.snet.gob.sv/apidoa/api/PronosticoModelos";
const BASE_ESTACIONES = "https://srt.snet.gob.sv/apidoa/api/datosestaciones/Medicion";

const CENTRALES = [
  { id: "CH_GUA", estacionid: 287 },
  { id: "CH_CRG", estacionid: 290 },
  { id: "CH_5NV", estacionid: 289 },
  { id: "CH_15S", estacionid: 154 },
  { id: "CH_3FB", estacionid: 44 },
];

const KT_TO_KMH = 1.852; // la API entrega viento en nudos

async function fetchJson(url, options = {}, timeoutMs = 15000) {
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), timeoutMs);
  try {
    const res = await fetch(url, { ...options, signal: ctrl.signal });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    return await res.json();
  } finally {
    clearTimeout(timer);
  }
}

// ─── Pronóstico (hoy y futuro) ───────────────────────────────────────────────

async function pronosticoParametro(codigoSitio, parametro, fecha) {
  const url = `${BASE_PRONOSTICO}/pronostico_from_now/${codigoSitio}/${parametro}`;
  const records = await fetchJson(url);
  if (!Array.isArray(records)) return [];
  return records
    .filter((r) => String(r.fecha || "").slice(0, 10) === fecha)
    .map((r) => (r.valor != null ? parseFloat(r.valor) : null))
    .filter((v) => v != null && !isNaN(v));
}

async function pronosticoCentral(codigoSitio, fecha) {
  try {
    const [temps, lluvias, nubs, vientosKt] = await Promise.all([
      pronosticoParametro(codigoSitio, "temperatura", fecha),
      pronosticoParametro(codigoSitio, "lluvia", fecha),
      pronosticoParametro(codigoSitio, "nubosidad", fecha),
      pronosticoParametro(codigoSitio, "v_10m", fecha),
    ]);
    if (!temps.length && !lluvias.length) return null;

    const vientos = vientosKt.map((v) => v * KT_TO_KMH);
    return {
      central: codigoSitio,
      fecha,
      esHistorico: false,
      tempMax: temps.length ? parseFloat(Math.max(...temps).toFixed(1)) : null,
      tempMin: temps.length ? parseFloat(Math.min(...temps).toFixed(1)) : null,
      precipitacion: parseFloat(lluvias.reduce((a, b) => a + b, 0).toFixed(1)),
      viento: vientos.length ? parseFloat(Math.max(...vientos).toFixed(1)) : null,
      nubosidad: nubs.length
        ? parseFloat((nubs.reduce((a, b) => a + b, 0) / nubs.length).toFixed(0))
        : null,
    };
  } catch {
    return null;
  }
}

// ─── Histórico (fechas pasadas) — mediciones de estaciones ──────────────────

async function medicionParametro(estacionid, parametroid, fecha) {
  const records = await fetchJson(`${BASE_ESTACIONES}/datos_centrales`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      estacionid,
      parametroid,
      fecha1: `${fecha}T00:00:00`,
      fecha2: `${fecha}T23:59:59`,
    }),
  });
  if (!Array.isArray(records)) return [];
  return records
    .filter((r) => String(r.horafecha || "").slice(0, 10) === fecha)
    .map((r) => (r.medicion != null ? parseFloat(r.medicion) : null))
    .filter((v) => v != null && !isNaN(v));
}

async function historicoCentral(central, fecha) {
  try {
    const [temps, vientos, precips] = await Promise.all([
      medicionParametro(central.estacionid, "AT", fecha), // temperatura
      medicionParametro(central.estacionid, "SA", fecha), // viento promedio
      medicionParametro(central.estacionid, "PP", fecha), // precipitación
    ]);
    if (!temps.length && !precips.length) return null;

    return {
      central: central.id,
      fecha,
      esHistorico: true,
      tempMax: temps.length ? parseFloat(Math.max(...temps).toFixed(1)) : null,
      tempMin: temps.length ? parseFloat(Math.min(...temps).toFixed(1)) : null,
      precipitacion: precips.length
        ? parseFloat(precips.reduce((a, b) => a + b, 0).toFixed(1))
        : 0,
      viento: vientos.length ? parseFloat(Math.max(...vientos).toFixed(1)) : null,
      nubosidad: null, // las estaciones no miden nubosidad
    };
  } catch {
    return null;
  }
}

// ─── Entrada principal ───────────────────────────────────────────────────────

async function consultarClima(fecha) {
  try {
    const hoy = new Date();
    hoy.setHours(0, 0, 0, 0);
    const esPasado = new Date(`${fecha}T00:00:00`) < hoy;

    const resultados = await Promise.all(
      CENTRALES.map((c) =>
        esPasado ? historicoCentral(c, fecha) : pronosticoCentral(c.id, fecha)
      )
    );
    return resultados.filter(Boolean);
  } catch {
    return [];
  }
}

module.exports = { consultarClima };
