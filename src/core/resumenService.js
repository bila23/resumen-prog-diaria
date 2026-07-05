/**
 * Lógica del Resumen Ejecutivo de Programación Diaria.
 *
 * Réplica exacta de services/util/progDiariaResumenService.js del servidor
 * (habana), con tres adaptaciones para funcionar como app de escritorio:
 *
 *   1. Las credenciales de la UT (Oracle) se reciben por parámetro.
 *   2. El catálogo de recursos llega como snapshot local (ver recursos.js)
 *      en lugar de consultarse en MongoDB.
 *   3. El clima se consulta directo a la API pública del MARN (ver clima.js).
 *
 * Todos los cálculos son idénticos al servidor para que el Excel y el PPT
 * salgan iguales a los que envía el job por correo.
 */
const { getQuery } = require("./oracle");
const { consultarClima } = require("./clima");

// ─── Catálogos ────────────────────────────────────────────────────────────────

const RECURSO_LABEL = {
  // Hidroeléctrica (se clasifica por HIDRO_CENTRALES, pero igual se mapea)
  HIDRO: "Hidroeléctrica",
  // Geotérmica
  GEO: "Geotérmica",
  // GRNC (solar + eólico)
  SOLAR: "GRNC",
  EOLICO: "GRNC",
  GRNC: "GRNC",
  // Gas Natural — valor exacto en el catálogo con espacio
  "GAS NATURAL": "Gas Natural",
  GN: "Gas Natural",
  // Térmica Convencional — valor exacto en el catálogo
  TERMICO: "Térmica Convencional",
  TER: "Térmica Convencional",
  TERM: "Térmica Convencional",
  // Biomasa / Ingenio
  INGENIO: "Biomasa",
  BIO: "Biomasa",
  BIOMASA: "Biomasa",
  // Importación / Exportación — todas las variantes
  "IMPORTACIÓN GUATE": "Importación",
  "IMPORTACION GUATE": "Importación",
  "IMPORTACIÓN HOND": "Importación",
  "IMPORTACION HOND": "Importación",
  IMPORTACION: "Importación",
  EXPORTACION: "Exportación",
  IMP: "Importación",
};

const HIDRO_CENTRALES = {
  "guaj-u1": "Guajoyo",
  "cgra-g1": "Cerrón Grande",
  "5nov-u1": "5 De Noviembre",
  "5nov-u2": "5 De Noviembre",
  "5nov-u3": "5 De Noviembre",
  "5nov-u4": "5 De Noviembre",
  "5nov-u5": "5 De Noviembre",
  "5nov-u6": "5 De Noviembre",
  "5nov-u7": "5 De Noviembre",
  "15se-g1": "15 de Septiembre",
  "3feb-g1": "3 de Febrero",
};

// Orden de unidades como aparece en el Excel (columnas B-L)
const HIDRO_UNIDADES = [
  "guaj-u1",
  "cgra-g1",
  "5nov-u1",
  "5nov-u2",
  "5nov-u3",
  "5nov-u4",
  "5nov-u5",
  "5nov-u6",
  "5nov-u7",
  "15se-g1",
  "3feb-g1",
];

// Mapeo cod_embalse → clave interna (mismo decode que consultarNiveles)
const COD_EMBALSE_MAP = { 11: "guaj", 17: "cgra", 10: "5nov", 18: "15se", 8: "3feb" };

// Orden en el Excel: A39=guaj … A43=3feb
const CAUDAL_ORDEN = ["guaj", "cgra", "5nov", "15se", "3feb"];

// ─── Clasificación de recursos ───────────────────────────────────────────────
// Primero intenta desde el catálogo (meta.recurso). Si el equipo no tiene
// registro, intenta clasificar por el nombre del cod_equipo directamente contra
// RECURSO_LABEL (cubre casos como "importacion guate", "exportacion", etc.).
// Retorna null si no se puede clasificar.

function resolverLabel(equipo, meta) {
  if (meta) {
    const tipoRaw = (meta.recurso || "").toUpperCase().trim();
    return RECURSO_LABEL[tipoRaw] || tipoRaw || RECURSO_LABEL[equipo.toUpperCase()] || null;
  }
  return RECURSO_LABEL[equipo.toUpperCase()] || null;
}

// ─── Normalización de filas Oracle ────────────────────────────────────────────
// Redondea cada valor MWh a 2 decimales antes de cualquier cálculo.

function normalizarRows(rows) {
  return rows.map(row => [
    row[0],
    row[1],
    parseFloat((parseFloat(row[2]) || 0).toFixed(2)),
    row[3],
  ]);
}

// ─── Consultas Oracle ────────────────────────────────────────────────────────

async function consultarOracle(fecha, cred) {
  const query = `
    SELECT a.hora, a.cod_equipo, a.mwh, b.cir AS cmo
    FROM mdo_progdia_despacho a
    JOIN mdo_progdia_costo_marginal b
      ON a.num_programacion = b.num_programacion
     AND TRUNC(a.fecha) = TRUNC(b.fecha)
     AND a.hora = b.hora
    WHERE TRUNC(a.fecha) = TRUNC(TO_DATE('${fecha}', 'YYYY-MM-DD'))
      AND a.num_programacion = 2
  `;
  return await getQuery(query, cred);
}

async function consultarMantenimientos(cred) {
  const query = `
    SELECT nombre_operador, nombre_subestacion, nombre_equipo,
           TO_CHAR(fh_inicio_mantto, 'DD/MM/YYYY HH24:MI') inicio,
           TO_CHAR(fh_fin_mantto,   'DD/MM/YYYY HH24:MI') fin,
           desc_tipo_mantto
    FROM vw_mantenimiento
    WHERE estado_manto = 'En proceso'
    ORDER BY nombre_operador, fh_inicio_mantto
  `;
  return await getQuery(query, cred);
}

async function consultarCaudales(fecha, cred) {
  const fechaDDMMYYYY = fecha.split("-").reverse().join("/");
  const query = `
    SELECT cod_embalse, AVG(pronostico)
    FROM MDO_PRON_CAUDALES_DIARIOS
    WHERE fecha = TO_DATE('${fechaDDMMYYYY}', 'DD/MM/YYYY')
    GROUP BY cod_embalse
  `;
  return await getQuery(query, cred);
}

async function consultarNiveles(fecha, cred) {
  const query = `
    SELECT hora,
           DECODE(cod_embalse, 18,'15se', 10,'5nov', 11,'guaj', 17,'cgra', 8,'3feb') central,
           cota
    FROM MDO_PROGDIA_COTAS_EMBALSES
    WHERE fecha = TO_DATE('${fecha}', 'YYYY-MM-DD')
      AND num_programacion = 2
      AND (hora = 0 OR hora = 23)
    ORDER BY 2, 1
  `;
  return await getQuery(query, cred);
}

// ─── Curva horaria (generación total MWh + CMO por hora) ─────────────────────

function calcularCurvaHoraria(rows) {
  const porHora = {};
  for (const row of rows) {
    const hora = row[0];
    const mwh = parseFloat(row[2]) || 0;
    const cmo = parseFloat(row[3]) || 0;
    if (!porHora[hora]) porHora[hora] = { totalMwh: 0, cmo };
    porHora[hora].totalMwh += mwh;
  }
  return Array.from({ length: 24 }, (_, h) => ({
    hora: h,
    totalMwh: porHora[h] ? parseFloat(porHora[h].totalMwh.toFixed(2)) : 0,
    cmo: porHora[h] ? porHora[h].cmo : 0,
  }));
}

// ─── CMO: promedio ponderado, mínimo y máximo del día ────────────────────────
// Promedio ponderado = costo_total / energía_total = SUM(cmo_h × mwh_h) / SUM(mwh_h)

function calcularCmo(curvaHoraria) {
  const conDatos = curvaHoraria.filter((h) => h.cmo > 0 && h.totalMwh > 0);
  if (!conDatos.length) return { prom: 0, min: 0, max: 0 };

  const totalCosto = conDatos.reduce((a, h) => a + h.totalMwh * h.cmo, 0);
  const totalMwh   = conDatos.reduce((a, h) => a + h.totalMwh, 0);

  const cmoValores = conDatos.map((h) => h.cmo);
  return {
    prom: parseFloat((totalCosto / totalMwh).toFixed(4)),
    min:  parseFloat(Math.min(...cmoValores).toFixed(4)),
    max:  parseFloat(Math.max(...cmoValores).toFixed(4)),
  };
}

// ─── Demanda: curva horaria + PROM / MIN / MAX ───────────────────────────────

function calcularDemanda(curvaHoraria) {
  const valores = curvaHoraria.map((h) => h.totalMwh).filter((v) => v > 0);
  if (!valores.length) return { curva: curvaHoraria, prom: 0, min: 0, max: 0 };
  const prom = valores.reduce((a, b) => a + b, 0) / valores.length;
  return {
    curva: curvaHoraria,
    prom: parseFloat(prom.toFixed(2)),
    min: parseFloat(Math.min(...valores).toFixed(2)),
    max: parseFloat(Math.max(...valores).toFixed(2)),
  };
}

// ─── Generación por tipo de recurso (Hidro, Geo, Biomasa…) ───────────────────

function calcularGenPorTipo(rowsNorm, recursoMap, genHidroCentral) {
  const acum = {};

  const totalHidro = parseFloat(
    genHidroCentral.reduce((a, r) => a + r.mwh, 0).toFixed(2)
  );
  if (totalHidro > 0) acum["Hidroeléctrica"] = totalHidro;

  for (const row of rowsNorm) {
    const equipo = (row[1] || "").toLowerCase();
    const mwh = parseFloat(row[2]) || 0;
    if (HIDRO_CENTRALES[equipo]) continue;

    const meta = recursoMap[equipo];
    const label = resolverLabel(equipo, meta) || "Sin clasificar";
    acum[label] = (acum[label] || 0) + mwh;
  }

  const totalMwh = Object.values(acum).reduce((a, b) => a + b, 0);
  return Object.entries(acum).map(([tipo, mwh]) => ({
    tipo,
    mwh: parseFloat(mwh.toFixed(2)),
    pct: totalMwh > 0 ? parseFloat(((mwh / totalMwh) * 100).toFixed(2)) : 0,
  }));
}

// ─── Generación por unidad hidroeléctrica y hora (para tabla Excel) ──────────

function calcularGenHidroUnidadHora(rows) {
  const acum = {};
  for (let h = 0; h < 24; h++) {
    acum[h] = {};
    HIDRO_UNIDADES.forEach((u) => {
      acum[h][u] = 0;
    });
  }
  for (const row of rows) {
    const hora = parseInt(row[0]);
    const equipo = (row[1] || "").toLowerCase();
    const mwh = parseFloat(row[2]) || 0;
    if (HIDRO_UNIDADES.includes(equipo) && hora >= 0 && hora < 24) {
      acum[hora][equipo] = (acum[hora][equipo] || 0) + mwh;
    }
  }
  const result = {};
  HIDRO_UNIDADES.forEach((u) => {
    result[u] = Array.from({ length: 24 }, (_, h) =>
      parseFloat((acum[h][u] || 0).toFixed(2))
    );
  });
  return result;
}

// ─── Generación por central hidroeléctrica ────────────────────────────────────

function calcularGenHidroCentral(unidadHora) {
  const acum = {};
  for (const [equipo, valores] of Object.entries(unidadHora)) {
    const central = HIDRO_CENTRALES[equipo];
    if (!central) continue;
    const totalUnidad = parseFloat(valores.reduce((a, v) => a + v, 0).toFixed(2));
    acum[central] = (acum[central] || 0) + totalUnidad;
  }
  return Object.entries(acum).map(([central, mwh]) => ({
    central,
    mwh: parseFloat(mwh.toFixed(2)),
  }));
}

// ─── Generación por tipo Y hora (para gráfico de área apilada) ───────────────

const TIPOS_ORDEN = [
  "Geotérmica",
  "Hidroeléctrica",
  "GRNC",
  "Biomasa",
  "Importación",
  "Gas Natural",
  "Térmica Convencional",
  "Exportación",
];

function calcularGenPorTipoYHora(rowsNorm, recursoMap, genHidroUnidadHora) {
  const acum = {};
  for (let h = 0; h < 24; h++) acum[h] = {};

  for (const [, valores] of Object.entries(genHidroUnidadHora)) {
    for (let h = 0; h < 24; h++) {
      if (valores[h]) acum[h]["Hidroeléctrica"] = (acum[h]["Hidroeléctrica"] || 0) + valores[h];
    }
  }

  for (const row of rowsNorm) {
    const hora = row[0];
    const equipo = (row[1] || "").toLowerCase();
    const mwh = parseFloat(row[2]) || 0;
    if (HIDRO_CENTRALES[equipo]) continue;

    const meta = recursoMap[equipo];
    const label = resolverLabel(equipo, meta) || "Sin clasificar";
    acum[hora][label] = (acum[hora][label] || 0) + mwh;
  }

  const tiposPresentes = [
    ...new Set(Object.values(acum).flatMap((h) => Object.keys(h))),
  ];
  tiposPresentes.sort((a, b) => {
    const ia = TIPOS_ORDEN.indexOf(a);
    const ib = TIPOS_ORDEN.indexOf(b);
    return (ia === -1 ? 99 : ia) - (ib === -1 ? 99 : ib);
  });

  return tiposPresentes.map((tipo) => ({
    tipo,
    datos: Array.from({ length: 24 }, (_, h) =>
      parseFloat((acum[h][tipo] || 0).toFixed(2))
    ),
  }));
}

// ─── Generación por empresa (CEL g01 / LAGEO g05 / INE g08 / Otros) ──────────

function buildEquiposPorCodpm(recursoMap) {
  const g05 = new Set();
  const g08 = new Set();
  for (const [equipo, meta] of Object.entries(recursoMap)) {
    const codpm = (meta.codpm || "").toLowerCase().trim();
    if (codpm === "g05") g05.add(equipo);
    if (codpm === "g08") g08.add(equipo);
  }
  return { g05, g08 };
}

function calcularGenPorEmpresa(rowsNorm, recursoMap, genHidroCentral) {
  const { g05, g08 } = buildEquiposPorCodpm(recursoMap);

  const celMwh = parseFloat(
    genHidroCentral.reduce((a, r) => a + r.mwh, 0).toFixed(2)
  );

  const acum = { lageo: 0, ine: 0, otros: 0 };
  for (const row of rowsNorm) {
    const equipo = (row[1] || "").toLowerCase();
    const mwh = parseFloat(row[2]) || 0;
    if (HIDRO_CENTRALES[equipo]) continue;
    if (mwh < 0) continue;                          // exportaciones (negativas de Oracle)
    if (!resolverLabel(equipo, recursoMap[equipo])) continue; // sin clasificar
    if (g05.has(equipo)) acum.lageo += mwh;
    else if (g08.has(equipo)) acum.ine += mwh;
    else acum.otros += mwh;
  }

  const lageo = parseFloat(acum.lageo.toFixed(2));
  const ine   = parseFloat(acum.ine.toFixed(2));
  const otros = parseFloat(acum.otros.toFixed(2));
  const total = parseFloat((celMwh + lageo + ine + otros).toFixed(2));

  return { cel: celMwh, lageo, ine, otros, total };
}

// ─── Mantenimientos programados ───────────────────────────────────────────────

function calcularMantenimientos(rows) {
  if (!rows || rows.length === 0) return [];
  return rows.map((row) => ({
    operador: String(row[0] || ""),
    subestacion: String(row[1] || ""),
    equipo: String(row[2] || ""),
    inicio: String(row[3] || ""),
    fin: String(row[4] || ""),
    tipo: String(row[5] || ""),
  }));
}

// ─── Caudales pronosticados por embalse ──────────────────────────────────────

function calcularCaudales(rows) {
  const map = {};
  for (const row of (rows || [])) {
    const clave = COD_EMBALSE_MAP[Number(row[0])];
    if (clave) map[clave] = parseFloat((parseFloat(row[1]) || 0).toFixed(2));
  }
  return CAUDAL_ORDEN.map((clave) => ({
    central: clave,
    caudal: map[clave] ?? null,
  }));
}

// ─── Variación de niveles de embalse ─────────────────────────────────────────

function calcularNivelesEmbalse(rows) {
  // rows: [hora, central, cota]  — hora 0 = inicial, hora 23 = final
  const ORDEN = ["guaj", "cgra", "5nov", "15se", "3feb"];
  const inicial = {};
  const final_ = {};

  for (const row of rows) {
    const hora = row[0];
    const central = (row[1] || "").toLowerCase().trim();
    const cota = parseFloat(row[2]) || 0;
    if (hora === 0) inicial[central] = cota;
    if (hora === 23) final_[central] = cota;
  }

  return ORDEN.map((central) => {
    const ini = inicial[central] ?? null;
    const fin = final_[central] ?? null;
    const variacion =
      ini !== null && fin !== null
        ? parseFloat(((fin - ini) * 100).toFixed(1))
        : null;
    return { central, inicial: ini, final: fin, variacion };
  });
}

// ─── Mercado Regional (Importación / Exportación) ─────────────────────────────
// Usa la misma fórmula que columna U del Excel, hora a hora:
//   netoH = curvaHoraria[h].totalMwh − domésticoH

function calcularMercadoRegional(curvaHoraria, genHidroUnidadHora, genPorTipoYHora, totalMwh) {
  const getTipo = (tipo) => {
    const s = (genPorTipoYHora || []).find((t) => t.tipo === tipo);
    return s ? s.datos : Array(24).fill(0);
  };

  const dGrnc = getTipo("GRNC");
  const dGeo  = getTipo("Geotérmica");
  const dBio  = getTipo("Biomasa");
  const dGas  = getTipo("Gas Natural");
  const dTer  = getTipo("Térmica Convencional");

  let importacionTotal = 0;
  let exportacionTotal = 0;

  for (let h = 0; h < 24; h++) {
    const wVal = curvaHoraria[h] ? curvaHoraria[h].totalMwh : 0;
    const totalHidro = HIDRO_UNIDADES.reduce(
      (s, u) => s + (genHidroUnidadHora[u] ? genHidroUnidadHora[u][h] : 0), 0
    );
    const domestico = totalHidro + (dGrnc[h] || 0) + (dGeo[h] || 0) +
                      (dBio[h] || 0) + (dGas[h] || 0) + (dTer[h] || 0);
    const neto = parseFloat((wVal - domestico).toFixed(2));
    if (neto > 0) importacionTotal += neto;
    else          exportacionTotal += Math.abs(neto);
  }

  const importacion = parseFloat(importacionTotal.toFixed(2));
  const exportacion = parseFloat(exportacionTotal.toFixed(2));
  const intercambio = parseFloat((importacion - exportacion).toFixed(2));
  const pct = totalMwh > 0
    ? parseFloat(((Math.abs(intercambio) / totalMwh) * 100).toFixed(2))
    : 0;

  return { importacion, exportacion, intercambio, pct };
}

// ─── Función principal ────────────────────────────────────────────────────────

/**
 * @param {string}   fecha       YYYY-MM-DD
 * @param {object}   cred        { user, password, connectString? } de la UT
 * @param {object}   recursoMap  { equipo(minúsculas) → doc } del catálogo
 * @param {function} onProgress  callback opcional (etapa: string)
 */
async function getResumen(fecha, cred, recursoMap, onProgress = () => {}) {
  // Oracle permite máx 2 sesiones simultáneas por usuario → una consulta a la vez.
  // El clima (API pública MARN) va en paralelo porque no toca Oracle.
  onProgress("despacho");
  const [rows, clima] = await Promise.all([
    consultarOracle(fecha, cred),
    consultarClima(fecha),
  ]);
  if (!rows || rows.length === 0) return null;

  onProgress("niveles");
  const nivelesRows = await consultarNiveles(fecha, cred);
  onProgress("mantenimientos");
  const mantenimientosRows = await consultarMantenimientos(cred);
  onProgress("caudales");
  const caudalRows = await consultarCaudales(fecha, cred);

  onProgress("calculos");
  // Fuente única: todos los cálculos parten de filas con MWh redondeados a 2 decimales.
  const rowsNorm           = normalizarRows(rows);
  const genHidroUnidadHora = calcularGenHidroUnidadHora(rowsNorm);
  const genHidroCentral    = calcularGenHidroCentral(genHidroUnidadHora);
  const curvaHoraria       = calcularCurvaHoraria(rowsNorm);
  const genPorTipo         = calcularGenPorTipo(rowsNorm, recursoMap, genHidroCentral);
  const genPorTipoYHora    = calcularGenPorTipoYHora(rowsNorm, recursoMap, genHidroUnidadHora);
  const totalMwh           = genPorTipo.reduce((a, g) => a + g.mwh, 0);

  return {
    cmo:             calcularCmo(curvaHoraria),
    demanda:         calcularDemanda(curvaHoraria),
    genPorTipo,
    genPorTipoYHora,
    genHidroCentral,
    genHidroUnidadHora,
    empresa:         calcularGenPorEmpresa(rowsNorm, recursoMap, genHidroCentral),
    niveles:         calcularNivelesEmbalse(nivelesRows || []),
    mercadoRegional: calcularMercadoRegional(curvaHoraria, genHidroUnidadHora, genPorTipoYHora, totalMwh),
    mantenimientos:  calcularMantenimientos(mantenimientosRows || []),
    caudales:        calcularCaudales(caudalRows || []),
    clima,
  };
}

module.exports = { getResumen };
