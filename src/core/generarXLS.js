/**
 * progDiariaResumenXLS.js
 *
 * Usa el template GPO-RSGC004 (con sus 5 gráficos incrustados) como base ZIP,
 * reemplaza únicamente las celdas de datos y devuelve el buffer XLSX listo para
 * descargar. Los gráficos referencian las mismas celdas → se actualizan solos
 * cuando Excel abre el archivo.
 */

const JSZip = require("jszip");
const fs    = require("fs");
const path  = require("path");

const TEMPLATE_PATH = path.join(__dirname, "../../assets/xlsx/template_resumen.xlsx");

// Orden de unidades hidro (columnas B-L en el template)
const HIDRO_UNIDADES = [
  "guaj-u1","cgra-g1",
  "5nov-u1","5nov-u2","5nov-u3","5nov-u4","5nov-u5","5nov-u6","5nov-u7",
  "15se-g1","3feb-g1",
];
const HIDRO_COLS = ["B","C","D","E","F","G","H","I","J","K","L"];

// ─── Formato de fecha en español ─────────────────────────────────────────────

const MESES_ES = [
  "enero","febrero","marzo","abril","mayo","junio",
  "julio","agosto","septiembre","octubre","noviembre","diciembre",
];
const DIAS_ES = ["domingo","lunes","martes","miércoles","jueves","viernes","sábado"];

/**
 * Convierte "YYYY-MM-DD" en objeto con partes de fecha en español.
 * Usa T12:00:00 para evitar desfases de zona horaria.
 */
function parseFechaES(fecha) {
  const d = new Date(`${fecha}T12:00:00`);
  return {
    dia:     d.getDate(),
    mes:     MESES_ES[d.getMonth()],
    anio:    d.getFullYear(),
    semana:  DIAS_ES[d.getDay()],
  };
}

// ─── XML helpers ──────────────────────────────────────────────────────────────

function esc(s) {
  return String(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

/** Celda numérica normal. Si v es 0 o null → celda vacía */
function nc(ref, s, v) {
  if (v == null || v === 0) return `<c r="${ref}" s="${s}"/>`;
  return `<c r="${ref}" s="${s}"><v>${v}</v></c>`;
}

/** Celda numérica — muestra cero cuando v===0 (para la hora 0) */
function ncZ(ref, s, v) {
  if (v == null) return `<c r="${ref}" s="${s}"/>`;
  return `<c r="${ref}" s="${s}"><v>${v}</v></c>`;
}

/** Celda con fórmula y valor calculado */
function fc(ref, s, formula, val) {
  const v = val != null ? `<v>${val}</v>` : "";
  return `<c r="${ref}" s="${s}"><f>${esc(formula)}</f>${v}</c>`;
}

// ─── Helpers de datos ─────────────────────────────────────────────────────────

function getTipoDatos(gpt, tipo) {
  const f = (gpt || []).find((t) => t.tipo === tipo);
  return f ? f.datos : Array(24).fill(0);
}

function getNivel(niveles, central) {
  return (niveles || []).find((n) => n.central === central) ||
    { inicial: null, final: null };
}

// ─── Constructor de fila horaria ──────────────────────────────────────────────

function buildHourRow(h, data) {
  const r     = h + 3;
  const hydro = data.genHidroUnidadHora || {};
  const gpt   = data.genPorTipoYHora   || [];
  const curva = (data.demanda || {}).curva || [];

  const dGrnc  = getTipoDatos(gpt, "GRNC");
  const dGeo   = getTipoDatos(gpt, "Geotérmica");
  const dBio   = getTipoDatos(gpt, "Biomasa");
  const dGas   = getTipoDatos(gpt, "Gas Natural");
  const dTer   = getTipoDatos(gpt, "Térmica Convencional");

  // wVal se calcula aquí para poder usarlo en columna U (intercambios netos)
  const wVal = curva[h] ? parseFloat((curva[h].totalMwh || 0).toFixed(2)) : 0;

  const cells = [];

  // A — hora como fracción de día (0/24, 1/24, …)
  cells.push(ncZ(`A${r}`, "2", h / 24));

  // B-L — MWh por unidad hidro
  HIDRO_UNIDADES.forEach((u, ui) => {
    const v = hydro[u] ? hydro[u][h] : 0;
    cells.push(nc(`${HIDRO_COLS[ui]}${r}`, "10", v));
  });

  // M — Total hidro (SUM con valor calculado)
  const totalHidro = parseFloat(
    HIDRO_UNIDADES.reduce((s, u) => s + (hydro[u] ? hydro[u][h] : 0), 0).toFixed(2)
  );
  cells.push(fc(`M${r}`, "11", `SUM(B${r}:L${r})`, totalHidro || null));

  // N — hora entera (duplicado)
  cells.push(ncZ(`N${r}`, "18", h));

  // O — Hidroeléctrica = referencia a M (garantiza siempre el mismo valor que col M)
  cells.push(fc(`O${r}`, "7", `M${r}`, totalHidro || null));
  // P — GRNC
  cells.push(nc(`P${r}`, "7", dGrnc[h] || null));
  // Q — Geotérmica
  cells.push(nc(`Q${r}`, "7", dGeo[h]  || null));
  // R — Biomasa
  cells.push(nc(`R${r}`, "7", dBio[h]  || null));
  // S — Gas Natural
  cells.push(nc(`S${r}`, "7", dGas[h]  || null));
  // T — Térmica Convencional
  cells.push(nc(`T${r}`, "7", dTer[h]  || null));

  // U — Intercambios Netos = totalMwh − generación doméstica.
  // curva[h].totalMwh suma TODOS los equipos (incluyendo exportación, que viene
  // negativa desde Oracle). Al restar la generación doméstica queda: imp + exp(neg)
  // = neto real, sin depender de clasificar importación/exportación en MongoDB.
  const domestico = totalHidro + (dGrnc[h] || 0) + (dGeo[h] || 0) +
                    (dBio[h] || 0) + (dGas[h] || 0) + (dTer[h] || 0);
  const neto = parseFloat(((wVal || 0) - domestico).toFixed(2));
  cells.push(nc(`U${r}`, "7", neto || null));

  // V — Déficit (siempre vacío)
  cells.push(`<c r="V${r}" s="8"/>`);

  // W — Total MWh = curva horaria (misma fuente que dashboard y PPT)
  cells.push(nc(`W${r}`, "8", wVal || null));

  // X — CMO (US$/MWh)
  const cmoH = curva[h] ? (curva[h].cmo || 0) : 0;
  cells.push(nc(`X${r}`, "7", cmoH || null));

  // Y — Costo del Sistema = W × CMO
  const costoH = wVal && cmoH ? parseFloat((wVal * cmoH).toFixed(2)) : null;
  cells.push(nc(`Y${r}`, "14", costoH));

  return `<row r="${r}" spans="1:25" x14ac:dyDescent="0.25">${cells.join("")}</row>`;
}

// ─── Manipulación del XML ─────────────────────────────────────────────────────

/**
 * Reemplaza el bloque de filas [fromRow, toRow] dentro de sheetData
 * por `newContent` (ya incluye los <row>…</row> nuevos).
 */
function replaceRows(xml, fromRow, toRow, newContent) {
  const startIdx = xml.indexOf(`<row r="${fromRow}"`);
  if (startIdx === -1) return xml + newContent; // fallback

  let pos = startIdx;
  for (let r = fromRow; r <= toRow; r++) {
    const rPos = xml.indexOf(`<row r="${r}"`, pos);
    if (rPos === -1) break;
    const rEnd = xml.indexOf("</row>", rPos) + 6;
    pos = rEnd;
  }

  return xml.slice(0, startIdx) + newContent + xml.slice(pos);
}

/**
 * Actualiza el valor de una celda con valor existente: <c r="E47" s="6"><v>X</v></c>
 * También maneja celdas self-closing: <c r="E47" s="6"/>
 */
function setCellValue(xml, ref, newValue) {
  // Celda con valor
  const re1 = new RegExp(`(<c r="${ref}"[^>]*>)<v>[^<]*<\\/v>`);
  if (re1.test(xml)) {
    return xml.replace(re1, `$1<v>${newValue}</v>`);
  }
  // Celda self-closing → expandir
  const re2 = new RegExp(`<c r="${ref}"([^/]*)\\/>`);
  if (re2.test(xml)) {
    return xml.replace(re2, `<c r="${ref}"$1><v>${newValue}</v></c>`);
  }
  return xml;
}

/**
 * Reemplaza completamente una celda (con o sin fórmula) por un valor numérico puro.
 * Extrae el atributo s="X" original para preservar el estilo.
 * Úsalo cuando la celda tiene <f>…</f> y no quieres que Excel recalcule desde la fórmula.
 */
function overrideCell(xml, ref, newValue) {
  // Capturar estilo original de la celda
  const styleMatch = xml.match(new RegExp(`<c r="${ref}" s="(\\d+)"`));
  const s = styleMatch ? styleMatch[1] : "0";

  // Regex que cubre: <c r="U49" s="13"><f>...</f><v>...</v></c>
  // o variantes sin <f> o sin <v>
  const reCell = new RegExp(
    `<c r="${ref}"[^>]*>(?:<f[^>]*>[^<]*<\\/f>)?(?:<v>[^<]*<\\/v>)?<\\/c>`
  );

  const replacement = (newValue != null && newValue !== 0)
    ? `<c r="${ref}" s="${s}"><v>${newValue}</v></c>`
    : `<c r="${ref}" s="${s}"/>`;

  if (reCell.test(xml)) return xml.replace(reCell, replacement);
  return xml;
}

// ─── Función principal ────────────────────────────────────────────────────────

async function generarXLS(fecha, data) {
  // Cargar template como ZIP (preserva charts, estilos, merges)
  const templateBuf = fs.readFileSync(TEMPLATE_PATH);
  const zip = await JSZip.loadAsync(templateBuf);

  // Leer XML de la hoja
  let sheetXml = await zip.file("xl/worksheets/sheet1.xml").async("string");

  // ── 1. Título (A1) — cambiar de shared string a inline string ─────────────
  const fechaFmt = fecha.replace(/-/g, ".");
  const titulo   = `Programación Diaria - ${fechaFmt}. GPO-RSGC004`;
  // A1 usa t="s" (shared string); lo convertimos a inlineStr con el nuevo texto
  sheetXml = sheetXml.replace(
    /<c r="A1"([^>]*)t="s"([^>]*)><v>\d+<\/v><\/c>/,
    `<c r="A1"$1t="inlineStr"$2><is><t>${esc(titulo)}</t></is></c>`
  );

  // ── 2. Filas horarias 3-26 ────────────────────────────────────────────────
  const hourRows = Array.from({ length: 24 }, (_, h) => buildHourRow(h, data)).join("");
  sheetXml = replaceRows(sheetXml, 3, 26, hourRows);

  // ── 3. Niveles de embalse — Inicial (fila 47) y Final (fila 48) ───────────
  // Orden en el template: guaj=E, cgra=F, 5nov=G, 15se=H, 3feb=I
  const ORDEN_NIVOS = ["guaj","cgra","5nov","15se","3feb"];
  const NIVEL_COLS  = ["E","F","G","H","I"];

  ORDEN_NIVOS.forEach((k, i) => {
    const niv = getNivel(data.niveles, k);
    if (niv.inicial != null)
      sheetXml = setCellValue(sheetXml, `${NIVEL_COLS[i]}47`, niv.inicial);
    if (niv.final != null)
      sheetXml = setCellValue(sheetXml, `${NIVEL_COLS[i]}48`, niv.final);
  });

  // ── 4. Importación Neta (U49) — intercambio neto del día (misma fuente que col U)
  // Se usa data.mercadoRegional.intercambio que ya aplica la fórmula totalBruto-doméstico,
  // idéntica a la columna U horaria. Si el neto es negativo (exportación neta) → 0.
  {
    const intercambioNeto = parseFloat(data.mercadoRegional?.intercambio || 0);
    const importacionNeta = parseFloat(Math.max(0, intercambioNeto).toFixed(2));
    sheetXml = overrideCell(sheetXml, "U49", importacionNeta || null);
  }

  // ── 5. Caudales pronosticados (B39:B43) — una fila por central hidro ────────
  // El template tiene los nombres de centrales en A39:A43; aquí se escribe el
  // promedio diario (m³/s) en la columna B contigua.
  if (Array.isArray(data.caudales)) {
    data.caudales.forEach((c, i) => {
      if (c.caudal != null)
        sheetXml = overrideCell(sheetXml, `B${39 + i}`, c.caudal);
    });
  }

  // ── 6. Empresa: INE (Q54) ────────────────────────────────────────────────
  // Solo Q54 necesita override porque no tiene fórmula (INE no es hidro ni geo).
  // R54 = SUM(O54:Q54) → calcula CEL+LAGEO+INE automáticamente con fullCalcOnLoad.
  // S54 = +V49-R54     → calcula Otros (positivo) automáticamente.
  // V49 = SUM(O49:U49) → TOTAL tipo de recurso; U49 ya incluye sin-clasificar
  //                       (= totalMwh - tipos domésticos). No sobreescribir.
  if (data.empresa) {
    if (data.empresa.ine != null) sheetXml = overrideCell(sheetXml, "Q54", data.empresa.ine);
  }

  // ── 7. Guardar sheet modificado ───────────────────────────────────────────
  zip.file("xl/worksheets/sheet1.xml", sheetXml);

  // ── 7b. Actualizar títulos de charts con la fecha real ───────────────────
  // chart3 → "Predespacho, 1 de junio de 2026 (En MWh)"
  // chart5 → "Demanda Proyectada - lunes, 1 de junio de 2026"
  {
    const fe = parseFechaES(fecha);
    const tituloChart3 = `Predespacho, ${fe.dia} de ${fe.mes} de ${fe.anio} (En MWh)`;
    const tituloChart5 = `Demanda Proyectada - ${fe.semana}, ${fe.dia} de ${fe.mes} de ${fe.anio}`;

    for (const [chartFile, tituloNuevo] of [
      ["xl/charts/chart3.xml", tituloChart3],
      ["xl/charts/chart5.xml", tituloChart5],
    ]) {
      const entry = zip.file(chartFile);
      if (!entry) continue;
      let chartXml = await entry.async("string");
      // Reemplaza el primer <a:t> dentro del bloque <c:title> que contenga la fecha
      // Los títulos están en nodos <a:t>texto</a:t> dentro de <c:title>
      // Reemplaza el <a:t> que contiene la fecha (el único con año de 4 dígitos)
      chartXml = chartXml.replace(
        /<a:t>([^<]*\d{1,2} de [^<]+ de \d{4}[^<]*)<\/a:t>/,
        `<a:t>${esc(tituloNuevo)}</a:t>`
      );
      zip.file(chartFile, chartXml);
    }
  }

  // ── 8. Forzar recálculo completo al abrir ─────────────────────────────────
  // Sin fullCalcOnLoad="1", Excel muestra los valores cacheados <v> del template
  // en lugar de recalcular las fórmulas → tablas y gráficos muestran datos viejos.
  // También se elimina calcChain para reforzar el recálculo.
  const wbEntry = zip.file("xl/workbook.xml");
  if (wbEntry) {
    let wbXml = await wbEntry.async("string");
    // Agregar fullCalcOnLoad="1" al elemento calcPr (lo crea si no existe)
    if (/<calcPr/.test(wbXml)) {
      wbXml = wbXml.replace(/<calcPr([^/]*)\/>/,
        (_, attrs) => `<calcPr${attrs} fullCalcOnLoad="1"/>`);
    } else {
      wbXml = wbXml.replace("</workbook>", '<calcPr fullCalcOnLoad="1"/></workbook>');
    }
    zip.file("xl/workbook.xml", wbXml);
  }
  if (zip.file("xl/calcChain.xml")) zip.remove("xl/calcChain.xml");

  // ── 9. Generar buffer ─────────────────────────────────────────────────────
  return await zip.generateAsync({
    type: "nodebuffer",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });
}

module.exports = { generarXLS };
