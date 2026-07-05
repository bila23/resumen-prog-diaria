const PptxGenJS = require("pptxgenjs");
const path = require("path");

// ─── Assets ───────────────────────────────────────────────────────────────────
const BG_PATH        = path.join(__dirname, "../../assets/ppt/bg.png");
const PORTADA_PATH   = path.join(__dirname, "../../assets/ppt/portada.jpeg");
const CONTRATAPA_PATH = path.join(__dirname, "../../assets/ppt/contratapa.jpeg");

// ─── Colores ──────────────────────────────────────────────────────────────────
const NAV    = "0A2240";
const WHITE  = "FFFFFF";
const BLUE_H = "1565C0";

const COLOR_TIPO = {
  "Geotérmica":           "43A047",
  "Hidroeléctrica":       "1565C0",
  "GRNC":                 "F9A825",
  "Biomasa":              "8BC34A",
  "Importación":          "00ACC1",
  "Importación Neta":     "00ACC1",
  "Gas Natural":          "9E9E9E",
  "Térmica Convencional": "7B1B1B",
  "Exportación":          "E64A19",
};
const COLORES_HIDRO = [
  "1565C0","2E7D32","E65100","6A1B9A",
  "00838F","F9A825","B71C1C","546E7A","00796B","AD1457",
];
const COLOR_EMPRESA = {
  "CEL (G01)":   "1565C0",
  "LAGEO (G05)": "E65100",
  "INE (G08)":   "2E7D32",
  "Otros":       "546E7A",
};

const WMO_DESC = {
  0:"Despejado", 1:"Mayormente despejado", 2:"Parcialmente nublado", 3:"Nublado",
  45:"Niebla", 48:"Niebla con escarcha",
  51:"Llovizna ligera", 53:"Llovizna moderada", 55:"Llovizna densa",
  61:"Lluvia ligera", 63:"Lluvia moderada", 65:"Lluvia intensa",
  80:"Chubascos ligeros", 81:"Chubascos moderados", 82:"Chubascos violentos",
  95:"Tormenta eléctrica", 96:"Tormenta c/ granizo", 99:"Tormenta c/ granizo fuerte",
};
const NOMBRE_CENTRAL_CLIMA = {
  CH_GUA:"C.H. Guajoyo", CH_CRG:"C.H. Cerrón Grande", CH_5NV:"C.H. 5 de Noviembre",
  CH_15S:"C.H. 15 de Septiembre", CH_3FB:"C.H. 3 de Febrero",
};

function marnCondicion(nubosidad = 0, precipitacion = 0) {
  if (precipitacion > 5)   return "Tormenta";
  if (precipitacion > 1)   return "Lluvia";
  if (precipitacion > 0.1) return "Llovizna";
  if (nubosidad > 75)      return "Nublado";
  if (nubosidad > 25)      return "Parcialmente nublado";
  return "Despejado";
}

// ─── Helpers generales ────────────────────────────────────────────────────────
function fmtNum(v) {
  const n = parseFloat(v);
  if (isNaN(n)) return "-";
  return n.toLocaleString("es-SV", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}
function fmtFecha(fecha) {
  try {
    return new Date(`${fecha}T12:00:00`).toLocaleDateString("es-SV", {
      weekday: "long", year: "numeric", month: "long", day: "numeric",
    });
  } catch { return fecha; }
}
function safeNum(v) {
  const n = parseFloat(v);
  return isNaN(n) ? 0 : n;
}
function safeArr(arr) {
  return Array.isArray(arr) && arr.length > 0;
}
function cleanValues(arr) {
  if (!Array.isArray(arr)) return [0];
  return arr.map((v) => { const n = parseFloat(v); return isNaN(n) ? 0 : n; });
}

// ─── Lógica Importación Neta ──────────────────────────────────────────────────
/**
 * Transforma genPorTipo aplicando la regla de Importación Neta:
 *   Neto = Importación.mwh + Exportación.mwh  (Exportación viene negativa de Oracle)
 *   Si Neto > 0 → reemplazar ambas filas por una sola "Importación Neta" con ese valor
 *   Si Neto ≤ 0 → eliminar ambas filas (no se muestra nada de intercambios)
 * Devuelve el arreglo transformado con pct recalculado.
 */
function calcGenPorTipoNeto(genPorTipo) {
  const rows   = Array.isArray(genPorTipo) ? genPorTipo : [];
  const impRow = rows.find((r) => r.tipo === "Importación");
  const expRow = rows.find((r) => r.tipo === "Exportación");
  const impMwh = impRow ? safeNum(impRow.mwh) : 0;
  const expMwh = expRow ? safeNum(expRow.mwh) : 0; // ya es negativo
  const neto   = impMwh + expMwh;                  // Imp - |Exp|

  // Filas sin Importación ni Exportación
  const otros  = rows.filter((r) => r.tipo !== "Importación" && r.tipo !== "Exportación");
  const result = [...otros];
  if (neto > 0) result.push({ tipo: "Importación Neta", mwh: neto, pct: 0 });

  const total = result.reduce((s, r) => s + safeNum(r.mwh), 0);
  return result.map((r) => ({
    ...r,
    pct: total > 0 ? (safeNum(r.mwh) / total) * 100 : 0,
  }));
}

// ─── Helpers de slide ─────────────────────────────────────────────────────────

// Calcula la altura real de una tabla (header + N filas de datos) para posicionar
// el siguiente elemento dinámicamente.
function tableHeight(dataRowCount, rowH = 0.28) {
  return parseFloat(((dataRowCount + 1) * rowH).toFixed(3)); // +1 = header
}

function addContentBg(slide) {
  try { slide.background = { path: BG_PATH }; }
  catch { slide.background = { color: "F0F4F8" }; }
}

// Título centrado en todas las slides
function addTitle(slide, text) {
  slide.addText(text, {
    x: 0.35, y: 0.2, w: 9.3, h: 0.6,
    fontSize: 24, bold: true, color: NAV, fontFace: "Calibri",
    align: "center", valign: "middle",
  });
}

/**
 * Tabla con:
 *  - Encabezado: fondo NAV, texto blanco
 *  - Filas de datos: fondo BLANCO (sin stripped)
 *  - Última fila (si hasTotal=true): fondo NAV, texto blanco (igual que encabezado)
 *  - Bordes azules
 */
function addTable(slide, headers, rows, opts = {}, hasTotal = false) {
  const { x = 0.35, y = 0.88, w = 9.3, colW, fontSize = 12, rowH = 0.34 } = opts;
  if (!safeArr(rows)) return;

  const colCount = headers.length;
  const autoColW = Array(colCount).fill(parseFloat((w / colCount).toFixed(3)));

  const headerRow = headers.map((h) => ({
    text: String(h ?? ""),
    options: {
      bold: true, color: WHITE, fill: NAV,
      align: "center", fontSize: fontSize + 1, fontFace: "Calibri", valign: "middle",
    },
  }));

  const dataRows = rows.map((row, ri) => {
    const isTotal = hasTotal && ri === rows.length - 1;
    const bgColor = isTotal ? NAV : WHITE;
    const txtColor = isTotal ? WHITE : NAV;
    const cells = Array.isArray(row) ? row : [];

    return Array.from({ length: colCount }, (_, ci) => {
      const cell = cells[ci] ?? "-";
      const isNum = typeof cell === "number" ||
        (typeof cell === "string" && /^[\d,\.\-\(\)\+%]+$/.test(cell.trim()) && cell.trim() !== "-");
      return {
        text: String(cell),
        options: {
          fontSize, fontFace: "Calibri", color: txtColor,
          fill: bgColor, bold: isTotal,
          align: ci === 0 ? "left" : "right",
          valign: "middle",
        },
      };
    });
  });

  slide.addTable([headerRow, ...dataRows], {
    x, y, w,
    colW: colW || autoColW,
    border: { type: "solid", pt: 0.5, color: "BBDEFB" },
    rowH,
    autoPage: false,
  });
}

// ─── SLIDES ───────────────────────────────────────────────────────────────────

// Slide 1 — Portada (fondo corporativo con logo CEL, escudo y línea divisoria)
function slidePortada(pptx, fecha) {
  const slide = pptx.addSlide();
  try { slide.background = { path: PORTADA_PATH }; }
  catch { slide.background = { color: NAV }; }

  // Título: "Resumen Ejecutivo Programación Diaria\n{fecha formateada}"
  // Posición extraída del XML original (EMU → pulgadas)
  // off x=4521506, y=2936837 / ext cx=3288545, cy=1118796
  slide.addText([
    { text: "Resumen Ejecutivo\nProgramación Diaria", options: { breakLine: false } },
    { text: `\n${fmtFecha(fecha)}` },
  ], {
    x: 4.945, y: 3.211, w: 3.597, h: 1.224,
    align: "center", valign: "middle",
    fontSize: 20, color: WHITE, fontFace: "Calibri",
    lineSpacingMultiple: 1.3,
  });

  // "Elaboró: Gerencia Comercial" — off x=6512260, y=6193702
  slide.addText("Elaboró: Gerencia Comercial", {
    x: 7.121, y: 6.773, w: 2.839, h: 0.37,
    align: "left", fontSize: 12, color: WHITE, fontFace: "Calibri",
  });
}

// Slide 2 — Centrales Hidroeléctricas: tabla horizontal arriba, pie centrado abajo
function slideCentralesHidro(pptx, data) {
  const slide = pptx.addSlide();
  addContentBg(slide);
  addTitle(slide, "Generación por Central Hidroeléctrica");

  try {
    const genH = safeArr(data.genHidroCentral)
      ? data.genHidroCentral.filter((r) => safeNum(r.mwh) > 0)
      : [];
    const total = genH.reduce((a, r) => a + safeNum(r.mwh), 0);

    const ROW_H = 0.28;
    const TABLE_Y = 0.88;
    const dataRows2 = genH.length + 1; // +1 fila total
    const PIE_Y = TABLE_Y + tableHeight(dataRows2, ROW_H) + 0.22;
    const PIE_H = Math.max(3.2, 7.3 - PIE_Y);

    addTable(slide,
      ["Central", "MWh", "% Participación"],
      [
        ...genH.map((r) => [
          r.central,
          fmtNum(r.mwh),
          total > 0 ? `${((safeNum(r.mwh) / total) * 100).toFixed(1)}%` : "-",
        ]),
        ["TOTAL", fmtNum(total), "100.0%"],
      ],
      { x: 1.5, y: TABLE_Y, w: 7.0, colW: [3.2, 2.0, 1.8], fontSize: 12, rowH: ROW_H },
      true
    );

    if (safeArr(genH)) {
      slide.addChart(pptx.ChartType.pie, [{
        name: "MWh",
        labels: genH.map((r) => String(r.central || "")),
        values: cleanValues(genH.map((r) => r.mwh)),
      }], {
        x: 1.5, y: PIE_Y, w: 7.0, h: PIE_H,
        chartColors: genH.map((_, i) => COLORES_HIDRO[i % COLORES_HIDRO.length]),
        showPercent: true,
        showLabel: true,
        showValue: false,
        dataLabelFontSize: 10,
        dataLabelFormatCode: "0.0%",
        showLegend: false,
      });
    }
  } catch (e) {
    slide.addText(`Error: ${e.message}`, { x: 0.5, y: 3.5, w: 9, h: 0.5, color: "CC0000", fontSize: 12 });
  }
}

// Slide 3 — CEL y Subsidiarias: tabla horizontal arriba, pie centrado abajo
function slideCelSubsidiarias(pptx, data) {
  const slide = pptx.addSlide();
  addContentBg(slide);
  addTitle(slide, "Generación CEL y Subsidiarias");

  try {
    // Replicar exactamente las fórmulas del Excel:
    //   O54 = +O49  → CEL   = total Hidroeléctrica
    //   P54 = +Q49  → LAGEO = total Geotérmica
    //   Q54         → INE   (valor explícito del servicio)
    //   R54 = SUM(O54:Q54) → celTotal = CEL + LAGEO + INE
    //   V49 = SUM(O49:U49) → totalTipos (equivalente: suma calcGenPorTipoNeto)
    //   S54 = V49 - R54    → Otros = totalTipos - celTotal
    const gptNeto = calcGenPorTipoNeto(data.genPorTipo);
    const totalTipos = parseFloat(
      gptNeto.reduce((s, r) => s + safeNum(r.mwh), 0).toFixed(2)
    );

    const rawGpt   = Array.isArray(data.genPorTipo) ? data.genPorTipo : [];
    const celMwh   = safeNum(rawGpt.find((r) => r.tipo === "Hidroeléctrica")?.mwh);
    const lageoMwh = safeNum(rawGpt.find((r) => r.tipo === "Geotérmica")?.mwh);
    const ineMwh   = safeNum(data.empresa?.ine);
    const celTotal = parseFloat((celMwh + lageoMwh + ineMwh).toFixed(2));
    const otrosMwh = parseFloat(Math.max(0, totalTipos - celTotal).toFixed(2));

    const filas = [
      { label: "CEL (G01)",   mwh: celMwh   },
      { label: "LAGEO (G05)", mwh: lageoMwh },
      { label: "INE (G08)",   mwh: ineMwh   },
      { label: "Otros",       mwh: otrosMwh },
    ];
    const total = totalTipos; // CEL + LAGEO + INE + Otros = igual al total por tipo de recurso
    const filasConDatos = filas.filter((f) => f.mwh > 0);

    const ROW_H3 = 0.28;
    const TABLE_Y3 = 0.88;
    const dataRows3 = filas.length + 1;
    const PIE_Y3 = TABLE_Y3 + tableHeight(dataRows3, ROW_H3) + 0.22;
    const PIE_H3 = Math.max(3.2, 7.3 - PIE_Y3);

    addTable(slide,
      ["Empresa", "MWh", "% Participación"],
      [
        ...filas.map((f) => [
          f.label,
          fmtNum(f.mwh),
          total > 0 ? `${((f.mwh / total) * 100).toFixed(1)}%` : "-",
        ]),
        ["TOTAL", fmtNum(total), "100.0%"],
      ],
      { x: 1.5, y: TABLE_Y3, w: 7.0, colW: [3.2, 2.0, 1.8], fontSize: 12, rowH: ROW_H3 },
      true
    );

    if (safeArr(filasConDatos)) {
      slide.addChart(pptx.ChartType.pie, [{
        name: "MWh",
        labels: filasConDatos.map((f) => f.label),
        values: cleanValues(filasConDatos.map((f) => f.mwh)),
      }], {
        x: 1.5, y: PIE_Y3, w: 7.0, h: PIE_H3,
        chartColors: filasConDatos.map((f) => COLOR_EMPRESA[f.label] || "546E7A"),
        showPercent: true,
        showLabel: true,
        showValue: false,
        dataLabelFontSize: 10,
        dataLabelFormatCode: "0.0%",
        showLegend: false,
      });
    }
  } catch (e) {
    slide.addText(`Error: ${e.message}`, { x: 0.5, y: 3.5, w: 9, h: 0.5, color: "CC0000", fontSize: 12 });
  }
}

// Slide 4 — Generación por Tipo: tabla horizontal arriba, pie centrado abajo
function slideGenPorTipo(pptx, data) {
  const slide = pptx.addSlide();
  addContentBg(slide);
  addTitle(slide, "Generación por Tipo de Recurso (MWh)");

  try {
    // Tipos en orden fijo; Biomasa siempre aparece en la tabla aunque sea 0.
    const TIPOS_FIJOS = ["Hidroeléctrica", "GRNC", "Geotérmica", "Biomasa", "Gas Natural", "Térmica Convencional"];
    const rawRows = Array.isArray(data.genPorTipo) ? data.genPorTipo : [];
    const sinIntercambios = rawRows.filter((r) => r.tipo !== "Importación" && r.tipo !== "Exportación");

    // Construir lista ordenada garantizando que todos los tipos fijos aparezcan.
    // "Sin clasificar" se excluye: en el Excel queda embebido en U49 (neto) y no
    // tiene fila propia, por lo que la PPT debe omitirlo también para que los
    // totales coincidan.
    const baseRows = TIPOS_FIJOS.map((tipo) => {
      const found = sinIntercambios.find((r) => r.tipo === tipo);
      return found || { tipo, mwh: 0, pct: 0 };
    });
    const extras = sinIntercambios.filter(
      (r) => !TIPOS_FIJOS.includes(r.tipo) && r.tipo !== "Sin clasificar"
    );
    const allRows = [...baseRows, ...extras];

    // Importación Neta: usar mercadoRegional (misma fuente que el Excel, col U49)
    const intercambioNeto = safeNum(data.mercadoRegional?.intercambio);
    if (intercambioNeto > 0) allRows.push({ tipo: "Importación Neta", mwh: intercambioNeto, pct: 0 });

    const total = allRows.reduce((s, r) => s + safeNum(r.mwh), 0);
    const gpt   = allRows.map((r) => ({
      ...r,
      pct: total > 0 ? (safeNum(r.mwh) / total) * 100 : 0,
    }));
    const gptPie = gpt.filter((r) => safeNum(r.mwh) > 0); // torta excluye ceros

    // Posición dinámica: la tabla puede tener entre 5 y 10 filas según los tipos activos
    const ROW_H4 = 0.26;
    const TABLE_Y4 = 0.88;
    const dataRows4 = gpt.length + 1; // +1 fila total
    const PIE_Y4 = TABLE_Y4 + tableHeight(dataRows4, ROW_H4) + 0.2;
    const PIE_H4 = Math.max(3.0, 7.3 - PIE_Y4);

    addTable(slide,
      ["Tipo de Recurso", "MWh", "% Participación"],
      [
        ...gpt.map((r) => [
          r.tipo,
          fmtNum(r.mwh),
          `${safeNum(r.pct).toFixed(1)}%`,
        ]),
        ["TOTAL", fmtNum(total), "100.0%"],
      ],
      { x: 1.5, y: TABLE_Y4, w: 7.0, colW: [3.2, 2.0, 1.8], fontSize: 11, rowH: ROW_H4 },
      true
    );

    if (safeArr(gptPie)) {
      slide.addChart(pptx.ChartType.pie, [{
        name: "MWh",
        labels: gptPie.map((r) => String(r.tipo || "")),
        values: cleanValues(gptPie.map((r) => r.mwh)),
      }], {
        x: 1.5, y: PIE_Y4, w: 7.0, h: PIE_H4,
        chartColors: gptPie.map((r) => COLOR_TIPO[r.tipo] || "546E7A"),
        showPercent: true,
        showLabel: true,
        showValue: false,
        dataLabelFontSize: 10,
        dataLabelFormatCode: "0.0%",
        showLegend: false,
      });
    }
  } catch (e) {
    slide.addText(`Error: ${e.message}`, { x: 0.5, y: 3.5, w: 9, h: 0.5, color: "CC0000", fontSize: 12 });
  }
}

// Slide 5 — CMO + Generación por Tipo y Hora (área apilada como el sistema)
function slideCmo(pptx, data) {
  const slide = pptx.addSlide();
  addContentBg(slide);
  addTitle(slide, "Costo Marginal de Operación  ·  Generación por Tipo y Hora");

  try {
    const cmo = data.cmo || {};
    // Tarjetas CMO más pequeñas (h=0.65) para que no tape el gráfico
    const cmoItems = [
      { label: "CMO Promedio", value: safeNum(cmo.prom) },
      { label: "CMO Mínimo",   value: safeNum(cmo.min)  },
      { label: "CMO Máximo",   value: safeNum(cmo.max)  },
    ];
    cmoItems.forEach((item, i) => {
      const x = 0.35 + i * 3.15;
      slide.addShape(pptx.ShapeType.roundRect, {
        x, y: 0.85, w: 3.0, h: 0.65,
        fill: { color: "DDEEFF" },
        line: { color: BLUE_H, pt: 1 },
        rectRadius: 0.06,
      });
      slide.addText(`${item.label}:  ${fmtNum(item.value)} US$/MWh`, {
        x, y: 0.85, w: 3.0, h: 0.65,
        align: "center", valign: "middle",
        fontSize: 13, bold: true, color: NAV, fontFace: "Calibri",
      });
    });

    // Gráfico de área apilada (igual que el sistema) + línea CMO en eje secundario
    const gph = safeArr(data.genPorTipoYHora)
      ? data.genPorTipoYHora.filter((s) => safeArr(s.datos))
      : [];
    const horas = Array.from({ length: 24 }, (_, i) => String(i + 1));

    // Valores CMO por hora (tomados de demanda.curva)
    const curva = safeArr(data.demanda?.curva) ? data.demanda.curva : [];
    const cmoValues = horas.map((_, i) => safeNum(curva[i]?.cmo));

    if (safeArr(gph)) {
      const seriesArea = gph.map((s) => ({
        name: String(s.tipo || ""),
        labels: horas,
        values: cleanValues(s.datos),
      }));
      const coloresArea = gph.map((s) => COLOR_TIPO[s.tipo] || "546E7A");

      try {
        // Intentar gráfico combo: área apilada + línea CMO en eje secundario
        slide.addChart(
          [
            {
              type: pptx.ChartType.area,
              data: seriesArea,
              options: {
                barGrouping: "stacked",
                chartColors: coloresArea,
              },
            },
            {
              type: pptx.ChartType.line,
              data: [{ name: "CMO (US$/MWh)", labels: horas, values: cmoValues }],
              options: {
                chartColors: ["1A237E"],
                lineDataSymbol: "diamond",
                lineDataSymbolSize: 4,
                secondaryValAxis: true,
                secondaryCatAxis: true,
              },
            },
          ],
          {
            x: 0.4, y: 1.68, w: 9.2, h: 5.1,
            valAxes: [
              { showValAxisTitle: true, valAxisTitle: "MWh", valAxisTitleFontSize: 11 },
              { showValAxisTitle: true, valAxisTitle: "US$/MWh", valAxisTitleFontSize: 11, valAxisTitleColor: "1A237E" },
            ],
            catAxes: [
              { catAxisLabelFontSize: 10, catAxisTitle: "Hora", catAxisTitleFontSize: 11 },
              { catAxisHide: true },
            ],
            legendPos: "b",
            showLegend: true,
            legendFontSize: 10,
          }
        );
      } catch {
        // Fallback: solo área apilada sin línea CMO
        slide.addChart(pptx.ChartType.area, seriesArea, {
          x: 0.4, y: 1.68, w: 9.2, h: 5.1,
          barGrouping: "stacked",
          chartColors: coloresArea,
          catAxisLabelFontSize: 10,
          valAxisLabelFontSize: 10,
          valAxisTitle: "MWh", showValAxisTitle: true,
          catAxisTitle: "Hora", showCatAxisTitle: true,
          legendPos: "b", showLegend: true, legendFontSize: 10,
        });
      }
    }
  } catch (e) {
    slide.addText(`Error: ${e.message}`, { x: 0.5, y: 4, w: 9, h: 0.5, color: "CC0000", fontSize: 12 });
  }
}

// Slide 6 — Demanda: tabla horizontal arriba, línea centrada abajo
function slideDemanda(pptx, data) {
  const slide = pptx.addSlide();
  addContentBg(slide);
  addTitle(slide, "Demanda (MWh)");

  try {
    const dem = data.demanda || {};
    const curva = safeArr(dem.curva) ? dem.curva : [];

    // Tabla horizontal centrada arriba
    addTable(slide,
      ["", "Promedio", "Mínimo", "Máximo"],
      [["Demanda (MWh)", fmtNum(dem.prom), fmtNum(dem.min), fmtNum(dem.max)]],
      { x: 1.0, y: 0.88, w: 8.0, colW: [2.4, 1.87, 1.87, 1.86], fontSize: 13 },
      false
    );

    // Línea grande centrada abajo
    if (safeArr(curva)) {
      slide.addChart(pptx.ChartType.line, [{
        name: "Demanda (MWh)",
        labels: curva.map((r) => `${r.hora ?? ""}:00`),
        values: cleanValues(curva.map((r) => r.totalMwh)),
      }], {
        x: 0.2, y: 1.55, w: 9.6, h: 5.7,
        lineDataSymbol: "circle",
        lineDataSymbolSize: 5,
        chartColors: ["1B5E20"],
        catAxisLabelFontSize: 11,
        valAxisLabelFontSize: 11,
        valAxisTitle: "MWh", showValAxisTitle: true, valAxisTitleFontSize: 12,
        catAxisTitle: "Hora", showCatAxisTitle: true, catAxisTitleFontSize: 12,
        showLegend: false,
      });
    }
  } catch (e) {
    slide.addText(`Error: ${e.message}`, { x: 0.5, y: 4, w: 9, h: 0.5, color: "CC0000", fontSize: 12 });
  }
}

// Slide 7 — Mantenimientos Programados
function slideMantenimientos(pptx, data) {
  const mants = data.mantenimientos;
  if (!safeArr(mants)) return; // si no hay mantenimientos, omite la slide

  const slide = pptx.addSlide();
  addContentBg(slide);
  addTitle(slide, "Mantenimientos Programados");

  try {
    // La tabla puede ser larga — usar fontSize más pequeño y rowH compacto
    const colW = [2.0, 1.8, 1.9, 1.55, 1.55, 1.5];
    const totalW = colW.reduce((a, b) => a + b, 0); // 10.3" → ajustar a 9.3"
    const scale = 9.3 / totalW;
    const colWAjustado = colW.map((c) => parseFloat((c * scale).toFixed(3)));

    addTable(slide,
      ["Operador", "Subestación", "Equipo", "Inicio", "Fin", "Tipo"],
      mants.map((m) => [m.operador, m.subestacion, m.equipo, m.inicio, m.fin, m.tipo]),
      { x: 0.35, y: 0.88, w: 9.3, colW: colWAjustado, fontSize: 10, rowH: 0.28 },
      false
    );
  } catch (e) {
    slide.addText(`Error: ${e.message}`, { x: 0.5, y: 4, w: 9, h: 0.5, color: "CC0000", fontSize: 12 });
  }
}

// Slide 8 — Variación de Niveles + Mercado Regional
function slideNivelesYMercado(pptx, data) {
  const slide = pptx.addSlide();
  addContentBg(slide);
  addTitle(slide, "Variación de Niveles (msnm)");

  try {
    const niveles = safeArr(data.niveles) ? data.niveles : [];

    addTable(slide,
      ["Central", "Nivel Inicial (msnm)", "Nivel Final (msnm)", "Variación (cm)"],
      niveles.map((n) => [
        (n.central || "").toUpperCase(),
        n.inicial != null ? safeNum(n.inicial).toFixed(2) : "-",
        n.final   != null ? safeNum(n.final).toFixed(2)   : "-",
        n.variacion != null
          ? (n.variacion < 0 ? `(${Math.abs(n.variacion)})` : `+${n.variacion}`)
          : "-",
      ]),
      { x: 0.35, y: 0.88, w: 9.3, colW: [2.3, 2.5, 2.5, 2.0], fontSize: 13 },
      false
    );

    slide.addText("Mercado Regional", {
      x: 0.35, y: 3.3, w: 9.3, h: 0.55,
      fontSize: 22, bold: true, color: NAV, fontFace: "Calibri", align: "center",
    });

    const mr = data.mercadoRegional || {};
    addTable(slide,
      ["Importación Total (MWh)", "Exportación Total (MWh)", "Intercambio Neto (MWh)", "% sobre Demanda"],
      [[
        fmtNum(mr.importacion),
        fmtNum(mr.exportacion),
        fmtNum(mr.intercambio),
        `${safeNum(mr.pct).toFixed(2)}%`,
      ]],
      { x: 0.35, y: 3.95, w: 9.3, colW: [2.5, 2.5, 2.5, 1.8], fontSize: 13 },
      false
    );
  } catch (e) {
    slide.addText(`Error: ${e.message}`, { x: 0.5, y: 4, w: 9, h: 0.5, color: "CC0000", fontSize: 12 });
  }
}

// Slide 8 — Clima
function slideClima(pptx, data, fecha) {
  if (!safeArr(data.clima)) return;

  const slide = pptx.addSlide();
  addContentBg(slide);

  try {
    const esHistorico = !!data.clima[0]?.esHistorico;
    addTitle(slide, esHistorico
      ? "Condiciones Climáticas Registradas en Centrales"
      : "Pronóstico Climático en Centrales"
    );

    slide.addText(fmtFecha(fecha), {
      x: 0.35, y: 0.78, w: 9.3, h: 0.28,
      fontSize: 12, color: "555555", fontFace: "Calibri", italic: true, align: "center",
    });

    addTable(slide,
      ["Central", "Condición", "T. Máx (°C)", "T. Mín (°C)", "Precip. (mm)", "Viento (km/h)"],
      data.clima.map((c) => [
        NOMBRE_CENTRAL_CLIMA[c.central] || String(c.central || ""),
        marnCondicion(c.nubosidad, c.precipitacion),
        c.tempMax != null ? safeNum(c.tempMax).toFixed(1) : "-",
        c.tempMin != null ? safeNum(c.tempMin).toFixed(1) : "-",
        c.precipitacion != null ? safeNum(c.precipitacion).toFixed(1) : "-",
        c.viento != null ? safeNum(c.viento).toFixed(0) : "-",
      ]),
      { x: 0.35, y: 1.12, w: 9.3, colW: [2.3, 2.2, 1.25, 1.25, 1.2, 1.1], fontSize: 13 },
      false
    );

    slide.addText(
      esHistorico ? "Fuente: Estaciones MARN/SNET" : "Fuente: MARN/SNET · Modelos numéricos",
      { x: 6.0, y: 7.05, w: 3.95, h: 0.3, fontSize: 9, color: "999999", align: "right", fontFace: "Calibri" }
    );
  } catch (e) {
    slide.addText(`Error: ${e.message}`, { x: 0.5, y: 4, w: 9, h: 0.5, color: "CC0000", fontSize: 12 });
  }
}

// Slide final — Contratapa (fondo corporativo con logo CEL grande centrado)
function slideContratapa(pptx) {
  const slide = pptx.addSlide();
  try { slide.background = { path: CONTRATAPA_PATH }; }
  catch { slide.background = { color: NAV }; }
}

// ─── Función principal ────────────────────────────────────────────────────────
async function generarPPT(fecha, data) {
  const pptx = new PptxGenJS();
  pptx.layout  = "LAYOUT_4x3";
  pptx.author  = "Gerencia Comercial - CEL";
  pptx.subject = `Resumen Programación Diaria ${fecha}`;
  pptx.title   = `Resumen Ejecutivo ${fecha}`;

  slidePortada(pptx, fecha);
  slideCentralesHidro(pptx, data);
  slideCelSubsidiarias(pptx, data);
  slideGenPorTipo(pptx, data);
  slideCmo(pptx, data);
  slideDemanda(pptx, data);
  slideMantenimientos(pptx, data);
  slideNivelesYMercado(pptx, data);
  slideClima(pptx, data, fecha);
  slideContratapa(pptx);

  return await pptx.write({ outputType: "nodebuffer" });
}

module.exports = { generarPPT };
