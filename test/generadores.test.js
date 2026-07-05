/**
 * Prueba local de los generadores de Excel y PowerPoint con datos ficticios
 * (no requiere Oracle ni red). Ejecutar: npm run test:generadores
 *
 * Escribe los archivos en test/out/ para revisión visual.
 */
const fs = require("fs");
const path = require("path");
const { generarXLS } = require("../src/core/generarXLS");
const { generarPPT } = require("../src/core/generarPPT");

const HIDRO_UNIDADES = [
  "guaj-u1","cgra-g1",
  "5nov-u1","5nov-u2","5nov-u3","5nov-u4","5nov-u5","5nov-u6","5nov-u7",
  "15se-g1","3feb-g1",
];

function curva() {
  return Array.from({ length: 24 }, (_, h) => ({
    hora: h,
    totalMwh: 700 + 200 * Math.sin((h / 24) * Math.PI * 2) + h,
    cmo: 80 + 30 * Math.sin((h / 24) * Math.PI * 2 + 1),
  }));
}

const data = {
  cmo: { prom: 92.1234, min: 61.5, max: 128.9 },
  demanda: { curva: curva(), prom: 705.5, min: 480.2, max: 910.7 },
  genPorTipo: [
    { tipo: "Hidroeléctrica", mwh: 5200.5, pct: 32 },
    { tipo: "Geotérmica", mwh: 3400.25, pct: 21 },
    { tipo: "GRNC", mwh: 2500.1, pct: 15 },
    { tipo: "Biomasa", mwh: 1200, pct: 7 },
    { tipo: "Gas Natural", mwh: 2100, pct: 13 },
    { tipo: "Térmica Convencional", mwh: 800, pct: 5 },
    { tipo: "Importación", mwh: 1300, pct: 8 },
    { tipo: "Exportación", mwh: -150, pct: -1 },
  ],
  genPorTipoYHora: [
    "Geotérmica","Hidroeléctrica","GRNC","Biomasa","Importación","Gas Natural","Térmica Convencional",
  ].map((tipo, i) => ({
    tipo,
    datos: Array.from({ length: 24 }, (_, h) => 50 + 30 * Math.abs(Math.sin(h / 3 + i))),
  })),
  genHidroCentral: [
    { central: "Guajoyo", mwh: 350.2 },
    { central: "Cerrón Grande", mwh: 1500.8 },
    { central: "5 De Noviembre", mwh: 1800.4 },
    { central: "15 de Septiembre", mwh: 1200.6 },
    { central: "3 de Febrero", mwh: 348.5 },
  ],
  genHidroUnidadHora: Object.fromEntries(
    HIDRO_UNIDADES.map((u, i) => [
      u,
      Array.from({ length: 24 }, (_, h) => parseFloat((10 + 5 * Math.sin(h / 4 + i)).toFixed(2))),
    ])
  ),
  empresa: { cel: 5200.5, lageo: 3400.25, ine: 950.3, otros: 6300, total: 15851.05 },
  niveles: [
    { central: "guaj", inicial: 427.5, final: 427.2, variacion: -30 },
    { central: "cgra", inicial: 241.8, final: 241.9, variacion: 10 },
    { central: "5nov", inicial: 180.1, final: 180.1, variacion: 0 },
    { central: "15se", inicial: 48.9, final: 48.7, variacion: -20 },
    { central: "3feb", inicial: 30.2, final: 30.3, variacion: 10 },
  ],
  mercadoRegional: { importacion: 1300, exportacion: 150, intercambio: 1150, pct: 7.25 },
  mantenimientos: [
    { operador: "ETESAL", subestacion: "Nejapa", equipo: "L-NEJ-SOY", inicio: "01/07/2026 08:00", fin: "01/07/2026 16:00", tipo: "Programado" },
    { operador: "CEL", subestacion: "5 de Noviembre", equipo: "U-3", inicio: "01/07/2026 06:00", fin: "02/07/2026 18:00", tipo: "Mayor" },
  ],
  caudales: [
    { central: "guaj", caudal: 12.5 },
    { central: "cgra", caudal: 210.7 },
    { central: "5nov", caudal: 245.1 },
    { central: "15se", caudal: 260.9 },
    { central: "3feb", caudal: null },
  ],
  clima: [
    { central: "CH_GUA", fecha: "2026-07-06", tempMax: 33.1, tempMin: 22.4, precipitacion: 4.2, viento: 18, nubosidad: 60, esHistorico: false },
    { central: "CH_CRG", fecha: "2026-07-06", tempMax: 34.0, tempMin: 23.0, precipitacion: 0.4, viento: 12, nubosidad: 30, esHistorico: false },
  ],
};

(async () => {
  const outDir = path.join(__dirname, "out");
  fs.mkdirSync(outDir, { recursive: true });
  const fecha = "2026-07-06";

  const xls = await generarXLS(fecha, data);
  if (!xls || xls.length < 10000) throw new Error("Excel demasiado pequeño");
  fs.writeFileSync(path.join(outDir, `Resumen_ProgDiaria_${fecha}.xlsx`), xls);
  console.log(`✓ Excel generado (${(xls.length / 1024).toFixed(1)} KB)`);

  const ppt = await generarPPT(fecha, data);
  if (!ppt || ppt.length < 10000) throw new Error("PPT demasiado pequeño");
  fs.writeFileSync(path.join(outDir, `Resumen_ProgDiaria_${fecha}.pptx`), ppt);
  console.log(`✓ PowerPoint generado (${(ppt.length / 1024).toFixed(1)} KB)`);

  console.log(`Archivos en ${outDir}`);
})().catch((e) => {
  console.error("✗ Falló:", e);
  process.exit(1);
});
