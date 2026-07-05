/* Lógica de la interfaz. Toda la generación corre en el proceso main;
   aquí solo se capturan parámetros y se pinta el progreso/resultado. */

const $ = (id) => document.getElementById(id);

const PASOS = [
  { id: "conexion",        texto: "Conectando con la base de datos de la UT" },
  { id: "despacho",        texto: "Consultando despacho programado y CMO" },
  { id: "niveles",         texto: "Consultando niveles de embalse" },
  { id: "mantenimientos",  texto: "Consultando mantenimientos programados" },
  { id: "caudales",        texto: "Consultando caudales pronosticados" },
  { id: "calculos",        texto: "Calculando indicadores del resumen" },
  { id: "xlsx",            texto: "Generando Excel" },
  { id: "pptx",            texto: "Generando PowerPoint" },
];

// ─── Inicialización ───────────────────────────────────────────────────────────

function fechaLocalISO(d) {
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, "0");
  const dd = String(d.getDate()).padStart(2, "0");
  return `${y}-${m}-${dd}`;
}

async function init() {
  // Fecha por defecto: mañana (igual que el job del servidor)
  const manana = new Date();
  manana.setDate(manana.getDate() + 1);
  $("fecha").value = fechaLocalISO(manana);
  actualizarAyudaFecha();
  $("fecha").addEventListener("change", actualizarAyudaFecha);

  const s = await window.api.getSettings();
  $("usuario").value = s.usuario;
  $("carpeta").value = s.carpeta;
  $("connect-string").value = s.connectString;
  $("mongo-url").value = s.mongoUrl;

  refrescarCatalogo();
}

function actualizarAyudaFecha() {
  const v = $("fecha").value;
  if (!v) return ($("fecha-ayuda").textContent = "");
  const hoy = fechaLocalISO(new Date());
  const manana = new Date();
  manana.setDate(manana.getDate() + 1);
  let nota = "";
  if (v === fechaLocalISO(manana)) nota = "Mañana — programación del día siguiente (uso normal).";
  else if (v === hoy) nota = "Hoy — programación vigente.";
  else if (v < hoy) nota = "Fecha pasada — se usarán datos históricos.";
  $("fecha-ayuda").textContent = nota;
}

async function refrescarCatalogo() {
  const info = await window.api.catalogoInfo();
  const el = $("catalogo-info");
  if (info.count === 0) {
    el.innerHTML = "⚠️ Sin catálogo cargado — los equipos no hidro pueden salir como «Sin clasificar».";
  } else {
    const fecha = info.actualizado ? new Date(info.actualizado).toLocaleDateString("es-SV") : "s/f";
    el.textContent = `${info.count} equipos · origen: ${info.origen} · actualizado: ${fecha}`;
  }
}

// ─── Helpers de vistas ────────────────────────────────────────────────────────

function mostrarVista(nombre) {
  ["form", "progreso", "resultado"].forEach((v) =>
    $(`vista-${v}`).classList.toggle("oculto", v !== nombre)
  );
}

function alerta(tipo, msg) {
  const el = $("alerta");
  if (!msg) return el.classList.add("oculto");
  el.className = `alerta ${tipo}`;
  el.textContent = msg;
  el.classList.remove("oculto");
}

// ─── Progreso ─────────────────────────────────────────────────────────────────

function pintarPasos(genXls, genPpt) {
  const ul = $("pasos");
  ul.innerHTML = "";
  for (const p of PASOS) {
    if (p.id === "xlsx" && !genXls) continue;
    if (p.id === "pptx" && !genPpt) continue;
    const li = document.createElement("li");
    li.className = "paso";
    li.id = `paso-${p.id}`;
    li.innerHTML = `<span class="icono">✓</span><span>${p.texto}</span>`;
    ul.appendChild(li);
  }
}

function marcarPaso(etapa) {
  const orden = PASOS.map((p) => p.id);
  const idx = orden.indexOf(etapa);
  for (const p of PASOS) {
    const li = $(`paso-${p.id}`);
    if (!li) continue;
    const i = orden.indexOf(p.id);
    li.className = "paso" + (i < idx || etapa === "listo" ? " hecho" : i === idx ? " activo" : "");
  }
}

window.api.onProgreso(({ etapa }) => marcarPaso(etapa));

// ─── Resultado ────────────────────────────────────────────────────────────────

const ICONO = { excel: "📊", powerpoint: "📽" };

function pintarResultado(res, fecha) {
  const header = $("resultado-header");
  const lista = $("resultado-archivos");
  const avisos = $("resultado-avisos");
  lista.innerHTML = "";
  avisos.innerHTML = "";

  if (res.ok) {
    header.innerHTML = `
      <div class="resultado-titulo">
        <div class="badge ok">✅</div>
        <div><h2>Resumen generado</h2>
        <p class="hint">Programación diaria del ${fecha}</p></div>
      </div>`;
    for (const a of res.archivos) {
      const div = document.createElement("div");
      div.className = "archivo";
      div.innerHTML = `
        <span class="archivo-icono">${ICONO[a.tipo] || "📄"}</span>
        <span class="archivo-nombre">${a.nombre}</span>
        <button class="btn primario" data-accion="abrir">Abrir</button>
        <button class="btn ghost" data-accion="mostrar">Ver en carpeta</button>`;
      div.querySelector('[data-accion="abrir"]').onclick = () => window.api.abrirArchivo(a.path);
      div.querySelector('[data-accion="mostrar"]').onclick = () => window.api.mostrarArchivo(a.path);
      lista.appendChild(div);
    }
    for (const msg of res.avisos || []) {
      const d = document.createElement("div");
      d.className = "alerta aviso";
      d.textContent = msg;
      avisos.appendChild(d);
    }
  } else {
    header.innerHTML = `
      <div class="resultado-titulo">
        <div class="badge error">${res.sinDatos ? "🕐" : "❌"}</div>
        <div><h2>${res.sinDatos ? "Sin datos todavía" : "No se pudo generar"}</h2></div>
      </div>
      <div class="alerta error" style="margin-top:14px">${res.error}</div>`;
  }
  mostrarVista("resultado");
}

// ─── Eventos ──────────────────────────────────────────────────────────────────

$("btn-carpeta").onclick = async () => {
  const c = await window.api.elegirCarpeta();
  if (c) {
    $("carpeta").value = c;
    window.api.saveSettings({ carpeta: c });
  }
};

$("btn-ver").onclick = () => {
  const p = $("password");
  p.type = p.type === "password" ? "text" : "password";
};

$("btn-probar").onclick = async () => {
  const usuario = $("usuario").value.trim();
  const password = $("password").value;
  if (!usuario || !password) return alerta("error", "Ingrese usuario y contraseña de la UT.");
  alerta("aviso", "Probando conexión con la UT…");
  $("btn-probar").disabled = true;
  const r = await window.api.probarConexion({
    usuario, password,
    connectString: $("connect-string").value.trim() || undefined,
  });
  $("btn-probar").disabled = false;
  if (r.ok) alerta("ok", "✓ Conexión exitosa con la base de datos de la UT.");
  else alerta("error", r.error);
};

$("btn-cat-actualizar").onclick = async () => {
  const mongoUrl = $("mongo-url").value.trim();
  if (!mongoUrl) return alerta("error", "Ingrese la URL de MongoDB en Opciones avanzadas.");
  window.api.saveSettings({ mongoUrl });
  alerta("aviso", "Descargando catálogo desde MongoDB…");
  $("btn-cat-actualizar").disabled = true;
  const r = await window.api.catalogoActualizar({ mongoUrl });
  $("btn-cat-actualizar").disabled = false;
  if (r.ok) {
    alerta("ok", `✓ Catálogo actualizado: ${r.count} equipos.`);
    refrescarCatalogo();
  } else alerta("error", `No se pudo actualizar el catálogo: ${r.error}`);
};

$("btn-cat-importar").onclick = async () => {
  const r = await window.api.catalogoImportar();
  if (r.cancelado) return;
  if (r.ok) {
    alerta("ok", `✓ Catálogo importado: ${r.count} equipos.`);
    refrescarCatalogo();
  } else alerta("error", r.error);
};

$("btn-volver").onclick = () => {
  alerta();
  mostrarVista("form");
};

$("form").onsubmit = async (e) => {
  e.preventDefault();
  alerta();

  const fecha = $("fecha").value;
  const usuario = $("usuario").value.trim();
  const password = $("password").value;
  const carpeta = $("carpeta").value;
  const genXls = $("gen-xls").checked;
  const genPpt = $("gen-ppt").checked;

  if (!genXls && !genPpt) return alerta("error", "Seleccione al menos un formato (Excel o PowerPoint).");
  if (!usuario || !password) return alerta("error", "Ingrese usuario y contraseña de la UT.");

  window.api.saveSettings({
    usuario,
    carpeta,
    connectString: $("connect-string").value.trim(),
  });

  $("progreso-fecha").textContent = `Resumen de programación diaria — ${fecha}`;
  pintarPasos(genXls, genPpt);
  marcarPaso("conexion");
  mostrarVista("progreso");

  const res = await window.api.generar({
    fecha, usuario, password, carpeta, genXls, genPpt,
    connectString: $("connect-string").value.trim() || undefined,
  });

  pintarResultado(res, fecha);
};

init();
