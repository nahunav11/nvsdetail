/**
 * NVS. Mobile Detail — reservas automáticas
 *
 * Guarda cada reserva de la página en esta planilla y le dice a la página
 * qué turnos están ocupados, para que nadie reserve un horario tomado.
 *
 * Para liberar un turno: en la columna "Estado" de esa fila escribí "Cancelado".
 */

const HOJA = "Reservas";
const ZONA = "America/Argentina/Buenos_Aires";
const ENCABEZADOS = ["Creado", "Fecha", "Inicio", "Horarios ocupados", "Nombre", "Celular", "Mail",
  "Dirección", "Vehículo", "Servicio", "Adicionales", "Precio", "Comentarios", "Estado"];

function hoja_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(HOJA);
  if (!sh) {
    sh = ss.insertSheet(HOJA);
    sh.appendRow(ENCABEZADOS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, ENCABEZADOS.length).setFontWeight("bold").setBackground("#f3f3f3");
  }
  return sh;
}

function texto_(v) {
  if (v instanceof Date) {
    // Fechas y horas que Sheets haya convertido solas
    return v.getFullYear() < 1901
      ? Utilities.formatDate(v, ZONA, "HH:mm")
      : Utilities.formatDate(v, ZONA, "yyyy-MM-dd");
  }
  return String(v || "").trim();
}

function ocupados_() {
  const filas = hoja_().getDataRange().getValues();
  const out = {};
  for (let i = 1; i < filas.length; i++) {
    const f = filas[i];
    if (texto_(f[13]).toLowerCase() === "cancelado") continue;
    const fecha = texto_(f[1]);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(fecha)) continue;
    texto_(f[3]).split(",").map(h => h.trim()).filter(h => /^\d{2}:\d{2}$/.test(h)).forEach(h => {
      (out[fecha] = out[fecha] || []).push(h);
    });
  }
  return out;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function corto_(v, max) {
  return String(v == null ? "" : v).slice(0, max || 300);
}

function doGet() {
  return json_({ ocupados: ocupados_() });
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, reason: "datos" }); }

  const fecha = corto_(d.fecha, 10);
  const horas = Array.isArray(d.horas) ? d.horas.map(h => corto_(h, 5)).filter(h => /^\d{2}:\d{2}$/.test(h)) : [];
  if (!/^\d{4}-\d{2}-\d{2}$/.test(fecha) || !horas.length || horas.length > 6) return json_({ ok: false, reason: "datos" });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ocup = ocupados_();
    const tomados = ocup[fecha] || [];
    if (horas.some(h => tomados.includes(h))) return json_({ ok: false, reason: "ocupado", ocupados: ocup });

    // La comilla al principio hace que Sheets lo guarde como texto y no lo convierta
    hoja_().appendRow([
      new Date(), "'" + fecha, "'" + corto_(d.inicio, 5), "'" + horas.join(", "),
      corto_(d.nombre, 100), "'" + corto_(d.tel, 40), corto_(d.mail, 120), corto_(d.direccion, 200),
      corto_(d.vehiculo, 40), corto_(d.servicio, 80), corto_(d.adicionales, 300),
      Number(d.precio) || "", corto_(d.notas, 500), "Pendiente"
    ]);
    return json_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
