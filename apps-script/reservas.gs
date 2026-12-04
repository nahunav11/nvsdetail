/**
 * NVS. Mobile Detail — reservas automáticas (versión 2)
 *
 * - Guarda cada reserva de la página en la hoja "Turnos" de esta planilla.
 * - Le dice a la página qué turnos están ocupados.
 * - Te manda un mail cada vez que alguien reserva, cambia o cancela un turno.
 * - Los clientes pueden cambiar o cancelar su turno desde la página.
 *
 * Para liberar un turno a mano: en la columna "Estado" escribí "Cancelado".
 */

const HOJA = "Turnos";
const ZONA = "America/Argentina/Buenos_Aires";
const ENCABEZADOS = ["Creado", "Fecha", "Inicio", "Horarios ocupados", "Nombre", "Celular", "Dirección",
  "Vehículo", "Servicio", "Precio", "Comentarios", "Estado", "ID", "Clave"];
const C = { creado: 0, fecha: 1, inicio: 2, horas: 3, nombre: 4, tel: 5, dir: 6, veh: 7, serv: 8,
  precio: 9, notas: 10, estado: 11, id: 12, clave: 13 };

// Mail donde llegan los avisos. Vacío = el mail de la cuenta de Google dueña de esta planilla.
const MAIL_AVISOS = "";

function hoja_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(HOJA);
  if (!sh) {
    sh = ss.insertSheet(HOJA, 0);
    sh.appendRow(ENCABEZADOS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, ENCABEZADOS.length).setFontWeight("bold").setBackground("#f3f3f3");
  }
  return sh;
}

function texto_(v) {
  if (v instanceof Date) {
    return v.getFullYear() < 1901
      ? Utilities.formatDate(v, ZONA, "HH:mm")
      : Utilities.formatDate(v, ZONA, "yyyy-MM-dd");
  }
  return String(v == null ? "" : v).trim();
}

function cancelado_(fila) {
  return texto_(fila[C.estado]).toLowerCase().indexOf("cancelado") === 0;
}

function ocupados_(filas, sinId) {
  const out = {};
  for (let i = 1; i < filas.length; i++) {
    const f = filas[i];
    if (cancelado_(f) || (sinId && texto_(f[C.id]) === sinId)) continue;
    const fecha = texto_(f[C.fecha]);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(fecha)) continue;
    texto_(f[C.horas]).split(",").map(h => h.trim()).filter(h => /^\d{2}:\d{2}$/.test(h)).forEach(h => {
      (out[fecha] = out[fecha] || []).push(h);
    });
  }
  return out;
}

function buscar_(filas, id, clave) {
  if (!id || !clave) return -1;
  for (let i = 1; i < filas.length; i++) {
    if (texto_(filas[i][C.id]) === id && texto_(filas[i][C.clave]) === clave) return i;
  }
  return -1;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function corto_(v, max) {
  return String(v == null ? "" : v).slice(0, max || 300);
}

function datosTurno_(d) {
  const fecha = corto_(d.fecha, 10);
  const horas = Array.isArray(d.horas) ? d.horas.map(h => corto_(h, 5)).filter(h => /^\d{2}:\d{2}$/.test(h)) : [];
  if (!/^\d{4}-\d{2}-\d{2}$/.test(fecha) || !horas.length || horas.length > 6) return null;
  return {
    fecha: fecha, horas: horas, inicio: corto_(d.inicio, 5) || horas[0],
    nombre: corto_(d.nombre, 100), tel: corto_(d.tel, 40), dir: corto_(d.direccion, 200),
    veh: corto_(d.vehiculo, 40), serv: corto_(d.servicio, 80), precio: Number(d.precio) || "",
    notas: corto_(d.notas, 500)
  };
}

function filaDe_(t, estado, id, clave, creado) {
  // La comilla al principio hace que Sheets lo guarde como texto y no lo convierta
  return [creado || new Date(), "'" + t.fecha, "'" + t.inicio, "'" + t.horas.join(", "), t.nombre,
    "'" + t.tel, t.dir, t.veh, t.serv, t.precio, t.notas, estado, id, clave];
}

function fechaLinda_(ymd) {
  const p = ymd.split("-").map(Number);
  const dias = ["domingo", "lunes", "martes", "miércoles", "jueves", "viernes", "sábado"];
  const d = new Date(p[0], p[1] - 1, p[2]);
  return dias[d.getDay()] + " " + p[2] + "/" + p[1];
}

function avisar_(titulo, t, extra) {
  try {
    const to = MAIL_AVISOS || Session.getEffectiveUser().getEmail();
    if (!to) return;
    const tel = (t.tel || "").replace(/\D/g, "");
    const cuerpo = [
      titulo, "",
      "Turno: " + fechaLinda_(t.fecha) + " a las " + t.inicio,
      "Servicio: " + t.serv + " (" + t.veh + ")",
      "Precio: $" + (t.precio ? Number(t.precio).toLocaleString("es-AR") : "-"),
      "Cliente: " + t.nombre,
      "Celular: " + t.tel + (tel ? "  →  https://wa.me/549" + tel.replace(/^(54)?9?0?/, "") : ""),
      "Dirección: " + t.dir,
      t.notas ? "Comentarios: " + t.notas : "",
      extra || "", "",
      "Planilla: " + SpreadsheetApp.getActiveSpreadsheet().getUrl()
    ].filter(x => x !== "").join("\n");
    MailApp.sendEmail(to, titulo + " · " + fechaLinda_(t.fecha) + " " + t.inicio + " · " + t.nombre, cuerpo);
  } catch (err) {
    console.error(err);
  }
}

function doGet() {
  return json_({ ocupados: ocupados_(hoja_().getDataRange().getValues()) });
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, reason: "datos" }); }
  const accion = d.action || "create";

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = hoja_();
    const filas = sh.getDataRange().getValues();

    if (accion === "cancel") {
      const i = buscar_(filas, corto_(d.id, 20), corto_(d.token, 60));
      if (i < 0) return json_({ ok: false, reason: "noexiste" });
      if (!cancelado_(filas[i])) {
        sh.getRange(i + 1, C.estado + 1).setValue("Cancelado por el cliente");
        const f = filas[i];
        avisar_("❌ Turno cancelado", {
          fecha: texto_(f[C.fecha]), inicio: texto_(f[C.inicio]), nombre: f[C.nombre], tel: texto_(f[C.tel]),
          dir: f[C.dir], veh: f[C.veh], serv: f[C.serv], precio: f[C.precio], notas: f[C.notas]
        });
      }
      return json_({ ok: true });
    }

    const t = datosTurno_(d);
    if (!t) return json_({ ok: false, reason: "datos" });

    if (accion === "edit") {
      const id = corto_(d.id, 20), clave = corto_(d.token, 60);
      const i = buscar_(filas, id, clave);
      if (i < 0 || cancelado_(filas[i])) return json_({ ok: false, reason: "noexiste" });
      const ocup = ocupados_(filas, id);
      if (t.horas.some(h => (ocup[t.fecha] || []).includes(h))) return json_({ ok: false, reason: "ocupado", ocupados: ocup });
      const antes = fechaLinda_(texto_(filas[i][C.fecha])) + " " + texto_(filas[i][C.inicio]);
      sh.getRange(i + 1, 1, 1, ENCABEZADOS.length).setValues([filaDe_(t, "Pendiente (modificado)", id, clave, filas[i][C.creado])]);
      avisar_("✏️ Turno modificado", t, "Antes era: " + antes);
      return json_({ ok: true, id: id, token: clave });
    }

    // Reserva nueva
    const ocup = ocupados_(filas);
    if (t.horas.some(h => (ocup[t.fecha] || []).includes(h))) return json_({ ok: false, reason: "ocupado", ocupados: ocup });
    const id = Utilities.getUuid().slice(0, 8);
    const clave = Utilities.getUuid();
    sh.appendRow(filaDe_(t, "Pendiente", id, clave));
    avisar_("🚗 Nuevo turno", t);
    return json_({ ok: true, id: id, token: clave });
  } finally {
    lock.releaseLock();
  }
}
