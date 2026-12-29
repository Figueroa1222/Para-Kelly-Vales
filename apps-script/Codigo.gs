/**
 * Vales de amor: guarda cada reclamo en esta hoja de cálculo y avisa por correo.
 * Se pega en Extensiones > Apps Script de la hoja y se implementa como aplicación web
 * (Ejecutar como: yo · Quién tiene acceso: cualquier persona).
 */
const HOJA = 'Reclamos';
const ZONA = 'America/Guayaquil';
const VALES = ['cena', 'cita', 'maraton', 'cocteles', 'desayuno', 'escapada', 'atardecer',
  'recuerdo', 'primera', 'anillo', 'libre1', 'libre2'];

const ID_HOJA = '1SlC8AB-41zKhrTGLcdn_8keKMumQsNEgOWm-ZVwqRQ8';

function libro_() {
  return SpreadsheetApp.openById(ID_HOJA);
}

function hoja_() {
  const libro = libro_();
  let hoja = libro.getSheetByName(HOJA);
  if (!hoja) {
    hoja = libro.insertSheet(HOJA);
    hoja.appendRow(['Recibido', 'Acción', 'Vale', 'Título', 'Fecha del reclamo', 'Fecha (ISO)', 'Dispositivo']);
    hoja.setFrozenRows(1);
  }
  if (hoja.getRange(1, 8).getValue() === '') hoja.getRange(1, 8).setValue('Pedido');
  return hoja;
}

function json_(dato) {
  return ContentService.createTextOutput(JSON.stringify(dato)).setMimeType(ContentService.MimeType.JSON);
}

/** Texto seguro para una celda: recortado y sin que la hoja lo lea como fórmula. */
function texto_(valor, max) {
  const t = String(valor == null ? '' : valor).slice(0, max);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

/** Estado actual: la última acción de cada vale decide si está reclamado. */
function estado_() {
  const filas = hoja_().getDataRange().getValues().slice(1);
  const reclamados = {}, pedidos = {};
  filas.forEach(function (f) {
    const accion = f[1], id = f[2], iso = f[5];
    if (VALES.indexOf(id) < 0) return;
    if (accion === 'reclamar') { reclamados[id] = String(iso); pedidos[id] = String(f[7] == null ? '' : f[7]); }
    else if (accion === 'quitar') { delete reclamados[id]; delete pedidos[id]; }
  });
  return { reclamados: reclamados, pedidos: pedidos };
}

function doGet() {
  const e_ = estado_();
  return json_({ ok: true, reclamados: e_.reclamados, pedidos: e_.pedidos });
}

function doPost(e) {
  const candado = LockService.getScriptLock();
  try {
    candado.waitLock(20000);
    const d = JSON.parse(e.postData.contents);
    if (VALES.indexOf(d.id) < 0 || (d.accion !== 'reclamar' && d.accion !== 'quitar')) {
      return json_({ ok: false, error: 'datos no válidos' });
    }
    const cuando = new Date(d.fecha);
    if (isNaN(cuando.getTime())) return json_({ ok: false, error: 'fecha no válida' });

    const ya = estado_().reclamados;
    if (d.accion === 'reclamar' && !ya[d.id]) {
      const dia = Utilities.formatDate(cuando, ZONA, 'yyyy-MM-dd');
      const otroHoy = Object.keys(ya).some(function (k) {
        return Utilities.formatDate(new Date(ya[k]), ZONA, 'yyyy-MM-dd') === dia;
      });
      if (otroHoy) return json_({ ok: false, error: 'uno_por_dia' });
    }
    if (d.accion === 'quitar' && ya[d.id] && Date.now() - new Date(ya[d.id]).getTime() > 15 * 60 * 1000) {
      return json_({ ok: false, error: 'tarde' });
    }
    const repetido = d.accion === 'reclamar' ? ya[d.id] === cuando.toISOString() : !ya[d.id];
    if (!repetido) {
      const legible = Utilities.formatDate(cuando, ZONA, 'dd/MM/yyyy HH:mm');
      const titulo = texto_(d.titulo, 80);
      const pedido = d.accion === 'reclamar' ? texto_(d.pedido, 300) : '';
      hoja_().appendRow([Utilities.formatDate(new Date(), ZONA, 'dd/MM/yyyy HH:mm:ss'), d.accion, d.id, titulo, legible, cuando.toISOString(), texto_(d.dispositivo, 200), pedido]);
      try {
        const asunto = d.accion === 'reclamar' ? 'Kelly reclamó un vale: ' + titulo : 'Se quitó el reclamo de: ' + titulo;
        MailApp.sendEmail(Session.getEffectiveUser().getEmail(), asunto,
          'Vale: ' + titulo + '\nAcción: ' + d.accion + '\nFecha: ' + legible + (pedido ? '\nPidió: ' + pedido : '') + '\n\nHoja: ' + libro_().getUrl());
      } catch (err) {
        // El reclamo ya quedó guardado; si falla el correo no se pierde nada.
      }
    }
    const fin = estado_();
    return json_({ ok: true, reclamados: fin.reclamados, pedidos: fin.pedidos });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    candado.releaseLock();
  }
}
