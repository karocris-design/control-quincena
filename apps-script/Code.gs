// Control de Quincena — Sincronización en la nube (Google Apps Script)
// Pega este código en tu Google Sheet: Extensiones -> Apps Script -> Guardar -> Implementar -> Nueva implementación -> Aplicación web
// Ejecutar como: Yo | Quién tiene acceso: Cualquier persona

const SECRET_PIN = '1234'; // Cambia este PIN por el que tú prefieras (úsalo igual en la app)
const SHEET_NAME = 'Sync';

function getSyncSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.getRange('A1:B1').setValues([['updatedAt', 'payload']]);
  }
  return sh;
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const pin = (e && e.parameter && e.parameter.pin) ? String(e.parameter.pin) : '';
    if (pin !== SECRET_PIN) {
      return jsonOut_({ ok: false, error: 'PIN incorrecto' });
    }
    const sh = getSyncSheet_();
    const updatedAt = Number(sh.getRange('A2').getValue()) || 0;
    const raw = sh.getRange('B2').getValue();
    const data = raw ? JSON.parse(String(raw)) : null;
    return jsonOut_({ ok: true, updatedAt: updatedAt, data: data });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    if (String(body.pin || '') !== SECRET_PIN) {
      return jsonOut_({ ok: false, error: 'PIN incorrecto' });
    }
    const data = body.data;
    if (!data || !data.quincenas) {
      return jsonOut_({ ok: false, error: 'Datos inválidos' });
    }
    const now = Number(data.updatedAt) || Date.now();
    data.updatedAt = now;
    const sh = getSyncSheet_();
    sh.getRange('A2:B2').setValues([[now, JSON.stringify(data)]]);
    return jsonOut_({ ok: true, updatedAt: now });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}
