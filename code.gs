/**
 * Registro de checklist VEX -> Google Sheets
 * Pegar en: Extensiones > Apps Script (desde la hoja de cálculo)
 */
const SHEET_NAME = "Hoja 1";
const HEADERS = ["Fecha", "Hora exacta", "Equipo", "Match", "Alianza", "Tarea", "Estado"];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const data = JSON.parse(e.postData.contents);
    const events = Array.isArray(data) ? data : [data];

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) sheet = ss.insertSheet(SHEET_NAME);

    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, HEADERS.length)
        .setValues([HEADERS])
        .setFontWeight("bold")
        .setBackground("#e11d48")
        .setFontColor("#ffffff");
      sheet.setFrozenRows(1);
    }

    const rows = events.map(ev => [
      ev.fecha, ev.hora, ev.equipo, ev.match, ev.alianza, ev.tarea, ev.estado
    ]);

    const start = sheet.getLastRow() + 1;
    // Formato texto para que Sheets no altere fecha/hora ni "Q-12"
    sheet.getRange(start, 1, rows.length, HEADERS.length)
      .setNumberFormat("@")
      .setValues(rows);

    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

// Para probar abriendo la URL en el navegador
function doGet() {
  return ContentService.createTextOutput("Webhook VEX activo ✔");
}
