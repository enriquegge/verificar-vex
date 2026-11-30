/**
 * Registro de checklist VEX -> Google Sheets
 * Pegar en: Extensiones > Apps Script (desde la hoja de cálculo)
 */
const SHEET_NAME = "Hoja 1";

// OPCIONAL: si el script NO fue creado desde la hoja (Extensiones > Apps Script),
// pega aquí el ID de tu Google Sheets. Es la parte larga de la URL de la hoja:
// https://docs.google.com/spreadsheets/d/ESTE_ES_EL_ID/edit
const SPREADSHEET_ID = "";
const HEADERS = ["Fecha", "Hora exacta", "Equipo", "Match", "Alianza", "Tarea", "Estado", "Responsable"];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    Logger.log("Recibido: " + e.postData.contents);
    const data = JSON.parse(e.postData.contents);
    const events = Array.isArray(data) ? data : [data];

    const ss = SPREADSHEET_ID
      ? SpreadsheetApp.openById(SPREADSHEET_ID)
      : SpreadsheetApp.getActiveSpreadsheet();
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
      ev.fecha, ev.hora, ev.equipo, ev.match, ev.alianza, ev.tarea, ev.estado, ev.responsable || "—"
    ]);

    const start = sheet.getLastRow() + 1;
    // Formato texto para que Sheets no altere fecha/hora ni "Q-12"
    sheet.getRange(start, 1, rows.length, HEADERS.length)
      .setNumberFormat("@")
      .setValues(rows);

    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    Logger.log("ERROR: " + err + " | " + (err.stack || ""));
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

/**
 * PRUEBA: selecciona "probar" en el menú de funciones del editor y pulsa "Ejecutar".
 * Sirve para autorizar permisos y confirmar que el script puede escribir en la hoja.
 */
function probar() {
  const fake = {
    postData: { contents: JSON.stringify({
      fecha: "01/01/2026", hora: "12:00:00.000", equipo: "PRUEBA",
      match: "Q-0", alianza: "ROJA", tarea: "Fila de prueba", estado: "Verificado", responsable: "Prueba"
    }) }
  };
  const out = doPost(fake).getContent();
  Logger.log("Resultado: " + out);
  const ss = SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  Logger.log("Hoja usada: " + ss.getName() + " | " + ss.getUrl());
}
// Para probar abriendo la URL en el navegador
function doGet() {
  return ContentService.createTextOutput("Webhook VEX activo ✔");
}
