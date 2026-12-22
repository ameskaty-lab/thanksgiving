// Get Strong Challenge family log: Google Apps Script for the sheet
// "Get Strong Challenge 2027 Log". Paste this into Extensions > Apps Script
// from inside that sheet, then deploy it as a web app.

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName("Sheet1") || ss.getSheets()[0];
}

function clean_(v, max) {
  let s = String(v == null ? "" : v).replace(/\s+/g, " ").trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s; // keep the sheet from treating it as a formula
  return s;
}

function dateText_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), "yyyy-MM-dd");
  return String(v || "");
}

function rows_() {
  const values = sheet_().getDataRange().getValues();
  return values.slice(1).filter(r => r[0]).map(r => ({
    id: String(r[0]),
    at: r[1] instanceof Date ? r[1].toISOString() : String(r[1] || ""),
    date: dateText_(r[2]),
    name: String(r[3] || "").replace(/^'/, ""),
    workout: String(r[4] || ""),
    note: String(r[5] || "").replace(/^'/, ""),
    exercises: String(r[6] || "").replace(/^'/, "")
  }));
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return out_({ ok: true, rows: rows_() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const sh = sheet_();
    if (body.action === "delete") {
      const id = String(body.id || "");
      const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
      for (let i = ids.length - 1; i >= 1; i--) {
        if (String(ids[i][0]) === id) { sh.deleteRow(i + 1); break; }
      }
      return out_({ ok: true, rows: rows_() });
    }
    const name = clean_(body.name, 40);
    const workout = clean_(body.workout, 80);
    const date = /^\d{4}-\d{2}-\d{2}$/.test(String(body.date || "")) ? String(body.date) : "";
    if (!name || !workout || !date) return out_({ ok: false, error: "missing name, workout or date" });
    const id = clean_(body.id, 40) || Utilities.getUuid();
    if (sh.getRange(1, 7).getValue() === "") sh.getRange(1, 7).setValue("exercises");
    sh.getRange(sh.getLastRow() + 1, 1, 1, 7).setNumberFormats([["@", "@", "@", "@", "@", "@", "@"]])
      .setValues([[id, new Date().toISOString(), date, name, workout, clean_(body.note, 200), clean_(body.exercises, 400)]]);
    return out_({ ok: true, rows: rows_() });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}
