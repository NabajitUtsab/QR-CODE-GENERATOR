// ==========================================
// Order Sticker QR  ->  Google Sheet (one tab per day)
// ==========================================
const SECRET = "CHANGE_THIS_SECRET";   // must match SHEET_CONFIG.secret in script.js

// Same order as FIELDS in script.js, then Saved Date, Saved Time and Section
const HEADERS = [
  "Buyer Name", "A/C Name", "4H Work Order No", "Item Description", "GSM", "Dia",
  "Color", "Batch/Lot No", "Size", "Shade/Art No", "Style No", "P/O No",
  "Supplier Name", "Received Date", "Received Quantity", "Location", "File No",
  "Saved Date", "Saved Time", "Section"
];

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const data = JSON.parse(e.postData.contents);

    if (data.secret !== SECRET) return out({ ok: false, error: "Wrong secret key" });
    if (!Array.isArray(data.row) || data.row.length !== HEADERS.length - 3) {
      return out({ ok: false, error: "Bad data" });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tz = ss.getSpreadsheetTimeZone();
    const now = new Date();
    const tabName = Utilities.formatDate(now, tz, "dd-MM-yyyy");

    let sheet = ss.getSheetByName(tabName);
    if (!sheet) {
      sheet = ss.insertSheet(tabName);
      sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight("bold");
      sheet.setFrozenRows(1);
    }

    const row = data.row.concat([
      Utilities.formatDate(now, tz, "dd-MM-yyyy"),
      Utilities.formatDate(now, tz, "hh:mm:ss a"),
      data.section || ""
    ]);
    const r = sheet.getLastRow() + 1;
    const range = sheet.getRange(r, 1, 1, row.length);
    range.setNumberFormat("@");          // keep text as typed (no auto date / number changes)
    range.setValues([row]);

    return out({ ok: true, tab: tabName });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
