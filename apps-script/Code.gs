/** CRM Hammer — Google Sheet sync endpoint
 *  1) Open your sheet → Extensions → Apps Script
 *  2) Replace everything with this code
 *  3) Change TOKEN below to a long random value
 *  4) Deploy → New deployment → Web app
 *     Execute as: Me   |   Who has access: Anyone
 *  5) Copy the /exec URL into CRM → Settings
 */
var TOKEN = 'CHANGE_ME_TO_A_LONG_RANDOM_TOKEN';
var SHEET_NAME = 'CRM-Live';
var COLUMNS = ["CRM ID","Ticket","Start Call","2nd Call","Closing Date","Branch","Complaints Destination","Mobile Type","Sold By","Customer Name","Contact Number","Description","Final Conclusion","Status","Handled by","Issue code","Exception","Exception End Date","Amount Refund","Refund Reason","Follow up","Note","Created By","Created At","Updated By","Updated At","Deleted"];

function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    if (p.action === "pull") {
      if (TOKEN && String(p.token || "").trim() !== String(TOKEN).trim()) return json({ ok: false, error: "invalid token" });
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
      ensureHeader(sh);
      return json({ ok: true, records: readAll(sh) });
    }
    return json({ ok: true, msg: "CRM Hammer endpoint ready" });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    if (TOKEN && String(body.token || "").trim() !== String(TOKEN).trim()) return json({ ok: false, error: "invalid token" });
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    ensureHeader(sh);
    if (body.action === "ping") {
      return json({ ok: true, v: 2, sheet: ss.getName(), tab: sh.getName(), rows: Math.max(0, sh.getLastRow() - 1), tokenLen: String(TOKEN).length });
    }
    if (body.action === "upsert") { upsert(sh, body.record); return json({ ok: true, rows: 1 }); }
    if (body.action === "bulk") {
      var recs = body.records || [];
      for (var i = 0; i < recs.length; i++) upsert(sh, recs[i]);
      return json({ ok: true, rows: recs.length });
    }
    return json({ ok: false, error: "unknown action" });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  }
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function readAll(sh) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var vals = sh.getRange(2, 1, last - 1, head.length).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var o = {};
    for (var c = 0; c < head.length; c++) {
      var v = vals[i][c];
      if (v instanceof Date) {
        var dt = String(head[c]).indexOf("At") >= 0;
        v = Utilities.formatDate(v, Session.getScriptTimeZone(), dt ? "yyyy-MM-dd HH:mm:ss" : "yyyy-MM-dd");
      }
      o[String(head[c])] = v;
    }
    if (String(o["CRM ID"] || o["Ticket"] || "").trim()) out.push(o);
  }
  return out;
}

function ensureHeader(sh) {
  var lastCol = Math.max(sh.getLastColumn(), 1);
  var head = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  if (!String(head[0] || "").trim()) {
    sh.getRange(1, 1, 1, COLUMNS.length).setValues([COLUMNS]);
    sh.setFrozenRows(1);
    return;
  }
  for (var c = 0; c < COLUMNS.length; c++) {
    if (head.indexOf(COLUMNS[c]) < 0) {
      sh.getRange(1, sh.getLastColumn() + 1).setValue(COLUMNS[c]);
      head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    }
  }
}

function upsert(sh, rec) {
  if (!rec) return;
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var keyCol = head.indexOf("CRM ID") + 1;
  var ticketCol = head.indexOf("Ticket") + 1;
  var row = 0;
  var last = sh.getLastRow();
  if (last > 1) {
    if (keyCol > 0 && rec["CRM ID"]) {
      var ids = sh.getRange(2, keyCol, last - 1, 1).getValues();
      for (var i = 0; i < ids.length; i++) { if (String(ids[i][0]) === String(rec["CRM ID"])) { row = i + 2; break; } }
    }
    if (!row && ticketCol > 0 && rec["Ticket"]) {
      var tks = sh.getRange(2, ticketCol, last - 1, 1).getValues();
      for (var j = 0; j < tks.length; j++) { if (String(tks[j][0]) === String(rec["Ticket"])) { row = j + 2; break; } }
    }
  }
  if (!row) row = Math.max(2, last + 1);
  var line = [];
  for (var c = 0; c < head.length; c++) {
    var h = String(head[c] || "");
    line.push(rec[h] == null ? "" : rec[h]);
  }
  sh.getRange(row, 1, 1, line.length).setValues([line]);
}