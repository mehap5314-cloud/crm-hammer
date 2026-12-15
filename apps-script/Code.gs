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
var ARCHIVE_SHEET_NAME = 'CRM-Archive';
var COLUMNS = ["CRM ID","Ticket","Start Call","2nd Call","Closing Date","Branch","Complaints Destination","Mobile Type","Sold By","Customer Name","Contact Number","Description","Final Conclusion","Status","Handled by","Issue code","Exception","Exception End Date","Amount Refund","Refund Reason","Follow up","Note","Created By","Created At","Updated By","Updated At","Deleted"];

function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    if (TOKEN && String(p.token || "").trim() !== String(TOKEN).trim()) return json({ ok: false, error: "invalid token" });
    if (p.action === "pull") {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var t = targetSheet(ss, p);
      ensureHeader(t.sh);
      return json({ ok: true, records: readAll(t.sh), tab: t.sh.getName(), archive: t.archive });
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
    var t = targetSheet(ss, body);
    var sh = t.sh;
    ensureHeader(sh);
    if (body.action === "ping") {
      var arc = ss.getSheetByName(ARCHIVE_SHEET_NAME);
      return json({
        ok: true, v: 4, sheet: ss.getName(), tab: sh.getName(),
        archive: !!arc, archiveTab: ARCHIVE_SHEET_NAME,
        archiveRows: arc ? Math.max(0, arc.getLastRow() - 1) : 0,
        rows: Math.max(0, sh.getLastRow() - 1), tokenLen: String(TOKEN).length, bulkMax: 300
      });
    }
    if (body.action === "upsert") { upsertMany(sh, [body.record], !t.archive); return json({ ok: true, rows: 1, tab: sh.getName() }); }
    if (body.action === "bulk") {
      var recs = body.records || [];
      var n = upsertMany(sh, recs, !t.archive);
      return json({ ok: true, rows: n, tab: sh.getName() });
    }
    return json({ ok: false, error: "unknown action" });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  }
}

/* Pick CRM-Live or the separate CRM-Archive tab. Old deployments (v3) did not
   understand `sheet`, which is why the app always preflights the archive. */
function targetSheet(ss, body) {
  var archive = String((body && body.sheet) || "").toLowerCase() === "archive";
  var name = archive ? ARCHIVE_SHEET_NAME : SHEET_NAME;
  return { sh: ss.getSheetByName(name) || ss.insertSheet(name), archive: archive };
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

function upsert(sh, rec) { upsertMany(sh, [rec], true); }

/* One read of the ID/Ticket columns, then a single append write for all new
   rows (plus grouped writes for existing rows). Keeps 300-record bulk imports
   well under the Apps Script execution limit. Archive rows match by CRM ID
   only: old sheets reuse ticket numbers. */
function upsertMany(sh, recs, matchTicket) {
  if (!recs || !recs.length) return 0;
  if (matchTicket == null) matchTicket = true;
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var last = sh.getLastRow();
  var keyCol = head.indexOf("CRM ID") + 1;
  var ticketCol = head.indexOf("Ticket") + 1;
  var idMap = {}, tkMap = {};
  if (last > 1) {
    if (keyCol > 0) {
      var ids = sh.getRange(2, keyCol, last - 1, 1).getValues();
      for (var i = 0; i < ids.length; i++) {
        var k = String(ids[i][0] || "").trim();
        if (k && !idMap[k]) idMap[k] = i + 2;
      }
    }
    if (matchTicket && ticketCol > 0) {
      var tks = sh.getRange(2, ticketCol, last - 1, 1).getValues();
      for (var j = 0; j < tks.length; j++) {
        var t = String(tks[j][0] || "").trim();
        if (t && !tkMap[t]) tkMap[t] = j + 2;
      }
    }
  }
  var appends = [], updates = [];
  for (var r = 0; r < recs.length; r++) {
    var rec = recs[r];
    if (!rec) continue;
    var id = String(rec["CRM ID"] || "").trim();
    var tk = String(rec["Ticket"] || "").trim();
    var row = (id && idMap[id]) || (matchTicket && tk && tkMap[tk]) || 0;
    var line = [];
    for (var c = 0; c < head.length; c++) {
      var h = String(head[c] || "");
      line.push(rec[h] == null ? "" : rec[h]);
    }
    if (row) {
      updates.push({ row: row, line: line });
    } else {
      appends.push(line);
      var newRow = last + appends.length;
      if (id) idMap[id] = newRow;
      if (matchTicket && tk) tkMap[tk] = newRow;
    }
  }
  if (appends.length) sh.getRange(last + 1, 1, appends.length, head.length).setValues(appends);
  updates.sort(function (a, b) { return a.row - b.row; });
  var u = 0;
  while (u < updates.length) {
    var start = updates[u].row, lines = [updates[u].line], n = u + 1;
    while (n < updates.length && updates[n].row === updates[n - 1].row + 1) { lines.push(updates[n].line); n++; }
    sh.getRange(start, 1, lines.length, head.length).setValues(lines);
    u = n;
  }
  return appends.length + updates.length;
}
