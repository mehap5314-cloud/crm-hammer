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
var USERS_SHEET_NAME = 'CRM-Users';
var COLUMNS = ["CRM ID","Ticket","Start Call","2nd Call","Closing Date","Branch","Complaints Destination","Mobile Type","Sold By","Customer Name","Contact Number","Description","Final Conclusion","Status","Handled by","Issue code","Exception","Exception End Date","Amount Refund","Refund Reason","Follow up","Note","Created By","Created At","Updated By","Updated At","Deleted"];
var USER_COLUMNS = ["User ID","Username","Name","Role","Active","Salt","Hash","Last Login","Created At","Updated At"];
var LIVE_REV_KEY = "crmh_live_rev";

/* A tiny change marker kept in Apps Script cache. Every write to CRM-Live
   bumps it; each employee's app checks this cheap key every few seconds and
   pulls the live tab only when it changed, so new complaints appear for
   everyone within seconds without re-reading the whole sheet constantly. */
function liveRev() {
  try {
    return CacheService.getScriptCache().get(LIVE_REV_KEY) || "0";
  } catch (err) {
    return "0";
  }
}

function bumpLiveRev() {
  try {
    CacheService.getScriptCache().put(LIVE_REV_KEY, String(Date.now()) + "-" + Math.random().toString(36).slice(2, 8), 21600);
  } catch (err) {}
}

function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    if (TOKEN && String(p.token || "").trim() !== String(TOKEN).trim()) return json({ ok: false, error: "invalid token" });
    if (p.action === "rev") return json({ ok: true, v: 6, rev: liveRev() });
    if (p.action === "pull") {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var t = targetSheet(ss, p);
      ensureHeader(t.sh);
      return json({ ok: true, v: 6, records: readAll(t.sh), tab: t.sh.getName(), archive: t.archive, rev: liveRev() });
    }
    return json({ ok: true, v: 6, msg: "CRM Hammer endpoint ready" });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    if (TOKEN && String(body.token || "").trim() !== String(TOKEN).trim()) return json({ ok: false, error: "invalid token" });
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var action = String(body.action || "");

    /* Accounts live in their own CRM-Users tab so a phone or browser that
       never created the account can still sign in. Only salted hashes are
       stored — never the password itself. */
    if (action === "users") {
      var ush = usersSheet(ss);
      ensureUserHeader(ush);
      return json({ ok: true, v: 6, tab: USERS_SHEET_NAME, users: readUsers(ush) });
    }
    if (action === "saveUsers") {
      var lock = LockService.getScriptLock();
      lock.waitLock(25000);
      try {
        var wsh = usersSheet(ss);
        ensureUserHeader(wsh);
        var n = writeUsers(wsh, body.users || []);
        return json({ ok: true, saved: n, tab: USERS_SHEET_NAME });
      } finally {
        lock.releaseLock();
      }
    }

    var t = targetSheet(ss, body);
    var sh = t.sh;
    ensureHeader(sh);
    if (action === "ping") {
      var arc = ss.getSheetByName(ARCHIVE_SHEET_NAME);
      var ush2 = ss.getSheetByName(USERS_SHEET_NAME);
      return json({
        ok: true, v: 6, sheet: ss.getName(), tab: sh.getName(),
        archive: !!arc, archiveTab: ARCHIVE_SHEET_NAME,
        archiveRows: arc ? Math.max(0, arc.getLastRow() - 1) : 0,
        rows: Math.max(0, sh.getLastRow() - 1), tokenLen: String(TOKEN).length, bulkMax: 300,
        usersTab: USERS_SHEET_NAME,
        usersRows: ush2 ? Math.max(0, ush2.getLastRow() - 1) : 0,
        rev: liveRev()
      });
    }
    if (action === "upsert" || action === "bulk") {
      var lock2 = LockService.getScriptLock();
      lock2.waitLock(25000);
      try {
        var recs = action === "upsert" ? [body.record] : (body.records || []);
        var nWrite = upsertMany(sh, recs, !t.archive);
        /* Only live CRM writes bump the marker; archive uploads do not need to
           trigger every employee's live view to re-read CRM-Live. */
        if (!t.archive) bumpLiveRev();
        return json({ ok: true, rows: action === "upsert" ? 1 : nWrite, tab: sh.getName() });
      } finally {
        lock2.releaseLock();
      }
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

/* ---------------------------- Accounts tab ---------------------------- */
function usersSheet(ss) {
  return ss.getSheetByName(USERS_SHEET_NAME) || ss.insertSheet(USERS_SHEET_NAME);
}

function ensureUserHeader(sh) {
  if (sh.getLastRow() === 0 || !String(sh.getRange(1, 1).getValue() || "").trim()) {
    sh.getRange(1, 1, 1, USER_COLUMNS.length).setValues([USER_COLUMNS]);
    sh.setFrozenRows(1);
    return;
  }
  var have = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  for (var c = 0; c < USER_COLUMNS.length; c++) {
    if (have.indexOf(USER_COLUMNS[c]) < 0) {
      sh.getRange(1, sh.getLastColumn() + 1).setValue(USER_COLUMNS[c]);
      have = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    }
  }
}

function userTimeCell(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ss'Z'");
  return String(v == null ? "" : v).trim();
}

function readUsers(sh) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  var head = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0];
  var idx = {};
  for (var c = 0; c < head.length; c++) {
    var h = String(head[c] || "").trim().toLowerCase();
    if (h && idx[h] == null) idx[h] = c;
  }
  function col(name) { var i = idx[String(name).toLowerCase()]; return i == null ? -1 : i; }
  var cols = { id: col("User ID"), user: col("Username"), name: col("Name"), role: col("Role"), active: col("Active"), salt: col("Salt"), hash: col("Hash"), login: col("Last Login"), created: col("Created At"), updated: col("Updated At") };
  var vals = sh.getRange(2, 1, last - 1, head.length).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var row = vals[i];
    var get = function (k) { var j = cols[k]; return j < 0 ? "" : row[j]; };
    var id = String(get("id") || "").trim();
    var username = String(get("user") || "").trim();
    var salt = String(get("salt") || "").trim();
    var hash = String(get("hash") || "").trim();
    if (!id || !username || !salt || !hash) continue;
    var av = String(get("active") == null ? "" : get("active")).trim().toLowerCase();
    var active = !(av === "0" || av === "false" || av === "no" || av === "inactive");
    var role = String(get("role") || "agent").trim().toLowerCase();
    if (role !== "admin" && role !== "manager" && role !== "agent") role = "agent";
    out.push({
      id: id, username: username, name: String(get("name") || "").trim() || username,
      role: role, active: active, salt: salt, hash: hash,
      lastLogin: userTimeCell(get("login")), createdAt: userTimeCell(get("created")), updatedAt: userTimeCell(get("updated"))
    });
  }
  return out;
}

/* Writes the whole (small) account list in one request. Locked in doPost so
   two managers editing at once cannot interleave rows. */
function writeUsers(sh, users) {
  var rows = [];
  var seenId = {}, seenName = {};
  for (var i = 0; i < users.length; i++) {
    var u = users[i] || {};
    var id = String(u.id || "").trim();
    var username = String(u.username || "").trim();
    var salt = String(u.salt || "").trim();
    var hash = String(u.hash || "").trim();
    if (!id || !username || !salt || !hash) continue;
    var lname = username.toLowerCase();
    if (seenId[id] || seenName[lname]) continue;
    seenId[id] = true; seenName[lname] = true;
    var role = String(u.role || "agent").trim().toLowerCase();
    if (role !== "admin" && role !== "manager" && role !== "agent") role = "agent";
    var av = u.active;
    var active = (av === false || av === 0 || av === "0" || String(av).toLowerCase() === "false") ? 0 : 1;
    rows.push([
      id, username, String(u.name || username).trim(), role, active,
      salt, hash, String(u.lastLogin || ""), String(u.createdAt || ""), String(u.updatedAt || "")
    ]);
  }
  var last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, USER_COLUMNS.length).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, USER_COLUMNS.length).setValues(rows);
  return rows.length;
}
