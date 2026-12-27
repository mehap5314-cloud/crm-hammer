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
var DELETED_SHEET_NAME = 'CRM-Deleted';
var COLUMNS = ["CRM ID","Ticket","Start Call","2nd Call","Closing Date","Branch","Complaints Destination","Mobile Type","Sold By","Customer Name","Contact Number","Description","Final Conclusion","Status","Handled by","Issue code","Exception","Exception End Date","Amount Refund","Refund Reason","Follow up","Note","Created By","Created At","Updated By","Updated At","Deleted","Exception By","Exception Type","Exception Notes"];
var USER_COLUMNS = ["User ID","Username","Name","Role","Active","Salt","Hash","Last Login","Created At","Updated At"];
var DELETED_COLUMNS = ["CRM ID","Ticket","Deleted At","Deleted By","Updated At"];
var API_V = 11;
var LIVE_REV_KEY = "crmh_live_rev";
var LIVE_REV_PROP = "crmh_live_rev";
var LIVE_DELTA_PREFIX = "crmh_delta_";
var LIVE_DELTA_TTL = 21600;
var LIVE_DELTA_MAX = 120;
var LIVE_DELTA_DIRECT_MAX = 30;
/* Inline delta payload caps (v10). A normal save/delete embeds its own record
   or tombstone in the revision entry (CacheService value limit is 100 KB), so
   followers get the change straight from cache without reading any sheet. */
var LIVE_INLINE_MAX_RECS = 12;
var LIVE_INLINE_MAX_DELS = 60;
var LIVE_INLINE_MAX_CHARS = 60000;
var LIVE_MERGE_MAX_EVENTS = 80;
var LIVE_MERGE_MAX_CHARS = 150000;
var CLEARED_KEY = "crmh_cleared_at";

/* Server time of the last "wipe everything" (v8). Clients that pull after a
   wipe clear their local data; stale uploads older than this marker are
   ignored so an offline device cannot bring erased complaints back. */
function clearedAt() {
  try {
    return String(PropertiesService.getScriptProperties().getProperty(CLEARED_KEY) || "");
  } catch (err) {
    return "";
  }
}

function timeMs(v) {
  var t = Date.parse(String(v == null ? "" : v));
  return isNaN(t) ? 0 : t;
}

/* A tiny change marker kept in Apps Script cache (with a Script Properties
   fallback so a cache eviction never resets the live revision to "0"). Every
   write to CRM-Live bumps it; each employee's app polls it cheaply and pulls
   only what changed since its last revision. */
function liveRev() {
  try {
    var v = CacheService.getScriptCache().get(LIVE_REV_KEY);
    if (v) return String(v);
  } catch (err) {}
  try {
    var p = PropertiesService.getScriptProperties().getProperty(LIVE_REV_PROP);
    if (p) {
      try { CacheService.getScriptCache().put(LIVE_REV_KEY, String(p), LIVE_DELTA_TTL); } catch (err2) {}
      return String(p);
    }
  } catch (err3) {}
  return "0";
}

/* Bumps the live revision and records a small delta entry (changed CRM IDs /
   tickets and deleted tombstones) chained to the previous revision. A client
   that is exactly one or a few revisions behind receives only those rows
   instead of the whole CRM-Live tab. When the chain cannot be read (cache
   eviction, too many revisions, very large bulk) the caller falls back to the
   full tab, so no change can ever be lost. Must run under the script lock.
   `events` (v10, optional) = { recs: [rows as written], dels: [tombstones] }:
   it is embedded in the delta entry so followers get the change from cache
   alone, with zero spreadsheet reads. Omitting `events` disables the inline
   payload for that entry (readers then read the changed rows from the sheet). */
function bumpLiveRev(changes, events) {
  var cache = CacheService.getScriptCache();
  var prev = liveRev();
  var rev = String(Date.now()) + "-" + Math.random().toString(36).slice(2, 10);
  var d = { rev: rev, prev: prev, ids: [], tickets: [], delIds: [], delTickets: [] };
  if (changes) {
    d.ids = changes.ids || [];
    d.tickets = changes.tickets || [];
    d.delIds = changes.delIds || [];
    d.delTickets = changes.delTickets || [];
  }
  if (d.ids.length + d.tickets.length + d.delIds.length + d.delTickets.length > 1200) d.full = true;
  if (!d.full && events) {
    var recs = events.recs || [], dels = events.dels || [];
    if (recs.length <= LIVE_INLINE_MAX_RECS && dels.length <= LIVE_INLINE_MAX_DELS) {
      try {
        if (JSON.stringify({ recs: recs, dels: dels }).length <= LIVE_INLINE_MAX_CHARS) {
          d.inl = 1; d.recs = recs; d.dels = dels;
        }
      } catch (err4) {}
    }
  }
  try { cache.put(LIVE_DELTA_PREFIX + rev, JSON.stringify(d), LIVE_DELTA_TTL); } catch (err) {}
  try { cache.put(LIVE_REV_KEY, rev, LIVE_DELTA_TTL); } catch (err2) {}
  try { PropertiesService.getScriptProperties().setProperty(LIVE_REV_PROP, rev); } catch (err5) {}
  return rev;
}

function changesFromRecords(records) {
  var out = { ids: [], tickets: [], delIds: [], delTickets: [] };
  for (var i = 0; i < (records || []).length; i++) {
    var r = records[i] || {};
    var id = String(r["CRM ID"] || r.id || "").trim();
    var tk = String(r["Ticket"] || r.ticket || "").trim();
    if (id) out.ids.push(id);
    if (tk) out.tickets.push(tk);
  }
  return out;
}

function changesFromDeletes(records) {
  var out = { ids: [], tickets: [], delIds: [], delTickets: [] };
  for (var i = 0; i < (records || []).length; i++) {
    var r = records[i] || {};
    var id = String(r.id || r["CRM ID"] || "").trim();
    var tk = String(r.ticket || r["Ticket"] || "").trim();
    if (id) { out.ids.push(id); out.delIds.push(id); }
    if (tk) { out.tickets.push(tk); out.delTickets.push(tk); }
  }
  return out;
}

/* Walks the revision chain backwards from revNow to `since`. Returns the
   delta entries newest-first, or null when any link is missing or the client
   is too far behind (caller then falls back to a full snapshot). */
function collectLiveChain(since, revNow) {
  if (!since || !revNow) return null;
  var cache = CacheService.getScriptCache();
  var cur = revNow, steps = 0, seen = {}, chain = [];
  while (cur !== since && steps < LIVE_DELTA_MAX && !seen[cur]) {
    seen[cur] = 1;
    steps++;
    var raw = null;
    try { raw = cache.get(LIVE_DELTA_PREFIX + cur); } catch (err) { raw = null; }
    if (!raw) return null;
    var d = null;
    try { d = JSON.parse(raw); } catch (err2) { d = null; }
    if (!d || d.full) return null;
    chain.push(d);
    cur = String(d.prev || "");
  }
  if (cur !== since) return null;
  return chain;
}

/* Unions the changed IDs/tickets of a revision chain (sheet-read fallback). */
function chainKeys(chain) {
  var out = { ids: {}, tickets: {}, delIds: {}, delTickets: {} };
  function addAll(target, arr) {
    for (var i = 0; i < (arr || []).length; i++) {
      var k = String(arr[i] == null ? "" : arr[i]).trim();
      if (k) target["k" + k] = 1;
    }
  }
  for (var j = 0; j < (chain || []).length; j++) {
    addAll(out.ids, chain[j].ids);
    addAll(out.tickets, chain[j].tickets);
    addAll(out.delIds, chain[j].delIds);
    addAll(out.delTickets, chain[j].delTickets);
  }
  return out;
}

function collectLiveDelta(since, revNow) {
  var chain = collectLiveChain(since, revNow);
  if (!chain) return null;
  return chainKeys(chain);
}

/* Cache-only delta (v10): merges the inline records/tombstones stored with
   each revision, oldest first so the latest event for each complaint wins
   (create then delete => tombstone only; delete then restore => record only).
   Returns { records, deleted } only when every link carries an inline payload
   and the merged result stays small; otherwise null so the caller reads the
   changed rows from the sheet as before. */
function chainInlineEvents(chain) {
  if (!chain || !chain.length) return null;
  var i, j;
  for (i = 0; i < chain.length; i++) if (chain[i].inl !== 1) return null;
  var latest = {}, order = [];
  function addEvent(kind, obj) {
    if (!obj) return;
    var id = String(obj["CRM ID"] || "").trim();
    var tk = String(obj["Ticket"] || "").trim();
    if (!id && !tk) return;
    var key = id ? ("i:" + id) : ("t:" + tk);
    if (!Object.prototype.hasOwnProperty.call(latest, key)) order.push(key);
    latest[key] = { kind: kind, obj: obj };
  }
  for (i = chain.length - 1; i >= 0; i--) {
    var recs = chain[i].recs || [], dels = chain[i].dels || [];
    for (j = 0; j < recs.length; j++) addEvent("r", recs[j]);
    for (j = 0; j < dels.length; j++) addEvent("d", dels[j]);
  }
  if (order.length > LIVE_MERGE_MAX_EVENTS) return null;
  var records = [], deleted = [];
  for (i = 0; i < order.length; i++) {
    var ev = latest[order[i]];
    if (ev.kind === "r") records.push(ev.obj); else deleted.push(ev.obj);
  }
  var out = { records: records, deleted: deleted };
  try {
    if (JSON.stringify(out).length > LIVE_MERGE_MAX_CHARS) return null;
  } catch (err) { return null; }
  return out;
}

function deltaKeyCount(delta) {
  var n = 0, maps = [delta.ids, delta.tickets, delta.delIds, delta.delTickets];
  for (var m = 0; m < maps.length; m++) {
    var o = maps[m] || {};
    for (var k in o) { if (Object.prototype.hasOwnProperty.call(o, k)) n++; }
  }
  return n;
}

function headCol(head, name) {
  for (var c = 0; c < head.length; c++) {
    if (String(head[c] || "").trim() === name) return c + 1;
  }
  return 0;
}

/* Rows whose CRM ID or Ticket is in the delta. Reads only the two key columns
   to locate rows, then the matching rows themselves. */
function readLiveDeltaRows(sh, delta) {
  var wantIds = delta.ids || {}, wantTk = delta.tickets || {};
  var wantIdN = deltaKeyCount({ ids: wantIds }), wantTkN = deltaKeyCount({ tickets: wantTk });
  if (!wantIdN && !wantTkN) return [];
  var last = sh.getLastRow();
  if (last < 2) return [];
  var head = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0];
  var idCol = headCol(head, "CRM ID"), tkCol = headCol(head, "Ticket");
  var maxCol = Math.max(idCol, tkCol);
  if (maxCol <= 0) return [];
  var vals = sh.getRange(2, 1, last - 1, maxCol).getValues();
  var rows = [], seen = {};
  for (var i = 0; i < vals.length; i++) {
    var id = idCol > 0 ? String(vals[i][idCol - 1] || "").trim() : "";
    var tk = tkCol > 0 ? String(vals[i][tkCol - 1] || "").trim() : "";
    if ((id && wantIds["k" + id]) || (tk && wantTk["k" + tk])) {
      var rn = i + 2;
      if (!seen[rn]) { seen[rn] = 1; rows.push(rn); }
    }
  }
  return readRowsAt(sh, head, rows);
}

function readRowsAt(sh, head, rows) {
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var vals = sh.getRange(rows[i], 1, 1, head.length).getValues()[0];
    var o = rowToObj(head, vals);
    if (String(o["CRM ID"] || o["Ticket"] || "").trim()) out.push(o);
  }
  return out;
}

function rowsToObjs(head, rows) {
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var o = rowToObj(head, rows[i]);
    if (String(o["CRM ID"] || o["Ticket"] || "").trim()) out.push(o);
  }
  return out;
}

function rowToObj(head, vals) {
  var o = {};
  for (var c = 0; c < head.length; c++) {
    var v = vals[c];
    if (v instanceof Date) {
      var dt = String(head[c]).indexOf("At") >= 0;
      v = dt
        ? Utilities.formatDate(v, "GMT", "yyyy-MM-dd'T'HH:mm:ss'Z'")
        : Utilities.formatDate(v, Session.getScriptTimeZone(), "yyyy-MM-dd");
    }
    o[String(head[c])] = v;
  }
  return o;
}

/* Builds a plain record object from a row line using the sheet headers. */
function lineToObj(head, line) {
  var o = {};
  for (var c = 0; c < head.length; c++) {
    var h = String(head[c] || "");
    if (h) o[h] = line[c] == null ? "" : line[c];
  }
  return o;
}

function filterLiveRecords(records, delta) {
  var out = [];
  for (var i = 0; i < (records || []).length; i++) {
    var r = records[i] || {};
    var id = String(r["CRM ID"] || "").trim();
    var tk = String(r["Ticket"] || "").trim();
    if ((id && delta.ids["k" + id]) || (tk && delta.tickets["k" + tk])) out.push(r);
  }
  return out;
}

function filterDeletedRows(rows, delta) {
  var out = [];
  for (var i = 0; i < (rows || []).length; i++) {
    var r = rows[i] || {};
    var id = String(r["CRM ID"] || "").trim();
    var tk = String(r["Ticket"] || "").trim();
    if ((id && delta.delIds["k" + id]) || (tk && delta.delTickets["k" + tk])) out.push(r);
  }
  return out;
}

function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    if (TOKEN && String(p.token || "").trim() !== String(TOKEN).trim()) return json({ ok: false, error: "invalid token" });
    if (p.action === "rev") return json({ ok: true, v: API_V, rev: liveRev(), delta: true });
    if (p.action === "pull") {
      var since = p.since == null ? "" : String(p.since);
      var waitMs = Math.max(0, Math.min(15000, Number(p.wait) || 0));
      var isArchive = String(p.sheet || "").toLowerCase() === "archive";
      /* v10+ clients (cv=10 is the delta protocol used by v1.7.7 and newer)
         understand needFull and fetch the full snapshot in a second request. */
      var newClient = Number(p.cv || 0) >= 10;
      var revNow = liveRev();
      /* Long-poll wait is kept only for older apps (v1.7.4-1.7.6 send
         wait>0). The v10 app polls with wait=0: a short cache-only request
         that frees its execution slot immediately, because Apps Script allows
         only 30 simultaneous executions per account and long-polls hold them. */
      if (since && revNow === since && waitMs > 0) {
        var deadline = Date.now() + waitMs;
        while (revNow === since && Date.now() < deadline) {
          Utilities.sleep(120);
          revNow = liveRev();
        }
      }
      if (since && revNow === since) {
        return json({ ok: true, v: API_V, deltaEnabled: true, rev: revNow, changed: false });
      }
      if (since && !isArchive) {
        /* Cache-only delta path: no spreadsheet access at all. */
        var chain = collectLiveChain(since, revNow);
        if (chain) {
          var inl = chainInlineEvents(chain);
          if (inl) {
            return json({
              ok: true, v: API_V, deltaEnabled: true, rev: revNow, changed: true, delta: true,
              records: inl.records, deleted: inl.deleted, clearedAt: clearedAt(),
              tab: SHEET_NAME, archive: false
            });
          }
        } else if (newClient) {
          /* Revision history expired (cache eviction, big burst, device was
             away). Answer fast and let the app fetch the full snapshot in a
             separate request with its own long timeout. */
          return json({
            ok: true, v: API_V, deltaEnabled: true, rev: revNow, changed: true, needFull: true,
            clearedAt: clearedAt(), tab: SHEET_NAME, archive: false
          });
        }
      }
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var t = targetSheet(ss, p);
      ensureHeader(t.sh);
      var dsh = null;
      if (!t.archive) {
        dsh = deletedSheet(ss);
        ensureDeletedHeader(dsh);
      }
      if (since && !t.archive && chain) {
        /* Targeted sheet read fallback: used when a delta entry was too big
           for the inline cache payload (bulk import) or written by a script
           version that did not embed data. */
        var delta = chainKeys(chain);
        var recsOut, delOut = [];
        if (deltaKeyCount(delta) <= LIVE_DELTA_DIRECT_MAX) {
          recsOut = readLiveDeltaRows(t.sh, delta);
          if (dsh) delOut = readDeletedDeltaRows(dsh, delta);
        } else {
          recsOut = filterLiveRecords(readAll(t.sh), delta);
          if (dsh) delOut = filterDeletedRows(readDeleted(dsh), delta);
        }
        return json({
          ok: true, v: API_V, deltaEnabled: true, rev: revNow, changed: true, delta: true,
          records: recsOut,
          deleted: delOut,
          clearedAt: clearedAt(), tab: t.sh.getName(), archive: t.archive
        });
      }
      return json({
        ok: true, v: API_V, deltaEnabled: true, rev: revNow, changed: true, full: true,
        records: readAll(t.sh), deleted: dsh ? readDeleted(dsh) : [],
        clearedAt: clearedAt(), tab: t.sh.getName(), archive: t.archive
      });
    }
    return json({ ok: true, v: API_V, msg: "CRM Hammer endpoint ready" });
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
      return json({ ok: true, v: API_V, tab: USERS_SHEET_NAME, users: readUsers(ush) });
    }
    if (action === "saveUsers") {
      var lock = LockService.getScriptLock();
      lock.waitLock(25000);
      try {
        var wsh = usersSheet(ss);
        ensureUserHeader(wsh);
        var n = writeUsers(wsh, body.users || []);
        return json({ ok: true, saved: n, v: API_V, tab: USERS_SHEET_NAME });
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
      var dsh2 = ss.getSheetByName(DELETED_SHEET_NAME);
      return json({
        ok: true, v: API_V, delta: true, sheet: ss.getName(), tab: sh.getName(),
        archive: !!arc, archiveTab: ARCHIVE_SHEET_NAME,
        archiveRows: arc ? Math.max(0, arc.getLastRow() - 1) : 0,
        rows: Math.max(0, sh.getLastRow() - 1), tokenLen: String(TOKEN).length, bulkMax: 300,
        usersTab: USERS_SHEET_NAME,
        usersRows: ush2 ? Math.max(0, ush2.getLastRow() - 1) : 0,
        deletedTab: DELETED_SHEET_NAME,
        deletedRows: dsh2 ? Math.max(0, dsh2.getLastRow() - 1) : 0,
        clearedAt: clearedAt(),
        rev: liveRev()
      });
    }
    if (action === "wipe") {
      /* Erase every complaint from CRM-Live and CRM-Archive and clear the
         tombstones. Other devices pick up `clearedAt` on their next pull and
         clear their local copy; stale uploads older than the marker are
         ignored by upsert/bulk. */
      var lockWipe = LockService.getScriptLock();
      lockWipe.waitLock(25000);
      try {
        var at = new Date().toISOString();
        var liveSh = ss.getSheetByName(SHEET_NAME);
        var liveN = 0;
        if (liveSh) { ensureHeader(liveSh); liveN = wipeRows(liveSh); }
        var arcSh = ss.getSheetByName(ARCHIVE_SHEET_NAME);
        var arcN = wipeRows(arcSh);
        var dshW = ss.getSheetByName(DELETED_SHEET_NAME);
        if (dshW) { ensureDeletedHeader(dshW); writeDeletedRows(dshW, []); }
        PropertiesService.getScriptProperties().setProperty(CLEARED_KEY, at);
        var revWipe = bumpLiveRev(null, { recs: [], dels: [] });
        return json({ ok: true, v: API_V, rev: revWipe, clearedAt: at, live: liveN, archive: arcN, tab: SHEET_NAME });
      } finally {
        lockWipe.releaseLock();
      }
    }
    if (action === "delete") {
      var lockDel = LockService.getScriptLock();
      lockDel.waitLock(25000);
      try {
        var delSh = deletedSheet(ss);
        ensureDeletedHeader(delSh);
        var delTombs = [];
        var removed = deleteMany(sh, delSh, body.records || [], body.by || "", delTombs);
        var revDel = t.archive ? "" : bumpLiveRev(changesFromDeletes(body.records || []), { recs: [], dels: delTombs });
        return json({ ok: true, v: API_V, rev: revDel, deleted: removed, tab: sh.getName(), deletedTab: DELETED_SHEET_NAME });
      } finally {
        lockDel.releaseLock();
      }
    }
    if (action === "restore") {
      var lockRes = LockService.getScriptLock();
      lockRes.waitLock(25000);
      try {
        var resSh = deletedSheet(ss);
        ensureDeletedHeader(resSh);
        var rrec = body.record || null;
        var cutRes = t.archive ? "" : clearedAt();
        var epochRes = String(body.epoch == null ? "" : body.epoch);
        if (rrec && cutRes && epochRes !== cutRes) {
          /* The device has not seen the latest global wipe yet: never
             resurrect an old complaint from its trash. */
          return json({ ok: true, v: API_V, restored: 0, stale: true, clearedAt: cutRes, tab: sh.getName() });
        }
        if (rrec) {
          /* Server-side timestamp keeps restore newer than the tombstone even
             when the restoring device's clock is a little off. */
          rrec["Updated At"] = new Date().toISOString();
          rrec["Deleted"] = "";
        }
        removeDeleted(resSh, rrec ? [rrec] : []);
        var skipRes = [];
        var resWritten = [];
        var nRes = upsertMany(sh, rrec ? [rrec] : [], !t.archive, null, null, skipRes, resWritten);
        /* The ticket was reused by another complaint since this one was
           deleted: bring it back under the fresh ticket the server picked. */
        if (rrec && skipRes.length && skipRes[0].reason === "ticket" && skipRes[0].hint) {
          rrec["Ticket"] = skipRes[0].hint;
          skipRes = [];
          resWritten = [];
          nRes = upsertMany(sh, [rrec], !t.archive, null, null, skipRes, resWritten);
        }
        var revRes = t.archive ? "" : bumpLiveRev(changesFromRecords(resWritten), { recs: resWritten, dels: [] });
        return json({ ok: true, v: API_V, rev: revRes, restored: nRes, ticket: rrec ? String(rrec["Ticket"] || "") : "", tab: sh.getName() });
      } finally {
        lockRes.releaseLock();
      }
    }
    if (action === "upsert" || action === "bulk") {
      var lock2 = LockService.getScriptLock();
      lock2.waitLock(25000);
      try {
        var recs = action === "upsert" ? [body.record] : (body.records || []);
        var tomb = t.archive ? null : deletedIndexMini(deletedSheet(ss));
        /* Old queued edits from before a global wipe must not reappear. A
           device that has already pulled the wipe marker (epoch matches) may
           write anything, including re-imported historical rows with old
           timestamps. A device with an old epoch can only add records newer
           than the wipe. */
        var cut = t.archive ? "" : clearedAt();
        var epoch = String(body.epoch == null ? "" : body.epoch);
        var notBefore = (cut && epoch !== cut) ? cut : null;
        var skipLog = [];
        var upWritten = [];
        var nWrite = upsertMany(sh, recs, !t.archive, tomb, notBefore, skipLog, upWritten);
        /* Only live CRM writes bump the marker; archive uploads do not need to
           trigger every employee's live view to re-read CRM-Live. */
        var revUp = t.archive ? "" : bumpLiveRev(changesFromRecords(upWritten), { recs: upWritten, dels: [] });
        return json({ ok: true, v: API_V, rev: revUp, rows: action === "upsert" ? 1 : nWrite, written: nWrite, skipped: skipLog.length, skippedList: skipLog, clearedAt: clearedAt(), tab: sh.getName() });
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
  var head = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0];
  return rowsToObjs(head, sh.getRange(2, 1, last - 1, head.length).getValues());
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

function upsert(sh, rec) { upsertMany(sh, [rec], true, null, null); }

/* Deletes all data rows below the header row of a sheet. */
function wipeRows(sh) {
  if (!sh) return 0;
  var n = Math.max(0, sh.getLastRow() - 1);
  if (n > 0) sh.deleteRows(2, n);
  return n;
}

/* One read of the ID/Ticket columns, then a single append write for all new
   rows (plus grouped writes for existing rows). Keeps 300-record bulk imports
   well under the Apps Script execution limit. Archive rows match by CRM ID
   only: old sheets reuse ticket numbers. */
function upsertMany(sh, recs, matchTicket, tombstones, notBefore, skipLog, writtenOut) {
  if (!recs || !recs.length) return 0;
  if (matchTicket == null) matchTicket = true;
  var cutMs = notBefore ? timeMs(notBefore) : 0;
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var last = sh.getLastRow();
  var keyCol = head.indexOf("CRM ID") + 1;
  var ticketCol = head.indexOf("Ticket") + 1;
  var idMap = {}, tkMap = {}, rowId = {}, tkMax = 0;
  function numTk(t) { var m = String(t == null ? "" : t).trim().match(/^(\d+)$/); return m ? Number(m[1]) : 0; }
  if (last > 1) {
    if (keyCol > 0) {
      var ids = sh.getRange(2, keyCol, last - 1, 1).getValues();
      for (var i = 0; i < ids.length; i++) {
        var k = String(ids[i][0] || "").trim();
        if (k) { rowId[i + 2] = k; if (!idMap[k]) idMap[k] = i + 2; }
      }
    }
    if (matchTicket && ticketCol > 0) {
      var tks = sh.getRange(2, ticketCol, last - 1, 1).getValues();
      for (var j = 0; j < tks.length; j++) {
        var t = String(tks[j][0] || "").trim();
        if (t) {
          if (!tkMap[t]) tkMap[t] = j + 2;
          var nt = numTk(t);
          if (nt > tkMax) tkMax = nt;
        }
      }
    }
  }
  if (tombstones) {
    for (var dt in tombstones.tickets) {
      var dn = numTk(dt);
      if (dn > tkMax) tkMax = dn;
    }
  }
  /* Next ticket number that is free both in CRM-Live and in CRM-Deleted. */
  function freshTk() { tkMax++; return String(tkMax); }
  var appends = [], updates = [];
  for (var r = 0; r < recs.length; r++) {
    var rec = recs[r];
    if (!rec) continue;
    var id = String(rec["CRM ID"] || "").trim();
    var tk = String(rec["Ticket"] || "").trim();
    /* A record that was deleted on another device must not be resurrected by
       an old copy still queued on this device. Restores use action=restore,
       which removes the tombstone before writing the row. The skip reason is
       returned so the app can tell a deleted complaint ("tombstone") from a
       brand-new complaint whose auto ticket collides with a deleted one
       ("ticket") and assign a fresh ticket instead of losing the save. */
    if (tombstones) {
      var hitId = id && tombstones.ids[id];
      var hitTk = tk && tombstones.tickets[tk];
      if (hitId || hitTk) {
        if (skipLog) {
          var skT = { id: id, ticket: tk, reason: hitId ? "tombstone" : "ticket" };
          if (!hitId) skT.hint = freshTk();
          skipLog.push(skT);
        }
        continue;
      }
    }
    /* Stale offline copy from before the last global wipe: ignore it. */
    if (cutMs) {
      var recMs = timeMs(rec["Updated At"] || rec["Created At"] || "");
      if (!recMs || recMs <= cutMs) {
        if (skipLog) skipLog.push({ id: id, ticket: tk, reason: "old" });
        continue;
      }
    }
    var row = (id && idMap[id]) || 0;
    if (!row && matchTicket && tk && tkMap[tk]) {
      var owner = rowId[tkMap[tk]] || "";
      /* The ticket belongs to a different live complaint (two devices can
         generate the same auto ticket after a wipe, or tickets were typed
         twice). Never overwrite that complaint: report the collision so the
         device picks the fresh ticket from `hint` and uploads it again.
         Imported rows and legacy sheet rows without a CRM ID still match by
         ticket so re-imports keep updating the same row. */
      if (owner && owner !== id && !rec.__byTicket) {
        if (skipLog) skipLog.push({ id: id, ticket: tk, reason: "ticket", hint: freshTk() });
        continue;
      }
      row = tkMap[tk];
    }
    var line = [];
    for (var c = 0; c < head.length; c++) {
      var h = String(head[c] || "");
      line.push(rec[h] == null ? "" : rec[h]);
    }
    /* v10: remember the row exactly as written so the revision log can hand
       it to other devices straight from cache (no sheet read needed). */
    if (writtenOut) writtenOut.push(lineToObj(head, line));
    if (row) {
      updates.push({ row: row, line: line });
      if (id) { rowId[row] = id; if (!idMap[id]) idMap[id] = row; }
    } else {
      appends.push(line);
      var newRow = last + appends.length;
      if (id) { idMap[id] = newRow; rowId[newRow] = id; }
      if (matchTicket && tk) {
        tkMap[tk] = newRow;
        var an = numTk(tk);
        if (an > tkMax) tkMax = an;
      }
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

/* ------------------------- Deleted records tab ------------------------- */
/* Deleting a complaint removes its row from CRM-Live (and CRM-Archive) and
   writes a small tombstone to the CRM-Deleted tab. Other employees' apps read
   those tombstones when they pull, so the complaint disappears from their
   devices too. A restore removes the tombstone and puts the row back. */
function deletedSheet(ss) {
  return ss.getSheetByName(DELETED_SHEET_NAME) || ss.insertSheet(DELETED_SHEET_NAME);
}

function ensureDeletedHeader(sh) {
  if (sh.getLastRow() === 0 || !String(sh.getRange(1, 1).getValue() || "").trim()) {
    sh.getRange(1, 1, 1, DELETED_COLUMNS.length).setValues([DELETED_COLUMNS]);
    sh.setFrozenRows(1);
    return;
  }
  var have = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0];
  for (var c = 0; c < DELETED_COLUMNS.length; c++) {
    if (have.indexOf(DELETED_COLUMNS[c]) < 0) {
      sh.getRange(1, sh.getLastColumn() + 1).setValue(DELETED_COLUMNS[c]);
      have = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    }
  }
}

function readDeleted(sh) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  var head = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0];
  var idx = {};
  for (var c = 0; c < head.length; c++) {
    var h = String(head[c] || "").trim();
    if (h) idx[h] = c;
  }
  var vals = sh.getRange(2, 1, last - 1, head.length).getValues();
  var out = [];
  var ci = idx["CRM ID"], ct = idx["Ticket"], cd = idx["Deleted At"], cb = idx["Deleted By"], cu = idx["Updated At"];
  for (var i = 0; i < vals.length; i++) {
    var row = vals[i];
    var id = String(ci == null ? "" : row[ci]).trim();
    var tk = String(ct == null ? "" : row[ct]).trim();
    if (!id && !tk) continue;
    out.push({
      "CRM ID": id,
      "Ticket": tk,
      "Deleted At": userTimeCell(cd == null ? "" : row[cd]),
      "Deleted By": String(cb == null ? "" : row[cb]).trim(),
      "Updated At": userTimeCell(cu == null ? "" : row[cu])
    });
  }
  return out;
}

/* Minimal tombstone lookup (ID/Ticket only): enough for upsertMany to block
   resurrections / reused tickets without parsing the whole tombstone tab. */
function deletedIndexMini(sh) {
  ensureDeletedHeader(sh);
  var ids = {}, tickets = {};
  var last = sh.getLastRow();
  if (last < 2) return { ids: ids, tickets: tickets };
  var head = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0];
  var ci = headCol(head, "CRM ID") - 1, ct = headCol(head, "Ticket") - 1;
  if (ci < 0 && ct < 0) return { ids: ids, tickets: tickets };
  var vals = sh.getRange(2, 1, last - 1, Math.max(ci, ct) + 1).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (ci >= 0) {
      var id = String(vals[i][ci] == null ? "" : vals[i][ci]).trim();
      if (id) ids[id] = 1;
    }
    if (ct >= 0) {
      var tk = String(vals[i][ct] == null ? "" : vals[i][ct]).trim();
      if (tk) tickets[tk] = 1;
    }
  }
  return { ids: ids, tickets: tickets };
}

/* Deleted rows referenced by a live-pull delta (deletes since `since`). */
function readDeletedDeltaRows(sh, delta) {
  var wantIds = (delta && delta.delIds) || {}, wantTks = (delta && delta.delTickets) || {};
  if (!deltaKeyCount({ delIds: wantIds }) && !deltaKeyCount({ delTickets: wantTks })) return [];
  var rows = readDeleted(sh);
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var id = rows[i]["CRM ID"], tk = rows[i]["Ticket"];
    if ((id && wantIds["k" + id]) || (tk && wantTks["k" + tk])) out.push(rows[i]);
  }
  return out;
}

function deletedIndex(sh) {
  ensureDeletedHeader(sh);
  var rows = readDeleted(sh);
  var ids = {}, tickets = {};
  for (var i = 0; i < rows.length; i++) {
    if (rows[i]["CRM ID"]) ids[rows[i]["CRM ID"]] = rows[i];
    if (rows[i]["Ticket"]) tickets[rows[i]["Ticket"]] = rows[i];
  }
  return { ids: ids, tickets: tickets, rows: rows };
}

function writeDeletedRows(sh, rows) {
  ensureDeletedHeader(sh);
  var head = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0];
  var last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, head.length).clearContent();
  if (!rows.length) return;
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i] || {};
    var line = [];
    for (var c = 0; c < head.length; c++) {
      var h = String(head[c] || "");
      if (h === "CRM ID") line.push(r["CRM ID"] || "");
      else if (h === "Ticket") line.push(r["Ticket"] || "");
      /* Text format keeps the exact ISO timestamp as text; otherwise Sheets
         may turn it into a Date and change its timezone. */
      else if (h === "Deleted At" || h === "Updated At") line.push(r[h] ? String(r[h]) : "");
      else if (h === "Deleted By") line.push(r["Deleted By"] || "");
      else line.push("");
    }
    out.push(line);
  }
  if (out.length) {
    var rng = sh.getRange(2, 1, out.length, head.length);
    rng.setNumberFormat("@");
    rng.setValues(out);
  }
}

function addDeletedTombstones(sh, records, by, tombsOut) {
  ensureDeletedHeader(sh);
  var now = new Date().toISOString();
  var byWho = String(by == null ? "" : by).trim();
  var rows = readDeleted(sh);
  for (var i = 0; i < records.length; i++) {
    var rec = records[i] || {};
    var id = String(rec.id || rec["CRM ID"] || "").trim();
    var tk = String(rec.ticket || rec["Ticket"] || "").trim();
    if (!id && !tk) continue;
    var hit = -1;
    for (var j = 0; j < rows.length; j++) {
      if ((id && rows[j]["CRM ID"] === id) || (tk && rows[j]["Ticket"] === tk)) { hit = j; break; }
    }
    var entry = {
      "CRM ID": id || (hit >= 0 ? rows[hit]["CRM ID"] : ""),
      "Ticket": tk || (hit >= 0 ? rows[hit]["Ticket"] : ""),
      "Deleted At": rows[hit] && rows[hit]["Deleted At"] ? rows[hit]["Deleted At"] : now,
      "Deleted By": byWho || (hit >= 0 ? rows[hit]["Deleted By"] : ""),
      "Updated At": now
    };
    if (hit >= 0) rows[hit] = entry; else rows.push(entry);
    if (tombsOut) tombsOut.push({ "CRM ID": entry["CRM ID"], "Ticket": entry["Ticket"], "Deleted At": entry["Deleted At"], "Deleted By": entry["Deleted By"], "Updated At": entry["Updated At"] });
  }
  writeDeletedRows(sh, rows);
  return rows.length;
}

function removeDeleted(sh, targets) {
  ensureDeletedHeader(sh);
  var ids = {}, tickets = {};
  for (var i = 0; i < (targets || []).length; i++) {
    var rec = targets[i] || {};
    var id = String(rec.id || rec["CRM ID"] || "").trim();
    var tk = String(rec.ticket || rec["Ticket"] || "").trim();
    if (id) ids[id] = 1;
    if (tk) tickets[tk] = 1;
  }
  if (!Object.keys(ids).length && !Object.keys(tickets).length) return 0;
  var rows = readDeleted(sh);
  var keep = [];
  for (var r = 0; r < rows.length; r++) {
    if ((rows[r]["CRM ID"] && ids[rows[r]["CRM ID"]]) || (rows[r]["Ticket"] && tickets[rows[r]["Ticket"]])) continue;
    keep.push(rows[r]);
  }
  if (keep.length !== rows.length) writeDeletedRows(sh, keep);
  return rows.length - keep.length;
}

/* Deletes matching rows from the live sheet (bottom-up so row numbers stay
   valid) and writes tombstones for every requested id/ticket. */
function deleteMany(sh, delSh, records, by, tombsOut) {
  var idSet = {}, tkSet = {};
  var list = [];
  for (var i = 0; i < (records || []).length; i++) {
    var rec = records[i] || {};
    var id = String(rec.id || rec["CRM ID"] || "").trim();
    var tk = String(rec.ticket || rec["Ticket"] || "").trim();
    if (!id && !tk) continue;
    list.push({ id: id, ticket: tk });
    if (id) idSet[id] = 1;
    if (tk) tkSet[tk] = 1;
  }
  if (!list.length) return 0;

  var head = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0];
  var idCol = head.indexOf("CRM ID") + 1;
  var tkCol = head.indexOf("Ticket") + 1;
  var last = sh.getLastRow();
  var rowsToDelete = [];
  var foundById = {}, foundByTk = {};
  if (last > 1 && (idCol > 0 || tkCol > 0)) {
    var maxCol = Math.max(idCol, tkCol);
    var vals = sh.getRange(2, 1, last - 1, maxCol).getValues();
    for (var r = vals.length - 1; r >= 0; r--) {
      var rid = idCol > 0 ? String(vals[r][idCol - 1] || "").trim() : "";
      var rtk = tkCol > 0 ? String(vals[r][tkCol - 1] || "").trim() : "";
      if ((rid && idSet[rid]) || (rtk && tkSet[rtk])) {
        rowsToDelete.push(r + 2);
        if (rid) foundById[rid] = { id: rid, ticket: rtk };
        if (rtk) foundByTk[rtk] = { id: rid, ticket: rtk };
      }
    }
    for (var d = 0; d < rowsToDelete.length; d++) {
      sh.deleteRow(rowsToDelete[d]);
    }
  }

  var tombstones = [];
  for (var k = 0; k < list.length; k++) {
    var want = list[k];
    var hit = (want.id && foundById[want.id]) || (want.ticket && foundByTk[want.ticket]) || null;
    tombstones.push({
      id: want.id || (hit ? hit.id : ""),
      ticket: want.ticket || (hit ? hit.ticket : "")
    });
  }
  addDeletedTombstones(delSh, tombstones, by, tombsOut);
  return rowsToDelete.length;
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
  /* GMT + trailing Z so Date cells compare correctly with client ISO times. */
  if (v instanceof Date) return Utilities.formatDate(v, "GMT", "yyyy-MM-dd'T'HH:mm:ss'Z'");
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
