/**
 * Pak Kret Territory Explorer -- Google Sheets backend (viewer read access).
 *
 * What this is: the API the hosted Territory Explorer page calls so a viewer
 * only has to sign in with Google -- no file picker, no per-viewer Drive
 * sharing to manage. It runs inside the "PakKret Data" Sheet, as that Sheet's
 * owner -- there is no separate server to host or pay for, and the Sheet
 * itself is the database. Modeled on the Route Planner's Apps Script backend
 * (see the Route Planner repo's "Sheets Sync - Apps Script Code.gs").
 *
 * ── Why this exists ──────────────────────────────────────────────────────
 * The dashboard used to have viewers sign in with an OAuth `drive.file`
 * token and pick the spreadsheet from a Picker before it could be read via
 * the Sheets REST API. That's not just a UX step: under `drive.file` scope,
 * ordinary Drive "Share" access does NOT by itself let the app read a file --
 * only running that exact file through the Picker records the per-file
 * grant. A viewer who never used the Picker got a 404 even though the sheet
 * was shared with them.
 *
 * This script sidesteps that entirely: it runs AS the sheet's owner (a bound
 * script, deployed "Execute as: Me"), so it already has permanent access.
 * The viewer only proves who they are with a lightweight Google Identity
 * Services sign-in (an ID token, not an API access token) -- no Drive/Sheets
 * OAuth scope is ever requested from them. Access control is an email
 * allowlist in this sheet instead of Drive sharing.
 *
 * ── Data layout ────────────────────────────────────────────────────────────
 * "meta", "rtr-YYYY-MM-*", "sev-YYYY-MM-*" -- written by
 *   update_territory_sheet.py (a plain local script, no browser) via the
 *   publishTerritory action below. This script only reads them back, by tab
 *   name, exactly as before.
 * "Viewers" -- who's allowed to read data. One column: email. Created
 *   automatically (with a sample row) the first time anyone signs in, if it
 *   doesn't exist yet -- replace the sample row with real teammate emails.
 * "Access Log" -- who opened the dashboard, how many times per day. One row per
 *   (day, email): date | email | visits | last visit time. A visit = one page
 *   load (the page sends a small "logVisit" call after it has rendered). "active sec" is the
 *   time the dashboard was really on screen (visible tab + recent activity), and "own-team sec"
 *   the part of it spent with the person's own CM/COM name selected (names listed in column C of
 *   their Viewers row). No clicks are recorded. Rows older than
 *   ACCESS_LOG_DAYS (45 = a month and a half) are deleted on every write, so
 *   the oldest day drops off as each new day starts. Created automatically.
 * "Access Summary" -- rebuilt from "Access Log" on every visit (page load, not the active-time reports): a people x days grid (last 14 days, shaded) + two charts. Names: optional 2nd column "name" on Viewers. Total visits, active
 *   days and last day per email inside that window. Created automatically.
 *   Neither tab is ever served to the page (see isReadableTab_).
 *
 * ── Auth (viewers) ─────────────────────────────────────────────────────────
 * The page signs the user in with Google Identity Services and sends the
 * resulting ID token on every request. This script verifies that token
 * against Google directly (no session/cookie trust needed) and checks the
 * token's audience against OAUTH_CLIENT_ID, so it only accepts tokens issued
 * for THIS app. The verified email is then checked against the Viewers tab.
 * getValuesBatch runs this same check, just once for a whole list of tabs
 * instead of once per tab -- see its own comment for why (Apps Script's
 * simultaneous-execution quota, not extra security).
 *
 * ── Speed and the device copy ─────────────────────────────────────────────
 * Verified tokens (5 min, never past their expiry) and the Viewers list (60 s) are cached, and every
 * readable tab is read from the Sheet once per data version, then served from CacheService (6 h).
 * publishTerritory bumps DATA_VERSION after writing, under the same script lock readers take on a
 * cache miss, so nobody reads or caches a half-written tab. A manual edit to a data tab in the Sheet
 * is NOT seen until the next publish (or 6 h): publish through update_territory_sheet.py.
 * Every read also returns deviceKey_(email): the page encrypts its local copy with it, so the copy
 * is unreadable without a signed-in Viewers account. Script property DEVICE_KEY_SECRET is created on
 * first use; deleting it makes every stored copy unreadable (they are simply downloaded again).
 *
 * ── Auth (publishing) ──────────────────────────────────────────────────────
 * publishTerritory and getSyncData aren't a person signing in -- they're
 * update_territory_sheet.py on the admin's own machine -- so neither can go
 * through the Viewers tab. Gated by a shared secret instead
 * (TERRITORY_SYNC_SECRET), same pattern as Route Planner's
 * syncStores/requireSyncSecret_. Neither endpoint does any business logic of
 * its own: getSyncData just hands back the raw tabs/meta as they currently
 * are, and publishTerritory writes exactly the tabs it's given and deletes
 * exactly the tab names it's told to -- every actual decision (targets, CM
 * rollups, which months survive retention, which months get merged in from
 * the Sheet's existing state) is made in the Python script, not here.
 *
 * ── SETUP (one-time) ─────────────────────────────────────────────────────
 *  1. Open the "PakKret Data" Sheet. Extensions -> Apps Script. Delete any
 *     starter code, paste this whole file in.
 *  2. Project Settings (gear icon, left sidebar) -> Script Properties -> Add:
 *       OAUTH_CLIENT_ID = 901392336998-4hkkmokj5mtph2u4c2dtem7mplv3o7sv.apps.googleusercontent.com
 *       (the same public Client ID already embedded in the dashboard's HTML
 *       -- it's already an OAuth "Web application" client with this site's
 *       origins authorized, and Identity Services sign-in can share it.)
 *       TERRITORY_SYNC_SECRET = <any random string -- generate one with, e.g.,
 *       `openssl rand -hex 24`. Also put this exact value into
 *       Config/territory_sync_secret.txt, which update_territory_sheet.py
 *       reads. Without this, "Anyone" access below means anyone, not just
 *       your own script, could overwrite the published data.>
 *  3. Deploy -> New deployment -> Type: Web app.
 *       - Execute as: Me
 *       - Who has access: Anyone
 *     ("Anyone" is fine here -- real access control happens via the ID token
 *     + Viewers tab check (reads) and the shared secret (publish), not via
 *     this deployment setting.)
 *  4. Deploy, authorize when prompted, copy the Web app URL into the page's
 *     VIEWER_SCRIPT_URL config AND into update_territory_sheet.py's SYNC_URL.
 *  5. Sign in once from the page -- this creates the Viewers tab. Edit the
 *     sample row to a real email, add the rest of the team below it.
 *  6. Optional cleanup: viewers no longer need the file Drive-shared with
 *     them individually -- the Viewers tab is now the real gate.
 */

function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);

    if (body.action === "getValues") {
      return jsonResponse_(getValuesForViewer_(body.idToken, body.tab));
    }

    if (body.action === "logVisit") {
      // Sent by the page AFTER it has rendered (fire-and-forget), so counting a visit never slows loading.
      return jsonResponse_(logVisitForViewer_(body.idToken));
    }

    if (body.action === "logActive") {
      // Sent by the page every few minutes and when the tab is hidden/closed: seconds the dashboard was really
      // on screen (visible tab + recent activity), plus seconds per selected CM/COM name. Names are matched to
      // the person's own team here (Viewers tab) -- the page never learns who "owns" which name.
      return jsonResponse_(logActiveForViewer_(body.idToken, body.seconds, body.views));
    }

    if (body.action === "getValuesBatch") {
      // Same viewer auth as getValues, but returns MULTIPLE tabs in one response -- see
      // getValuesBatchForViewer_'s own comment for why this exists.
      return jsonResponse_(getValuesBatchForViewer_(body.idToken, body.tabs));
    }

    if (body.action === "publishTerritory") {
      requireSyncSecret_(body.secret);
      return jsonResponse_(publishTerritory_(body));
    }

    if (body.action === "getSyncData") {
      // Read-only counterpart of publishTerritory, for update_territory_sheet.py to fetch
      // the Sheet's current state before merging in fresh local months -- gated by the same
      // secret (not a person signing in, so no ID token). See getSyncData_'s own comment for
      // why this round-trip exists.
      requireSyncSecret_(body.secret);
      return jsonResponse_(getSyncData_());
    }

    return jsonResponse_({ ok: false, error: "unknown action" });
  } catch (err) {
    return errorResponse_(err);
  }
}

// Only messages we wrote for the caller go back as-is; anything else (Apps Script / Sheets internals,
// quota names, "script property is not set") is logged for the owner and answered with a generic code.
var CALLER_ERROR_RE = /^(forbidden|not_signed_in|no_access|busy|bad_request)/;
function errorResponse_(err) {
  var msg = String((err && err.message) || err);
  if (CALLER_ERROR_RE.test(msg)) return jsonResponse_({ ok: false, error: msg });
  console.error(msg);
  return jsonResponse_({ ok: false, error: "server_error" });
}

// update_territory_sheet.py isn't a person signing in -- it's a script on the
// admin's own machine -- so it can't be checked against the Viewers tab. A
// shared secret (set once as a Script Property, and passed by the python
// script) is the minimum needed so this deployment's public URL alone isn't
// enough to overwrite the published data.
function requireSyncSecret_(secret) {
  var expected = PropertiesService.getScriptProperties().getProperty(
    "TERRITORY_SYNC_SECRET",
  );
  if (!expected)
    throw new Error(
      "TERRITORY_SYNC_SECRET script property is not set -- see setup notes at the top of this file",
    );
  if (secret !== expected) throw new Error("forbidden: bad sync secret");
}

// ---------- publishTerritory: dumb executor, no business logic ----------
// payload = {
//   tables: { "<tabName>": { headers: [...], rows: [[...], ...] }, ... },
//   meta: { rtr_months: [...], sev_months: [...], updated_at: <ms> },
//   deleteTabs: ["<tabName>", ...],
// }
// Writes each table as a plain grid (identical shape to what the browser's
// own writeTableTab already wrote -- the read side, scriptReadTable, is
// agnostic to how a tab was populated). Writes meta as a single JSON string
// in cell A1 of the "meta" tab -- scriptReadTab already does
// values.map(r=>r[0]).join("") then JSON.parse, and a join-of-one is exactly
// that string, so no viewer-side change is needed for this. Deletes every
// tab name in deleteTabs -- retention/pruning is the Python script's
// decision, this just carries it out.
// Tab names the publisher may write or delete: the monthly data tabs and "meta" -- never Viewers,
// Access Log, Access Summary or anything else. If the sync secret ever leaked, this is what keeps it
// from being a way to edit the allowlist.
function isPublishableTab_(name) {
  return name === "meta" || /^(rtr|sev)-/.test(String(name));
}

function publishTerritory_(payload) {
  // Readers that miss the cache take the same lock before reading tabs (readTabsCached_), so nobody
  // reads (or caches) a tab while it is half rewritten. The data version is bumped last: until then
  // every reader keeps getting the previous, complete version from the cache.
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(120000)) throw new Error("busy: another publish is running");
  try {
    var out = publishTerritoryLocked_(payload);
    PropertiesService.getScriptProperties().setProperty("DATA_VERSION", String(Date.now()));
    return out;
  } finally {
    lock.releaseLock();
  }
}

function publishTerritoryLocked_(payload) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tables = payload.tables || {};
  Object.keys(tables)
    .concat(payload.deleteTabs || [])
    .forEach(function (name) {
      if (!isPublishableTab_(name)) throw new Error("forbidden: tab not publishable: " + name);
    });
  Object.keys(tables).forEach(function (tabName) {
    var t = tables[tabName];
    var sheet = ss.getSheetByName(tabName);
    if (!sheet) sheet = ss.insertSheet(tabName);
    sheet.clearContents();
    var grid = [t.headers].concat(t.rows);
    if (grid.length && grid[0].length) {
      var range = sheet.getRange(1, 1, grid.length, grid[0].length);
      // Set BEFORE writing, not after: Range.setValues() does the same locale-aware
      // auto-detection as USER_ENTERED input (unlike the old direct-REST-API sync, which
      // explicitly used RAW to avoid this) -- a label like "May 2026" or "Aug.26" gets
      // silently parsed into a real date, which then serializes to a full ISO timestamp
      // ("2026-05-01T00:00:00.000Z") the instant a viewer reads it back as JSON. This is
      // the exact same bug class as Route Planner's "7-11 got parsed as a date" fix --
      // forcing the whole range to plain text before the values land avoids it entirely,
      // regardless of which specific column would otherwise look date-like.
      range.setNumberFormat("@");
      range.setValues(grid);
    }
  });

  if (payload.meta) {
    var metaSheet = ss.getSheetByName("meta");
    if (!metaSheet) metaSheet = ss.insertSheet("meta");
    metaSheet.clearContents();
    var metaRange = metaSheet.getRange(1, 1);
    metaRange.setNumberFormat("@");
    metaRange.setValue(JSON.stringify(payload.meta));
  }

  (payload.deleteTabs || []).forEach(function (tabName) {
    var sheet = ss.getSheetByName(tabName);
    if (sheet) ss.deleteSheet(sheet);
  });

  return {
    ok: true,
    tablesWritten: Object.keys(tables).length,
    tabsDeleted: (payload.deleteTabs || []).length,
  };
}

// ---------- getSyncData: update_territory_sheet.py's read-before-merge ----------
// Returns every existing rtr-/sev- tab as a raw grid, plus meta, in the exact same
// {tables: {tabName: {headers, rows}}, meta: {...}} shape publishTerritory_ writes --
// so update_territory_sheet.py can merge fresh local months into this directly with no
// reconstruction step (unlike Route Planner/TOL Tracker, this project's storage is
// already flat per-month tabs, not one nested blob, so there's no nested shape to rebuild).
// Exists so a local run missing an older source file can't make that month silently
// vanish from the dashboard -- see build_payload's own docstring in the Python script.
function getSyncData_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tables = {};
  var meta = null;
  ss.getSheets().forEach(function (sheet) {
    var name = sheet.getName();
    if (name === "meta") {
      var metaValues = sheet.getDataRange().getValues();
      var joined = metaValues
        .map(function (r) {
          return r[0];
        })
        .join("");
      try {
        meta = JSON.parse(joined);
      } catch (e) {
        meta = null;
      }
      return;
    }
    if (name.indexOf("rtr-") !== 0 && name.indexOf("sev-") !== 0) return;
    var values = sheet.getDataRange().getValues();
    if (!values.length || !values[0].length) return;
    tables[name] = { headers: values[0], rows: values.slice(1) };
  });
  return { ok: true, tables: tables, meta: meta };
}

// ---------- auth ----------

// Verifies the ID token directly against Google (not just trusting the client) and
// checks it was issued for THIS app specifically, via the audience claim.
var TOKEN_CACHE_SECONDS = 300;
function verifyIdToken_(idToken) {
  if (!idToken || typeof idToken !== "string" || idToken.length > 4096) return null;
  var cache = CacheService.getScriptCache();
  var ck = "tok:" + sha256_(idToken);
  var hit = cache.get(ck);
  if (hit) return hit;
  var v = verifyIdTokenRemote_(idToken);
  if (!v) return null;
  // remembered at most 5 minutes and never past the token's own expiry
  var ttl = Math.min(TOKEN_CACHE_SECONDS, Math.floor((v.exp * 1000 - Date.now()) / 1000));
  if (ttl > 5) cache.put(ck, v.email, ttl);
  return v.email;
}

function sha256_(text) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8));
}

function verifyIdTokenRemote_(idToken) {
  var resp = UrlFetchApp.fetch(
    "https://oauth2.googleapis.com/tokeninfo?id_token=" +
      encodeURIComponent(idToken),
    { muteHttpExceptions: true },
  );
  if (resp.getResponseCode() !== 200) return null;
  var data = JSON.parse(resp.getContentText());
  var expectedClientId =
    PropertiesService.getScriptProperties().getProperty("OAUTH_CLIENT_ID");
  if (!expectedClientId)
    throw new Error(
      "OAUTH_CLIENT_ID script property is not set -- see setup notes at the top of this file",
    );
  if (data.aud !== expectedClientId) return null;
  if (!data.email || data.email_verified !== "true") return null;
  return { email: data.email, exp: Number(data.exp) || 0 };
}

// Looks up whether a verified email is on the allowlist. Creates the Viewers tab
// (with a sample row) on first use if it doesn't exist yet, so there's something to edit.
function lookupViewer_(email) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Viewers");
  if (!sheet) {
    sheet = ss.insertSheet("Viewers");
    sheet.appendRow(["email"]);
    sheet.appendRow(["example@gmail.com"]);
    sheet.setFrozenRows(1);
    return false; // just created -- nothing real to match against yet
  }
  var cache = CacheService.getScriptCache();
  var list = cache.get("viewers");
  if (list == null) {
    list = "\n" + sheet.getRange(1, 1, Math.max(sheet.getLastRow(), 1), 1).getValues()
      .slice(1)
      .map(function (r) { return String(r[0]).trim().toLowerCase(); })
      .filter(String)
      .join("\n") + "\n";
    if (list.length < 90000) cache.put("viewers", list, 60); // a Viewers edit takes effect within a minute
  }
  return list.indexOf("\n" + String(email).trim().toLowerCase() + "\n") !== -1;
}

// ---------- device key ----------
// The page keeps the last data on the device encrypted (AES-GCM) with this key. It is handed out only
// after a verified sign-in of a Viewers row, and differs per person, so the stored copy is unreadable
// without signing in, and another account on the same browser cannot read it. Removing someone from
// Viewers means they never get the key again.
function deviceKey_(email) {
  var props = PropertiesService.getScriptProperties();
  var secret = props.getProperty("DEVICE_KEY_SECRET");
  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty("DEVICE_KEY_SECRET", secret);
  }
  var mac = Utilities.computeHmacSha256Signature(String(email).toLowerCase(), secret);
  return Utilities.base64Encode(mac); // 32 bytes = an AES-256 key
}

// ---------- tab cache ----------
// Tabs are read from the Sheet once per data version and then served from CacheService (6 h, the
// maximum), so after a publish only the first viewer waits for the Sheet. Cache keys carry
// DATA_VERSION, which publishTerritory_ bumps after writing: old entries are simply never asked for
// again. Values over CacheService's 100 KB limit are split into parts.
var TAB_CACHE_SECONDS = 21600;
var PART_CHARS = 90000;
function dataVersion_() {
  return PropertiesService.getScriptProperties().getProperty("DATA_VERSION") || "0";
}
function cacheGetJson_(cache, key) {
  var head = cache.get(key);
  if (head == null) return null;
  var n = Number(head);
  if (!(n > 0)) return null;
  var names = [];
  for (var i = 0; i < n; i++) names.push(key + "#" + i);
  var got = cache.getAll(names), text = "";
  for (var j = 0; j < n; j++) {
    if (got[names[j]] == null) return null; // a part was evicted: treat as a miss
    text += got[names[j]];
  }
  return JSON.parse(text);
}
function cachePutJson_(cache, key, value) {
  var text = JSON.stringify(value), parts = {}, n = Math.ceil(text.length / PART_CHARS) || 1;
  for (var i = 0; i < n; i++) parts[key + "#" + i] = text.slice(i * PART_CHARS, (i + 1) * PART_CHARS);
  try {
    cache.putAll(parts, TAB_CACHE_SECONDS);
    cache.put(key, String(n), TAB_CACHE_SECONDS);
  } catch (e) {
    // too big for the cache in total: serve it uncached, nothing breaks
  }
}
// {tab: values | null (missing)} for readable tab names, cache first
function readTabsCached_(tabs) {
  var cache = CacheService.getScriptCache(), ver = dataVersion_(), out = {}, miss = [];
  tabs.forEach(function (tab) {
    var v = cacheGetJson_(cache, "tab:" + ver + ":" + tab);
    if (v) out[tab] = v; else miss.push(tab);
  });
  if (!miss.length) return out;
  // wait for a running publish to finish, so a half-written tab is never read or cached
  var lock = LockService.getScriptLock();
  var locked = lock.tryLock(60000);
  try {
    var ver2 = dataVersion_(), ss = SpreadsheetApp.getActiveSpreadsheet();
    miss.forEach(function (tab) {
      var sheet = ss.getSheetByName(tab);
      var values = sheet ? sheet.getDataRange().getValues() : null;
      out[tab] = values;
      if (values && locked) cachePutJson_(cache, "tab:" + ver2 + ":" + tab, values);
    });
  } finally {
    if (locked) lock.releaseLock();
  }
  return out;
}

// The person's own team: names in column C of their Viewers row (their CM / COM / AE names, comma or / separated).
function viewerTeam_(email) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Viewers");
  var team = {};
  if (!sheet || sheet.getLastRow() < 2 || sheet.getLastColumn() < 3) return team;
  var lower = String(email).trim().toLowerCase();
  sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues().forEach(function (r) {
    if (String(r[0]).trim().toLowerCase() !== lower) return;
    String(r[2] || "")
      .split(/[,/;\n]/)
      .forEach(function (n) {
        n = n.trim().toLowerCase();
        if (n) team[n] = true;
      });
  });
  return team;
}

// ---------- Access log ----------
var ACCESS_LOG_DAYS = 45; // a month and a half; older rows are pruned on every write
var ACCESS_LOG_TZ = "Asia/Bangkok";

function accessDayKey_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, ACCESS_LOG_TZ, "yyyy-MM-dd");
  return String(v).trim();
}

// Adds one visit for this email today, then drops rows older than ACCESS_LOG_DAYS. Never throws:
// a logging problem must not stop anyone from seeing the dashboard. The Access Summary is rebuilt
// only on a visit (rebuild true), not on every 3-minute active-time report: the rebuild holds the
// script lock for seconds, and reports queued behind it past waitLock's 5 s were dropped.
function logAccess_(email, addVisits, addActiveSec, addOwnSec, rebuild) {
  if (addVisits === undefined) addVisits = 1;
  addActiveSec = addActiveSec || 0;
  addOwnSec = addOwnSec || 0;
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(5000);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Access Log");
    if (!sheet) {
      sheet = ss.insertSheet("Access Log");
      sheet.appendRow(["date", "email", "visits", "last visit", "active sec", "own-team sec"]);
      sheet.setFrozenRows(1);
      sheet.getRange("A:A").setNumberFormat("@"); // keep the day as plain text, not a date cell
      sheet.getRange("D:D").setNumberFormat("@");
    }
    if (!sheet.getRange(1, 5).getValue()) sheet.getRange(1, 5, 1, 2).setValues([["active sec", "own-team sec"]]); // older logs had 4 columns
    var now = new Date();
    var today = Utilities.formatDate(now, ACCESS_LOG_TZ, "yyyy-MM-dd");
    var stamp = Utilities.formatDate(now, ACCESS_LOG_TZ, "HH:mm:ss");
    var lower = String(email).trim().toLowerCase();
    var last = sheet.getLastRow();
    var hit = 0;
    if (last >= 2) {
      var vals = sheet.getRange(2, 1, last - 1, 3).getValues();
      for (var i = vals.length - 1; i >= 0; i--) {
        if (accessDayKey_(vals[i][0]) !== today) break; // rows are in date order: today's are at the bottom
        if (String(vals[i][1]).trim().toLowerCase() === lower) {
          hit = i + 2;
          break;
        }
      }
    }
    if (hit) {
      var curRow = sheet.getRange(hit, 3, 1, 4).getValues()[0];
      sheet.getRange(hit, 3, 1, 4).setValues([
        [
          (Number(curRow[0]) || 0) + addVisits,
          stamp,
          (Number(curRow[2]) || 0) + addActiveSec,
          (Number(curRow[3]) || 0) + addOwnSec,
        ],
      ]);
    } else {
      sheet.appendRow([today, lower, addVisits, stamp, addActiveSec, addOwnSec]);
      sheet.getRange(sheet.getLastRow(), 1).setNumberFormat("@").setValue(today);
    }
    // prune: delete rows from the top while their day is before the cutoff
    var cutoff = Utilities.formatDate(new Date(now.getTime() - ACCESS_LOG_DAYS * 86400000), ACCESS_LOG_TZ, "yyyy-MM-dd");
    var rows = sheet.getLastRow() - 1;
    if (rows > 0) {
      var days = sheet.getRange(2, 1, rows, 1).getValues();
      var old = 0;
      while (old < days.length && accessDayKey_(days[old][0]) < cutoff) old++;
      if (old > 0) sheet.deleteRows(2, old);
    }
    if (rebuild) rebuildAccessSummary_(ss, sheet);
  } catch (err) {
    // swallow: logging is best-effort
  } finally {
    try {
      lock.releaseLock();
    } catch (e2) {}
  }
}

// ---------- Access Summary ----------
var ACCESS_GRID_DAYS = 14; // days shown as columns in the grid (the log itself keeps ACCESS_LOG_DAYS)

// Pure data step (no Sheets calls), so it can be checked on its own.
//   data:   [[day, email, visits], ...] from the log     names: {email: shortName} from the Viewers tab
//   dayKeys: the ACCESS_GRID_DAYS day labels shown as columns, oldest first
// Returns people sorted by total visits (whole window), each with their per-day cells, plus per-day totals.
function buildAccessGrid_(data, names, dayKeys) {
  var people = {};
  var perDay = {};
  data.forEach(function (r) {
    var day = accessDayKey_(r[0]);
    var email = String(r[1]).trim().toLowerCase();
    var v = Number(r[2]) || 0;
    if (!day || !email) return;
    var p = people[email] || (people[email] = { email: email, total: 0, activeSec: 0, ownSec: 0, ownDays: 0, byDay: {} });
    p.total += v;
    p.activeSec += Number(r[4]) || 0;
    p.ownSec += Number(r[5]) || 0;
    if ((Number(r[5]) || 0) >= 30) p.ownDays += 1; // a day counts as "saw own team" with at least 30 s on their own name
    p.byDay[day] = (p.byDay[day] || 0) + v;
    var d = perDay[day] || (perDay[day] = { visits: 0, people: {} });
    d.visits += v;
    d.people[email] = true;
  });
  var list = Object.keys(people)
    .map(function (k) {
      return people[k];
    })
    .sort(function (a, b) {
      return b.total - a.total || (a.email < b.email ? -1 : 1);
    })
    .map(function (p) {
      var nm = (names && names[p.email]) || p.email.split("@")[0];
      return {
        name: nm,
        email: p.email,
        total: p.total,
        activeMin: Math.round(p.activeSec / 60),
        ownMin: Math.round(p.ownSec / 60),
        ownDays: p.ownDays,
        cells: dayKeys.map(function (k) {
          return p.byDay[k] || "";
        }),
      };
    });
  var days = Object.keys(perDay)
    .sort()
    .map(function (k) {
      return [k, perDay[k].visits, Object.keys(perDay[k].people).length];
    });
  return { people: list, days: days };
}

// Rebuilds "Access Summary" on every visit (plain values + built-in colour scale, no formulas to break):
//   A..P  grid: one row per person, last ACCESS_GRID_DAYS days as columns, shaded by visits, Total = whole window
//   R:S   visits per person (feeds the bar chart)      U:W  visits / people per day (feeds the day chart)
// Names come from an optional second column "name" on the Viewers tab; otherwise the part of the email before @.
function rebuildAccessSummary_(ss, logSheet) {
  var sh = ss.getSheetByName("Access Summary") || ss.insertSheet("Access Summary");
  var n = logSheet.getLastRow() - 1;
  var data = n > 0 ? logSheet.getRange(2, 1, n, 6).getValues() : [];
  var names = {};
  var hasTeam = {}; // people with no team in Viewers column C (admins) show "-" for the own-team columns
  var vs = ss.getSheetByName("Viewers");
  if (vs && vs.getLastRow() >= 2 && vs.getLastColumn() >= 2) {
    vs.getRange(2, 1, vs.getLastRow() - 1, Math.min(vs.getLastColumn(), 3)).getValues().forEach(function (r) {
      var e = String(r[0]).trim().toLowerCase();
      var nm = String(r[1] || "").trim();
      if (e && nm) names[e] = nm;
      if (e && String(r[2] || "").trim()) hasTeam[e] = true;
    });
  }
  var now = new Date();
  var dayKeys = [];
  var dayLabels = [];
  for (var k = ACCESS_GRID_DAYS - 1; k >= 0; k--) {
    var key = Utilities.formatDate(new Date(now.getTime() - k * 86400000), ACCESS_LOG_TZ, "yyyy-MM-dd");
    dayKeys.push(key);
    dayLabels.push(key.slice(5)); // MM-dd
  }
  var g = buildAccessGrid_(data, names, dayKeys);

  sh.clear();
  sh.getCharts().forEach(function (c) {
    sh.removeChart(c);
  });
  sh.setConditionalFormatRules([]);
  // text only where a value could be mistaken for a date ("10-27", "2026-10-27"); counts stay real numbers
  sh.getRange("A:A").setNumberFormat("@");
  sh.getRange("1:1").setNumberFormat("@");
  sh.getRange("V:V").setNumberFormat("@");
  sh.getRange("Z:Z").setNumberFormat("@");
  var head = ["name"].concat(dayLabels).concat(["Total (" + ACCESS_LOG_DAYS + "d)", "Active min", "Own team min", "Days saw own team"]);
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight("bold");
  var rows = g.people.map(function (p) {
    return [p.name].concat(p.cells).concat([p.total, p.activeMin, hasTeam[p.email] ? p.ownMin : "-", hasTeam[p.email] ? p.ownDays : "-"]);
  });
  if (rows.length) {
    sh.getRange(2, 1, rows.length, head.length).setValues(rows);
    sh.getRange(2, 2, rows.length, ACCESS_GRID_DAYS + 4).setHorizontalAlignment("center");
    var rule = SpreadsheetApp.newConditionalFormatRule()
      .setGradientMinpoint("#ffffff")
      .setGradientMaxpoint("#0f766e")
      .setRanges([sh.getRange(2, 2, rows.length, ACCESS_GRID_DAYS)])
      .build();
    sh.setConditionalFormatRules([rule]);
  }
  sh.getRange(1, 2, 1, head.length - 1).setHorizontalAlignment("center");
  sh.setFrozenRows(1);
  sh.setFrozenColumns(1);
  sh.setColumnWidth(1, 150);
  for (var c = 2; c <= head.length; c++) sh.setColumnWidth(c, 54);
  sh.setColumnWidth(head.length - 3, 84);
  sh.setColumnWidth(head.length - 2, 80);
  sh.setColumnWidth(head.length - 1, 96);
  sh.setColumnWidth(head.length, 120);

  // helper tables that feed the two charts (kept to the right, out of the way)
  sh.getRange(1, 22, 1, 3).setValues([["name", "active min", "own team min"]]).setFontWeight("bold");
  if (g.people.length)
    sh.getRange(2, 22, g.people.length, 3).setValues(
      g.people.map(function (p) {
        return [p.name, p.activeMin, p.ownMin];
      }),
    );
  sh.getRange(1, 26, 1, 3).setValues([["day", "visits", "people"]]).setFontWeight("bold");
  if (g.days.length) sh.getRange(2, 26, g.days.length, 3).setValues(g.days);

  try {
    var below = Math.max(rows.length + 3, 6);
    var np = Math.max(g.people.length, 1);
    sh.insertChart(
      sh
        .newChart()
        .asBarChart()
        .addRange(sh.getRange(1, 22, np + 1, 3))
        .setNumHeaders(1)
        .setPosition(below, 1, 0, 0)
        .setOption("title", "Minutes on the dashboard per person (" + ACCESS_LOG_DAYS + " days)")
        .setOption("legend", { position: "bottom" })
        .setOption("colors", ["#9fd3cc", "#0f766e"])
        .setOption("width", 520)
        .setOption("height", Math.max(220, 40 + np * 28))
        .build(),
    );
    sh.insertChart(
      sh
        .newChart()
        .asColumnChart()
        .addRange(sh.getRange(1, 26, Math.max(g.days.length, 1) + 1, 2))
        .setNumHeaders(1)
        .setPosition(below, 9, 0, 0)
        .setOption("title", "Visits per day")
        .setOption("legend", { position: "none" })
        .setOption("colors", ["#0f766e"])
        .setOption("width", 520)
        .setOption("height", 260)
        .build(),
    );
  } catch (e) {}
}

// Counts one visit for the signed-in, allow-listed viewer (one page load = one call).
function logVisitForViewer_(idToken) {
  var email = verifyIdToken_(idToken);
  if (!email || !lookupViewer_(email)) return { ok: false };
  logAccess_(email, 1, 0, 0, true);
  return { ok: true };
}

// Adds time looked at the dashboard. seconds = active seconds since the page's last report (capped, so a bad
// client can't inflate it); views = {selected CM/COM/AE name: seconds}. Seconds on a name that is in this
// person's own team (Viewers column C) also count as "own team" time.
function logActiveForViewer_(idToken, seconds, views) {
  var email = verifyIdToken_(idToken);
  if (!email || !lookupViewer_(email)) return { ok: false };
  var sec = Math.max(0, Math.min(Number(seconds) || 0, 900));
  if (!sec) return { ok: true };
  var team = viewerTeam_(email);
  var own = 0;
  Object.keys(views || {})
    .slice(0, 12)
    .forEach(function (name) {
      if (team[String(name).trim().toLowerCase()]) own += Math.max(0, Math.min(Number(views[name]) || 0, sec));
    });
  logAccess_(email, 0, sec, Math.min(own, sec), false);
  return { ok: true };
}

// ---------- getValues: the whole point of this script ----------
// Returns one tab's raw grid, in the same {values: [[...]]} shape the Sheets
// REST API's values.get already returns -- so the dashboard's existing
// per-row parsing logic (readRtrMonthGroup, readSevMonthGroup, ...) doesn't
// need to change at all, only the transport that feeds it.
function getValuesForViewer_(idToken, tab) {
  var email = verifyIdToken_(idToken);
  if (!email) return { ok: false, error: "not_signed_in" };
  if (!lookupViewer_(email)) {
    return {
      ok: false,
      error: "no_access",
      message:
        "บัญชีนี้ (" +
        email +
        ") ยังไม่ได้รับสิทธิ์ดูข้อมูล -- แจ้งผู้ดูแลให้เพิ่มอีเมลนี้ในแท็บ Viewers",
    };
  }
  if (!tab || !isReadableTab_(tab)) return { ok: false, error: "no_such_tab" };
  var values = readTabsCached_([tab])[tab];
  if (!values) return { ok: false, error: "no_such_tab" };
  return { ok: true, values: values, deviceKey: deviceKey_(email) };
}

// ---------- getValuesBatch: same viewer auth as getValues, but for MULTIPLE tabs ----------
// loadFromCloud used to fire one getValues call PER TAB -- ~54 for a full 6-month load --
// comfortably over Apps Script's own simultaneous-execution quota (documented around 30
// for a personal Google account) the moment more than a couple of viewers load around the
// same time; past that ceiling Apps Script starts returning degraded/error responses that
// often carry no CORS header at all, which the browser reports as a misleading "blocked by
// CORS policy" instead of the real cause. Doing the auth check ONCE here and returning
// every requested tab's raw grid together cuts a full page load down to about 2 requests
// total (one for meta, one for everything else), regardless of how many months that
// covers -- so the simultaneous-execution ceiling is no longer in reach even with several
// viewers loading at once. Per-tab results use the exact same {ok, values} / {ok, error}
// shape getValues already returns, keyed by tab name, so scriptGetValuesBatch on the
// dashboard side can reuse getValues' own error handling per tab.
function getValuesBatchForViewer_(idToken, tabs) {
  var email = verifyIdToken_(idToken);
  if (!email) return { ok: false, error: "not_signed_in" };
  if (!lookupViewer_(email)) {
    return {
      ok: false,
      error: "no_access",
      message:
        "บัญชีนี้ (" +
        email +
        ") ยังไม่ได้รับสิทธิ์ดูข้อมูล -- แจ้งผู้ดูแลให้เพิ่มอีเมลนี้ในแท็บ Viewers",
    };
  }
  if (!Array.isArray(tabs) || tabs.length > 200) return { ok: false, error: "bad_request" };
  var result = {}, wanted = [];
  tabs.forEach(function (tab) {
    if (typeof tab === "string" && isReadableTab_(tab)) wanted.push(tab);
    else result[tab] = { ok: false, error: "no_such_tab" };
  });
  var got = readTabsCached_(wanted);
  wanted.forEach(function (tab) {
    result[tab] = got[tab] ? { ok: true, values: got[tab] } : { ok: false, error: "no_such_tab" };
  });
  return { ok: true, tabs: result, deviceKey: deviceKey_(email) };
}

// Being on the Viewers allowlist only proves WHO someone is, not that every tab in the
// spreadsheet is meant for them -- without this, an approved viewer could ask for the
// "Viewers" tab itself and read every other approved teammate's email. Only the tabs the
// dashboard actually reads are servable; everything else (including "Viewers") answers
// the same "no_such_tab" as a genuinely missing tab, so this doesn't even reveal that a
// tab exists but is off-limits.
function isReadableTab_(tab) {
  return (
    tab === "meta" || tab.indexOf("rtr-") === 0 || tab.indexOf("sev-") === 0
  );
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON,
  );
}
