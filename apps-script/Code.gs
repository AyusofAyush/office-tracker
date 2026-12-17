/* Track — Apps Script backend (the Sheet API)
 *
 * Paste two files into the Sheet's Apps Script project:
 *   Code.gs   (this file)
 *   Logic.gs  (a copy of ../logic.js — the page loads the same file, so both sides agree)
 *
 * Tabs it manages:
 *   Settings    key / value (Google client ID, allowed emails, WFO target, credits, sleep)
 *   Categories  day categories: type + office / deep / family hours per day
 *   Fields      the things you mark each day: tick / multi / text
 *   Summary     one row per month, written by this script; past months are frozen here
 *   Dec26, …    one tab per month, created automatically on the first sign-in of a new IST month
 *
 * API (deployed as a Web app: Execute as Me, Who has access: Anyone):
 *   GET                   the OAuth client ID, and this month's office days against the target.
 *   POST {token, action}  needs a Google ID token for an email in ALLOWED_EMAILS:
 *        bootstrap | month | save | addCategory | updateCategory | addField | updateField |
 *        addOption | removeOption | setActive | updateSettings
 *
 * The Settings, Categories and Fields tabs are the source of truth. Every request reads them fresh,
 * each new month's tab is built from them, and the current month's tab is kept in step with them.
 * Months that have ended are never touched.
 *
 * The sign-in values live in the Sheet's Settings tab: the OAuth client ID in B2 and the allowed
 * emails in B3. The addresses below are dummies that never grant access; replace them in the Sheet,
 * or here in the Apps Script editor before running setup. Don't commit real emails to GitHub.
 * There is no client secret anywhere: the page gets a signed ID token from Google, and verify_()
 * checks it. Run Track → Check setup to confirm.
 *
 * Audit: every save stamps the day's row with the verified email and the time (AUDIT_COLS in Logic.gs).
 * Edits made by hand in the Sheet aren't stamped; the Sheet's own version history covers those.
 */

var TZ = "Asia/Kolkata";
var TAB = { settings: "Settings", categories: "Categories", fields: "Fields", summary: "Summary" };
var SETTINGS_HEAD = ["Key", "Value", "Notes"];
var CAT_HEAD = ["Category", "Type", "Sleep h", "Office h", "Deep h", "Family h", "Active"];
var FIELD_HEAD = ["Field", "Type", "Options", "Hours bucket", "Hours", "Active"];
var SUMMARY_HEAD = ["Month", "Working days", "Required WFO", "WFO days", "Credits counted", "Attended",
  "Shortfall", "WFO %", "Days logged", "Sleep h", "Office h", "Deep h", "Family h", "Exercise h", "Unidentified h", "Frozen", "Data"];

/**
 * Who can sign in: one email per line, in quotes, with a comma after each. setup copies this list
 * into Settings!B3 while that cell has no real email. After that, B3 is the list that counts.
 * These are dummies that never grant access.
 */
var ALLOWED_EMAILS_START = [
  "your-email@example.com",
  "second-email@example.com"
];

/* ===== Menu & one-time setup ======================================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu("Track")
    .addItem("Set up / repair tabs", "setup")
    .addItem("Check setup", "checkSetup")
    .addItem("Create this month's tab", "createCurrentMonth")
    .addItem("Refresh Summary", "refreshSummary")
    .addSeparator()
    .addItem("Install 1st-of-month trigger", "installMonthlyTrigger")
    .addToUi();
}

/** Checks the sign-in values as soon as one is edited by hand in the Settings tab. */
function onEdit(e) {
  var r = e && e.range;
  if (r && r.getSheet().getName() === TAB.settings && r.getRow() <= 3) checkSetup();
}

/** Run once from the editor. Safe to re-run: it adds what is missing and keeps what is there. */
function setup() {
  var L = TrackLogic;
  var ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TZ);

  var found = strayValues_(ss.getSheetByName(TAB.settings));
  var settingRows = [
    ["GOOGLE_CLIENT_ID", found.clientId, "OAuth 2.0 Web client ID (ends in .apps.googleusercontent.com). Never the client secret."],
    ["ALLOWED_EMAILS", found.emails || startEmails_(), "REPLACE the dummies with your Google account emails, separated by commas. Only these accounts can see daily details and write."],
    ["WFO_DAYS_PER_WEEK", L.DEFAULT_SETTINGS.WFO_DAYS_PER_WEEK, "Monthly target = ceil(working days × this ÷ 5). Holidays/leave on weekdays lower it."],
    ["WFO_CREDITS_PER_QUARTER", L.DEFAULT_SETTINGS.WFO_CREDITS_PER_QUARTER, "WFO Credit days that count as WFO per calendar quarter."],
    ["SLEEP_HOURS", L.DEFAULT_SETTINGS.SLEEP_HOURS, "Usual hours of sleep per logged day. A category can have its own in the Categories tab (Sleep h)."]
  ];
  var st = ensureTab_(ss, TAB.settings, SETTINGS_HEAD, settingRows);
  var have = Object.keys(readSettings_());
  settingRows.forEach(function (r) { // put back a row that was deleted
    if (have.indexOf(r[0]) < 0) st.getRange(st.getLastRow() + 1, 1, 1, r.length).setValues([r]);
  });
  // Real emails put in ALLOWED_EMAILS_START after a first setup replace the dummy, never real ones.
  var now = readSettings_();
  if (!allowedEmails_(now).length && allowedEmails_({ ALLOWED_EMAILS: startEmails_() }).length) {
    st.getRange(rowByName_(st, "ALLOWED_EMAILS"), 2).setValue(startEmails_());
  }
  st.setColumnWidth(1, 200); st.setColumnWidth(2, 360); st.setColumnWidth(3, 520);

  var cat = ensureTab_(ss, TAB.categories, CAT_HEAD, L.DEFAULT_CATEGORIES.map(function (c) {
    return [c.name, c.type, "", c.office, c.deep, c.family, true]; // blank sleep = SLEEP_HOURS
  }));
  listRule_(cat, "Type", L.TYPES);
  checkbox_(column_(cat, "Active"));
  cat.setColumnWidth(1, 200);

  var fl = ensureTab_(ss, TAB.fields, FIELD_HEAD, L.DEFAULT_FIELDS.map(function (f) {
    return [f.name, f.type, f.options.join(", "), f.bucket, f.hours, true];
  }));
  listRule_(fl, "Type", L.FIELD_TYPES);
  listRule_(fl, "Hours bucket", L.BUCKETS.filter(String));
  checkbox_(column_(fl, "Active"));
  fl.setColumnWidth(1, 200); fl.setColumnWidth(3, 360);

  var sm = ensureTab_(ss, TAB.summary, SUMMARY_HEAD, []);
  sm.hideColumns(SUMMARY_HEAD.length);
  sm.getRange("A2:A").setNumberFormat("@"); // "Dec26" must stay text, not become a date

  var blank = ss.getSheetByName("Sheet1");
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);

  Logger.log("Setup done. Next: fill in Settings!B2 (OAuth client ID) and B3 (your email), run checkSetup, then Deploy → New deployment → Web app.");
}

/** Says what is still missing before sign-in can work. */
function checkSetup() {
  var ss = SpreadsheetApp.getActive();
  var problems = [];
  if (typeof TrackLogic === "undefined") problems.push("Logic.gs is missing: paste logic.js into a script file named Logic.");
  var missing = Object.keys(TAB).filter(function (k) { return !ss.getSheetByName(TAB[k]); });
  [[TAB.categories, CAT_HEAD], [TAB.fields, FIELD_HEAD]].forEach(function (t) {
    var sh = ss.getSheetByName(t[0]);
    var gone = sh ? t[1].filter(function (h) { return headers_(sh).indexOf(h) < 0; }) : [];
    if (gone.length) problems.push("The " + t[0] + " tab has no column called " + gone.join(", ") + ". If you renamed one, change it back; otherwise run setup.");
  });
  if (missing.length) problems.push("Run setup: missing tab " + missing.map(function (k) { return TAB[k]; }).join(", ") + ".");
  else {
    var s = readSettings_();
    var noRow = Object.keys(TrackLogic.DEFAULT_SETTINGS).concat("GOOGLE_CLIENT_ID", "ALLOWED_EMAILS").filter(function (k) { return !(k in s); });
    if (noRow.length) problems.push("The Settings tab has no row for " + noRow.join(", ") + " in column A. Run setup to repair it.");
    var id = String(s.GOOGLE_CLIENT_ID || "").trim();
    if (!id) problems.push("Settings!B2 (GOOGLE_CLIENT_ID) is empty.");
    else if (/^GOCSPX-/.test(id)) problems.push("Settings!B2 holds a client SECRET. Remove it and paste the client ID instead.");
    else if (!/^\d+(-\w+)?\.apps\.googleusercontent\.com$/.test(id)) problems.push("Settings!B2 doesn't look like a client ID (123456-abc….apps.googleusercontent.com).");
    var em = checkEmails_(s);
    if (em.dummy.length) problems.push("Settings!B3 still has the dummy email " + em.dummy.join(", ") + ". Replace it with your Google account email.");
    if (em.invalid.length) problems.push("Settings!B3 has something that isn't an email: " + em.invalid.join(", ") + ".");
    if (!em.valid.length && !em.dummy.length && !em.invalid.length) problems.push("Settings!B3 (ALLOWED_EMAILS) is empty.");
    if (!em.valid.length) problems.push("Nobody can sign in yet.");
  }
  var msg = problems.length ? problems.join("  •  ") : "Settings look right. Can sign in: " + em.valid.join(", ") + ". Deploy as a Web app and put the /exec URL in index.html.";
  Logger.log(msg);
  ss.toast(msg, "Track setup", 15);
  return problems;
}

function createCurrentMonth() {
  withLock_(function () {
    var cfg = readConfig_();
    ensureMonth_(cfg, TrackLogic.monthKeyOfDate(today_()));
    summaries_(cfg);
  });
}

function refreshSummary() {
  withLock_(function () { summaries_(readConfig_()); });
}

/** Optional backup: creates the new month's tab at ~00:05 IST on the 1st, even if nobody opens the page. */
function installMonthlyTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === "createCurrentMonth") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("createCurrentMonth").timeBased().onMonthDay(1).atHour(0).nearMinute(5).inTimezone(TZ).create();
}

/* ===== HTTP ========================================================== */

/**
 * All the API says without a sign-in: the client ID the page needs to show Google's button (not a
 * secret), and what publicMonth() in Logic.gs allows. It only reads, so visitors can't cause writes.
 */
function doGet() {
  try {
    var cfg = readConfig_();
    return json_({
      ok: true,
      clientId: String(cfg.settings.GOOGLE_CLIENT_ID || "").trim(),
      month: TrackLogic.publicMonth(currentSummary_(cfg))
    });
  } catch (err) {
    return json_({ ok: false, error: "The tracker isn't set up yet." });
  }
}

/** This month worked out from its tab as of today, so a planned day counts once it arrives. Reads only. */
function currentSummary_(cfg) {
  var L = TrackLogic, ss = SpreadsheetApp.getActive();
  var today = today_(), key = L.monthKeyOfDate(today), p = L.parseMonthKey(key);
  var creditsBefore = 0;
  var sm = ss.getSheetByName(TAB.summary);
  var at = sm ? headers_(sm).indexOf("Data") : -1;
  if (at >= 0 && sm.getLastRow() >= 2) {
    sm.getRange(2, at + 1, sm.getLastRow() - 1, 1).getValues().forEach(function (r) {
      try { var s = JSON.parse(r[0]); if (s.key === key) creditsBefore = s.creditsBefore; } catch (_) { /* not a summary */ }
    });
  }
  var sh = ss.getSheetByName(key);
  var month = sh ? readMonth_(sh, cfg) : { key: key, year: p.y, month: p.m, rows: [], columns: [] };
  return L.computeMonth(month, cfg, { today: today, creditsBefore: creditsBefore });
}

function doPost(e) {
  var body;
  try { body = JSON.parse(e.postData.contents); } catch (_) { return json_({ ok: false, error: "Bad request" }); }
  try {
    var email = verify_(body.token, readSettings_());
    // Config is read inside the lock, so two quick changes can't overwrite each other.
    var out = withLock_(function () { return handle_(body, readConfig_(), email); });
    return json_(Object.assign({ ok: true, email: email }, out));
  } catch (err) {
    return json_({ ok: false, error: String((err && err.message) || err), auth: !!(err && err.auth) });
  }
}

function handle_(body, cfg, email) {
  var L = TrackLogic;
  var ss = SpreadsheetApp.getActive();
  var today = today_();
  var curKey = L.monthKeyOfDate(today);

  // Before any rule changes, freeze a month that just ended under the rules it ran with.
  if (/^(add|update|remove|set)/.test(String(body.action))) { ensureMonth_(cfg, curKey); summaries_(cfg); }

  switch (body.action) {
    case "bootstrap": {
      var sh = ensureMonth_(cfg, curKey); // a new IST month starts its tab here
      syncMonth_(cfg, sh); // pick up anything changed by hand in the Categories or Fields tab
      return {
        today: today,
        clientId: String(cfg.settings.GOOGLE_CLIENT_ID || "").trim(),
        allowedEmails: allowedEmails_(cfg.settings), // shown read-only, and only to signed-in owners
        config: clientConfig_(cfg),
        current: readMonth_(sh, cfg),
        summaries: summaries_(cfg),
        months: monthSheets_().map(function (m) { return m.key; }).reverse()
      };
    }
    case "month": {
      var msh = L.parseMonthKey(body.key) && ss.getSheetByName(body.key);
      if (!msh) throw new Error("No tab for " + body.key + ".");
      return { month: readMonth_(msh, cfg) };
    }
    case "save": {
      var row = save_(cfg, body, today, email);
      summaries_(cfg);
      return { row: row };
    }
    case "addCategory": {
      var c = L.validateCategory(body.category, cfg);
      writeRow_(ss.getSheetByName(TAB.categories), 0, categoryRow_(c));
      return configChanged_(curKey);
    }
    case "updateCategory": {
      var uc = L.validateCategory(body.category, cfg, String(body.name || " "));
      var csh = ss.getSheetByName(TAB.categories);
      writeRow_(csh, rowByName_(csh, uc.name), categoryRow_(uc));
      return configChanged_(curKey);
    }
    case "addOption": {
      var o = L.validateOption(body.field, body.option, cfg);
      var fsh = ss.getSheetByName(TAB.fields);
      writeRow_(fsh, rowByName_(fsh, o.field), { "Options": o.options.join(", ") });
      return configChanged_(curKey);
    }
    case "removeOption": {
      var ro = L.validateRemoveOption(body.field, body.option, cfg);
      var rsh = ss.getSheetByName(TAB.fields);
      writeRow_(rsh, rowByName_(rsh, ro.field), { "Options": ro.options.join(", ") });
      return configChanged_(curKey);
    }
    case "setActive": { // remove or restore a category or field
      var sa = L.validateActive(body.kind, body.name, body.active, cfg);
      var ash = ss.getSheetByName(body.kind === "category" ? TAB.categories : TAB.fields);
      writeRow_(ash, rowByName_(ash, sa.name), { "Active": sa.active });
      return configChanged_(curKey);
    }
    case "updateField": {
      var uf = L.validateField(body.field, cfg, String(body.name || " "));
      var ush = ss.getSheetByName(TAB.fields);
      writeRow_(ush, rowByName_(ush, uf.name), fieldRow_(uf));
      return configChanged_(curKey);
    }
    case "updateSettings": {
      var ns = L.validateSettings(body.settings);
      var ssh = ss.getSheetByName(TAB.settings);
      Object.keys(ns).forEach(function (k) { ssh.getRange(rowByName_(ssh, k), 2).setValue(ns[k]); });
      return configChanged_(curKey);
    }
    case "addField": {
      var f = L.validateField(body.field, cfg);
      writeRow_(ss.getSheetByName(TAB.fields), 0, fieldRow_(f));
      return configChanged_(curKey);
    }
    default:
      throw new Error("Unknown action " + body.action);
  }
}

/** After any config change: bring the current month's tab, the live summary and the public cache in step. */
function configChanged_(curKey) {
  SpreadsheetApp.flush();
  var cfg = readConfig_();
  var sh = SpreadsheetApp.getActive().getSheetByName(curKey);
  syncMonth_(cfg, sh);
  summaries_(cfg);
  return { config: clientConfig_(cfg), current: readMonth_(sh, cfg) };
}

/* ===== Auth: Google ID token, verified by Google, email on the allowlist ====
 * Google's sign-in button on the page returns a signed ID token for our "Web application"
 * OAuth client. There is no redirect URI, no authorization code and no client secret.
 * Accepted only if Google confirms the token, it was issued for OUR client ID (aud), it has
 * not expired, and its verified email is in ALLOWED_EMAILS.
 */

/** Sorts ALLOWED_EMAILS into usable addresses, leftover dummies (example.com) and typos. */
function checkEmails_(settings) {
  var out = { valid: [], dummy: [], invalid: [] };
  String(settings.ALLOWED_EMAILS || "").toLowerCase().split(/[\s,;]+/).filter(String).forEach(function (x) {
    if (/@example\.(com|org|net)$/.test(x)) out.dummy.push(x);
    else if (/^[^@]+@[a-z0-9-]+(\.[a-z0-9-]+)+$/.test(x)) out.valid.push(x);
    else out.invalid.push(x);
  });
  return out;
}

/** Only these get in. Dummies and typos never do. */
function allowedEmails_(settings) { return checkEmails_(settings).valid; }

/** ALLOWED_EMAILS_START as text for Settings!B3. Unused dummies are left out once there's a real email. */
function startEmails_() {
  var all = ALLOWED_EMAILS_START.join(", ");
  var em = checkEmails_({ ALLOWED_EMAILS: all });
  return em.valid.length ? em.valid.concat(em.invalid).join(", ") : all;
}

function verify_(token, settings) {
  function fail(msg) { var e = new Error(msg); e.auth = true; throw e; }
  if (!token) fail("Sign in with Google first.");
  var clientId = String(settings.GOOGLE_CLIENT_ID || "").trim();
  if (!clientId) fail("GOOGLE_CLIENT_ID is empty in the Settings tab.");
  var allowed = allowedEmails_(settings);
  if (!allowed.length) fail("No allowed email is set yet. Put your Google account email in the Sheet: Settings tab, cell B3.");

  var cache = CacheService.getScriptCache();
  // Keyed by client ID too, so changing it in Settings drops every earlier sign-in.
  var ck = "tok:" + clientId.slice(0, 100) + ":" + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(token)));
  var email = cache.get(ck);
  if (!email) {
    var res = UrlFetchApp.fetch("https://oauth2.googleapis.com/tokeninfo?id_token=" + encodeURIComponent(token), { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) fail("Your Google sign-in expired. Sign in again.");
    var t = JSON.parse(res.getContentText());
    if (t.aud !== clientId) fail("This sign-in was issued for a different app.");
    if (t.iss !== "accounts.google.com" && t.iss !== "https://accounts.google.com") fail("Untrusted sign-in issuer.");
    if (String(t.email_verified) !== "true") fail("Your Google email is not verified.");
    var exp = Number(t.exp) * 1000;
    if (!(exp > Date.now())) fail("Your Google sign-in expired. Sign in again.");
    email = String(t.email).toLowerCase();
    var ttl = Math.min(21600, Math.floor((exp - Date.now()) / 1000));
    if (ttl > 30) cache.put(ck, email, ttl);
  }
  if (allowed.indexOf(email) < 0) fail(email + " is not allowed to use this tracker.");
  return email;
}

/* ===== Config ======================================================== */

function readSettings_() {
  var settings = {};
  dataRows_(SpreadsheetApp.getActive(), TAB.settings).forEach(function (r) {
    var k = String(r[0]).trim();
    if (k) settings[k] = r[1];
  });
  return settings;
}

function readConfig_() {
  var L = TrackLogic;
  var ss = SpreadsheetApp.getActive();
  var settings = readSettings_();
  var categories = records_(ss, TAB.categories, CAT_HEAD).map(function (r) {
    return {
      name: String(r["Category"]).trim(), type: String(r["Type"]).trim(),
      sleep: L.num(r["Sleep h"], null), // blank = the usual SLEEP_HOURS
      office: L.num(r["Office h"], 0), deep: L.num(r["Deep h"], 0), family: L.num(r["Family h"], 0),
      active: r["Active"] === "" ? true : L.truthy(r["Active"])
    };
  });
  var fields = records_(ss, TAB.fields, FIELD_HEAD).map(function (r) {
    return {
      name: String(r["Field"]).trim(), type: String(r["Type"]).trim().toLowerCase() || "text",
      options: L.splitList(r["Options"]), bucket: String(r["Hours bucket"]).trim().toLowerCase(), hours: L.num(r["Hours"], 0),
      active: r["Active"] === "" ? true : L.truthy(r["Active"])
    };
  });
  return { settings: settings, categories: categories, fields: fields };
}

/** What the page needs: no emails, no client ID. */
function clientConfig_(cfg) {
  var s = cfg.settings;
  return {
    settings: {
      WFO_DAYS_PER_WEEK: s.WFO_DAYS_PER_WEEK, WFO_CREDITS_PER_QUARTER: s.WFO_CREDITS_PER_QUARTER, SLEEP_HOURS: s.SLEEP_HOURS
    },
    categories: cfg.categories,
    fields: cfg.fields
  };
}

/* ===== Month tabs ==================================================== */

function monthSheets_() {
  var L = TrackLogic;
  return SpreadsheetApp.getActive().getSheets()
    .map(function (sh) { return { sh: sh, key: sh.getName(), idx: L.keyIndex(sh.getName()) }; })
    .filter(function (m) { return m.idx >= 0; })
    .sort(function (a, b) { return a.idx - b.idx; });
}

function headers_(sh) {
  return sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(function (h) { return String(h).trim(); });
}

/** Creates the month's tab from the current Fields and Categories. Freezes every older month. */
function ensureMonth_(cfg, key) {
  var L = TrackLogic;
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(key);
  if (sh) return sh;

  var p = L.parseMonthKey(key);
  var n = L.daysInMonth(p.y, p.m);
  var fields = cfg.fields.filter(function (f) { return f.active; });
  var head = L.FIXED_COLS.concat(fields.map(function (f) { return f.name; }), L.AUDIT_COLS);

  // Newest month sits right after the config tabs.
  var after = 0;
  ss.getSheets().forEach(function (s, i) {
    var n2 = s.getName();
    if (n2 === TAB.settings || n2 === TAB.categories || n2 === TAB.fields || n2 === TAB.summary) after = i + 1;
  });
  sh = ss.insertSheet(key, after);
  if (head.length > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), head.length - sh.getMaxColumns());

  var body = [];
  for (var d = 1; d <= n; d++) {
    var iso = L.isoOf(p.y, p.m, d);
    var row = [Utilities.parseDate(iso, TZ, "yyyy-MM-dd"), L.DOW[L.weekday(iso)], ""];
    fields.forEach(function (f) { row.push(f.type === "tick" ? false : ""); });
    L.AUDIT_COLS.forEach(function () { row.push(""); });
    body.push(row);
  }
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight("bold").setBackground("#e2f0f1").setWrap(true);
  sh.getRange(2, 1, n, head.length).setValues(body);
  sh.getRange(2, 1, n, 1).setNumberFormat("dd-mmm-yyyy");
  fields.forEach(function (f, i) {
    var cells = sh.getRange(2, L.FIXED_COLS.length + 1 + i, n, 1);
    if (f.type === "tick") checkbox_(cells); else cells.setNumberFormat("@");
  });
  applyCategoryValidation_(sh, cfg);
  for (var r = 0; r < n; r++) {
    if (!L.isWeekday(L.isoOf(p.y, p.m, r + 1))) sh.getRange(r + 2, 1, 1, head.length).setBackground("#eef1f3");
  }
  sh.setFrozenRows(1);
  sh.setFrozenColumns(3);
  sh.setColumnWidth(1, 110); sh.setColumnWidth(2, 50); sh.setColumnWidth(3, 170);
  var extra = sh.getMaxRows() - (n + 1);
  if (extra > 0) sh.deleteRows(n + 2, extra);

  freezePast_(key);
  return sh;
}

/**
 * Keeps the current month's tab in step with the config tabs: a column for every active field, and
 * a dropdown of active categories. It only ever adds. A removed field keeps its column (and data)
 * until the month ends, and next month's tab is created without it.
 */
function syncMonth_(cfg, sh) {
  var head = headers_(sh).map(function (h) { return h.toLowerCase(); });
  cfg.fields.forEach(function (f) {
    var known = TrackLogic.FIELD_TYPES.indexOf(f.type) >= 0;
    if (!f.active || !known || head.indexOf(f.name.toLowerCase()) >= 0) return;
    addColumn_(sh, f);
    head.push(f.name.toLowerCase());
  });
  TrackLogic.AUDIT_COLS.forEach(function (h) { if (head.indexOf(h.toLowerCase()) < 0) colOf_(sh, h); });
  applyCategoryValidation_(sh, cfg);
}

function applyCategoryValidation_(sh, cfg) {
  if (!sh) return;
  var names = cfg.categories.filter(function (c) { return c.active; }).map(function (c) { return c.name; });
  var p = TrackLogic.parseMonthKey(sh.getName());
  var n = TrackLogic.daysInMonth(p.y, p.m);
  var col = headers_(sh).indexOf(TrackLogic.COL_CAT) + 1;
  if (col < 1 || !names.length) return;
  sh.getRange(2, col, n, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(names, true).setAllowInvalid(false).build());
}

/** Past months get a warning-only protection: editing them in the Sheet asks you to confirm first. */
function freezePast_(curKey) {
  var cur = TrackLogic.keyIndex(curKey);
  monthSheets_().forEach(function (m) {
    if (m.idx < cur && m.sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).length === 0) {
      m.sh.protect().setDescription("Frozen: past month (read-only)").setWarningOnly(true);
    }
  });
}

function addColumn_(sh, f) {
  var L = TrackLogic;
  var p = L.parseMonthKey(sh.getName());
  var n = L.daysInMonth(p.y, p.m);
  var col = sh.getLastColumn() + 1;
  if (col > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), 1);
  sh.getRange(1, col).setValue(f.name).setFontWeight("bold").setBackground("#e2f0f1").setWrap(true);
  var cells = sh.getRange(2, col, n, 1);
  if (f.type !== "tick") cells.setNumberFormat("@");
  else {
    cells.setValues(Array.apply(null, Array(n)).map(function () { return [false]; }));
    checkbox_(cells);
  }
}

function readMonth_(sh, cfg) {
  var L = TrackLogic;
  var p = L.parseMonthKey(sh.getName());
  var n = L.daysInMonth(p.y, p.m);
  var lastCol = sh.getLastColumn();
  var vals = sh.getRange(1, 1, n + 1, lastCol).getValues();
  var head = vals[0].map(function (h) { return String(h).trim(); });

  var columns = [];
  for (var c = 2; c < head.length; c++) {
    if (!head[c] || L.AUDIT_COLS.indexOf(head[c]) >= 0) continue;
    var colVals = vals.slice(1).map(function (r) { return r[c]; });
    columns.push({ name: head[c], idx: c, type: L.columnType(head[c], cfg, colVals) });
  }
  var rows = [];
  for (var d = 1; d <= n; d++) {
    var r = vals[d];
    var values = {};
    columns.forEach(function (col) {
      var v = r[col.idx];
      if (col.type === "tick") { if (v === true) values[col.name] = true; return; }
      if (v instanceof Date) v = Utilities.formatDate(v, TZ, "yyyy-MM-dd");
      v = String(v == null ? "" : v).trim();
      if (v) values[col.name] = v;
    });
    var who = L.AUDIT_COLS.map(function (h) { var i = head.indexOf(h); return i < 0 ? "" : r[i]; });
    var day = { date: L.isoOf(p.y, p.m, d), values: values };
    if (who[1]) day.audit = { added: String(who[0]), by: String(who[1]), at: who[2] instanceof Date ? who[2].toISOString() : "" };
    rows.push(day);
  }
  return {
    key: sh.getName(), year: p.y, month: p.m,
    columns: columns.map(function (c) { return { name: c.name, type: c.type }; }),
    rows: rows
  };
}

/** One day, one or more columns. Any day of the current IST month, upcoming ones included. */
function save_(cfg, body, today, email) {
  var L = TrackLogic;
  var date = String(body.date || "");
  if (!L.isISO(date)) throw new Error("Bad date.");
  if (!L.canEdit(date, today)) {
    throw new Error(date > today ? "Only the current month can be marked." : "Past months are frozen (read-only).");
  }
  var sh = ensureMonth_(cfg, L.monthKeyOfDate(date));
  var head = headers_(sh);
  var row = L.parseISO(date).d + 1;
  var set = body.set || {};
  var keys = Object.keys(set);
  if (!keys.length) throw new Error("Nothing to save.");

  var writes = keys.map(function (col) {
    var ci = head.indexOf(col);
    if (ci < 2 || L.AUDIT_COLS.indexOf(col) >= 0) throw new Error('Unknown column "' + col + '".'); // Date and Day are never written from the page
    var now = sh.getRange(row, ci + 1).getValue();
    var type = L.columnType(col, cfg, [now]);
    var clean = L.cleanValue(type, set[col], cfg, col, now);
    if (!clean.ok) throw new Error(clean.error);
    return { col: ci + 1, value: clean.value, text: type === "multi" || type === "text" };
  });
  writes.forEach(function (w) {
    var cell = sh.getRange(row, w.col);
    if (w.text) setText_(cell, w.value); else cell.setValue(w.value);
  });
  stamp_(sh, row, email);
  SpreadsheetApp.flush();
  return readMonth_(sh, cfg).rows[row - 2];
}

/** Who saved this day: the first email stays in "Added by", the latest goes in "Last edited by". */
function stamp_(sh, row, email) {
  var c = TrackLogic.AUDIT_COLS.map(function (h) { return colOf_(sh, h); });
  var added = sh.getRange(row, c[0]);
  if (!String(added.getValue()).trim()) setText_(added, email);
  setText_(sh.getRange(row, c[1]), email);
  sh.getRange(row, c[2]).setNumberFormat("dd-mmm-yyyy hh:mm").setValue(new Date());
}

/* ===== Summary tab =================================================== */

/**
 * Computes every month's summary (credits carried through each quarter) and writes the
 * Summary tab. A month that has ended is stored once with Frozen = Yes and never recomputed,
 * so later changes to categories or settings can't rewrite history.
 */
function summaries_(cfg) {
  var L = TrackLogic;
  var ss = SpreadsheetApp.getActive();
  var sm = ss.getSheetByName(TAB.summary);
  var today = today_();

  var stored = {}, rowOf = {};
  var head = headers_(sm), at = function (h) { return head.indexOf(h); };
  var last = sm.getLastRow();
  if (last >= 2) {
    sm.getRange(2, 1, last - 1, head.length).getValues().forEach(function (r, i) {
      // Take the key from the Data column first: Sheets can't reformat that one into a date.
      var data = null;
      try { data = JSON.parse(r[at("Data")]); } catch (_) { /* recompute below */ }
      var key = (data && data.key) || String(r[0]).trim();
      if (!key) return;
      rowOf[key] = i + 2;
      if (r[at("Frozen")] === "Yes" && data) stored[key] = data;
    });
  }
  // Columns from an older version of this script: lay the tab out again, keeping frozen months as stored.
  var relayout = head.join("|") !== SUMMARY_HEAD.join("|");
  if (relayout) {
    sm.showColumns(1, head.length);
    sm.clearContents();
    sm.getRange(1, 1, 1, SUMMARY_HEAD.length).setValues([SUMMARY_HEAD]).setFontWeight("bold").setBackground("#e2f0f1");
    sm.hideColumns(SUMMARY_HEAD.length);
    rowOf = {};
  }

  var sheets = monthSheets_();
  var months = sheets.map(function (m) {
    if (stored[m.key]) { var p = L.parseMonthKey(m.key); return { key: m.key, year: p.y, month: p.m, rows: [], columns: [] }; }
    return readMonth_(m.sh, cfg);
  });
  var sums = L.computeAll(months, cfg, today, stored);

  sums.forEach(function (s) {
    if (stored[s.key] && !relayout) return; // frozen and already written
    var h = s.hours;
    var line = [s.key, s.workingDays, s.required, s.wfo, s.creditsCounted, s.attended, s.shortfall,
      Math.round(s.wfoPct * 1000) / 10 + "%", s.daysLogged, h.sleep, h.office, h.deep, h.family, h.health || 0, h.unidentified,
      s.frozen ? "Yes" : "", JSON.stringify(s)];
    if (!rowOf[s.key]) rowOf[s.key] = sm.getLastRow() + 1;
    if (rowOf[s.key] > sm.getMaxRows()) sm.insertRowsAfter(sm.getMaxRows(), 1);
    sm.getRange(rowOf[s.key], 1).setNumberFormat("@");
    sm.getRange(rowOf[s.key], 1, 1, line.length).setValues([line]);
  });
  return sums;
}

/* ===== Helpers ======================================================= */

function today_() { return TrackLogic.istToday(Date.now()); }

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/** Row of an entry in the Settings, Categories or Fields tab, found by its first cell. */
function rowByName_(sh, name) {
  var v = sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 1).getValues();
  for (var i = 0; i < v.length; i++) {
    if (String(v[i][0]).trim().toLowerCase() === String(name).toLowerCase()) return i + 2;
  }
  throw new Error('"' + name + '" has no row in the ' + sh.getName() + " tab.");
}

/** Writes literal text. setValue() would turn "12/5" into a date and "=x" into a formula. */
function setText_(cell, text) {
  if (!text) { cell.setValue(""); return; }
  cell.setRichTextValue(SpreadsheetApp.newRichTextValue().setText(text).build());
}

/** True for a tab setup didn't lay out (made by hand, or empty): no heading in A1 and no names in column A. */
function notLaidOut_(sh, head) {
  if (headers_(sh)[0] === head[0]) return false;
  return !sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 1).getValues().some(function (r) { return String(r[0]).trim(); });
}

/** The client ID and emails typed into a Settings tab before setup had laid it out. */
function strayValues_(sh) {
  if (!sh || !sh.getLastRow() || !notLaidOut_(sh, SETTINGS_HEAD)) return { clientId: "", emails: "" };
  var text = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues().map(function (r) { return r.join(" "); }).join(" ");
  return {
    clientId: (/\d+-\w+\.apps\.googleusercontent\.com/.exec(text) || [""])[0],
    emails: checkEmails_({ ALLOWED_EMAILS: text }).valid.join(", ")
  };
}

function ensureTab_(ss, name, head, rows) {
  var sh = ss.getSheetByName(name);
  if (sh && notLaidOut_(sh, head)) { // keep it under another name, so nothing typed there is lost
    var old = name + " (old)";
    for (var n = 2; ss.getSheetByName(old); n++) old = name + " (old " + n + ")";
    sh.setName(old);
    sh = null;
  }
  if (sh) {
    // A column added in a newer version of this script goes at the end; nothing else moves.
    if (name !== TAB.summary) head.forEach(function (h) { colOf_(sh, h); });
    return sh;
  }
  sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight("bold").setBackground("#e2f0f1");
  if (rows.length) sh.getRange(2, 1, rows.length, head.length).setValues(rows);
  sh.setFrozenRows(1);
  return sh;
}

function dataRows_(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh) throw new Error('Missing tab "' + name + '". Run setup() from the Apps Script editor.');
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
}

/** Column number of a header, added at the end when missing. Config tabs are read by header, not position. */
function colOf_(sh, header) {
  var i = headers_(sh).indexOf(header);
  if (i >= 0) return i + 1;
  var c = sh.getLastColumn() + 1;
  if (c > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), 1);
  sh.getRange(1, c).setValue(header).setFontWeight("bold").setBackground("#e2f0f1");
  return c;
}
function column_(sh, header) { return sh.getRange(2, colOf_(sh, header), Math.max(1, sh.getMaxRows() - 1), 1); }
function listRule_(sh, header, values) {
  column_(sh, header).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(values, true).build());
}

/** Rows of a config tab as objects keyed by header. Rows without a name are skipped. */
function records_(ss, name, wanted) {
  var rows = dataRows_(ss, name);
  var head = headers_(ss.getSheetByName(name));
  return rows.filter(function (r) { return String(r[0]).trim(); }).map(function (r) {
    var o = {};
    wanted.forEach(function (h) { var i = head.indexOf(h); o[h] = i < 0 || r[i] == null ? "" : r[i]; });
    return o;
  });
}

function categoryRow_(c) {
  return { "Category": c.name, "Type": c.type, "Sleep h": c.sleep == null ? "" : c.sleep, "Office h": c.office, "Deep h": c.deep, "Family h": c.family, "Active": c.active };
}
function fieldRow_(f) {
  return { "Field": f.name, "Type": f.type, "Options": f.options.join(", "), "Hours bucket": f.bucket, "Hours": f.hours, "Active": f.active };
}

/** Writes {header: value} into a row of a config tab. Row 0 = the first row without a name. */
function writeRow_(sh, row, values) {
  if (!row) {
    var names = sh.getRange(2, 1, Math.max(1, sh.getMaxRows() - 1), 1).getValues();
    row = 2;
    for (var i = 0; i < names.length; i++) if (String(names[i][0]).trim()) row = i + 3;
    if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 1);
  }
  Object.keys(values).forEach(function (h) {
    var cell = sh.getRange(row, colOf_(sh, h));
    if (typeof values[h] === "string") setText_(cell, values[h]); else cell.setValue(values[h]);
    if (h === "Active") checkbox_(cell);
  });
}

/** Checkbox rule only: unlike insertCheckboxes(), it never resets the cells' values. */
function checkbox_(range) {
  range.setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
