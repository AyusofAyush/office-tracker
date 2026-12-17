/* Track — shared logic.
 *
 * One file, two homes:
 *   - the page loads it as  <script src="logic.js">
 *   - Apps Script gets a copy pasted in as  Logic.gs
 * so the page and the Sheet always agree on dates, targets and hours.
 *
 * Pure functions only: no DOM, no SpreadsheetApp. Plain ES2017 so both runtimes accept it.
 */
var TrackLogic = (function () {
  "use strict";

  var MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  var MONTHS_LONG = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
  var DOW = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];

  // Fixed columns at the start of every month tab. Everything after them is a Field.
  var COL_DATE = "Date";
  var COL_DAY = "Day";
  var COL_CAT = "Day Category";
  var FIXED_COLS = [COL_DATE, COL_DAY, COL_CAT];
  /** Audit columns of a month tab. Only the server writes them, from the verified Google sign-in. */
  var AUDIT_COLS = ["Added by", "Last edited by", "Last edited at"];

  var IST_OFFSET_MIN = 330; // UTC+05:30, no daylight saving — a fixed offset is exact.

  /* ---- Day-category types -------------------------------------------------
   * Every category belongs to one type. The type decides attendance; the
   * category's own hours decide the hour breakdown. `defaults` pre-fill the
   * hours when a new category of that type is added.
   */
  var TYPES = ["WFO", "WFH", "WFO Credit", "Holiday", "Leave", "Weekend", "Other"];
  var TYPE_INFO = {
    "WFO": { office: 9, deep: 0, family: 0, hint: "In office. Counts toward the WFO target." },
    "WFH": { office: 6, deep: 0, family: 0, hint: "Working from home. A working day, not a WFO day." },
    "WFO Credit": { office: 6, deep: 0, family: 0, hint: "Counts as a WFO day, up to the quarterly credit limit." },
    "Holiday": { office: 0, deep: 0, family: 16, hint: "Company or public holiday. Lowers the WFO target." },
    "Leave": { office: 0, deep: 0, family: 16, hint: "Personal leave. Lowers the WFO target." },
    "Weekend": { office: 0, deep: 10, family: 2, hint: "Saturday or Sunday. Not a working day." },
    "Other": { office: 6, deep: 0, family: 0, hint: "Your own category. Only its hours count; it has no effect on WFO." }
  };

  // Default hours per category (Office/Deep/Family rows).
  var DEFAULT_CATEGORIES = [
    { name: "WFO", type: "WFO", office: 9, deep: 0, family: 0 },
    { name: "WFH", type: "WFH", office: 6, deep: 0, family: 0 },
    { name: "WFO + TTS", type: "WFO", office: 11, deep: 0, family: 0 },
    { name: "WFH + TTS", type: "WFH", office: 8, deep: 0, family: 0 },
    { name: "WFO Credit", type: "WFO Credit", office: 6, deep: 0, family: 0 },
    { name: "Holiday", type: "Holiday", office: 0, deep: 0, family: 16 },
    { name: "Leave", type: "Leave", office: 0, deep: 0, family: 16 },
    { name: "Weekend (Sat / Sun)", type: "Weekend", office: 0, deep: 10, family: 2 },
    { name: "Weekend + TTS", type: "Weekend", office: 0, deep: 8, family: 2 }
  ];

  var FIELD_TYPES = ["tick", "multi", "text"];
  /** Where hours go. The first key is what the Sheet and code use, the second what people read. */
  var HOURS = [["sleep", "Sleep"], ["office", "Work"], ["deep", "Study & personal work"],
    ["family", "Family & leisure"], ["health", "Exercise"], ["unidentified", "Unaccounted"]];
  var BUCKETS = ["", "office", "deep", "family", "health"];
  var DEFAULT_FIELDS = [
    { name: "The GYM & Exercise", type: "tick", options: [], bucket: "health", hours: 1 },
    { name: "Deep Work / Career", type: "tick", options: [], bucket: "deep", hours: 2 },
    { name: "Family / Free Time", type: "tick", options: [], bucket: "family", hours: 2 },
    { name: "Content Creation", type: "multi", options: ["Medium Draft", "Medium Publish", "Short Video", "Special Video"], bucket: "deep", hours: 1 },
    { name: "Technical Topics", type: "multi", options: ["DSA", "LLD", "HLD"], bucket: "", hours: 0 },
    { name: "Remarks", type: "text", options: [], bucket: "", hours: 0 }
  ];

  var DEFAULT_SETTINGS = { WFO_DAYS_PER_WEEK: 3, WFO_CREDITS_PER_QUARTER: 5, SLEEP_HOURS: 7 };

  /* ---- Dates (all ISO "YYYY-MM-DD" strings, all IST) ---------------------- */
  function pad(n) { return (n < 10 ? "0" : "") + n; }
  function isoOf(y, m, d) { return y + "-" + pad(m) + "-" + pad(d); }
  function parseISO(s) {
    var p = String(s).split("-");
    return { y: Number(p[0]), m: Number(p[1]), d: Number(p[2]) };
  }
  function isISO(s) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(String(s))) return false;
    var p = parseISO(s);
    return p.m >= 1 && p.m <= 12 && p.d >= 1 && p.d <= daysInMonth(p.y, p.m);
  }
  /** Today's date in IST from an epoch-ms clock reading (the browser's, or the server's). */
  function istToday(nowMs) {
    var d = new Date((nowMs == null ? Date.now() : nowMs) + IST_OFFSET_MIN * 60000);
    return isoOf(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate());
  }
  function daysInMonth(y, m) { return new Date(Date.UTC(y, m, 0)).getUTCDate(); }
  function weekday(iso) { var p = parseISO(iso); return new Date(Date.UTC(p.y, p.m - 1, p.d)).getUTCDay(); }
  function isWeekday(iso) { var w = weekday(iso); return w >= 1 && w <= 5; }
  function monthKey(y, m) { return MONTHS[m - 1] + String(y).slice(-2); }
  function monthKeyOfDate(iso) { var p = parseISO(iso); return monthKey(p.y, p.m); }
  /** "Dec26" -> {y: 2026, m: 12}; anything else -> null. */
  function parseMonthKey(k) {
    var r = /^([A-Z][a-z]{2})(\d{2})$/.exec(String(k));
    if (!r) return null;
    var i = MONTHS.indexOf(r[1]);
    return i < 0 ? null : { y: 2000 + Number(r[2]), m: i + 1 };
  }
  function monthIndex(y, m) { return y * 12 + (m - 1); }
  function keyIndex(k) { var p = parseMonthKey(k); return p ? monthIndex(p.y, p.m) : -1; }
  function monthLabel(y, m) { return MONTHS_LONG[m - 1] + " " + y; }
  function quarterOf(m) { return Math.floor((m - 1) / 3) + 1; }
  function quarterKey(y, m) { return "Q" + quarterOf(m) + " " + y; }

  /** Any day of the current IST month is writable, upcoming days included. Past months are frozen. */
  function canEdit(iso, today) {
    return isISO(iso) && monthKeyOfDate(iso) === monthKeyOfDate(today);
  }

  /* ---- Small helpers ------------------------------------------------------ */
  function num(v, dflt) {
    var n = Number(v);
    return v === "" || v == null || isNaN(n) ? dflt : n;
  }
  function truthy(v) {
    if (v === true) return true;
    if (v === false || v == null) return false;
    return /^(y|yes|true|1)$/i.test(String(v).trim());
  }
  function settingsOf(cfg) {
    var s = (cfg && cfg.settings) || {};
    return {
      perWeek: num(s.WFO_DAYS_PER_WEEK, DEFAULT_SETTINGS.WFO_DAYS_PER_WEEK),
      creditLimit: num(s.WFO_CREDITS_PER_QUARTER, DEFAULT_SETTINGS.WFO_CREDITS_PER_QUARTER),
      sleep: num(s.SLEEP_HOURS, DEFAULT_SETTINGS.SLEEP_HOURS)
    };
  }
  function findCategory(cfg, name) {
    var n = String(name).trim().toLowerCase();
    var list = (cfg && cfg.categories) || [];
    for (var i = 0; i < list.length; i++) if (list[i].name.toLowerCase() === n) return list[i];
    return null;
  }
  function findField(cfg, name) {
    var n = String(name).trim().toLowerCase();
    var list = (cfg && cfg.fields) || [];
    for (var i = 0; i < list.length; i++) if (list[i].name.toLowerCase() === n) return list[i];
    return null;
  }
  function splitList(v) {
    if (Array.isArray(v)) return v.map(function (x) { return String(x).trim(); }).filter(Boolean);
    return String(v == null ? "" : v).split(",").map(function (x) { return x.trim(); }).filter(Boolean);
  }
  function round1(x) { return Math.round(x * 10) / 10; }

  /**
   * Type of a month-tab column. Config wins; a column the config no longer knows
   * (renamed or removed field in an old month) is read by its values.
   */
  function columnType(name, cfg, values) {
    if (name === COL_CAT) return "category";
    var f = findField(cfg, name);
    if (f) return f.type;
    var seen = (values || []).filter(function (v) { return v !== "" && v != null; });
    if (seen.length && seen.every(function (v) { return typeof v === "boolean"; })) return "tick";
    return "text";
  }

  function isLogged(row) {
    if (!row || !row.values) return false;
    for (var k in row.values) {
      var v = row.values[k];
      if (v === true || (typeof v === "string" && v.trim())) return true;
    }
    return false;
  }

  /**
   * Where one day's 24 hours went (an estimate): the category's hours, plus each tick or pick that
   * adds time. A day never exceeds 24 h: extra activity comes out of family & leisure first, then
   * study, then work. Two hours of study on a holiday are two hours less leisure, not a 26-hour day.
   */
  function dayHours(values, cfg) {
    values = values || {};
    var c = values[COL_CAT] ? findCategory(cfg, values[COL_CAT]) : null;
    var h = {
      sleep: c && c.sleep != null ? c.sleep : settingsOf(cfg).sleep,
      office: c ? c.office : 0, deep: c ? c.deep : 0, family: c ? c.family : 0, health: 0
    };
    Object.keys(values).forEach(function (k) {
      if (k === COL_CAT) return;
      var f = findField(cfg, k);
      if (!f || !f.bucket || h[f.bucket] == null) return;
      if (f.type === "tick" ? values[k] === true : f.type === "multi" && splitList(values[k]).length > 0) h[f.bucket] += num(f.hours, 0);
    });
    var left = 24 - (h.sleep + h.office + h.deep + h.family + h.health);
    ["family", "deep", "office", "health", "sleep"].forEach(function (k) {
      if (left >= 0) return;
      var less = Math.min(h[k], -left);
      h[k] -= less; left += less;
    });
    h.unidentified = left;
    Object.keys(h).forEach(function (k) { h[k] = round1(h[k]); });
    return h;
  }
  function noHours() { return { sleep: 0, office: 0, deep: 0, family: 0, health: 0, unidentified: 0 }; }
  function addHours(to, h) { Object.keys(to).forEach(function (k) { to[k] = round1(to[k] + num(h && h[k], 0)); }); }

  /* ---- The month summary ---------------------------------------------------
   * month = {key, year, month, columns:[{name,type}], rows:[{date, values:{col: value}}]}
   * opts  = {today: ISO (IST), creditsBefore: credits counted earlier in the same quarter}
   *
   * WFO target (monthly): working days = Mon–Fri in the month, minus weekdays marked
   * Holiday or Leave. Required = ceil(working days × perWeek / 5).
   * Attended = WFO-type days + WFO Credit days, credits capped per calendar quarter.
   */
  function computeMonth(month, cfg, opts) {
    opts = opts || {};
    var st = settingsOf(cfg);
    var y = month.year, m = month.month, n = daysInMonth(y, m);
    var today = opts.today || istToday();
    var tp = parseISO(today);
    var mi = monthIndex(y, m), ti = monthIndex(tp.y, tp.m);
    var creditsBefore = num(opts.creditsBefore, 0);
    var creditsLeft = Math.max(0, st.creditLimit - creditsBefore);

    var byDate = {};
    (month.rows || []).forEach(function (r) { byDate[r.date] = r; });
    var columns = month.columns || [];
    var tickCols = columns.filter(function (c) { return c.type === "tick"; });
    var multiCols = columns.filter(function (c) { return c.type === "multi"; });

    var s = {
      key: month.key || monthKey(y, m), year: y, month: m, label: monthLabel(y, m),
      quarter: quarterKey(y, m), frozen: mi < ti, current: mi === ti,
      daysInMonth: n, daysLogged: 0, weekdays: 0, offDays: 0, workingDays: 0,
      perWeek: st.perWeek, required: 0, wfo: 0,
      creditLimit: st.creditLimit, creditsBefore: creditsBefore, creditsCounted: 0, creditsOver: 0, creditsUsedQuarter: 0,
      attended: 0, planned: 0, shortfall: 0, surplus: 0, wfoPct: 0,
      remainingWorkingDays: 0, reachable: true,
      byType: {}, byCategory: {},
      hours: noHours(),
      split: { work: { days: 0, hours: noHours() }, off: { days: 0, hours: noHours() } }, // workdays vs days off
      habits: [], multis: [], unmarkedPast: 0
    };
    var habitDone = {}, multiCounts = {}, multiDays = {};
    tickCols.forEach(function (c) { habitDone[c.name] = 0; });
    multiCols.forEach(function (c) { multiCounts[c.name] = {}; multiDays[c.name] = 0; });

    for (var d = 1; d <= n; d++) {
      var iso = isoOf(y, m, d);
      var wd = isWeekday(iso);
      var row = byDate[iso];
      var logged = isLogged(row);
      var cat = row && row.values ? String(row.values[COL_CAT] || "").trim() : "";
      if (wd) s.weekdays++;

      if (!logged) {
        if (wd && iso >= today) s.remainingWorkingDays++;
        else if (iso < today) s.unmarkedPast++;
        continue;
      }
      if (iso > today) {
        // Marked ahead. A holiday or leave lowers the target now; anything else is only a plan and
        // counts (attendance, hours, habits) once its day arrives.
        var ahead = findCategory(cfg, cat), kind = ahead ? ahead.type : "";
        if (wd && (kind === "Holiday" || kind === "Leave")) s.offDays++;
        else if (wd) s.remainingWorkingDays++;
        if (kind === "WFO") s.planned++;
        else if (kind === "WFO Credit" && creditsLeft > 0) { s.planned++; creditsLeft--; }
        continue;
      }
      s.daysLogged++;
      var dh = dayHours(row.values, cfg);
      addHours(s.hours, dh);

      if (cat) {
        var c = findCategory(cfg, cat);
        var type = c ? c.type : "Unknown";
        s.byType[type] = (s.byType[type] || 0) + 1;
        s.byCategory[cat] = (s.byCategory[cat] || 0) + 1;
        if (type === "WFO") s.wfo++;
        else if (type === "WFO Credit") {
          if (creditsLeft > 0) { s.creditsCounted++; creditsLeft--; } else s.creditsOver++;
        }
        if ((type === "Holiday" || type === "Leave") && wd) s.offDays++;
        var atWork = type === "WFO" || type === "WFH" || type === "WFO Credit" || (type === "Other" && dh.office > 0);
        var part = atWork ? s.split.work : s.split.off;
        part.days++;
        addHours(part.hours, dh);
      } else if (wd && iso >= today) {
        // Today, ticked but no category yet: still counts as a working day to plan for.
        s.remainingWorkingDays++;
      }

      tickCols.forEach(function (col) {
        if (row.values[col.name] === true) habitDone[col.name]++;
      });
      multiCols.forEach(function (col) {
        var picked = splitList(row.values[col.name]);
        if (picked.length) multiDays[col.name]++;
        picked.forEach(function (o) { multiCounts[col.name][o] = (multiCounts[col.name][o] || 0) + 1; });
      });
    }

    s.workingDays = s.weekdays - s.offDays;
    s.required = Math.ceil((s.workingDays * st.perWeek) / 5 - 1e-9);
    s.attended = s.wfo + s.creditsCounted;
    s.shortfall = Math.max(0, s.required - s.attended);
    s.surplus = Math.max(0, s.attended - s.required);
    s.wfoPct = s.workingDays ? s.attended / s.workingDays : 0;
    s.creditsUsedQuarter = creditsBefore + s.creditsCounted;
    if (s.frozen) s.remainingWorkingDays = 0;
    s.reachable = s.shortfall <= s.remainingWorkingDays;

    s.habits = tickCols.map(function (col) {
      var done = habitDone[col.name];
      return { name: col.name, done: done, of: s.daysLogged, pct: s.daysLogged ? done / s.daysLogged : 0 };
    });
    s.multis = multiCols.map(function (col) {
      var counts = multiCounts[col.name];
      var list = Object.keys(counts).map(function (k) { return { option: k, days: counts[k] }; })
        .sort(function (a, b) { return b.days - a.days || a.option.localeCompare(b.option); });
      return { name: col.name, days: multiDays[col.name], options: list };
    });
    return s;
  }

  /**
   * Summaries for many months, oldest first, carrying WFO credits through each quarter.
   * `stored[key]` (a frozen summary saved earlier) is used as-is instead of recomputing.
   */
  function computeAll(months, cfg, today, stored) {
    stored = stored || {};
    var sorted = months.slice().sort(function (a, b) { return monthIndex(a.year, a.month) - monthIndex(b.year, b.month); });
    var usedByQuarter = {};
    return sorted.map(function (mo) {
      var q = quarterKey(mo.year, mo.month);
      var before = usedByQuarter[q] || 0;
      var prev = stored[mo.key];
      var s = prev && prev.frozen ? prev : computeMonth(mo, cfg, { today: today, creditsBefore: before });
      usedByQuarter[q] = before + (s.creditsCounted || 0);
      return s;
    });
  }

  /**
   * The only record data anyone sees without signing in: office days against the target and working
   * days left, for the current month. No leave, holidays, plans, credits, hours, habits, dates or past months.
   */
  function publicMonth(s) {
    return { label: s.label, attended: s.attended, required: s.required, perWeek: s.perWeek, left: s.remainingWorkingDays };
  }

  /* ---- Everything so far ---------------------------------------------------- */
  /** Adds up any set of month summaries: hours, day types, habits and topics. */
  function overall(sums) {
    var o = {
      days: 0, hours: noHours(), byType: {}, habits: [], multis: [], unmarked: 0,
      work: { days: 0, hours: noHours() }, off: { days: 0, hours: noHours() },
      endedMonths: 0, metMonths: 0, months: []
    };
    var habit = {}, multi = {};
    sums.slice().sort(function (a, b) { return monthIndex(a.year, a.month) - monthIndex(b.year, b.month); }).forEach(function (s) {
      if (!s.daysLogged) return;
      o.months.push(s.label);
      o.days += s.daysLogged;
      o.unmarked += num(s.unmarkedPast, 0);
      if (s.frozen) { o.endedMonths++; if (!s.shortfall) o.metMonths++; }
      addHours(o.hours, s.hours);
      ["work", "off"].forEach(function (k) {
        var part = s.split && s.split[k];
        if (part) { o[k].days += part.days; addHours(o[k].hours, part.hours); }
      });
      Object.keys(s.byType || {}).forEach(function (t) { o.byType[t] = (o.byType[t] || 0) + s.byType[t]; });
      (s.habits || []).forEach(function (hb) {
        var x = habit[hb.name];
        if (!x) o.habits.push(x = habit[hb.name] = { name: hb.name, done: 0, of: 0, pct: 0 });
        x.done += hb.done; x.of += hb.of; x.pct = x.of ? x.done / x.of : 0;
      });
      (s.multis || []).forEach(function (m) {
        var x = multi[m.name];
        if (!x) o.multis.push(x = multi[m.name] = { name: m.name, days: 0, counts: {} });
        x.days += m.days;
        m.options.forEach(function (p) { x.counts[p.option] = (x.counts[p.option] || 0) + p.days; });
      });
    });
    o.multis.forEach(function (x) {
      x.options = Object.keys(x.counts).map(function (k) { return { option: k, days: x.counts[k] }; })
        .sort(function (a, b) { return b.days - a.days || a.option.localeCompare(b.option); });
      delete x.counts;
    });
    return o;
  }

  var MIN_INSIGHT_DAYS = 7;
  /** Plain-language observations, most useful first. Empty until a week of days is marked. */
  function insights(sums, cfg) {
    var all = overall(sums), out = [];
    if (all.days < MIN_INSIGHT_DAYS) return out;
    function avg(o, k) { return o.days ? o.hours[k] / o.days : 0; }
    function say(tone, text) { out.push({ tone: tone, text: text }); }
    function live(list, find) { return list.filter(function (x) { var f = find(cfg, x.name); return f && f.active; }); }

    // The latest month against everything before it, like for like: workdays with workdays and days
    // off with days off. Otherwise a month with fewer weekends so far would look like less study.
    var used = sums.filter(function (s) { return s.daysLogged; })
      .sort(function (a, b) { return monthIndex(a.year, a.month) - monthIndex(b.year, b.month); });
    var last = used[used.length - 1], now = overall([last]), before = overall(used.slice(0, -1));
    var changes = [];
    [["work", "On workdays, "], ["off", "On days off, "]].forEach(function (p) {
      var a = now[p[0]], b = before[p[0]];
      if (a.days < 4 || b.days < 4) return;
      HOURS.forEach(function (x) {
        if (x[0] === "sleep" || x[0] === "unidentified") return;
        changes.push({ key: x[0], on: p[1], name: x[1].toLowerCase(), by: round1(avg(a, x[0]) - avg(b, x[0])) });
      });
    });
    changes.filter(function (x) { return Math.abs(x.by) >= 0.5; })
      .sort(function (a, b) { return Math.abs(b.by) - Math.abs(a.by); }).slice(0, 2)
      .forEach(function (x) {
        say(x.key === "office" ? "info" : x.by > 0 ? "good" : "warn",
          x.on + x.name + " is " + (x.by > 0 ? "up " : "down ") + Math.abs(x.by) + " h a day in " + last.label + " compared with earlier months.");
      });

    var habits = live(all.habits, findField).filter(function (x) { return x.of >= MIN_INSIGHT_DAYS; })
      .sort(function (a, b) { return a.pct - b.pct; });
    var low = habits[0], high = habits[habits.length - 1];
    if (low && low.pct < 0.5) say("warn", low.name + " is your least regular habit: " + (low.done ? low.done + " of " + low.of + " days, about " + round1(low.pct * 7) + " a week." : "not once in " + low.of + " days."));
    if (high && high !== low && high.pct >= 0.5) say("good", high.name + " is your most regular habit, on " + Math.round(high.pct * 100) + "% of days.");

    live(all.multis, findField).forEach(function (m) {
      var f = findField(cfg, m.name);
      if (m.days < 5 || f.options.length < 2) return;
      var counts = f.options.map(function (o) {
        var hit = m.options.filter(function (p) { return p.option === o; })[0];
        return { option: o, days: hit ? hit.days : 0 };
      }).sort(function (a, b) { return a.days - b.days; });
      var least = counts[0], most = counts[counts.length - 1];
      if (least.days * 3 <= most.days) say("warn", m.name + ": " + least.option + " came up on " + least.days + " of " + m.days + " days, " + most.option + " on " + most.days + ".");
    });

    if (avg(all, "sleep") < 7) say("warn", "Sleep averages " + round1(avg(all, "sleep")) + " h a day. Adults are usually advised to get 7 h or more.");
    if (all.work.days >= 5 && avg(all.work, "office") > 10) say("warn", "Workdays average " + round1(avg(all.work, "office")) + " h of work.");
    if (avg(all, "unidentified") > 6) say("info", round1(avg(all, "unidentified")) + " h a day is unaccounted for. Meals, commute and chores explain part of it; a tick that adds hours can capture the rest.");
    return out.slice(0, 6);
  }

  /* ---- Validation (the server trusts nothing the page sends) --------------- */
  /** `current` = what the cell holds now, so a retired category or removed option can stay put. */
  function cleanValue(type, value, cfg, colName, current) {
    if (type === "category") {
      var v = String(value == null ? "" : value).trim();
      if (!v) return { ok: true, value: "" };
      var c = findCategory(cfg, v);
      if (!c || (!c.active && c.name !== current)) return { ok: false, error: 'Unknown day category "' + v + '".' };
      return { ok: true, value: c.name };
    }
    if (type === "tick") {
      if (typeof value !== "boolean") return { ok: false, error: colName + " must be true or false." };
      return { ok: true, value: value };
    }
    if (type === "multi") {
      var f = findField(cfg, colName);
      var opts = (f ? f.options : []).concat(splitList(current));
      var out = [];
      var picked = splitList(value);
      for (var i = 0; i < picked.length; i++) {
        var match = null;
        for (var j = 0; j < opts.length; j++) if (opts[j].toLowerCase() === picked[i].toLowerCase()) match = opts[j];
        if (!match) return { ok: false, error: '"' + picked[i] + '" is not an option of ' + colName + "." };
        if (out.indexOf(match) < 0) out.push(match);
      }
      return { ok: true, value: out.join(", ") };
    }
    var t = String(value == null ? "" : value).trim();
    if (t.length > 1000) return { ok: false, error: colName + " is too long (1000 characters max)." };
    return { ok: true, value: t };
  }

  function cleanName(v, what) {
    var n = String(v == null ? "" : v).trim().replace(/\s+/g, " ");
    if (!n) throw new Error(what + " name is required.");
    if (n.length > 40) throw new Error(what + " name is too long (40 characters max).");
    if (/,/.test(n)) throw new Error(what + " name can't contain a comma.");
    if (/^[=+\-@']/.test(n)) throw new Error(what + " name can't start with = + - @ or an apostrophe."); // Sheets would read a formula
    return n;
  }
  function taken(what, entry) {
    return "A " + what + ' called "' + entry.name + '" ' +
      (entry.active ? "already exists." : "was removed earlier. Restore it from the Removed list instead.");
  }
  function cleanHours(v, label) {
    var h = Number(v);
    if (v === "" || v == null || isNaN(h) || h < 0 || h > 24) throw new Error(label + " must be a number from 0 to 24.");
    return round1(h);
  }

  /**
   * A new day category, or (with `existing`) an edit of that one. Names never change once
   * created, because month tabs refer to categories by name. Hours left blank default from
   * the type. Throws on bad input.
   */
  function validateCategory(input, cfg, existing) {
    input = input || {};
    var old = existing ? findCategory(cfg, existing) : null;
    if (existing && !old) throw new Error('No category called "' + existing + '".');
    var name = old ? old.name : cleanName(input.name, "Category");
    if (!old && findCategory(cfg, name)) throw new Error(taken("category", findCategory(cfg, name)));
    var type = String(input.type || "Other").trim();
    if (TYPES.indexOf(type) < 0) throw new Error("Pick a type: " + TYPES.join(", ") + ".");
    var d = TYPE_INFO[type];
    var office = cleanHours(input.office === "" || input.office == null ? d.office : input.office, "Work hours");
    var deep = cleanHours(input.deep === "" || input.deep == null ? d.deep : input.deep, "Study hours");
    var family = cleanHours(input.family === "" || input.family == null ? d.family : input.family, "Family & leisure hours");
    var usual = settingsOf(cfg).sleep;
    var sleep = input.sleep === "" || input.sleep == null ? usual : cleanHours(input.sleep, "Sleep hours");
    var total = sleep + office + deep + family;
    if (total > 24) throw new Error("Sleep + work + study + family & leisure is " + total + " h, more than 24 h in a day.");
    // sleep null = follow the usual sleep hours in Settings, also if those change later
    return { name: name, type: type, sleep: sleep === usual ? null : sleep, office: office, deep: deep, family: family, active: old ? old.active : true };
  }

  /** A new field, or (with `existing`) an edit of that one. Name and type are fixed once created. */
  function validateField(input, cfg, existing) {
    input = input || {};
    var old = existing ? findField(cfg, existing) : null;
    if (existing && !old) throw new Error('No field called "' + existing + '".');
    var name = old ? old.name : cleanName(input.name, "Field");
    if (FIXED_COLS.concat(AUDIT_COLS).some(function (c) { return c.toLowerCase() === name.toLowerCase(); }))
      throw new Error('"' + name + '" is a reserved column name.');
    if (!old && findField(cfg, name)) throw new Error(taken("field", findField(cfg, name)));
    var type = old ? old.type : String(input.type || "").trim();
    if (FIELD_TYPES.indexOf(type) < 0) throw new Error("Field type must be tick, multi or text.");
    var options = [];
    if (type === "multi") {
      splitList(input.options).forEach(function (o) {
        var c = cleanName(o, "Option");
        if (!options.some(function (x) { return x.toLowerCase() === c.toLowerCase(); })) options.push(c);
      });
      if (!options.length) throw new Error("A multi-select field needs at least one option.");
    }
    var bucket = type !== "text" ? String(input.bucket || "").trim().toLowerCase() : "";
    if (BUCKETS.indexOf(bucket) < 0) throw new Error("Hours must go to work, study, family & leisure, exercise, or none.");
    var hours = bucket ? cleanHours(input.hours, "Hours") : 0;
    if (hours > 12) throw new Error("A field can add at most 12 hours a day.");
    return { name: name, type: type, options: options, bucket: bucket, hours: hours, active: old ? old.active : true };
  }

  /** The targets that can be changed from the page. Client ID and allowed emails are deliberately not here. */
  function validateSettings(input) {
    input = input || {};
    function read(key, label, max, whole) {
      var v = Number(input[key]);
      if (input[key] === "" || input[key] == null || isNaN(v) || v < 0 || v > max || (whole && v !== Math.floor(v)))
        throw new Error(label + " must be a " + (whole ? "whole " : "") + "number from 0 to " + max + ".");
      return v;
    }
    return {
      WFO_DAYS_PER_WEEK: read("WFO_DAYS_PER_WEEK", "WFO days a week", 5, false),
      WFO_CREDITS_PER_QUARTER: read("WFO_CREDITS_PER_QUARTER", "WFO Credits a quarter", 60, true),
      SLEEP_HOURS: read("SLEEP_HOURS", "Sleep hours", 16, false)
    };
  }

  function validateOption(fieldName, option, cfg) {
    var f = findField(cfg, fieldName);
    if (!f || f.type !== "multi") throw new Error('"' + fieldName + '" is not a multi-select field.');
    var o = cleanName(option, "Option");
    if (f.options.some(function (x) { return x.toLowerCase() === o.toLowerCase(); }))
      throw new Error('"' + o + '" is already an option of ' + f.name + ".");
    return { field: f.name, option: o, options: f.options.concat([o]) };
  }

  function validateRemoveOption(fieldName, option, cfg) {
    var f = findField(cfg, fieldName);
    if (!f || f.type !== "multi") throw new Error('"' + fieldName + '" is not a multi-select field.');
    var o = String(option == null ? "" : option).trim();
    var left = f.options.filter(function (x) { return x.toLowerCase() !== o.toLowerCase(); });
    if (left.length === f.options.length) throw new Error('"' + o + '" is not an option of ' + f.name + ".");
    if (!left.length) throw new Error('"' + o + '" is the only option of ' + f.name + ". Remove the whole field instead.");
    return { field: f.name, option: o, options: left };
  }

  /**
   * Remove (active = false) or restore a category or field. The entry stays in its tab, switched
   * off, because days already marked still need its type and hours.
   */
  function validateActive(kind, name, active, cfg) {
    if (kind !== "category" && kind !== "field") throw new Error("Unknown kind " + kind + ".");
    if (typeof active !== "boolean") throw new Error("active must be true or false.");
    var entry = kind === "category" ? findCategory(cfg, name) : findField(cfg, name);
    if (!entry) throw new Error("No " + kind + ' called "' + name + '".');
    if (kind === "category" && !active && !cfg.categories.some(function (c) { return c.active && c !== entry; }))
      throw new Error("Keep at least one day category.");
    return { name: entry.name, active: active };
  }

  return {
    MONTHS: MONTHS, MONTHS_LONG: MONTHS_LONG, DOW: DOW,
    COL_DATE: COL_DATE, COL_DAY: COL_DAY, COL_CAT: COL_CAT, FIXED_COLS: FIXED_COLS, AUDIT_COLS: AUDIT_COLS,
    TYPES: TYPES, TYPE_INFO: TYPE_INFO, FIELD_TYPES: FIELD_TYPES, BUCKETS: BUCKETS, HOURS: HOURS,
    DEFAULT_CATEGORIES: DEFAULT_CATEGORIES, DEFAULT_FIELDS: DEFAULT_FIELDS, DEFAULT_SETTINGS: DEFAULT_SETTINGS,
    pad: pad, isoOf: isoOf, parseISO: parseISO, isISO: isISO, istToday: istToday, daysInMonth: daysInMonth,
    weekday: weekday, isWeekday: isWeekday, monthKey: monthKey, monthKeyOfDate: monthKeyOfDate,
    parseMonthKey: parseMonthKey, monthIndex: monthIndex, keyIndex: keyIndex, monthLabel: monthLabel,
    quarterOf: quarterOf, quarterKey: quarterKey, canEdit: canEdit,
    num: num, truthy: truthy, settingsOf: settingsOf, findCategory: findCategory, findField: findField,
    splitList: splitList, columnType: columnType, isLogged: isLogged,
    computeMonth: computeMonth, computeAll: computeAll, publicMonth: publicMonth, dayHours: dayHours, overall: overall, insights: insights,
    cleanValue: cleanValue, validateCategory: validateCategory, validateField: validateField, validateOption: validateOption,
    validateSettings: validateSettings, validateRemoveOption: validateRemoveOption, validateActive: validateActive
  };
})();

if (typeof module !== "undefined" && module.exports) module.exports = TrackLogic;
