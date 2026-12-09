// Team Time Tracker - Excel connection, saving and report
/* global Office, Excel, PTT, PTT_CONFIG */
(function () {
  "use strict";
  const cfg = window.PTT_CONFIG;
  const $ = id => document.getElementById(id);
  const LOG_HDR = ["Date", "Employee", "Start", "End", "Minutes", "Sheet", "File ID", "Row", "Activity", "Mode", "Edits"];
  const LOG_FMT = ["yyyy-mm-dd", "@", "yyyy-mm-dd hh:mm:ss", "yyyy-mm-dd hh:mm:ss", "0.00", "@", "@", "0", "@", "@", "0"];
  const ITEM_HDR = ["Date", "Time", "Employee", "Sheet", "File ID", "Item", "Detail"];
  const ITEM_FMT = ["yyyy-mm-dd", "yyyy-mm-dd hh:mm:ss", "@", "@", "@", "@", "@"];

  // ---------- small storage helpers (browser storage can be blocked, so never trust it) ----------
  const store = {
    get(k, d) { try { const v = localStorage.getItem(k); return v === null ? d : JSON.parse(v); } catch (e) { return d; } },
    set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { /* ignore */ } }
  };

  let user = store.get("ptt_user", null);
  let tracker = null;
  let buffer = store.get("ptt_buffer", { log: [], items: [], since: 0 });
  let queue = Promise.resolve();
  let lastError = "";
  const sheetNames = new Map();
  const keyCache = new Map();

  // Run one task at a time, but never let a stuck Excel request block everything after it
  const diag = { events: 0, lastEvent: 0, timeouts: 0 };
  function withTimeout(p, ms) {
    return Promise.race([p, new Promise((_, rej) => setTimeout(() => rej(new Error("Excel did not respond in time")), ms))]);
  }
  function enqueue(fn) {
    queue = queue.then(() => withTimeout(Promise.resolve().then(fn), 20000))
      .catch(err => {
        const msg = String(err && err.message || err);
        if (/did not respond/.test(msg)) diag.timeouts++;
        lastError = msg;
        try { render(); } catch (e) { /* ignore */ }
      });
  }
  const userKey = () => String(user || "").replace(/[^A-Za-z0-9]/g, "").slice(0, 20) || "User";

  // ---------- reading from Excel (only sheet names and the File ID cell) ----------
  async function loadSheetNames() {
    await Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets;
      ws.load("items/id,items/name");
      await ctx.sync();
      sheetNames.clear();
      ws.items.forEach(s => sheetNames.set(s.id, s.name));
    });
  }
  async function sheetName(id) {
    if (!sheetNames.has(id)) await loadSheetNames();
    return sheetNames.get(id) || "Unknown";
  }
  async function readKey(id, row) {
    const k = id + "|" + row, hit = keyCache.get(k), now = Date.now();
    if (hit && now - hit.t < 60000) return hit.v;
    let v = "";
    try {
      await withTimeout(Excel.run(async ctx => {
        const r = ctx.workbook.worksheets.getItem(id).getRange(cfg.keyColumn + row);
        r.load("values");
        await ctx.sync();
        v = r.values[0][0];
      }), 8000);
    } catch (e) { lastError = "Could not read File ID: " + (e.message || e); }
    v = v === null || v === undefined ? "" : String(v);
    keyCache.set(k, { v, t: now });
    return v;
  }

  // ---------- saving ----------
  function collect() {
    if (!tracker) return;
    const o = tracker.take();
    if (o.log.length || o.items.length) {
      if (!buffer.log.length && !buffer.items.length) buffer.since = Date.now();
      buffer.log.push(...o.log);
      buffer.items.push(...o.items);
      store.set("ptt_buffer", buffer);
      const today = Math.floor(PTT.toSerial(Date.now()));
      const t = store.get("ptt_today", { d: today, m: 0 });
      if (t.d !== today) { t.d = today; t.m = 0; }
      o.log.forEach(r => { t.m += Number(r[4]) || 0; });
      store.set("ptt_today", t);
    }
  }

  async function appendRows(ctx, name, hdr, fmt, rows) {
    if (!rows.length) return;
    let ws = ctx.workbook.worksheets.getItemOrNullObject(name);
    await ctx.sync();
    if (ws.isNullObject) {
      ws = ctx.workbook.worksheets.add(name);
      ws.getRangeByIndexes(0, 0, 1, hdr.length).values = [hdr];
      ws.visibility = Excel.SheetVisibility.veryHidden;
      await ctx.sync();
    }
    const used = ws.getUsedRangeOrNullObject(true);
    used.load("rowCount,rowIndex");
    await ctx.sync();
    const start = used.isNullObject ? 1 : used.rowIndex + used.rowCount;
    // make every row exactly as wide as the header (older versions saved fewer columns)
    const fixed = rows.map(r => { const x = Array.isArray(r) ? r.slice(0, hdr.length) : []; while (x.length < hdr.length) x.push(""); return x.map(v => v === null || v === undefined ? "" : v); });
    const rng = ws.getRangeByIndexes(start, 0, fixed.length, hdr.length);
    rng.numberFormat = fixed.map(() => fmt);
    rng.values = fixed;
    await ctx.sync();
  }

  async function save(force) {
    collect();
    if (!buffer.log.length && !buffer.items.length) return;
    const busy = tracker && tracker.seg;
    const overdue = Date.now() - (buffer.since || 0) > cfg.saveEveryMinutes * 60000;
    if (!force && busy && !overdue) return;     // don't write while someone is mid-task
    const log = buffer.log.slice(), items = buffer.items.slice();
    if (log.length) {
      await Excel.run(ctx => appendRows(ctx, "TT_Log_" + userKey(), LOG_HDR, LOG_FMT, log));
      buffer.log.splice(0, log.length);
      store.set("ptt_buffer", buffer);
    }
    if (items.length) {
      await Excel.run(ctx => appendRows(ctx, "TT_Items_" + userKey(), ITEM_HDR, ITEM_FMT, items));
      buffer.items.splice(0, items.length);
    }
    buffer.since = buffer.log.length || buffer.items.length ? Date.now() : 0;
    store.set("ptt_buffer", buffer);
    store.set("ptt_lastSave", Date.now());
    lastError = "";
  }

  // ---------- start tracking ----------
  async function start() {
    $("setup").hidden = true;
    $("main").hidden = false;
    $("who").textContent = user;
    tracker = new PTT.Tracker(cfg, { sheetName, readKey }, user);
    if (store.get("ptt_paused", false)) tracker.paused = true;

    await Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets;
      ws.onSelectionChanged.add(ev => { const t = Date.now(); diag.events++; diag.lastEvent = t; enqueue(async () => { await tracker.selection(ev, t); collect(); render(); }); });
      ws.onChanged.add(ev => { const t = Date.now(); diag.events++; diag.lastEvent = t; enqueue(async () => { await tracker.change(ev, t); collect(); render(); }); });
      ws.onAdded.add(() => enqueue(loadSheetNames));
      await ctx.sync();
      // start from wherever the cursor is now
      const cell = ctx.workbook.getActiveCell();
      const sh = ctx.workbook.worksheets.getActiveWorksheet();
      cell.load("address");
      sh.load("id");
      await ctx.sync();
      const t = Date.now();
      enqueue(() => tracker.selection({ address: cell.address, worksheetId: sh.id }, t));
    });

    // Keep running in the background every time this workbook is opened, even with the panel closed
    try { Office.addin.setStartupBehavior(Office.StartupBehavior.load); } catch (e) { /* older Excel */ }
    try {
      if (Office.context.document.settings.get("Office.AutoShowTaskpaneWithDocument") !== null) {
        Office.context.document.settings.remove("Office.AutoShowTaskpaneWithDocument");
        Office.context.document.settings.saveAsync(() => {});
      }
    } catch (e) { /* not critical */ }

    let panelOpen = true;
    try {
      Office.addin.onVisibilityModeChanged(a => { panelOpen = a.visibilityMode === "Taskpane"; });
    } catch (e) { /* not available */ }
    document.addEventListener("visibilitychange", () => {
      if (document.visibilityState === "hidden" && panelOpen) {
        const t = Date.now();
        enqueue(async () => { tracker.hidden(t); await save(true); render(); });
      }
    });
    setInterval(() => {
      const t = Date.now();
      enqueue(async () => { tracker.checkIdle(t); await save(false); render(); });
    }, 15000);
    enqueue(() => save(true));   // anything left from last time
    setInterval(() => { try { render(); } catch (e) { /* ignore */ } }, 5000);
    render();
  }

  // ---------- status display ----------
  function fmtMins(m) {
    m = Math.round(m || 0);
    return m >= 60 ? Math.floor(m / 60) + "h " + (m % 60) + "m" : m + "m";
  }
  function render() {
    if (!tracker) return;
    const s = tracker.seg, card = $("statusCard"), btn = $("pauseBtn");
    if (tracker.paused) {
      card.className = "card status paused"; $("dot").className = "dot paused";
      $("stateLabel").textContent = "Paused";
      $("now").textContent = "Not counting";
      $("nowSub").textContent = "Click Resume when you are back. Editing a cell also resumes.";
      btn.textContent = "Resume tracking"; btn.className = "wide resume";
    } else {
      btn.textContent = "Pause (meeting or break)"; btn.className = "wide pause";
      if (s) {
        card.className = "card status on"; $("dot").className = "dot on";
        $("stateLabel").textContent = "Working on";
        $("now").textContent = s.fileId ? "File " + s.fileId : (s.key.endsWith("|nav") ? "Headings" : s.sheet);
        $("nowSub").textContent = L(s.curGroup || "") + " · " + fmtMins((Date.now() - s.start) / 60000);
      } else {
        card.className = "card status"; $("dot").className = "dot";
        $("stateLabel").textContent = "Ready";
        $("now").textContent = "Not on a case";
        $("nowSub").textContent = "Starts as soon as you click a case";
      }
    }
    $("note").textContent = tracker.autoResumed ? "Tracking resumed because you edited a cell." : "";
    if (!tracker.paused && store.get("ptt_paused", false)) store.set("ptt_paused", false);
    const today = Math.floor(PTT.toSerial(Date.now()));
    const t = store.get("ptt_today", { d: today, m: 0 });
    $("today").textContent = fmtMins(t.d === today ? t.m : 0);
    const ls = store.get("ptt_lastSave", 0);
    $("saved").textContent = ls ? new Date(ls).toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" }) : "not yet";
    $("pending").textContent = buffer.log.length + buffer.items.length;
    $("err").textContent = lastError ? "Problem: " + lastError : "";
    $("diag").textContent = "Clicks seen " + diag.events + (diag.timeouts ? " · delays " + diag.timeouts : "") + " · version 22";
  }


  // ---------- report ----------
  function periodRange(kind) {
    const today = Math.floor(PTT.toSerial(Date.now()));
    const dow = (new Date().getDay() + 6) % 7;   // Monday = 0
    const d = new Date();
    if (kind === "today") return [today, today];
    if (kind === "week") return [today - dow, today];
    if (kind === "lastweek") return [today - dow - 7, today - dow - 1];
    if (kind === "month") return [today - d.getDate() + 1, today];
    if (kind === "lastmonth") {
      const first = today - d.getDate() + 1;
      const prevLast = first - 1;
      const prevDays = new Date(d.getFullYear(), d.getMonth(), 0).getDate();
      return [prevLast - prevDays + 1, prevLast];
    }
    return [0, 1e9];
  }

  async function readAll() {
    const logs = [], items = [];
    await Excel.run(async ctx => {
      const wss = ctx.workbook.worksheets;
      wss.load("items/name");
      await ctx.sync();
      const parts = [];
      wss.items.forEach(ws => {
        if (ws.name.startsWith("TT_Log_") || ws.name.startsWith("TT_Items_")) {
          const u = ws.getUsedRangeOrNullObject(true);
          u.load("values");
          parts.push([ws.name, u]);
        }
      });
      await ctx.sync();
      parts.forEach(([n, u]) => {
        if (u.isNullObject) return;
        const rows = u.values.slice(1);
        (n.startsWith("TT_Log_") ? logs : items).push(...rows);
      });
    });
    return { logs, items };
  }

  function table(head, rows) {
    const esc = s => String(s).replace(/[&<>]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" }[c]));
    return "<table><tr>" + head.map(h => "<th>" + esc(h) + "</th>").join("") + "</tr>" +
      rows.map(r => "<tr>" + r.map(c => "<td>" + esc(c) + "</td>").join("") + "</tr>").join("") + "</table>";
  }
  const mn = m => Math.round((m || 0) * 10) / 10;   // minutes, 1 decimal
  const hm = m => { m = Math.round(m || 0); return Math.floor(m / 60) + "h " + (m % 60) + "m"; };
  const sortDesc = o => Object.entries(o).sort((a, b) => b[1] - a[1]);
  const pct = (m, t) => t ? Math.round(m / t * 100) + "%" : "";

  // Your own names for activities, saved inside the workbook (not on GitHub)
  function getLabels() { try { return Office.context.document.settings.get("ptt_labels") || {}; } catch (e) { return {}; } }
  const L = name => getLabels()[name] || name;
  function labelNames() {
    const names = cfg.activities.map(a => a.name).concat(cfg.summary.map(x => x.label));
    return names.filter((n, i) => names.indexOf(n) === i);
  }
  function showLabels() {
    const lab = getLabels();
    $("labelRows").innerHTML = labelNames().map((n, i) =>
      '<label class="muted">' + n.replace(/&/g, "&amp;") + '</label><input data-name="' + n.replace(/"/g, "&quot;") +
      '" value="' + String(lab[n] || "").replace(/"/g, "&quot;") + '" placeholder="(keep as is)">').join("");
    $("labels").hidden = !$("labels").hidden;
  }
  function saveLabels() {
    const lab = {};
    document.querySelectorAll("#labelRows input").forEach(i => { if (i.value.trim()) lab[i.dataset.name] = i.value.trim(); });
    Office.context.document.settings.set("ptt_labels", lab);
    Office.context.document.settings.saveAsync(() => { $("labelMsg").textContent = "Saved."; });
  }

  async function getReport() {
    if (tracker) tracker.checkpoint(Date.now());   // include the task you are on right now, keep tracking
    await save(true);
    const { logs, items } = await readAll();
    const [from, to] = periodRange($("period").value);
    return PTT.buildReport(logs, items, from, to, cfg);
  }

  async function showReport() {
    $("repOut").innerHTML = "Working…";
    const R = await getReport();
    if (!R.totalMins && !Object.keys(R.items).length) { $("repOut").innerHTML = "<p>No time recorded for this period yet.</p>"; return; }
    let h = "<h3>Total time: " + mn(R.totalMins) + " minutes (" + hm(R.totalMins) + ")</h3>";
    if (R.outsideMins) h += '<p class="muted">Includes ' + mn(R.outsideMins) + " minutes estimated outside the tracker (e.g. quoting sheet, Connect, PDFs).</p>";
    h += "<h4>Time by activity</h4>" + table(["Activity", "Minutes", "%"],
      sortDesc(R.byActivity).map(([k, v]) => [L(k), mn(v), pct(v, R.totalMins)]));
    h += "<h4>Work done</h4>" + table(["Work", "Done", "Minutes", "Avg each"],
      R.summary.filter(x => x.count || x.mins).map(x => [L(x.label), x.count, mn(x.mins), x.avg === null ? "–" : mn(x.avg)]));
    if (Object.keys(R.byEmployee).length > 1)
      h += "<h4>Time by person</h4>" + table(["Person", "Minutes"], sortDesc(R.byEmployee).map(([k, v]) => [k, mn(v)]));
    $("repOut").innerHTML = h;
  }

  // ---------- report sheets ----------
  const NAVY = "#1F3864", HEAD = "#1F4E79", LINE = "#D9D9D9", INPUT = "#FFF2CC", GREY = "#595959";
  const FONT = "Calibri", INK = "#1F1F1F", BORDER = "#BFBFBF", BAND = "#F3F6FA", TOTAL = "#DCE6F1";
  const safeSheet = n => String(n).replace(/[\[\]:*?\/\\]/g, " ").slice(0, 31);
  const colLetter = n => { let x = ""; while (n > 0) { const m = (n - 1) % 26; x = String.fromCharCode(65 + m) + x; n = Math.floor((n - 1) / 26); } return x; };

  // writes a titled table; returns the next free row (0-based)
  // A clean, consistent table:
  //  - headings: white on dark blue, centred (first column left)
  //  - text columns (first column + opts.textCols) left-aligned; numbers, hours, dates, % centred
  //  - thin light-grey borders on every cell, subtle banding, bold total row
  let fitLater = [];
  function writeTable(ws, r, title, head, rows, opts) {
    opts = opts || {};
    const w = head.length, text = new Set([0, ...(opts.textCols || [])]);
    if (title) {
      const t = ws.getRangeByIndexes(r, 0, 1, 1);
      t.values = [[title]];
      t.format.font.set({ name: FONT, bold: true, size: 13, color: NAVY });
      t.format.rowHeight = 22;
      r++;
    }
    const h = ws.getRangeByIndexes(r, 0, 1, w);
    h.values = [head];
    h.format.font.set({ name: FONT, bold: true, size: 11, color: "#FFFFFF" });
    h.format.fill.color = HEAD;
    h.format.wrapText = true;
    h.format.verticalAlignment = "Center";
    h.format.horizontalAlignment = "Center";
    h.format.rowHeight = 34;
    ws.getRangeByIndexes(r, 0, 1, 1).format.horizontalAlignment = "Left";
    const headRow = r;
    r++;
    let n = 0;
    if (rows.length) {
      const fixed = rows.map(x => { const y = x.slice(0, w); while (y.length < w) y.push(""); return y; });
      n = fixed.length;
      const body = ws.getRangeByIndexes(r, 0, n, w);
      body.values = fixed;
      body.format.font.set({ name: FONT, size: 11, color: INK });
      body.format.verticalAlignment = "Center";
      body.format.wrapText = true;
      fitLater.push(body);
      (opts.numCols || []).forEach(c => { ws.getRangeByIndexes(r, c, n, 1).numberFormat = fixed.map(() => [opts.numFormat || "0.0"]); });
      (opts.pctCols || []).forEach(c => { ws.getRangeByIndexes(r, c, n, 1).numberFormat = fixed.map(() => ["0%"]); });
      for (let c = 0; c < w; c++) {
        ws.getRangeByIndexes(r, c, n, 1).format.horizontalAlignment = text.has(c) ? "Left" : "Center";
      }
      for (let i = 1; i < n; i += 2) {                     // banding
        if (opts.totalRow && i === n - 1) break;
        ws.getRangeByIndexes(r + i, 0, 1, w).format.fill.color = BAND;
      }
      if (opts.totalRow) {
        const t = ws.getRangeByIndexes(r + n - 1, 0, 1, w);
        t.format.font.bold = true;
        t.format.fill.color = TOTAL;
      }
      r += n;
    } else {
      const e = ws.getRangeByIndexes(r, 0, 1, 1);
      e.values = [["Nothing recorded yet"]];
      e.format.font.set({ name: FONT, italic: true, color: GREY });
      r++;
    }
    // borders on the whole table (heading + rows)
    const all = ws.getRangeByIndexes(headRow, 0, 1 + Math.max(n, 1), w);
    ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight", "InsideHorizontal", "InsideVertical"].forEach(k => {
      const bd = all.format.borders.getItem(k);
      bd.style = "Continuous"; bd.color = BORDER; bd.weight = "Thin";
    });
    if (opts.totalRow && n) {
      const top = ws.getRangeByIndexes(headRow + n, 0, 1, w).format.borders.getItem("EdgeTop");
      top.style = "Continuous"; top.color = HEAD; top.weight = "Medium";
    }
    if (opts.note) {
      const nt = ws.getRangeByIndexes(r, 0, 1, 1);
      nt.values = [[opts.note]];
      nt.format.font.set({ name: FONT, italic: true, size: 9, color: GREY });
      nt.format.wrapText = false;
      r++;
    }
    return r + 1;
  }


  // size columns to their content (titles in column A are ignored), within limits
  async function fitColumns(ctx, ws, firstRow, colCount, minW, maxW) {
    const cols = [];
    for (let c = 0; c < colCount; c++) {
      const rg = ws.getRangeByIndexes(firstRow, c, 1, 1).getEntireColumn();
      cols.push(rg);
    }
    ws.getRangeByIndexes(firstRow, 0, 1, colCount).getEntireColumn().format.autofitColumns();
    cols.forEach(rg => rg.format.load("columnWidth"));
    await ctx.sync();
    cols.forEach((rg, c) => {
      const w = rg.format.columnWidth;
      rg.format.columnWidth = Math.max(minW[c] || minW.d, Math.min(maxW[c] || maxW.d, w + 12));
    });
  }

  // consistent widths: first column sized to its longest label, every other column the same width
  // after the widths are set: let Excel size each table row to its content again
  function fitRows() {
    fitLater.forEach(rg => rg.format.autofitRows());
    fitLater = [];
  }
  function setWidths(ws, count, firstLabels, other, wide) {
    const longest = Math.max(12, ...firstLabels.map(x => String(x || "").length));
    ws.getRange("A:A").format.columnWidth = Math.min(330, Math.max(170, longest * 6.6 + 16));
    for (let c = 1; c < count; c++) {
      ws.getRangeByIndexes(0, c, 1, 1).getEntireColumn().format.columnWidth = (wide && wide[c]) || other;
    }
  }

  function sheetTitle(ws, title, subtitle) {
    ws.getRange("A:Y").format.font.name = FONT;
    const t = ws.getRange("A1"); t.values = [[title]]; t.format.font.set({ name: FONT, bold: true, size: 18, color: NAVY });
    t.format.rowHeight = 28;
    const s = ws.getRange("A2"); s.values = [[subtitle]]; s.format.font.set({ name: FONT, size: 10, color: GREY });
    ws.showGridlines = false;
  }

  // confirmed minutes and notes already typed on the TT_Cases tabs, by tracker sheet and File ID
  async function readConfirmed(sheetNames) {
    const out = {};
    await Excel.run(async ctx => {
      const wss = ctx.workbook.worksheets;
      wss.load("items/name");
      await ctx.sync();
      const parts = [];
      wss.items.filter(w => w.name.startsWith("TT_Cases ")).forEach(w => {
        const u = w.getUsedRangeOrNullObject(true);
        u.load("values");
        parts.push([w.name, u]);
      });
      await ctx.sync();
      parts.forEach(([name, u]) => {
        if (u.isNullObject) return;
        const vals = u.values;
        const hi = vals.findIndex(row => String(row[0]).trim() === "File ID");
        if (hi < 0) return;
        let ci = vals[hi].indexOf("Adjusted minutes");
        if (ci < 0) ci = vals[hi].indexOf("Confirmed minutes");
        const ni = vals[hi].indexOf("Notes");
        const sheet = sheetNames.find(sn => safeSheet("TT_Cases " + sn) === name) || name.replace(/^TT_Cases /, "");
        const m = out[sheet] = {};
        for (let i = hi + 1; i < vals.length; i++) {
          const f = String(vals[i][0]).trim();
          if (!f || f === "Total") continue;
          const c = ci >= 0 ? vals[i][ci] : "", no = ni >= 0 ? vals[i][ni] : "";
          if (c !== "" || no !== "") m[f] = { c, no };
        }
      });
    });
    return out;
  }

  // ---------- staff adjustments (typed in the daily timesheet, stored on a hidden tab) ----------
  const ADJ_SHEET = "TT_Adjustments", ADJ_HDR = ["Date", "Person", "Activity", "Adjusted minutes", "Notes"];
  const blankish = v => v === "" || v === null || v === undefined;
  function toDay(v) {
    if (typeof v === "number" && isFinite(v)) return Math.floor(v);
    const t = String(v || "").trim();
    let m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(t);
    if (m) return Math.floor(PTT.toSerial(new Date(+m[1], +m[2] - 1, +m[3]).getTime()));
    m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(t);
    if (m) return Math.floor(PTT.toSerial(new Date(+m[3], +m[1] - 1, +m[2]).getTime()));
    return null;
  }
  function unlabel(name) {          // the display name of an activity back to its own name
    const lab = getLabels(), n = String(name || "").trim();
    return Object.keys(lab).find(k => lab[k] === n) || n;
  }
  // rows typed in the daily timesheet of the current TT_Report (before it is rebuilt)
  async function readDailyFromReport(ctx) {
    const ws = ctx.workbook.worksheets.getItemOrNullObject("TT_Report");
    await ctx.sync();
    if (ws.isNullObject) return [];
    const u = ws.getUsedRangeOrNullObject(true);
    u.load("values");
    await ctx.sync();
    if (u.isNullObject) return [];
    const v = u.values;
    const hi = v.findIndex(r => String(r[0]).trim() === "Date" && String(r[1]).trim() === "Person" && String(r[2]).trim() === "Activity");
    if (hi < 0) return [];
    const ai = v[hi].indexOf("Adjusted minutes"), ni = v[hi].indexOf("Notes");
    if (ai < 0) return [];
    const out = [];
    for (let i = hi + 1; i < v.length; i++) {
      if (String(v[i][0]).trim() === "Total") break;
      const d = toDay(v[i][0]), p = String(v[i][1] || "").trim(), a = unlabel(v[i][2]);
      if (d === null || !p || !a) continue;
      out.push({ d, p, a, adj: v[i][ai], note: ni >= 0 ? v[i][ni] : "" });
    }
    return out;
  }
  // merge what was typed into the stored adjustments, save them, and return them all
  async function syncAdjustments() {
    let all = [];
    await Excel.run(async ctx => {
      const typed = await readDailyFromReport(ctx);
      let ws = ctx.workbook.worksheets.getItemOrNullObject(ADJ_SHEET);
      await ctx.sync();
      const map = new Map();
      if (!ws.isNullObject) {
        const u = ws.getUsedRangeOrNullObject(true);
        u.load("values");
        await ctx.sync();
        if (!u.isNullObject) u.values.slice(1).forEach(r => {
          const d = toDay(r[0]);
          if (d !== null && r[1] && r[2]) map.set(d + "|" + r[1] + "|" + r[2], { d, p: String(r[1]), a: String(r[2]), adj: r[3], note: r[4] });
        });
      }
      typed.forEach(x => {
        const k = x.d + "|" + x.p + "|" + x.a;
        if (blankish(x.adj) && blankish(x.note)) map.delete(k); else map.set(k, x);
      });
      all = [...map.values()];
      if (ws.isNullObject) {
        ws = ctx.workbook.worksheets.add(ADJ_SHEET);
        ws.visibility = Excel.SheetVisibility.veryHidden;
      } else {
        ws.getRange().clear();
      }
      const rows = [ADJ_HDR, ...all.map(x => [x.d, x.p, x.a, blankish(x.adj) ? "" : x.adj, blankish(x.note) ? "" : String(x.note)])];
      const rg = ws.getRangeByIndexes(0, 0, rows.length, ADJ_HDR.length);
      rg.numberFormat = rows.map(() => ["0", "@", "@", "General", "@"]);
      rg.values = rows;
      await ctx.sync();
    });
    return all;
  }

  async function writeReportSheet() {
    $("repOut").innerHTML = "<p class='muted'>Building the report…</p>";
    const R = await getReport();
    const { logs } = await readAll();
    const cases = PTT.buildCases(logs);
    let trackerSheets = [];
    await Excel.run(async ctx => {
      const wss = ctx.workbook.worksheets;
      wss.load("items/name,items/visibility");
      await ctx.sync();
      trackerSheets = wss.items.filter(w => !w.name.startsWith("TT_") && w.visibility === "Visible").map(w => w.name);
    });
    Object.keys(cases).forEach(sn => { if (!trackerSheets.includes(sn)) trackerSheets.push(sn); });
    const kept = await readConfirmed(trackerSheets);
    // final minutes per case: the adjusted figure where someone entered one, otherwise the tool's estimate
    const isNum = v => v !== "" && v !== null && v !== undefined && !isNaN(Number(v));
    function caseTotals(sheet) {
      const data = cases[sheet] || {}, k = kept[sheet] || {};
      const files = new Set([...Object.keys(data), ...Object.keys(k).filter(f => isNum(k[f].c))]);
      let est = 0, fin = 0, adjusted = 0;
      files.forEach(f => {
        const e = data[f] ? data[f].mins : 0;
        est += e;
        if (k[f] && isNum(k[f].c)) { fin += Number(k[f].c); adjusted++; } else fin += e;
      });
      return { cases: files.size, est, fin, adjusted };
    }
    const periodText = $("period").options[$("period").selectedIndex].text;
    const people = Object.keys(R.byEmployee).sort();
    const stamp = new Date().toLocaleString([], { dateStyle: "medium", timeStyle: "short" });
    const actNames = cfg.activities.map(a => a.name).concat(["Other"]);

    // ---- 1. Summary sheet ----
    const [pFrom, pTo] = periodRange($("period").value);
    const adjs = (await syncAdjustments()).filter(x => x.d >= pFrom && x.d <= pTo);
    const A = PTT.applyAdjustments(R, adjs, cfg);
    const allPeople = [...new Set([...people, ...Object.keys(A.byEmp)])].sort();
    const notesText = list => { const t = list.join("; "); return t.length > 250 ? t.slice(0, 247) + "…" : t; };
    await Excel.run(async ctx => {
      const old = ctx.workbook.worksheets.getItemOrNullObject("TT_Report");
      await ctx.sync();
      if (!old.isNullObject) { old.delete(); await ctx.sync(); }
      const ws = ctx.workbook.worksheets.add("TT_Report");
      fitLater = [];
      sheetTitle(ws, "Time Report", "Period: " + periodText + "   ·   Created " + stamp);
      let r = 3;

      const tTotal = r;
      r = writeTable(ws, r, "Total time", ["", "Minutes", "Hours", "Notes"], [
        ["In the tracker", mn(R.totalMins - R.outsideMins), hm(R.totalMins - R.outsideMins), ""],
        ["Outside the tracker (estimated)", mn(R.outsideMins), hm(R.outsideMins), ""],
        ["Staff adjustments (+/−)", mn(A.delta), (A.delta < 0 ? "−" : "") + hm(Math.abs(A.delta)),
          A.nAdjusted ? A.nAdjusted + " adjusted " + (A.nAdjusted === 1 ? "entry" : "entries") + " in the daily timesheet" : ""],
        ["Final total", mn(A.final), hm(A.final), ""]
      ], { numCols: [1], textCols: [3], totalRow: true,
           note: "Outside time is time away from the tracker before returning to the same case within " + cfg.maxAwayMinutes + " minutes. Staff adjustments come from the daily timesheet below." });

      const pc = allPeople.length;
      const actRows = Object.keys(A.byAct).filter(a => A.byAct[a].final || A.byAct[a].tool)
        .sort((x, y) => A.byAct[y].final - A.byAct[x].final)
        .map(a => { const b = A.byAct[a];
          return [L(a), ...allPeople.map(p => mn((A.byEmpAct[p] || {})[a])), mn(b.tool), b.delta ? mn(b.delta) : "", mn(b.final),
                  A.final ? b.final / A.final : 0, notesText(b.notes)]; });
      actRows.push(["Total", ...allPeople.map(p => mn(A.byEmp[p])), mn(A.tool), A.delta ? mn(A.delta) : "", mn(A.final), 1, ""]);
      const tAct = r, actLabels = actRows.slice(0, -1).map(x => x[0]);
      r = writeTable(ws, r, "Time by activity (minutes)",
        ["Activity", ...allPeople, "Tool minutes", "Staff adjustments", "Final minutes", "% of time", "Notes"], actRows,
        { numCols: [...allPeople.map((_, i) => i + 1), pc + 1, pc + 2, pc + 3], pctCols: [pc + 4], textCols: [pc + 5], totalRow: true,
          note: "Calculated from the daily timesheet below. Person columns show final minutes." });

      const tWork = r;
      r = writeTable(ws, r, "Work done",
        ["Work", "Number done", "Tool minutes", "Staff adjustments", "Final minutes", "Average minutes each", "Notes"],
        A.summary.map(x => [L(x.label), x.count, mn(x.tool), x.delta ? mn(x.delta) : "", mn(x.final), x.avg === null ? "" : mn(x.avg), notesText(x.notes)]),
        { numCols: [2, 3, 4, 5], textCols: [6], note: "Calculated from the daily timesheet below. Average minutes each = final minutes ÷ number done." });

      // daily timesheet: the place to type corrections
      const SPARE_DAYS = 5;
      const dRows = A.rows.map(x => [x.d, x.p, L(x.a), x.tool ? mn(x.tool) : "", x.adj === "" ? "" : x.adj, x.note || "", ""]);
      for (let i = 0; i < SPARE_DAYS; i++) dRows.push(["", "", "", "", "", "", ""]);
      const dTot = ["Total", "", "", mn(A.tool), "", "", ""];
      const dTitle = r;
      r = writeTable(ws, r, "Daily timesheet (minutes)",
        ["Date", "Person", "Activity", "Tool minutes", "Adjusted minutes", "Notes", "Final minutes"], dRows.concat([dTot]),
        { numCols: [3, 4, 6], textCols: [1, 2, 5], totalRow: true,
          note: "This is the only place to make corrections. If the tool missed time, type the correct total in Adjusted minutes and the reason in Notes. Use an empty yellow row for time the tool did not record at all (date, initials, activity from the list). The tables above update straight away, and your entries are kept when the report is rebuilt." });
      const top = dTitle + 1, n = dRows.length, first = top + 2, last = top + 1 + n;   // header row (0-based), data rows (1-based)
      ws.getRangeByIndexes(top + 1, 0, n, 1).numberFormat = dRows.map(() => ["yyyy-mm-dd"]);
      ws.getRangeByIndexes(top + 1, 4, n, 2).format.fill.color = INPUT;
      ws.getRangeByIndexes(top + 1 + n - SPARE_DAYS, 0, SPARE_DAYS, 3).format.fill.color = INPUT;
      ws.getRangeByIndexes(top + 1, 5, n, 1).format.wrapText = true;
      ws.getRangeByIndexes(top + 1, 6, n, 1).formulas = dRows.map((_, i) => {
        const rr = first + i;
        return ['=IF(AND(D' + rr + '="",E' + rr + '=""),"",IF(E' + rr + '="",D' + rr + ',E' + rr + '))'];
      });
      ws.getRangeByIndexes(top + 1, 6, n, 1).format.font.bold = true;
      ws.getRangeByIndexes(top + 1 + n, 4, 1, 1).formulas = [['=IF(COUNT(E' + first + ':E' + last + ')=0,"",SUM(E' + first + ':E' + last + '))']];
      ws.getRangeByIndexes(top + 1 + n, 6, 1, 1).formulas = [['=SUM(G' + first + ':G' + last + ')']];
      ws.getRangeByIndexes(top + 1 + n, 4, 1, 3).numberFormat = [["0.0", "@", "0.0"]];

      // ---- live links: the tables above recalculate from the daily timesheet as soon as it changes ----
      const rng = c => "$" + c + "$" + first + ":$" + c + "$" + last;
      const Gd = rng("G"), Dd = rng("D"), Ed = rng("E"), Fd = rng("F"), Bd = rng("B"), Cd = rng("C");
      const qs = t => '"' + String(t).replace(/"/g, '""') + '"';
      const hoursF = c => '=IF(' + c + '<0,"−","")&INT(ROUND(ABS(' + c + '),0)/60)&"h "&MOD(ROUND(ABS(' + c + '),0),60)&"m"';
      // Total time: rows are In the tracker, Outside, Staff adjustments, Final total
      const ta = tTotal + 2 + 2 + 1, tf = tTotal + 2 + 3 + 1;    // 1-based Excel rows
      ws.getRangeByIndexes(ta - 1, 1, 1, 3).formulas = [['=SUM(' + Gd + ')-SUM(' + Dd + ')', hoursF("B" + ta),
        '=IF(COUNT(' + Ed + ')=0,"",COUNT(' + Ed + ')&IF(COUNT(' + Ed + ')=1," adjusted entry"," adjusted entries")&" in the daily timesheet")']];
      ws.getRangeByIndexes(tf - 1, 1, 1, 2).formulas = [['=SUM(' + Gd + ')', hoursF("B" + tf)]];
      // Time by activity
      const L1 = c => colLetter(c + 1);
      const aFirst = tAct + 3, aTotal = aFirst + actLabels.length;      // 1-based rows
      const toolC = L1(pc + 1), adjC = L1(pc + 2), finC = L1(pc + 3);
      const actF = actLabels.map((_, i) => {
        const er = aFirst + i, lab = "$A" + er;
        return [...allPeople.map(p => '=SUMIFS(' + Gd + ',' + Bd + ',' + qs(p) + ',' + Cd + ',' + lab + ')'),
                '=IF(ROUND(' + finC + er + '-' + toolC + er + ',1)=0,"",' + finC + er + '-' + toolC + er + ')',
                '=SUMIFS(' + Gd + ',' + Cd + ',' + lab + ')',
                '=IF(' + finC + aTotal + '=0,0,' + finC + er + '/' + finC + aTotal + ')',
                '=TEXTJOIN("; ",TRUE,IF((' + Cd + '=' + lab + ')*(' + Fd + '<>""),' + Fd + ',""))'];
      });
      const totF = [...allPeople.map(p => '=SUMIFS(' + Gd + ',' + Bd + ',' + qs(p) + ')'),
                    '=IF(ROUND(' + finC + aTotal + '-' + toolC + aTotal + ',1)=0,"",' + finC + aTotal + '-' + toolC + aTotal + ')',
                    '=SUM(' + Gd + ')', '=1', '=""'];
      const putRow = (row1, cols, vals) => cols.forEach((c, j) => { ws.getRangeByIndexes(row1 - 1, c, 1, 1).formulas = [[vals[j]]]; });
      const actCols = [...allPeople.map((_, i) => i + 1), pc + 2, pc + 3, pc + 4, pc + 5];
      actF.forEach((f, i) => putRow(aFirst + i, actCols, f));
      putRow(aTotal, actCols, totF);
      // Work done
      const wFirst = tWork + 3;
      A.summary.forEach((x, i) => {
        const er = wFirst + i;
        const labs = cfg.summary[i].activities.map(L);
        const fin = '=' + labs.map(l => 'SUMIFS(' + Gd + ',' + Cd + ',' + qs(l) + ')').join('+');
        const match = labs.map(l => '(' + Cd + '=' + qs(l) + ')').join('+');
        putRow(er, [3, 4, 5, 6], [
          '=IF(ROUND(E' + er + '-C' + er + ',1)=0,"",E' + er + '-C' + er + ')', fin,
          '=IF(B' + er + '=0,"",E' + er + '/B' + er + ')',
          '=TEXTJOIN("; ",TRUE,IF((' + match + ')*(' + Fd + '<>""),' + Fd + ',""))']);
      });
      // activity dropdown on the daily rows (list kept in hidden column Z)
      const listNames = cfg.activities.map(a => L(a.name)).concat(["Other"]);
      ws.getRangeByIndexes(0, 25, listNames.length, 1).values = listNames.map(x => [x]);
      ws.getRange("Z:Z").columnHidden = true;
      const dv = ws.getRangeByIndexes(top + 1, 2, n, 1).dataValidation;
      dv.clear();
      dv.rule = { list: { inCellDropDown: true, source: "=$Z$1:$Z$" + listNames.length } };

      const nt = ws.getRangeByIndexes(r, 0, 1, 1);
      nt.values = [["Time per case is on the TT_Cases tabs, one for each sheet of the tracker."]];
      nt.format.font.set({ italic: true, color: GREY });

      const firstCol = ["Outside the tracker (estimated)", ...actLabels, ...A.summary.map(x => L(x.label))];
      setWidths(ws, Math.max(pc + 6, 7), firstCol, 130);
      ws.getRange("A1:A2").format.wrapText = false;
      await ctx.sync();
      fitRows();
      ws.activate();
      await ctx.sync();
    });

    // ---- 2. One case tab per tracker sheet (all dates), keeping adjusted minutes and notes ----
    const SPARE = 5;   // empty rows for adding a case the tool did not record
    for (const sheet of trackerSheets) {
      const name = safeSheet("TT_Cases " + sheet);
      const data = cases[sheet] || {};
      await Excel.run(async ctx => {
        const keep = kept[sheet] || {};
        const old = ctx.workbook.worksheets.getItemOrNullObject(name);
        await ctx.sync();
        if (!old.isNullObject) { old.delete(); await ctx.sync(); }
        const ws = ctx.workbook.worksheets.add(name);
        fitLater = [];
        sheetTitle(ws, "Time per case – " + sheet,
          "All time recorded for cases on the \u201c" + sheet + "\u201d sheet   ·   Updated " + stamp);
        const help = ws.getRange("A3");
        help.values = [["If the tool missed time on a case, type the correct total in Adjusted minutes and the reason in Notes. " +
                        "For a case it did not record at all, use an empty yellow row. Your entries are kept when the report is rebuilt."]];
        help.format.font.set({ size: 10, color: "#7F6000", italic: true });

        const files = Object.keys(data);
        Object.keys(keep).forEach(f => { if (!data[f]) files.push(f); });
        files.sort((x, y) => (Number(x) || 0) - (Number(y) || 0) || x.localeCompare(y));
        const usedActs = actNames.filter(a => files.some(f => data[f] && data[f].acts[a]));
        const block = cfg.billingBlockMinutes || 15;
        const head = ["File ID", "Estimated minutes", "Outside tracker (est.)", "Adjusted minutes", "Notes",
                      "Final minutes", "Rounded to " + block + " min", ...usedActs.map(L), "People", "First worked", "Last worked"];
        const top = 4;   // 0-based header row
        const rows = files.map(f => {
          const c = data[f];
          const k = keep[f] || { c: "", no: "" };
          return [f, c ? mn(c.mins) : "", c ? mn(c.outside) : "", k.c, k.no, "", "",
                  ...usedActs.map(a => c && c.acts[a] ? mn(c.acts[a]) : ""), c ? [...c.people].join(", ") : "",
                  c ? PTT.serialToLabel(c.first) : "", c ? PTT.serialToLabel(c.last) : ""];
        });
        const blank = head.map(() => "");
        for (let i = 0; i < SPARE; i++) rows.push(blank.slice());
        const sum = i => mn(rows.reduce((t, x) => t + (Number(x[i]) || 0), 0));
        const totals = ["Total", sum(1), sum(2), "", "", "", "", ...usedActs.map((_, i) => sum(7 + i)), "", "", ""];
        writeTable(ws, top, null, head, rows.concat([totals]),
          { numCols: [1, 2, 3, 5, ...usedActs.map((_, i) => 7 + i)], textCols: [4, 7 + usedActs.length], totalRow: true });

        const n = rows.length, first = top + 2, last = top + 1 + n;   // 1-based Excel rows of the data
        ws.getRangeByIndexes(top + 1, 0, n, 1).numberFormat = rows.map(() => ["@"]);           // File IDs as typed
        ws.getRangeByIndexes(top + 1, 3, n, 2).format.fill.color = INPUT;                       // Adjusted minutes, Notes
        ws.getRangeByIndexes(top + 1 + n - SPARE, 0, SPARE, 1).format.fill.color = INPUT;      // File ID in spare rows
        ws.getRangeByIndexes(top + 1, 4, n, 1).format.wrapText = true;
        ws.getRangeByIndexes(top + 1, 5, n, 1).formulas = rows.map((_, i) => {
          const r1 = first + i;
          return ['=IF(AND(B' + r1 + '="",D' + r1 + '=""),"",IF(D' + r1 + '="",B' + r1 + ',D' + r1 + '))'];
        });
        ws.getRangeByIndexes(top + 1, 6, n, 1).formulas = rows.map((_, i) => {
          const r1 = first + i;
          return ['=IF(F' + r1 + '="","",ROUND(F' + r1 + '/' + block + ',0)*' + block + ')'];
        });
        ws.getRangeByIndexes(top + 1, 5, n, 2).numberFormat = rows.map(() => ["0.0", "0"]);
        ws.getRangeByIndexes(top + 1, 5, n, 1).format.font.bold = true;
        ws.getRangeByIndexes(top + 1 + n, 3, 1, 1).formulas = [['=IF(COUNT(D' + first + ':D' + last + ')=0,"",SUM(D' + first + ':D' + last + '))']];
        ws.getRangeByIndexes(top + 1 + n, 5, 1, 2).formulas = [['=SUM(F' + first + ':F' + last + ')', '=SUM(G' + first + ':G' + last + ')']];
        ws.getRangeByIndexes(top + 1 + n, 5, 1, 2).numberFormat = [["0.0", "0"]];
        setWidths(ws, head.length, ["File ID", "Total"], 105, { 4: 240 });
        ws.getRange("A1:A3").format.wrapText = false;
        await ctx.sync();
        fitRows();
        ws.freezePanes.freezeAt(ws.getRange("A1:A" + (top + 1)));
        await ctx.sync();
      });
    }
    const caseTabs = trackerSheets.length;
    $("repOut").innerHTML = "<p class='ok'>Report ready. See <b>TT_Report</b>" +
      (caseTabs ? " and the <b>TT_Cases</b> tab" + (caseTabs > 1 ? "s" : "") + " for time per case." : ".") +
      "</p><p class='muted'>If the tool missed time on a case, enter it in Adjusted minutes on the case tab. It is kept each time you rebuild.</p>";
  }

  // ---------- clear all tracked data (for testing) ----------
  let clearArmed = 0;
  async function clearData() {
    if (Date.now() - clearArmed > 5000) {
      clearArmed = Date.now();
      $("clearBtn").textContent = "Click again to confirm";
      setTimeout(() => { $("clearBtn").textContent = "Delete all tracked data"; }, 5000);
      return;
    }
    clearArmed = 0;
    $("clearBtn").textContent = "Delete all tracked data";
    if (tracker) { tracker.seg = null; tracker.take(); }
    buffer = { log: [], items: [], since: 0 };
    store.set("ptt_buffer", buffer);
    store.set("ptt_today", { d: 0, m: 0 });
    await Excel.run(async ctx => {
      const wss = ctx.workbook.worksheets;
      wss.load("items/name");
      await ctx.sync();
      const doomed = wss.items.filter(w => /^TT_(Log_|Items_|Report$|Adjustments$|Cases )/.test(w.name));
      if (doomed.length && doomed.length === wss.items.length) return;
      doomed.forEach(w => { w.visibility = Excel.SheetVisibility.hidden; });
      await ctx.sync();
      doomed.forEach(w => w.delete());
      await ctx.sync();
    });
    $("repOut").innerHTML = "<p>All tracked data deleted. Tracking starts fresh from now.</p>";
    render();
  }

  // ---------- page wiring ----------
  Office.onReady(info => {
    if (info.host !== Office.HostType.Excel) { document.body.textContent = "This add-in only works in Excel."; return; }
    if (!Office.context.requirements.isSetSupported("ExcelApi", "1.9")) {
      document.body.textContent = "This version of Excel is too old for the time tracker."; return;
    }
    $("startBtn").onclick = () => {
      const n = $("nameIn").value.trim();
      if (!n) { $("nameIn").focus(); return; }
      if (tracker) {            // already running: just switch the name
        enqueue(async () => {
          tracker.hidden(Date.now());
          await save(true);
          user = n; tracker.user = n; store.set("ptt_user", user);
          $("who").textContent = user; $("setup").hidden = true; $("main").hidden = false; render();
        });
        return;
      }
      user = n;
      store.set("ptt_user", user);
      start().catch(e => { lastError = e.message; render(); });
    };
    $("pauseBtn").onclick = () => enqueue(async () => {
      if (!tracker) return;
      if (tracker.paused) { tracker.resume(); store.set("ptt_paused", false); }
      else { tracker.pause(Date.now()); store.set("ptt_paused", true); collect(); await save(true); }
      render();
    });
    $("saveBtn").onclick = e => {
      if (e) e.preventDefault();
      $("saveMsg").textContent = "Saving…";
      enqueue(async () => {
        if (tracker) tracker.checkpoint(Date.now());
        collect();
        const n = buffer.log.length + buffer.items.length;
        await save(true);
        $("saveMsg").textContent = n ? "Saved at " + new Date().toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" })
                                     : "Nothing new to save yet";
        render();
      });
    };
    $("repBtn").onclick = () => enqueue(showReport);
    $("sheetBtn").onclick = () => enqueue(writeReportSheet);
    $("clearBtn").onclick = () => enqueue(clearData);
    $("labelsLink").onclick = e => { e.preventDefault(); showLabels(); };
    $("saveLabels").onclick = saveLabels;
    $("tabTrack").onclick = () => { $("viewTrack").hidden = false; $("viewReport").hidden = true; $("tabTrack").className = "tab sel"; $("tabReport").className = "tab"; };
    $("tabReport").onclick = () => { $("viewTrack").hidden = true; $("viewReport").hidden = false; $("tabTrack").className = "tab"; $("tabReport").className = "tab sel"; };
    $("changeName").onclick = () => { $("main").hidden = true; $("setup").hidden = false; $("nameIn").value = user || ""; };
    if (user) start().catch(e => { lastError = e.message; render(); });
    else $("setup").hidden = false;
  });
})();
