// Team Time Tracker - Excel connection, saving and report
/* global Office, Excel, PTT, PTT_CONFIG */
(function () {
  "use strict";
  const cfg = window.PTT_CONFIG;
  const $ = id => document.getElementById(id);
  const LOG_HDR = ["Date", "Employee", "Start", "End", "Minutes", "Sheet", "File ID", "Row", "Activity", "Mode", "Edits"];
  const LOG_FMT = ["yyyy-mm-dd", "@", "yyyy-mm-dd hh:mm:ss", "yyyy-mm-dd hh:mm:ss", "0.00", "@", "@", "0", "@", "@", "0"];
  const ITEM_HDR = ["Date", "Time", "Employee", "Sheet", "File ID", "Item"];
  const ITEM_FMT = ["yyyy-mm-dd", "yyyy-mm-dd hh:mm:ss", "@", "@", "@", "@"];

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

  function enqueue(fn) {
    queue = queue.then(fn).catch(err => { lastError = String(err && err.message || err); render(); });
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
    await Excel.run(async ctx => {
      const r = ctx.workbook.worksheets.getItem(id).getRange(cfg.keyColumn + row);
      r.load("values");
      await ctx.sync();
      v = r.values[0][0];
    });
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
    const rng = ws.getRangeByIndexes(start, 0, rows.length, hdr.length);
    rng.numberFormat = rows.map(() => fmt);
    rng.values = rows;
    await ctx.sync();
  }

  async function save(force) {
    collect();
    if (!buffer.log.length && !buffer.items.length) return;
    const busy = tracker && tracker.seg;
    const overdue = Date.now() - (buffer.since || 0) > cfg.saveEveryMinutes * 60000;
    if (!force && busy && !overdue) return;     // don't write while someone is mid-task
    const log = buffer.log.slice(), items = buffer.items.slice();
    await Excel.run(async ctx => {
      await appendRows(ctx, "TT_Log_" + userKey(), LOG_HDR, LOG_FMT, log);
      await appendRows(ctx, "TT_Items_" + userKey(), ITEM_HDR, ITEM_FMT, items);
    });
    buffer.log.splice(0, log.length);
    buffer.items.splice(0, items.length);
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

    await Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets;
      ws.onSelectionChanged.add(ev => { const t = Date.now(); enqueue(async () => { await tracker.selection(ev, t); collect(); render(); }); });
      ws.onChanged.add(ev => { const t = Date.now(); enqueue(async () => { await tracker.change(ev, t); collect(); render(); }); });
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

    // open this pane automatically next time the workbook is opened
    try {
      Office.context.document.settings.set("Office.AutoShowTaskpaneWithDocument", true);
      Office.context.document.settings.saveAsync(() => {});
    } catch (e) { /* not critical */ }

    document.addEventListener("visibilitychange", () => {
      if (document.visibilityState === "hidden") {
        const t = Date.now();
        enqueue(async () => { tracker.hidden(t); await save(true); render(); });
      }
    });
    setInterval(() => {
      const t = Date.now();
      enqueue(async () => { tracker.checkIdle(t); await save(false); render(); });
    }, 15000);
    enqueue(() => save(true));   // anything left from last time
    render();
  }

  // ---------- status display ----------
  function fmtMins(m) {
    m = Math.round(m || 0);
    return m >= 60 ? Math.floor(m / 60) + "h " + (m % 60) + "m" : m + "m";
  }
  function render() {
    if (!tracker) return;
    const s = tracker.seg;
    if (s) {
      const label = s.fileId ? "File " + s.fileId : (s.key.endsWith("|nav") ? "Headings / scrolling" : s.sheet);
      $("now").textContent = label;
      $("nowSub").textContent = (s.curGroup || "") + " · " + fmtMins((Date.now() - s.start) / 60000);
      $("dot").className = "dot on";
    } else {
      $("now").textContent = "Paused";
      $("nowSub").textContent = "Starts again when you click in the tracker";
      $("dot").className = "dot";
    }
    const today = Math.floor(PTT.toSerial(Date.now()));
    const t = store.get("ptt_today", { d: today, m: 0 });
    $("today").textContent = fmtMins(t.d === today ? t.m : 0);
    const ls = store.get("ptt_lastSave", 0);
    $("saved").textContent = ls ? new Date(ls).toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" }) : "not yet";
    $("pending").textContent = buffer.log.length + buffer.items.length;
    $("err").textContent = lastError ? "Problem: " + lastError : "";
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
  const sortDesc = o => Object.entries(o).sort((a, b) => b[1] - a[1]);

  async function showReport() {
    $("repOut").innerHTML = "Working…";
    if (tracker) tracker.hidden(Date.now());   // include the task you are on right now
    await save(true);
    const { logs, items } = await readAll();
    const [from, to] = periodRange($("period").value);
    const R = PTT.buildReport(logs, items, from, to, cfg);
    if (!R.totalMins && !Object.keys(R.items).length) { $("repOut").innerHTML = "<p>No time recorded for this period yet.</p>"; return; }
    let h = "<h3>Total: " + mn(R.totalMins) + " minutes</h3>";
    h += "<h4>By person (minutes)</h4>" + table(["Person", "Minutes"], sortDesc(R.byEmployee).map(([k, v]) => [k, mn(v)]));
    h += "<h4>By activity (minutes)</h4>" + table(["Activity", "Minutes"], sortDesc(R.byActivity).map(([k, v]) => [k, mn(v)]));
    h += "<h4>By sheet (minutes)</h4>" + table(["Sheet", "Minutes"], sortDesc(R.bySheet).map(([k, v]) => [k, mn(v)]));
    h += "<h4>Items done</h4>" + table(["Item", "Count"], sortDesc(R.items));
    h += "<h4>Average time</h4>" + table(["", "Per item", "Per file worked"],
      R.averages.map(a => [a.label, a.avg === null ? "–" : a.avg.toFixed(1) + " min", a.perFile === null ? "–" : a.perFile.toFixed(1) + " min"]));
    $("repOut").innerHTML = h;
  }

  async function writeReportSheet() {
    $("repOut").innerHTML = "Writing report sheet…";
    if (tracker) tracker.hidden(Date.now());   // include the task you are on right now
    await save(true);
    const { logs, items } = await readAll();
    const [from, to] = periodRange($("period").value);
    const R = PTT.buildReport(logs, items, from, to, cfg);
    const periodText = $("period").options[$("period").selectedIndex].text;
    const blocks = [];
    const block = (title, head, rows) => blocks.push({ title, head, rows });

    const acts = Object.keys(R.byActivity).sort();
    block("Minutes by person and activity", ["Person", ...acts, "Total"],
      Object.keys(R.byEmpAct).sort().map(e => [e, ...acts.map(a => mn(R.byEmpAct[e][a])), mn(R.byEmployee[e])]));
    block("Minutes by sheet", ["Sheet", "Minutes"], sortDesc(R.bySheet).map(([k, v]) => [k, mn(v)]));
    block("Items done", ["Item", "Count"], sortDesc(R.items));
    block("Average minutes", ["Measure", "Minutes", "Items", "Avg per item", "Files worked", "Avg per file"],
      R.averages.map(a => [a.label, mn(a.mins), a.count, a.avg === null ? "" : +a.avg.toFixed(1), a.files, a.perFile === null ? "" : +a.perFile.toFixed(1)]));
    block("Daily timesheet (minutes)", ["Date", "Person", "Activity", "Minutes"],
      Object.entries(R.daily).sort().map(([k, m]) => { const [d, e, a] = k.split("|"); return [PTT.serialToLabel(+d), e, a, mn(m)]; }));
    block("Time by File ID (minutes)", ["File ID", "Total minutes", "Main activity"],
      Object.entries(R.byFile).sort((a, b) => b[1].mins - a[1].mins).map(([f, v]) => [f, mn(v.mins), sortDesc(v.acts)[0][0]]));

    await Excel.run(async ctx => {
      const old = ctx.workbook.worksheets.getItemOrNullObject("TT_Report");
      await ctx.sync();
      if (!old.isNullObject) { old.delete(); await ctx.sync(); }
      const ws = ctx.workbook.worksheets.add("TT_Report");
      let r = 0;
      ws.getRangeByIndexes(r, 0, 1, 1).values = [["Time report - " + periodText + " (created " + new Date().toLocaleString() + ")"]];
      ws.getRangeByIndexes(r, 0, 1, 1).format.font.bold = true;
      r += 2;
      for (const b of blocks) {
        ws.getRangeByIndexes(r, 0, 1, 1).values = [[b.title]];
        ws.getRangeByIndexes(r, 0, 1, 1).format.font.bold = true;
        r++;
        const w = b.head.length;
        const hr = ws.getRangeByIndexes(r, 0, 1, w);
        hr.values = [b.head];
        hr.format.font.bold = true;
        hr.format.fill.color = "#E7F1FB";
        r++;
        if (b.rows.length) {
          const fixed = b.rows.map(row => { const x = row.slice(0, w); while (x.length < w) x.push(""); return x; });
          ws.getRangeByIndexes(r, 0, fixed.length, w).values = fixed;
          r += fixed.length;
        }
        r += 2;
      }
      ws.getRange("A:Z").format.autofitColumns();
      ws.activate();
      await ctx.sync();
    });
    $("repOut").innerHTML = "<p>Done — see the <b>TT_Report</b> sheet. You can delete it any time; it's rebuilt each time.</p>";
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
      const doomed = wss.items.filter(w => /^TT_(Log_|Items_|Report$)/.test(w.name));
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
    $("saveBtn").onclick = () => enqueue(async () => { await save(true); render(); });
    $("repBtn").onclick = () => enqueue(showReport);
    $("sheetBtn").onclick = () => enqueue(writeReportSheet);
    $("clearBtn").onclick = () => enqueue(clearData);
    $("tabTrack").onclick = () => { $("viewTrack").hidden = false; $("viewReport").hidden = true; $("tabTrack").className = "tab sel"; $("tabReport").className = "tab"; };
    $("tabReport").onclick = () => { $("viewTrack").hidden = true; $("viewReport").hidden = false; $("tabTrack").className = "tab"; $("tabReport").className = "tab sel"; };
    $("changeName").onclick = () => { $("main").hidden = true; $("setup").hidden = false; $("nameIn").value = user || ""; };
    if (user) start().catch(e => { lastError = e.message; render(); });
    else $("setup").hidden = false;
  });
})();
