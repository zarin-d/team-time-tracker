// Team Time Tracker - core logic (no Excel calls here, so it can be tested on its own)
(function (root) {
  "use strict";

  // ---------- column helpers ----------
  function colToNum(s) {
    let n = 0;
    for (const ch of String(s).toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n;
  }
  function parseSpec(spec) {
    return String(spec).split(",").map(p => p.trim()).filter(Boolean).map(p => {
      const [a, b] = p.split(":");
      return [colToNum(a), colToNum(b || a)];
    });
  }
  function buildLookup(list) {
    const parsed = (list || []).map(x => ({ name: x.name, ranges: parseSpec(x.columns) }));
    return col => {
      for (const p of parsed) for (const [a, b] of p.ranges) if (col >= a && col <= b) return p.name;
      return null;
    };
  }
  // "Sheet1!$B$12:D14" -> {col: 2, row: 12, single: false}
  function parseAddress(addr) {
    let a = String(addr || "");
    const bang = a.lastIndexOf("!");
    if (bang >= 0) a = a.slice(bang + 1);
    const first = a.split(",")[0];
    const single = first.indexOf(":") < 0 && a.indexOf(",") < 0;
    const cell = first.split(":")[0].replace(/\$/g, "");
    const m = /^([A-Za-z]+)?(\d+)?$/.exec(cell);
    if (!m) return { col: 0, row: 0, single: false };
    return { col: m[1] ? colToNum(m[1]) : 0, row: m[2] ? parseInt(m[2], 10) : 0, single };
  }
  function isBlank(v) { return v === null || v === undefined || String(v).trim() === ""; }
  // How many entries a cell holds: a number or single value = 1; text with several dates = number of dates
  function entryCount(v) {
    if (isBlank(v)) return 0;
    if (typeof v === "number") return 1;
    const dates = String(v).match(/\d{4}[-\/.]\d{1,2}[-\/.]\d{1,2}|\d{1,2}[-\/.]\d{1,2}[-\/.]\d{2,4}/g);
    return dates ? dates.length : 1;
  }

  // ---------- dates as Excel serial numbers (local time) ----------
  function toSerial(ms) {
    const offset = new Date(ms).getTimezoneOffset() * 60000;
    return (ms - offset) / 86400000 + 25569;
  }
  function serialToLabel(serial) {
    const d = new Date(Math.round((serial - 25569) * 86400000));
    return d.toISOString().slice(0, 10);
  }

  // ---------- the tracker ----------
  // io = { sheetName(id) -> Promise<string>, readKey(id,row) -> Promise<string> }
  class Tracker {
    constructor(cfg, io, user) {
      this.cfg = cfg;
      this.io = io;
      this.user = user;
      this.activityOf = buildLookup(cfg.activities);
      this.itemOf = buildLookup(cfg.items);
      this.itemCfg = {};
      (cfg.items || []).forEach(x => { this.itemCfg[x.name] = x; });
      this.idleMs = cfg.idleMinutes * 60000;
      this.seg = null;
      this.lastEventAt = 0;
      this.out = { log: [], items: [] };
    }

    ignored(sheet) {
      return (this.cfg.ignoreSheetPrefixes || []).some(p => String(sheet).startsWith(p));
    }

    async context(worksheetId, sheet, row) {
      if (this.ignored(sheet)) return { key: "other|" + sheet, sheet, fileId: "", row: 0 };
      if (row < this.cfg.dataStartRow) return { key: sheet + "|nav", sheet, fileId: "", row: 0 };
      const fileId = row ? String(await this.io.readKey(worksheetId, row) || "").trim() : "";
      return { key: sheet + "|" + (fileId || "row" + row), sheet, fileId, row };
    }

    groupFor(sheet, col, row) {
      if (this.ignored(sheet)) return "Other";
      if (row < this.cfg.dataStartRow) return "Other";
      return this.activityOf(col) || "Other";
    }

    // Stopped working in the tracker (idle, or switched to another tab/program).
    // Remember which file we were on: if the person comes back to the SAME file soon,
    // the time away is counted as work on that file (e.g. quoting sheet, Connect, PDF).
    checkIdle(now) {
      if (this.seg && now - this.lastEventAt > this.idleMs) {
        const end = this.lastEventAt + this.cfg.idleCreditSeconds * 1000;
        const key = this.seg.key;
        this.close(end);
        this.away = { key, since: end };
      }
    }

    open(ctx, now) {
      this.seg = { key: ctx.key, sheet: ctx.sheet, fileId: ctx.fileId, row: ctx.row,
                   start: now, lastAt: now, curGroup: null, firstGroup: null, secs: {}, edits: {},
                   awayStart: 0, awayMs: 0 };
    }

    credit(now) {
      const s = this.seg;
      if (!s) return;
      if (s.curGroup && now > s.lastAt) s.secs[s.curGroup] = (s.secs[s.curGroup] || 0) + (now - s.lastAt);
      s.lastAt = Math.max(s.lastAt, now);
    }

    close(end) {
      const s = this.seg;
      if (!s) return;
      this.credit(end);
      const dur = Math.max(0, s.lastAt - s.start);
      this.seg = null;
      const pick = obj => Object.keys(obj).sort((a, b) => obj[b] - obj[a])[0];
      if (s.awayMs > 0) {
        // time spent outside the tracker before coming back to this file
        const g = pick(s.edits) || s.firstGroup || "Other";
        this.out.log.push([
          Math.floor(toSerial(s.awayStart)), this.user, toSerial(s.awayStart), toSerial(s.start),
          Math.round(s.awayMs / 600) / 100, s.sheet, s.fileId, s.row || "",
          g, "Outside tracker", 0
        ]);
      }
      if (dur < this.cfg.minSegmentSeconds * 1000) return;
      // One row per activity worked on during this visit to the file,
      // with the time actually spent in that activity's columns.
      const groups = new Set([...Object.keys(s.secs), ...Object.keys(s.edits)]);
      for (const g of groups) {
        const ms = s.secs[g] || 0, ed = s.edits[g] || 0;
        if (ms < 1000 && !ed) continue;
        this.out.log.push([
          Math.floor(toSerial(s.start)), this.user, toSerial(s.start), toSerial(s.lastAt),
          Math.round(ms / 600) / 100, s.sheet, s.fileId, s.row || "",
          g, ed ? "Editing" : "Viewing", ed
        ]);
      }
    }

    async moveTo(worksheetId, address, now) {
      const { col, row, single } = parseAddress(address);
      const sheet = await this.io.sheetName(worksheetId);
      const away = this.away;
      this.away = null;
      if (this.ignored(sheet)) {          // the tool's own sheets (e.g. TT_Report) are not work time
        if (this.seg) this.close(now);
        this.lastEventAt = now;
        return null;
      }
      const ctx = await this.context(worksheetId, sheet, row);
      if (!this.seg || this.seg.key !== ctx.key) {
        if (this.seg) this.close(now);
        this.open(ctx, now);
        const maxAway = (this.cfg.maxAwayMinutes || 0) * 60000;
        if (away && ctx.fileId && away.key === ctx.key && now > away.since && now - away.since <= maxAway) {
          this.seg.awayStart = away.since;
          this.seg.awayMs = now - away.since;
        }
      } else {
        this.credit(now);
      }
      this.seg.curGroup = this.groupFor(sheet, col, row);
      if (!this.seg.firstGroup) this.seg.firstGroup = this.seg.curGroup;
      this.lastEventAt = now;
      return { col, row, single, sheet, ctx };
    }

    async selection(ev, now) {
      this.checkIdle(now);
      await this.moveTo(ev.worksheetId, ev.address, now);
    }

    async change(ev, now) {
      if (ev.source && ev.source !== "Local") return;   // a co-author's edit, not ours
      this.checkIdle(now);
      const r = await this.moveTo(ev.worksheetId, ev.address, now);
      if (!r || r.row < this.cfg.dataStartRow) return;
      const g = this.seg.curGroup;
      this.seg.edits[g] = (this.seg.edits[g] || 0) + 1;
      const item = this.itemOf(r.col);
      const d = ev.details;
      if (item && r.single && d) {
        // counts each new entry, e.g. a second follow-up date added to the same cell
        const added = entryCount(d.valueAfter) - entryCount(d.valueBefore);
        // items counted once per block (e.g. invoice #1, #2 ...) remember which block they belong to
        const blk = this.itemCfg[item].oncePerBlock;
        const detail = blk ? r.sheet + "!" + r.row + "#" + Math.floor((r.col - colToNum(blk.start)) / blk.width) : "";
        for (let k = 0; k < added; k++) {
          this.out.items.push([Math.floor(toSerial(now)), toSerial(now), this.user, r.sheet, r.ctx.fileId, item, detail]);
        }
      }
    }

    hidden(now, rememberFile) {
      this.checkIdle(now);
      if (this.seg) {
        const key = this.seg.key;
        this.close(now);
        if (rememberFile !== false) this.away = { key, since: now };
      }
      if (rememberFile === false) this.away = null;
    }

    take() {
      const o = this.out;
      this.out = { log: [], items: [] };
      return o;
    }
  }

  // ---------- report ----------
  // logRows: [Date, Employee, Start, End, Minutes, Sheet, FileID, Row, Activity, Mode, Edits]
  // itemRows: [Date, Time, Employee, Sheet, FileID, Item, Detail]
  function buildReport(logRows, itemRows, fromSerial, toSerial_, cfg) {
    const inRange = d => d >= fromSerial && d <= toSerial_;
    const add = (o, k, v) => { o[k] = (o[k] || 0) + v; };
    const R = { totalMins: 0, outsideMins: 0, byEmployee: {}, byActivity: {}, bySheet: {}, byEmpAct: {}, byFile: {},
                items: {}, daily: {}, summary: [] };
    for (const r of logRows) {
      const d = Math.floor(Number(r[0]));
      if (!isFinite(d) || !inRange(d)) continue;
      const emp = String(r[1]), mins = Number(r[4]) || 0, file = String(r[6] || "");
      let act = String(r[8]);
      if (act === "Navigating / headings" || act === "Other tracker work") act = "Other";
      R.totalMins += mins;
      if (String(r[9]) === "Outside tracker") R.outsideMins += mins;
      add(R.byEmployee, emp, mins);
      add(R.byActivity, act, mins);
      add(R.bySheet, String(r[5]), mins);
      R.byEmpAct[emp] = R.byEmpAct[emp] || {};
      add(R.byEmpAct[emp], act, mins);
      if (file) {
        R.byFile[file] = R.byFile[file] || { mins: 0, acts: {} };
        R.byFile[file].mins += mins;
        add(R.byFile[file].acts, act, mins);
      }
      add(R.daily, d + "|" + emp + "|" + act, mins);
    }
    const seen = new Set();
    for (const r of itemRows) {
      const d = Math.floor(Number(r[0]));
      if (!isFinite(d) || !inRange(d)) continue;
      const item = String(r[5]), detail = String(r[6] || "");
      if (detail) {                         // e.g. invoice #2 on a row is counted only once
        const k = item + "|" + detail;
        if (seen.has(k)) continue;
        seen.add(k);
      }
      add(R.items, item, 1);
    }
    for (const a of (cfg.summary || [])) {
      const mins = a.activities.reduce((n, x) => n + (R.byActivity[x] || 0), 0);
      const count = [].concat(a.items || []).reduce((n, x) => n + (R.items[x] || 0), 0);
      R.summary.push({ label: a.label, mins, count, avg: count ? mins / count : null });
    }
    return R;
  }

  const api = { colToNum, parseSpec, buildLookup, parseAddress, isBlank, entryCount, toSerial, serialToLabel, Tracker, buildReport };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.PTT = api;
})(typeof window !== "undefined" ? window : this);
