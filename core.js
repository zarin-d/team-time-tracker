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
      this.away = null;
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

    // ---- Time outside the tracker ----
    // Two cases are treated as work outside the tracker (quoting sheet, Connect, PDFs...):
    //  1. A quiet spell of more than `outsideAfterMinutes` with no clicks, after which the person
    //     carries on with the same file.
    //  2. The person stops working long enough for the tool to pause (idle, or the browser tab
    //     is hidden), then comes back to the SAME file within `maxAwayMinutes`.
    // In both cases the time is credited to that file, under what they do when they come back.
    // Clicking around other rows first does not lose it; editing a different file does.

    checkIdle(now) {
      if (this.seg && now - this.lastEventAt > this.idleMs) {
        this.leave(this.lastEventAt + this.cfg.idleCreditSeconds * 1000);
      }
    }

    // stop timing the current file and remember it, in case the person comes back to it
    leave(end) {
      const s = this.seg;
      if (!s) return;
      this.close(end);
      this.away = s.fileId ? { key: s.key, since: s.lastAt, back: 0 } : null;
    }

    open(ctx, now) {
      this.seg = { key: ctx.key, sheet: ctx.sheet, fileId: ctx.fileId, row: ctx.row,
                   start: now, lastAt: now, curGroup: null, firstGroup: null, secs: {}, edits: {},
                   outside: {}, pending: 0, awayStart: 0 };
    }

    credit(now) {
      const s = this.seg;
      if (!s) return;
      const gap = now - s.lastAt;
      if (gap > 0) {
        if (gap > (this.cfg.outsideAfterMinutes || 2) * 60000) s.pending += gap;   // quiet spell: likely outside
        else if (s.curGroup) s.secs[s.curGroup] = (s.secs[s.curGroup] || 0) + gap;
      }
      s.lastAt = Math.max(s.lastAt, now);
    }

    // give any pending outside time to the activity the person is doing now
    settle(group) {
      const s = this.seg;
      if (s && s.pending) { s.outside[group] = (s.outside[group] || 0) + s.pending; s.pending = 0; }
    }

    close(end) {
      const s = this.seg;
      if (!s) return;
      this.credit(end);
      this.seg = null;
      // a quiet spell at the very end, with no return to this file, is not counted
      s.pending = 0;
      const row = (g, ms, mode, ed, from, to) => this.out.log.push([
        Math.floor(toSerial(from)), this.user, toSerial(from), toSerial(to),
        Math.round(ms / 600) / 100, s.sheet, s.fileId, s.row || "", g, mode, ed
      ]);
      for (const g of Object.keys(s.outside)) {
        if (s.outside[g] >= 1000) row(g, s.outside[g], "Outside tracker", 0, s.awayStart || s.start, s.lastAt);
      }
      const inside = Object.values(s.secs).reduce((a, b) => a + b, 0);
      if (inside < this.cfg.minSegmentSeconds * 1000 && !Object.keys(s.edits).length) return;   // just clicking past
      const groups = new Set([...Object.keys(s.secs), ...Object.keys(s.edits)]);
      for (const g of groups) {
        const ms = s.secs[g] || 0, ed = s.edits[g] || 0;
        if (ms < 1000 && !ed) continue;
        row(g, ms, ed ? "Editing" : "Viewing", ed, s.start, s.lastAt);
      }
    }

    async moveTo(worksheetId, address, now) {
      const { col, row, single } = parseAddress(address);
      const sheet = await this.io.sheetName(worksheetId);
      const limit = (this.cfg.maxAwayMinutes || 0) * 60000;
      if (this.away) {
        if (!this.away.back) this.away.back = now;                       // first sign of being back
        if (this.away.back - this.away.since > limit) this.away = null;   // away too long
      }
      if (this.ignored(sheet)) {          // the tool's own sheets (e.g. TT_Report) are not work time
        if (this.seg) this.close(now);
        this.lastEventAt = now;
        return null;
      }
      const ctx = await this.context(worksheetId, sheet, row);
      if (!this.seg || this.seg.key !== ctx.key) {
        if (this.seg) this.close(now);
        this.open(ctx, now);
        const a = this.away;
        if (a && ctx.fileId && a.key === ctx.key && a.back > a.since) {
          this.seg.pending = a.back - a.since;
          this.seg.awayStart = a.since;
          this.away = null;
        }
      } else {
        this.credit(now);
      }
      this.seg.curGroup = this.groupFor(sheet, col, row);
      if (!this.seg.firstGroup) this.seg.firstGroup = this.seg.curGroup;
      this.lastEventAt = now;
      return { col, row, single, sheet, ctx };
    }

    // ---- Pause (meetings, breaks) ----
    pause(now) {
      if (this.seg) this.close(now);
      this.away = null;
      this.paused = true;
    }
    resume() { this.paused = false; this.autoResumed = false; }

    async selection(ev, now) {
      if (this.paused) return;            // looking around while paused is not counted
      this.checkIdle(now);
      const r = await this.moveTo(ev.worksheetId, ev.address, now);
      if (r && this.seg) this.settle(this.seg.curGroup);
    }

    async change(ev, now) {
      if (ev.source && ev.source !== "Local") return;   // a co-author's edit, not ours
      // the tool saving its own records (TT_ sheets) is not the person working
      if (this.ignored(await this.io.sheetName(ev.worksheetId))) return;
      if (this.paused) { this.paused = false; this.autoResumed = true; }   // editing means they're back
      this.checkIdle(now);
      const r = await this.moveTo(ev.worksheetId, ev.address, now);
      if (!r || r.row < this.cfg.dataStartRow) return;
      if (this.away && this.away.key !== r.ctx.key) this.away = null;   // moved on to other work
      const g = this.seg.curGroup;
      this.settle(g);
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

    // Save what has been timed so far on the current file, and carry on timing it
    // (used by "Save now" and the report, so they never interrupt tracking)
    checkpoint(now) {
      this.checkIdle(now);
      const s = this.seg;
      if (!s) return;
      this.credit(now);
      const keep = { pending: s.pending, awayStart: s.awayStart, cur: s.curGroup, first: s.firstGroup };
      s.pending = 0;
      this.close(now);
      this.open({ key: s.key, sheet: s.sheet, fileId: s.fileId, row: s.row }, now);
      Object.assign(this.seg, { pending: keep.pending, awayStart: keep.awayStart, curGroup: keep.cur, firstGroup: keep.first });
    }

    hidden(now, rememberFile) {
      this.checkIdle(now);
      if (rememberFile === false) {
        if (this.seg) this.close(now);
        this.away = null;
      } else if (this.seg) {
        this.leave(now);
      }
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

  // ---------- time per case, grouped by the sheet the case sits on (all dates) ----------
  function buildCases(logRows) {
    const C = {};
    for (const r of logRows) {
      const d = Math.floor(Number(r[0]));
      const sheet = String(r[5] || ""), file = String(r[6] || "").trim();
      if (!isFinite(d) || !sheet || !file) continue;
      let act = String(r[8]);
      if (act === "Navigating / headings" || act === "Other tracker work") act = "Other";
      const mins = Number(r[4]) || 0;
      const c = ((C[sheet] = C[sheet] || {})[file] = C[sheet][file] ||
        { mins: 0, outside: 0, acts: {}, people: new Set(), first: d, last: d });
      c.mins += mins;
      if (String(r[9]) === "Outside tracker") c.outside += mins;
      c.acts[act] = (c.acts[act] || 0) + mins;
      c.people.add(String(r[1]));
      c.first = Math.min(c.first, d);
      c.last = Math.max(c.last, d);
    }
    return C;
  }

  // ---------- staff adjustments typed in the daily timesheet ----------
  // R = buildReport(...) for the period; adjs = [{d, p, a, adj, note}] already filtered to the period.
  // An adjusted figure replaces the tool's minutes for that day / person / activity.
  function applyAdjustments(R, adjs, cfg) {
    const isNum = v => v !== "" && v !== null && v !== undefined && !isNaN(Number(v));
    const rows = {};
    for (const [k, m] of Object.entries(R.daily)) {
      const [d, p, a] = k.split("|");
      rows[k] = { d: Number(d), p, a, tool: m, adj: "", note: "" };
    }
    for (const x of adjs) {
      const k = x.d + "|" + x.p + "|" + x.a;
      rows[k] = rows[k] || { d: x.d, p: x.p, a: x.a, tool: 0, adj: "", note: "" };
      rows[k].adj = isNum(x.adj) ? Number(x.adj) : "";
      rows[k].note = x.note ? String(x.note) : "";
    }
    const out = { rows: [], tool: 0, final: 0, delta: 0, nAdjusted: 0, byAct: {}, byEmpAct: {}, byEmp: {}, summary: [] };
    Object.keys(rows).sort().forEach(k => {
      const r = rows[k];
      r.final = r.adj === "" ? r.tool : r.adj;
      const delta = r.final - r.tool;
      if (r.adj !== "") out.nAdjusted++;
      out.rows.push(r);
      out.tool += r.tool; out.final += r.final; out.delta += delta;
      const b = out.byAct[r.a] = out.byAct[r.a] || { tool: 0, final: 0, delta: 0, notes: [] };
      b.tool += r.tool; b.final += r.final; b.delta += delta;
      if (r.note) b.notes.push(r.note);
      (out.byEmpAct[r.p] = out.byEmpAct[r.p] || {})[r.a] = (out.byEmpAct[r.p][r.a] || 0) + r.final;
      out.byEmp[r.p] = (out.byEmp[r.p] || 0) + r.final;
    });
    for (const x of (cfg.summary || [])) {
      const acts = x.activities.map(a => out.byAct[a] || { tool: 0, final: 0, delta: 0, notes: [] });
      const tool = acts.reduce((t, a) => t + a.tool, 0), final = acts.reduce((t, a) => t + a.final, 0);
      const count = [].concat(x.items || []).reduce((n, i) => n + (R.items[i] || 0), 0);
      out.summary.push({ label: x.label, count, tool, delta: final - tool, final, avg: count ? final / count : null,
                         notes: [].concat(...acts.map(a => a.notes)) });
    }
    return out;
  }

  const api = { buildCases, applyAdjustments, colToNum, parseSpec, buildLookup, parseAddress, isBlank, entryCount, toSerial, serialToLabel, Tracker, buildReport };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.PTT = api;
})(typeof window !== "undefined" ? window : this);
