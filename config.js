// =====================================================================
//  Team Time Tracker - SETTINGS
//  This is the only file you should need to change.
//  Column letters match the tracking workbook.
// =====================================================================
window.PTT_CONFIG = {
  // First row that holds real records (rows above are headings)
  dataStartRow: 5,

  // Column that identifies the record. Only this cell is ever read.
  keyColumn: "A",            // Service Provider - File ID

  // Sheets whose name starts with these are ignored (the tool's own sheets)
  ignoreSheetPrefixes: ["TT_"],

  // No clicks or edits for this long = the person is treated as idle
  idleMinutes: 5,
  // When someone goes idle, credit this much time after their last click
  idleCreditSeconds: 60,
  // Ignore very short stops on a row (scrolling / clicking past)
  minSegmentSeconds: 5,
  // Save the log at least this often while someone is busy (minutes)
  saveEveryMinutes: 20,

  // ---- Which columns mean which activity (first match wins) ----
  activities: [
    { name: "Tracker updates & comments",   columns: "E:F" },
    { name: "New request entry & intake",   columns: "A:D,G:AC" },
    { name: "Quote preparation",            columns: "AD:AI" },
    { name: "Approval - initial",           columns: "AJ:AL" },
    { name: "Approval - revisions",         columns: "BE:BM" },
    { name: "Case assignment & scheduling", columns: "AM:AT" },
    { name: "Report review & QA",           columns: "AU:BD" },
    { name: "File close",                   columns: "BN" },
    { name: "Invoice submission",           columns: "CC,CM,CW,DG,DQ,EA,EK,EU,FE,FO" },
    { name: "Invoice review & prep",        columns: "BO:FP" }
  ],

  // ---- What counts as "1 item done": a cell in these columns goes from empty to filled ----
  // oncePerBlock: count only once per block of columns on a row (each invoice # is a block of 10 columns)
  items: [
    { name: "New request",          columns: "A" },
    { name: "Quote sent",           columns: "AH" },
    { name: "Approval received",    columns: "AK" },
    { name: "Approval revision",    columns: "BE,BG,BI,BK" },
    { name: "Case assigned",        columns: "AM" },
    { name: "Report - preliminary", columns: "AU" },
    { name: "Report - follow-up",   columns: "AV" },
    { name: "Report - final",       columns: "BC" },
    { name: "File closed",          columns: "BN" },
    { name: "Invoice",              columns: "CA:CC,CK:CM,CU:CW,DE:DG,DO:DQ,DY:EA,EI:EK,ES:EU,FC:FE,FM:FO",
      oncePerBlock: { start: "BU", width: 10 } }
  ],

  // ---- "Work done" table in the report: items done, minutes spent, average minutes each ----
  summary: [
    { label: "New requests",       activities: ["New request entry & intake"], items: ["New request"] },
    { label: "Quotes",             activities: ["Quote preparation"], items: ["Quote sent"] },
    { label: "Approvals",          activities: ["Approval - initial"], items: ["Approval received"] },
    { label: "Approval revisions", activities: ["Approval - revisions"], items: ["Approval revision"] },
    { label: "Case assignments",   activities: ["Case assignment & scheduling"], items: ["Case assigned"] },
    { label: "Reports (preliminary, follow-up and final)", activities: ["Report review & QA"],
      items: ["Report - preliminary", "Report - follow-up", "Report - final"] },
    { label: "Invoices",           activities: ["Invoice review & prep", "Invoice submission"], items: ["Invoice"] },
    { label: "Files closed",       activities: ["File close"], items: ["File closed"] }
  ]
};
