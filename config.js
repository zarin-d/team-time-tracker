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
    { name: "Report - preliminary",         columns: "AU" },
    { name: "Report - follow-up",           columns: "AV" },
    { name: "Report - final & QA",          columns: "AW:BD" },
    { name: "File close",                   columns: "BN" },
    { name: "Invoice submission",           columns: "CC,CM,CW,DG,DQ,EA,EK,EU,FE,FO" },
    { name: "Invoice review & prep",        columns: "BO:FP" }
  ],

  // ---- What counts as "1 item done": a cell in these columns goes from empty to filled ----
  items: [
    { name: "New request",            columns: "A" },
    { name: "Quote sent",             columns: "AH" },
    { name: "Approval received",      columns: "AK" },
    { name: "Approval revision",      columns: "BE,BG,BI,BK" },
    { name: "Case assigned",          columns: "AM" },
    { name: "Report - preliminary",   columns: "AU" },
    { name: "Report - follow-up",     columns: "AV" },
    { name: "Report sent for QA",     columns: "BB" },
    { name: "Report - final",         columns: "BC" },
    { name: "File closed",            columns: "BN" },
    { name: "Invoice sent to client", columns: "CC,CM,CW,DG,DQ,EA,EK,EU,FE,FO" }
  ],

  // ---- Averages shown in the report: time in these activities / number of items ----
  averages: [
    { label: "Minutes per new request",        activities: ["New request entry & intake"], item: "New request" },
    { label: "Minutes per quote",              activities: ["Quote preparation"], item: "Quote sent" },
    { label: "Minutes per approval",           activities: ["Approval - initial"], item: "Approval received" },
    { label: "Minutes per approval revision",  activities: ["Approval - revisions"], item: "Approval revision" },
    { label: "Minutes per case assigned",      activities: ["Case assignment & scheduling"], item: "Case assigned" },
    { label: "Minutes per preliminary report", activities: ["Report - preliminary"], item: "Report - preliminary" },
    { label: "Minutes per follow-up report",   activities: ["Report - follow-up"], item: "Report - follow-up" },
    { label: "Minutes per final report",       activities: ["Report - final & QA"], item: "Report - final" },
    { label: "Minutes per invoice",            activities: ["Invoice review & prep", "Invoice submission"], item: "Invoice sent to client" }
  ]
};
