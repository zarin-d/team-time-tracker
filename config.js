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
    { name: "Tracker updates & comments", columns: "E:F" },
    { name: "New request entry & intake",         columns: "A:D,G:AC" },
    { name: "Quote preparation",          columns: "AD:AI" },
    { name: "Approval processing",              columns: "AJ:AL,BE:BM" },
    { name: "Case assignment & scheduling", columns: "AM:AT" },
    { name: "Report review & QA",            columns: "AU:BD" },
    { name: "File close",                 columns: "BN" },
    { name: "Invoice submission",         columns: "CC,CM,CW,DG,DQ,EA,EK,EU,FE,FO" },
    { name: "Invoice review & prep",      columns: "BO:FP" }
  ],

  // ---- What counts as "1 item done": a cell in these columns goes from empty to filled ----
  items: [
    { name: "New request",               columns: "A" },
    { name: "Quote sent",            columns: "AH" },
    { name: "Approval received",         columns: "AK" },
    { name: "Case assigned",         columns: "AM" },
    { name: "Report sent for QA",       columns: "BB" },
    { name: "Report final",             columns: "BC" },
    { name: "File closed",           columns: "BN" },
    { name: "Invoice sent to client", columns: "CC,CM,CW,DG,DQ,EA,EK,EU,FE,FO" }
  ],

  // ---- Averages shown in the report: time in these activities / number of items ----
  averages: [
    { label: "Minutes per new request",  activities: ["New request entry & intake"], item: "New request" },
    { label: "Minutes per quote",    activities: ["Quote preparation"], item: "Quote sent" },
    { label: "Minutes per approval",       activities: ["Approval processing"], item: "Approval received" },
    { label: "Minutes per case assigned", activities: ["Case assignment & scheduling"], item: "Case assigned" },
    { label: "Minutes per report",      activities: ["Report review & QA"], item: "Report final" },
    { label: "Minutes per invoice",  activities: ["Invoice review & prep", "Invoice submission"], item: "Invoice sent to client" }
  ]
};
