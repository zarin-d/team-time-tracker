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
  // Time spent outside the tracker (quoting sheet, Connect, PDFs...) is counted for a file
  // if the person comes back to the SAME file within this many minutes. 0 = switch off.
  maxAwayMinutes: 15,
  // A pause of more than this many minutes with no clicks, before carrying on with the same file,
  // is shown as time outside the tracker (still counted for that file)
  outsideAfterMinutes: 2,
  // Case tabs show each case's time rounded to blocks of this many minutes (billing increments)
  billingBlockMinutes: 15,
  // Ignore very short stops on a row (scrolling / clicking past)
  minSegmentSeconds: 5,
  // Save the log at least this often while someone is busy (minutes)
  saveEveryMinutes: 20,

  // ---- Which columns mean which activity (first match wins) ----
  activities: [
    { name: "Tracker updates & comments",   columns: "E:F" },
    { name: "New request, intake & quote",  columns: "A:D,G:AI" },
    { name: "Task & quote approval",        columns: "AJ:AL" },
    { name: "Task approval revisions",      columns: "BE:BM" },
    { name: "Case assignment & scheduling", columns: "AM:AT" },
    { name: "Report review & QA",           columns: "AU:BD" },
    { name: "File close",                   columns: "BN" },
    { name: "Invoicing",                    columns: "BO:FP" }
  ],

  // ---- What counts as "1 item done": a cell in these columns goes from empty to filled ----
  // oncePerBlock: count only once per block of columns on a row (each invoice # is a block of 10 columns)
  items: [
    { name: "New request",          columns: "A" },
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
    { label: "New requests (incl. quotes)", activities: ["New request, intake & quote"], items: ["New request"] },
    { label: "Task & quote approvals",      activities: ["Task & quote approval"], items: ["Approval received"] },
    { label: "Task approval revisions",     activities: ["Task approval revisions"], items: ["Approval revision"] },
    { label: "Case assignments",            activities: ["Case assignment & scheduling"], items: ["Case assigned"] },
    { label: "Reports (preliminary, follow-up and final)", activities: ["Report review & QA"],
      items: ["Report - preliminary", "Report - follow-up", "Report - final"] },
    { label: "Invoices",                    activities: ["Invoicing"], items: ["Invoice"] },
    { label: "Files closed",                activities: ["File close"], items: ["File closed"] }
  ]
};
