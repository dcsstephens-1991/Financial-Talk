/**
 * MonthSync.js
 * 3-BLOCK OVERVIEW ENGINE
 * Left  = B:E (Expenses)
 * Middle = H:K (Banking, Health, Vacation, Debt)
 * Right  = M:P (Income, Savings)
 *
 * Full name-based mapping (safe, stable, index-independent)
 */
function a1ToCol_(a) {
  let n = 0;
  for (let i = 0; i < a.length; i++) {
    n = n * 26 + (a.charCodeAt(i) - 64);
  }
  return n;
}

const SETTINGS_SHEET = 'Settings';
const OVERVIEW_SHEET = 'Overview';

const OVERVIEW = {
  periodCell: 'B2',

  // All 3 blocks updated by value-mapping engine
  blocks: [
    { catCol: "B", valCol: "E", startRow: 5 },  // LEFT EXPENSE BLOCK
    { catCol: "H", valCol: "K", startRow: 5 },  // MIDDLE BLOCK
    { catCol: "M", valCol: "P", startRow: 5 }   // RIGHT BLOCK (Income, Savings)
  ]
};


// ENTRY POINT
function MonthSync() {
  return {
    updateSummary: updateSummarySheet,
    fetchData: fetchDataFromSettings_
  };
}



/* ============================================================================
   MAIN SUMMARY UPDATE
   Writes values to category rows ONLY, then computes header subtotals.
============================================================================ */
function updateSummarySheet(sh, silent) {
  if (!sh || sh.getName() !== OVERVIEW_SHEET) return;

  const ss = SpreadsheetApp.getActive();
  const period = sh.getRange(OVERVIEW.periodCell).getDisplayValue().trim();

  if (!period) return;

  const dataMap = fetchDataFromSettings_(ss, period);
  if (!dataMap) {
    if (!silent) ss.toast("Period not found in Settings.", "Error");
    return;
  }

  // Fill categories for all 3 blocks
  OVERVIEW.blocks.forEach(b => updateBlockByName_(sh, b, dataMap));

  // Compute subtotals directly into header rows
  updateSubtotals_(sh);

  if (!silent)
    ss.toast(`Overview updated (${period})`, "Done", 1);
}



/* ============================================================================
   FETCH PERIOD DATA FROM SETTINGS – NAME BASED
============================================================================ */
function fetchDataFromSettings_(ss, period) {
  const sh = ss.getSheetByName(SETTINGS_SHEET);
  if (!sh) return null;

  // Find period column in AE:AU etc
  const lastCol = sh.getLastColumn();
  const headers = sh.getRange(7, 31, 1, lastCol - 30).getValues()[0];
  const idx = headers.indexOf(period);
  if (idx === -1) return null;

  const periodCol = 31 + idx;
  const lastRow = sh.getLastRow();

  // Pull master categories + period values
  const names = sh.getRange(8, 30, lastRow - 7, 1).getValues().flat(); // AD
  const vals  = sh.getRange(8, periodCol, lastRow - 7, 1).getValues().flat();

  const map = {};
  for (let i = 0; i < names.length; i++) {
    const key = normalizeKey_(names[i]);
    if (!key) continue;

    map[key] = typeof vals[i] === "number" ? vals[i] : 0;
  }

  return map;
}



/* ============================================================================
   WRITE VALUES INTO CATEGORY ROWS OF ONE BLOCK
============================================================================ */
function updateBlockByName_(sh, block, map) {

  const catCol = a1ToCol_(block.catCol);
  const valCol = a1ToCol_(block.valCol);

  const last = sh.getLastRow();
  const rows = last - block.startRow + 1;

  const names = sh.getRange(block.startRow, catCol, rows, 1).getValues().flat();
  const out = [];

  for (let i = 0; i < names.length; i++) {
    const raw = String(names[i]).trim();

    // Blank = no category here
    if (!raw) {
      out.push([""]);
      continue;
    }

    // Header row? (ALL CAPS)
    const isHeader =
      raw === raw.toUpperCase() &&
      /[A-Z]/.test(raw);

    if (isHeader) {
      // Leave header value empty for now (subtotal engine will fill)
      out.push([""]);
      continue;
    }

    // Normal category row
    const key = normalizeKey_(raw);
    out.push([map[key] || 0]);
  }

  sh.getRange(block.startRow, valCol, out.length, 1).setValues(out);
}



/* ============================================================================
   SUBTOTAL ENGINE (PER YOUR REQUIREMENT)
   Section header = total of all categories below it until next header.
============================================================================ */
function updateSubtotals_(sh) {

  const blocks = [
    { catCol: "B", valCol: "E" },
    { catCol: "H", valCol: "K" },
    { catCol: "M", valCol: "P" }
  ];

  blocks.forEach(b => subtotalBlock_(sh, b.catCol, b.valCol));
}


function subtotalBlock_(sh, catColLetter, valColLetter) {

  const catCol = a1ToCol_(catColLetter);
  const valCol = a1ToCol_(valColLetter);

  const last = sh.getLastRow();
  const catValues = sh.getRange(5, catCol, last - 4, 1).getValues();
  const valValues = sh.getRange(5, valCol, last - 4, 1).getValues();

  let headerRow = null;
  let running = 0;

  for (let i = 0; i < catValues.length; i++) {
    const row = 5 + i;
    const name = String(catValues[i][0]).trim();
    const val  = Number(valValues[i][0]) || 0;

    const isHeader =
      name &&
      name === name.toUpperCase() &&
      /[A-Z]/.test(name);

    if (isHeader) {
      // Save previous subtotal
      if (headerRow !== null) {
        sh.getRange(headerRow, valCol).setValue(running);
      }

      // Start new section
      headerRow = row;
      running   = 0;
      continue;
    }

    if (!name) continue; // blank

    running += val;
  }

  // Write last section subtotal
  if (headerRow !== null) {
    sh.getRange(headerRow, valCol).setValue(running);
  }
}



/* ============================================================================
   HELPERS
============================================================================ */
function normalizeKey_(str) {
  if (!str) return "";
  return String(str).replace(/[^a-zA-Z0-9]/g, "").toUpperCase();
}

function a1ToCol_(a) {
  let n = 0;
  for (let i = 0; i < a.length; i++)
    n = n * 26 + (a.charCodeAt(i) - 64);
  return n;
}
