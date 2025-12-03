/**
 * MonthSync.js (SHARED DATA FETCHING)
 * * Provides data to both Overview Tables and ComputeEngine.
 * * Updated: All sections start at Row 5 to align with Layout.
 */

const SETTINGS_SHEET = 'Settings';
const OVERVIEW_SHEET = 'Overview';

const OVERVIEW = {
  periodCell: 'B2',
  sections: [
    // EXPENSES: Categories B5, Values E5
    { catCol: 'B', sumCol: 'E', startRow: 5, mode: 'Expenses', stopOnEmpty: false },
    
    // INCOME: Categories H5, Values K5
    { catCol: 'H', sumCol: 'K', startRow: 5, mode: 'Income', stopOnEmpty: true },
    
    // SAVINGS: Categories H21, Values K21 (Stays at 21 to sit below Income)
    { catCol: 'H', sumCol: 'K', startRow: 22, mode: 'Savings', stopOnEmpty: true }
  ]
};

// Global Access Point
function MonthSync() {
  return {
    updateSummary: updateSummarySheet,
    fetchData: fetchDataFromSettings_
  };
}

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

  OVERVIEW.sections.forEach(sec => updateSectionFromMap_(sh, sec, dataMap));
  updateSubtotals_(sh);

  if (!silent) ss.toast(`Overview updated (${period})`, 'Done', 1);
}

// SHARED FETCHER: Used by ComputeEngine too
function fetchDataFromSettings_(ss, period) {
  const sh = ss.getSheetByName(SETTINGS_SHEET);
  if (!sh) return null;

  const lastCol = sh.getLastColumn();
  const headers = sh.getRange(7, 31, 1, lastCol - 30).getValues()[0]; 
  const periodIdx = headers.indexOf(period);
  if (periodIdx === -1) return null;

  const targetCol = 31 + periodIdx;
  const lastRow = sh.getLastRow();
  if (lastRow < 8) return {}; 

  const keys = sh.getRange(8, 30, lastRow - 7, 1).getValues(); // AD
  const values = sh.getRange(8, targetCol, lastRow - 7, 1).getValues(); // Target

  const map = {};
  for (let i = 0; i < keys.length; i++) {
    const key = String(keys[i][0]).replace(/[^a-zA-Z0-9]/g, '').toUpperCase(); // Norm
    const val = values[i][0];
    if (key) map[key] = (typeof val === 'number') ? val : 0;
  }
  return map;
}

function updateSectionFromMap_(sh, sec, map) {
  const catCol = a1ToCol_(sec.catCol);
  const valCol = a1ToCol_(sec.sumCol);
  const lastRow = sh.getLastRow();
  const maxRows = lastRow - sec.startRow + 1;
  const catRange = sh.getRange(sec.startRow, catCol, maxRows, 1).getValues();
  const out = [];

  for (let i = 0; i < catRange.length; i++) {
    const key = String(catRange[i][0]).replace(/[^a-zA-Z0-9]/g, '').toUpperCase();
    if (!key) {
      if (sec.stopOnEmpty) break;
      else { out.push(['']); continue; }
    }
    out.push([ map[key] || 0 ]);
  }
  if (out.length > 0) sh.getRange(sec.startRow, valCol, out.length, 1).setValues(out);
}

function updateSubtotals_(sh) {
  // Update subtotals starting at Row 5
  const groups = [{c:'B', v:'E', r:5}, {c:'H', v:'K', r:5}];
  groups.forEach(g => {
    const last = sh.getLastRow();
    const cats = sh.getRange(`${g.c}${g.r}:${g.c}${last}`).getValues();
    const vals = sh.getRange(`${g.v}${g.r}:${g.v}${last}`).getValues();
    const headers = [];
    for(let i=0; i<cats.length; i++) {
      const txt = String(cats[i][0]);
      if(txt && txt === txt.toUpperCase() && /[A-Z]/.test(txt)) headers.push(i);
    }
    headers.forEach((idx, h) => {
      const start = idx + 1;
      const end = (h === headers.length - 1) ? cats.length : headers[h+1];
      let sum = 0;
      for(let r=start; r<end; r++) { if(typeof vals[r][0] === 'number') sum += vals[r][0]; }
      vals[idx][0] = sum;
    });
    sh.getRange(`${g.v}${g.r}:${g.v}${last}`).setValues(vals);
  });
}

function a1ToCol_(a){ let n=0; for(let i=0;i<a.length;i++) n=n*26+(a.charCodeAt(i)-64); return n; }