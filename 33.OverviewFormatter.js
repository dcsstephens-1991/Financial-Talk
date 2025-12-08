function a1ToCol_(a) {
  let n = 0;
  for (let i = 0; i < a.length; i++) {
    n = n * 26 + (a.charCodeAt(i) - 64);
  }
  return n;
}

function formatOverviewHeaders() {
  const sh = SpreadsheetApp.getActive().getSheetByName("Overview");
  if (!sh) return;

  // Requested colors
  const expenseHeaderColor = "#7b2cbf"; // B:E and H:K
  const incomeHeaderColor  = "#377d61"; // M:P INCOME
  const savingsHeaderColor = "#00008b"; // M:P SAVINGS

  // Left block (RESIDENCE, TRANSPORTATION, DAILY LIVING)
  applyHeaderFormatBlock(sh, "B", "E", function () {
    return expenseHeaderColor;
  });

  // Middle block (BANKING, HEALTH, VACATION, DEBT)
  applyHeaderFormatBlock(sh, "H", "K", function () {
    return expenseHeaderColor;
  });

  // Right block (INCOME, SAVINGS)
  applyHeaderFormatBlock(sh, "M", "P", function (name) {
    if (name === "INCOME")  return incomeHeaderColor;
    if (name === "SAVINGS") return savingsHeaderColor;
    return expenseHeaderColor;  // fallback
  });
}

/**
 * Detects header rows (ALL CAPS in category column) and:
 * - Colors the entire row from catColLetter → valColLetter
 * - White bold text
 * - Thin bottom border
 */
function applyHeaderFormatBlock(sh, catColLetter, valColLetter, getColorForHeader) {
  const catCol = a1ToCol_(catColLetter);
  const valCol = a1ToCol_(valColLetter);
  const width  = valCol - catCol + 1;

  const last = sh.getLastRow();
  if (last < 5) return;

  const values = sh.getRange(5, catCol, last - 4, 1).getValues();

  for (let i = 0; i < values.length; i++) {
    const row  = 5 + i;
    const text = String(values[i][0]).trim();
    if (!text) continue;

    const isHeader =
      text === text.toUpperCase() &&
      /[A-Z]/.test(text);

    if (!isHeader) continue;

    const color = getColorForHeader(text);

    const rowRange = sh.getRange(row, catCol, 1, width);
    rowRange
      .setBackground(color)
      .setFontColor("white")
      .setFontWeight("bold")
      .setBorder(
        false, false, true, false, false, false,
        "black",
        SpreadsheetApp.BorderStyle.SOLID_THIN
      );
  }
}

function updateViewsOnly() {
  const sh = SpreadsheetApp.getActive().getSheetByName("Overview");
  if (!sh) return;

  MonthSync().updateSummary(sh, true); // write values
  formatOverviewHeaders();             // format headers
  shadeEmptyCategoryRows();            // format empty rows
  shadeBottomRegion();                 // bottom shading
}

function shadeEmptyCategoryRows() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName("Overview");
  if (!sh) return;

  const last = sh.getLastRow();
  const purple = "#3C096C";

  const isHeader = t =>
    t &&
    t === t.toUpperCase() &&
    /[A-Z]/.test(t) &&
    t.length > 2;

  // Helper to process one block
  function shadeBlock(catColLetter, valColLetter) {
    const catCol = a1ToCol_(catColLetter);
    const valCol = a1ToCol_(valColLetter);
    const width  = valCol - catCol + 1;

    const vals = sh.getRange(5, catCol, last - 4, 1).getValues();

    for (let i = 0; i < vals.length; i++) {
      const txt = vals[i][0];
      const row = 5 + i;
      const r   = sh.getRange(row, catCol, 1, width);

      if (!txt) {
        r.setBackground(purple);
      } else if (isHeader(String(txt))) {
        // keep header formatting
      } else {
        r.setBackground(null);
      }
    }
  }

  // LEFT B:E, MIDDLE H:K, RIGHT M:P
  shadeBlock("B", "E");
  shadeBlock("H", "K");
  shadeBlock("M", "P");
}

function updateSectionFromMap_(sh, sec, map) {
  const catCol = a1ToCol_(sec.catCol);
  const valCol = a1ToCol_(sec.sumCol);
  const lastRow = sh.getLastRow();
  const count = lastRow - sec.startRow + 1;

  const catRange = sh.getRange(sec.startRow, catCol, count, 1).getValues();
  const out = [];

  for (let i = 0; i < catRange.length; i++) {
    const raw = catRange[i][0];
    if (!raw) {
      if (sec.stopOnEmpty) break;
      out.push([""]);
      continue;
    }

    const key = normalizeKey_(raw);
    out.push([map[key] || 0]);
  }

  sh.getRange(sec.startRow, valCol, out.length, 1).setValues(out);
}

function shadeBottomRegion() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName("Overview");
  if (!sh) return;

  const purple = "#3C096C";
  const maxRows = sh.getMaxRows();

  // Find last non-empty row across the three category columns B, H, M
  const catCols = ["B", "H", "M"];
  let lastContentRow = 4; // before first data row (5)

  catCols.forEach(function(letter) {
    const col = a1ToCol_(letter);
    const values = sh.getRange(5, col, maxRows - 4, 1).getValues();

    for (let i = values.length - 1; i >= 0; i--) {
      if (String(values[i][0]).trim() !== "") {
        const row = 5 + i;
        if (row > lastContentRow) lastContentRow = row;
        break;
      }
    }
  });

  const startRow = Math.min(maxRows, lastContentRow + 1);
  if (startRow > maxRows) return;

  // Fill A:P from the first empty row down
  const width = a1ToCol_("P"); // column P index
  const height = maxRows - startRow + 1;
  if (height <= 0) return;

  sh.getRange(startRow, 1, height, width).setBackground(purple);
}

