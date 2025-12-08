/**
 * OverviewLayout.gs
 * Builds the three Overview blocks from Settings tables.
 *
 * LEFT block   (B:E):  RESIDENCE, TRANSPORTATION, DAILY LIVING
 * MIDDLE block (H:K):  BANKING, HEALTH, VACATION, DEBT
 * RIGHT block  (M:P):  INCOME, SAVINGS
 */

function rebuildOverviewCategories() {
  const ss  = SpreadsheetApp.getActive();
  const shO = ss.getSheetByName("Overview");
  const shS = ss.getSheetByName("Settings");
  if (!shO || !shS) return;

  const lastRow = shS.getLastRow();
  if (lastRow < 8) return;

  // Helper to read a single Settings table column
  function readTable(colLetter) {
    const col = Utils.a1ToCol(colLetter);          // from 00.Utils.js
    const values = shS.getRange(8, col, lastRow - 7, 1).getValues();
    return values
      .map(r => String(r[0]).trim())
      .filter(v => v !== "");
  }

  // Block definitions, matching your layout
  const LEFT = [
    { title: "RESIDENCE",     col: "F" },
    { title: "TRANSPORTATION", col: "H" },
    { title: "DAILY LIVING",   col: "J" }
  ];

  const MIDDLE = [
    { title: "BANKING",  col: "L" },
    { title: "HEALTH",   col: "N" },
    { title: "VACATION", col: "P" },
    { title: "DEBT",     col: "R" }
  ];

  const RIGHT = [
    { title: "INCOME",  col: "D" },
    { title: "SAVINGS", col: "T" }
  ];

  // Clear existing Overview content (but not headers, year, etc)
  shO.getRange("B5:E200").clearContent().clearFormat();
  shO.getRange("H5:K200").clearContent().clearFormat();
  shO.getRange("M5:P200").clearContent().clearFormat();

  // Generic block writer: writes HEADER, then categories, then a blank row
  function writeBlock(startColLetter, startRow, sections) {
    const col = Utils.a1ToCol(startColLetter);
    let row = startRow;

    sections.forEach(sec => {
      // Header row (ALL CAPS)
      shO.getRange(row, col).setValue(sec.title);
      row++;

      // Categories from Settings
      const cats = readTable(sec.col);
      if (cats.length) {
        const out = cats.map(name => [name]);
        shO.getRange(row, col, out.length, 1).setValues(out);
        row += out.length;
      }

      // Blank separator row
      row++;
    });
  }

  // Build blocks
  writeBlock("B", 5, LEFT);
  writeBlock("H", 5, MIDDLE);
  writeBlock("M", 5, RIGHT);
}
