/**
 * buildMonthMasterList.js (LAYOUT UPDATE: ROW 5)
 * * Updated: Expenses and Income now start at Row 5.
 */

function buildMonthMasterList() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();

  if (sheet.getName() === 'Settings' || sheet.getName() === 'Transactions') {
    SpreadsheetApp.getUi().alert("STOP\nYou cannot run this on Settings or Transactions.");
    return;
  }

  const ui = SpreadsheetApp.getUi();
  const response = ui.alert('Update Layout?', 'Overwrite columns B and H with latest layout (Row 5)?', ui.ButtonSet.YES_NO);
  if (response !== ui.Button.YES) return;

  updateSheetLayout_(sheet, false);
  
  if (typeof SyncEngine === 'function') SyncEngine().refreshSystem();
}

function updateSheetLayout_(sheet, isSilent) {
  const blocks = CategoryEngine().getBlocks();
  
  // Smart Check: Are we already on Row 5?
  if (isLayoutCurrent_(sheet, blocks)) {
    if (!isSilent) SpreadsheetApp.getActive().toast("Layout is already up to date.", "Skipped", 1);
    return; 
  }

  if (!isSilent) SpreadsheetApp.getActive().toast("Updating layout...", "Working", 1);

  const COLORS = {
    INCOME: '#356854', SAVINGS: '#073763', EXPENSE: '#4c1130',
    WHITE: '#ffffff', BLACK: '#000000'
  };

  // 1. EXPENSES -> Left (Col B, Row 5)
  const exclude = ["INCOME", "SAVINGS"];
  const expenseBlocks = Object.keys(blocks).filter(b => !exclude.includes(b)).map(b => ({
    name: b, values: blocks[b]
  }));
  
  writeStackedBlocks_(sheet, "B", 5, expenseBlocks, COLORS.EXPENSE, COLORS.WHITE);


  // 2. INCOME -> Right (Col H, Row 5)
  if (blocks["INCOME"]) {
    writeSingleBlock_(sheet, "H", 5, "INCOME", blocks["INCOME"], COLORS.INCOME, COLORS.WHITE, 15);
  }

  // 3. SAVINGS -> Right (Col H, Row 21)
  // (Starts at 21 to sit directly below the 15-row Income block)
  if (blocks["SAVINGS"]) {
    writeSingleBlock_(sheet, "H", 21, "SAVINGS", blocks["SAVINGS"], COLORS.SAVINGS, COLORS.WHITE, null);
  }

  if (!isSilent) SpreadsheetApp.getActive().toast("Layout updated.", "Done", 1);
}

function isLayoutCurrent_(sheet, blocks) {
  try {
    // Check if Headers are at Row 5
    const rightHead = sheet.getRange("H5").getValue();
    const leftHead = sheet.getRange("B5").getValue();
    
    if (rightHead === "INCOME" && leftHead !== "INCOME" && leftHead !== "") {
      return true;
    }
    return false; 
  } catch(e) { return false; }
}

function writeSingleBlock_(sheet, colLetter, startRow, headerName, values, bgColor, txtColor, limit) {
  const col = letterToCol(colLetter);
  const maxRows = sheet.getMaxRows();
  const clearHeight = limit ? limit : (maxRows - startRow + 1);

  sheet.getRange(startRow, col, clearHeight, 1).clearContent();

  const output = [[headerName], ...values.map(v => [v])];
  sheet.getRange(startRow, col, output.length, 1).setValues(output);
  sheet.getRange(startRow, col, 1, 1).setFontWeight("bold").setBackground(bgColor).setFontColor(txtColor);
  
  if (output.length > 1) {
    sheet.getRange(startRow + 1, col, output.length - 1, 1).setBackground(null).setFontColor(null);
  }
}

function writeStackedBlocks_(sheet, colLetter, startRow, blockList, bgColor, txtColor) {
  const col = letterToCol(colLetter);
  const maxRows = sheet.getMaxRows();
  sheet.getRange(startRow, col, maxRows - startRow + 1, 1).clearContent();

  let output = [];
  let headerIndexes = [];

  blockList.forEach(b => {
    if (!b.values.length) return;
    headerIndexes.push(output.length);
    output.push([b.name]);
    b.values.forEach(v => output.push([v]));
    output.push([""]);
  });

  if (output.length === 0) return;

  sheet.getRange(startRow, col, output.length, 1).setValues(output);

  headerIndexes.forEach(idx => {
    sheet.getRange(startRow + idx, col, 1, 1).setFontWeight("bold").setBackground(bgColor).setFontColor(txtColor);
  });
}

function letterToCol(letter) {
  let sum = 0;
  for (let i = 0; i < letter.length; i++) sum = sum * 26 + (letter.charCodeAt(i) - 64);
  return sum;
}