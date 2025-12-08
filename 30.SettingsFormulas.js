/**
 * SettingsFormulas.js
 * Generates dynamic SMART formulas in Settings (Cols AE-AU).
 * UPDATED: Uses Helper Column AC to determine sign (Positive Savings).
 */

function isSummaryRow(name) {
  if (!name) return false;
  const n = String(name).trim().toUpperCase();
  return ["INCOME","NEED","WANT","SAVINGS","DEBT"].includes(n);
}

function updateSettingsFormulas() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName("Settings");
  
  // 1. Setup Headers
  const headers = [
    "Annual", 
    "Q1", "Q2", "Q3", "Q4",
    "January", "February", "March", "April", "May", "June", 
    "July", "August", "September", "October", "November", "December"
  ];
  
  sh.getRange(7, 31, 1, headers.length).setValues([headers]);

  // 2. Determine Data Range
  const lastRow = sh.getLastRow();
  const dataEndRow = Math.max(lastRow, 8); 
  const numRows = dataEndRow - 7;

  // 3. Build Formulas (R1C1)
  const formulas = [];
  const yearRef = "Overview!R1C2"; 
  const typeRef = "RC29"; // Col AC (Type)
  const itemRef = "RC30"; // Col AD (Category Name)
  
  for (let i = 0; i < headers.length; i++) {
    let startM, startD, endM, endD;
    
    if (i === 0) { // Annual
      startM=1; startD=1; endM=12; endD=31;
    } else if (i >= 1 && i <= 4) { // Quarters
      const q = i; 
      startM = (q - 1) * 3 + 1; startD = 1;
      endM = startM + 2;        endD = 0; 
    } else { // Months
      const m = i - 4;
      startM = m; startD = 1;
      endM = m;   endD = 31;
    }

    const sDate = `DATE(${yearRef}, ${startM}, 1)`;
    const eDate = (i===0) ? `DATE(${yearRef}, 12, 31)` : `DATE(${yearRef}, ${endM} + 1, 0)`;

    // --- FORMULA BUILDING BLOCKS ---
    // Standard: (Credits - Debits)
    const calcStandard = `
      (SUMIFS(Transactions!C4, Transactions!C6, ${itemRef}, Transactions!C1, ">="&${sDate}, Transactions!C1, "<="&${eDate})
      -SUMIFS(Transactions!C3, Transactions!C6, ${itemRef}, Transactions!C1, ">="&${sDate}, Transactions!C1, "<="&${eDate})
      +SUMIFS(Transactions!C13, Transactions!C15, ${itemRef}, Transactions!C11, ">="&${sDate}, Transactions!C11, "<="&${eDate}))
    `;

    // Flipped: (Debits - Credits) -> For Savings
    const calcFlipped = `
      (SUMIFS(Transactions!C3, Transactions!C6, ${itemRef}, Transactions!C1, ">="&${sDate}, Transactions!C1, "<="&${eDate})
      -SUMIFS(Transactions!C4, Transactions!C6, ${itemRef}, Transactions!C1, ">="&${sDate}, Transactions!C1, "<="&${eDate})
      -SUMIFS(Transactions!C13, Transactions!C15, ${itemRef}, Transactions!C11, ">="&${sDate}, Transactions!C11, "<="&${eDate}))
    `;

    // Type Standard: Summing by Type Column (C7/C16)
    const calcTypeStandard = `
      (SUMIFS(Transactions!C4, Transactions!C7, ${itemRef}, Transactions!C1, ">="&${sDate}, Transactions!C1, "<="&${eDate})
      -SUMIFS(Transactions!C3, Transactions!C7, ${itemRef}, Transactions!C1, ">="&${sDate}, Transactions!C1, "<="&${eDate})
      +SUMIFS(Transactions!C13, Transactions!C16, ${itemRef}, Transactions!C11, ">="&${sDate}, Transactions!C11, "<="&${eDate}))
    `;

    // Type Flipped: Summing by Type Column (C7/C16) - For Savings Summary
    const calcTypeFlipped = `
      (SUMIFS(Transactions!C3, Transactions!C7, ${itemRef}, Transactions!C1, ">="&${sDate}, Transactions!C1, "<="&${eDate})
      -SUMIFS(Transactions!C4, Transactions!C7, ${itemRef}, Transactions!C1, ">="&${sDate}, Transactions!C1, "<="&${eDate})
      -SUMIFS(Transactions!C13, Transactions!C16, ${itemRef}, Transactions!C11, ">="&${sDate}, Transactions!C11, "<="&${eDate}))
    `;

    // --- MASTER LOGIC ---
    // 1. Is it a Summary Row? (Check if Name matches known Types)
    // 2. Is it a Savings Type? (Check Column AC)
    
    const isSummary = `ISNUMBER(MATCH(${itemRef},{"Income","Need","Want","Savings","Debt"},0))`;
    const isSavings = `${typeRef}="Savings"`;

    const f = `
      =IF(${isSummary}, 
          IF(${isSavings}, ${calcTypeFlipped}, ${calcTypeStandard}),
          IF(${isSavings}, ${calcFlipped}, ${calcStandard})
      )
    `.replace(/\s+/g, '');

    formulas.push(f);
  }

  // 4. Apply Formulas
  // Clear all formatting in the formula matrix area BEFORE writing new formulas
  sh.getRange(8, 31, sh.getMaxRows(), headers.length).clearFormat();
  const formulaMatrix = Array(numRows).fill(formulas);
  const targetRange = sh.getRange(8, 31, numRows, formulas.length);
  targetRange.setFormulasR1C1(formulaMatrix);
  targetRange.setNumberFormat("#,##0.00;-#,##0.00;");

  // 5. Formatting
  const bands = sh.getBandings();
  bands.forEach(b => {
    if (b.getRange().getColumn() <= 31 && b.getRange().getLastColumn() >= 31) b.remove(); 
  });
  const banding = targetRange.applyRowBanding();
  banding.setFirstRowColor('#ffffff'); 
  banding.setSecondRowColor('#f3f3f3'); 

  // 6. Reset Empty Rows
  const totalSheetRows = sh.getMaxRows();
  if (totalSheetRows > dataEndRow) {
    const emptyRange = sh.getRange(dataEndRow + 1, 31, totalSheetRows - dataEndRow, formulas.length);
    emptyRange.clearContent();       
    emptyRange.clearFormat();        
    emptyRange.setBackground('#ffd6ff'); 
  }

  SpreadsheetApp.getActive().toast("Formulas updated. Savings are now Positive.", "Success", 1);
}