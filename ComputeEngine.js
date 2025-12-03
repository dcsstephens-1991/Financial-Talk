/** ============================================================================
 * COMPUTE ENGINE (CLEANER)
 * ----------------------------------------------------------------------------
 * Calculates totals but ONLY writes Section Totals to Cols H/I.
 * Removed writing to Column C to prevent overwriting your tables.
 * ============================================================================
 */

function ComputeEngine() {
  return {
    updateOverview: updateOverviewTotals
  };
}

function updateOverviewTotals() {
  const ss = SpreadsheetApp.getActive();
  const shOv = ss.getSheetByName("Overview");
  if (!shOv) return;

  const period = shOv.getRange("B2").getDisplayValue().trim();
  if (!period) return;

  // 1. Fetch Pre-Calculated Data
  const MonthSyncLib = MonthSync(); 
  const dataMap = MonthSyncLib.fetchData(ss, period);
  if (!dataMap) return;

  // 2. Get Category Structure
  const blocks = CategoryEngine().getBlocks(); 

  // 3. Initialize Totals
  const totals = {
    income: dataMap["INCOME"] || 0,
    spending: 0,
    needs: dataMap["NEED"] || 0,
    wants: dataMap["WANT"] || 0,
    savings: dataMap["SAVINGS"] || 0,
    debt: dataMap["DEBT"] || 0,
    sections: {}
  };

  // 4. Calculate Section Totals
  const spendingSections = ["RESIDENCE", "TRANSPORTATION", "DAILY LIVING", "BANKING", "HEALTH", "VACATION", "DEBT", "ENTERTAINMENT"];
  
  Object.keys(blocks).forEach(section => {
    const cats = blocks[section];
    let sum = 0;
    cats.forEach(c => {
      const key = String(c).replace(/[^a-zA-Z0-9]/g, '').toUpperCase();
      sum += (dataMap[key] || 0);
    });
    
    totals.sections[section] = sum;

    if (spendingSections.includes(section)) {
      totals.spending += sum;
    }
  });

  // 5. Write Results (ONLY to Section Totals area, NOT Column C)
  writeResults_(shOv, totals);
}

function writeResults_(sh, t) {
  // REMOVED: Writing to C6-C15 (This was the source of your random numbers)

  // Write Section Totals (Col H/I - Row 60+)
  const secOrder = ["RESIDENCE", "TRANSPORTATION", "DAILY LIVING", "BANKING", "HEALTH", "VACATION", "DEBT", "SAVINGS", "INCOME"];
  
  const prettyLabels = {
    "RESIDENCE": "Residence", "TRANSPORTATION": "Transportation", "DAILY LIVING": "Daily Living",
    "BANKING": "Banking", "HEALTH": "Health", "VACATION": "Vacation", 
    "DEBT": "Debt", "SAVINGS": "Savings", "INCOME": "Income"
  };

  const outLabels = secOrder.map(k => [prettyLabels[k] || k]);
  const outVals = secOrder.map(k => [t.sections[k] || 0]);

  // Write to H60:I68 (Safe area)
  sh.getRange(60, 8, outLabels.length, 1).setValues(outLabels);
  sh.getRange(60, 9, outVals.length, 1).setValues(outVals);
}