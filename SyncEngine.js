/** ============================================================================
 * SYNC ENGINE (CENTRAL CONTROLLER)
 * ============================================================================ */

function SyncEngine() {
  return {
    refreshSystem: fullSystemRefresh,    // Manual Button
    fastRefresh: updateViewsOnly,        // OnEdit / OnChange
    afterRuleSave: runRuleProcessing     // After resolving unknowns
  };
}

/** 1. FULL REFRESH (Manual Button) - Does Everything */
function fullSystemRefresh() {
  // A. Data Maintenance (Slowest)
  CategoryEngine().rebuild(); // Sync Settings to AD
  processRulesAndRepair_();   // Fix Types & Apply Rules
  
  // B. Formula Update (Medium)
  // Ensure formulas cover new rows
  if (typeof updateSettingsFormulas === 'function') updateSettingsFormulas(true);

  // C. View Update (Fast)
  if (typeof buildMonthMasterList === 'function') {
    const ss = SpreadsheetApp.getActive();
    updateSheetLayout_(ss.getSheetByName("Overview"), true);
  }
  updateViewsOnly(); // Update numbers

  // D. Scan Unknowns
  UnknownsEngine().scan();

  SpreadsheetApp.getActive().toast("System Fully Synced", "Done", 1);
}

/** 2. FAST REFRESH (View Only) - Runs on B2 change */
function updateViewsOnly() {
  ComputeEngine().updateOverview();
  MonthSync().updateSummary(SpreadsheetApp.getActive().getSheetByName("Overview"), true);
}

/** 3. RULE PROCESSING - Runs after "Save Rules" */
function runRuleProcessing() {
  processRulesAndRepair_();
  updateViewsOnly();
  UnknownsEngine().scan();
}

/** HELPER: Combined Rule/Repair Pass */
function processRulesAndRepair_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName("Transactions");
  if (!sh) return;
  const last = sh.getLastRow();
  if (last < 5) return;

  const range = sh.getRange(5, 1, last - 4, 16);
  const data = range.getValues();
  let modified = false;

  // Load Maps
  const catData = CategoryEngine().getList();
  const typeMap = {};
  catData.flatList.forEach(i => typeMap[i.category.toUpperCase()] = i.type);
  
  // Process Rows
  for (let i = 0; i < data.length; i++) {
    // Self-Heal Types (Left/Right)
    const fixType = (cIdx, tIdx) => {
      const c = String(data[i][cIdx]||"").trim().toUpperCase();
      if(c && typeMap[c] && data[i][tIdx] !== typeMap[c]) {
        data[i][tIdx] = typeMap[c];
        modified = true;
      }
    };
    fixType(5, 6);
    fixType(14, 15);
  }

  // Apply Rules (In-Memory)
  if (RuleEngine().processDataList(data)) modified = true;

  if (modified) range.setValues(data);
}