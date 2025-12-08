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

/** ============================================================================
 * MAIN FULL SYSTEM REFRESH
 * Rebuilds categories, repairs rules, updates formulas, and refreshes views
 * ============================================================================ */
function fullSystemRefresh() {

  CategoryEngine().rebuild();        // Sync Settings → Master list
  processRulesAndRepair_();          // Fix types and apply rules

  rebuildOverviewCategories();       // Rebuild Overview B/H/M layout

  if (typeof updateSettingsFormulas === "function")
    updateSettingsFormulas(true);    // Rebuild AE:AU formulas in Settings

  updateViewsOnly();                 // Values + formatting
  UnknownsEngine().scan();           // Refresh unknowns pane

  SpreadsheetApp.getActive()
    .toast("System Fully Synced", "Done", 1);
}

function updateViewsOnly() {
  const sh = SpreadsheetApp.getActive().getSheetByName("Overview");
  if (!sh) return;

  MonthSync().updateSummary(sh, true);  // Numbers
  formatOverviewHeaders();              // Header bars
  shadeEmptyCategoryRows();             // Purple empty rows
  shadeBottomRegion();                  // Purple tail area
}


/** ============================================================================
 * FAST REFRESH — Runs when B2 changes or after small edits
 * Updates Overview numbers and reapplies formatting
 * ============================================================================ */
function updateViewsOnly() {
  const sh = SpreadsheetApp.getActive().getSheetByName("Overview");
  if (!sh) return;

  MonthSync().updateSummary(sh, true);  // Update values from Settings
  formatOverviewHeaders();              // Reapply header bar colors
  shadeEmptyCategoryRows();             // Shade empty rows in B/E and H/K
  shadeBottomRegion();                  // Shade extra purple space
}

/** ============================================================================
 * RULE PROCESSING — Runs when user saves rules
 * ============================================================================ */
function runRuleProcessing() {
  processRulesAndRepair_();
  updateViewsOnly();
  UnknownsEngine().scan();
}

/** ============================================================================
 * Fix category types + apply rules
 * ============================================================================ */
function processRulesAndRepair_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName("Transactions");
  if (!sh) return;

  const last = sh.getLastRow();
  if (last < 5) return;

  const range = sh.getRange(5, 1, last - 4, 16);
  const data = range.getValues();
  let modified = false;

  // Load Type Map from Settings Master List
  const catData = CategoryEngine().getList();
  const typeMap = {};
  catData.flatList.forEach(i => typeMap[i.category.toUpperCase()] = i.type);

  // Fix Type Columns (C6 and C15)
  for (let i = 0; i < data.length; i++) {
    const fixType = (cIdx, tIdx) => {
      const c = String(data[i][cIdx] || "").trim().toUpperCase();
      if (c && typeMap[c] && data[i][tIdx] !== typeMap[c]) {
        data[i][tIdx] = typeMap[c];
        modified = true;
      }
    };

    fixType(5, 6);   // Left category → left type
    fixType(14, 15); // Right category → right type
  }

  // Apply rule engine in-memory
  if (RuleEngine().processDataList(data)) modified = true;

  if (modified) range.setValues(data);
}
