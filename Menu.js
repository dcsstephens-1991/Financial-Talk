/**
 * MASTER MENU & TRIGGERS
 */

function onOpen() {
  SpreadsheetApp.getUi().createMenu("Budget Tools")
    .addItem("Import Transactions", "showImporterDialog")
    .addSeparator()
    .addItem("Resolve Unknown Transactions", "openResolveUnknownsDialog")
    .addItem("Rename Category", "openRenameCategoryDialog")
    .addSeparator()
    .addItem("Refresh Budget System", "RefreshBudgetSystem")
    .addItem("Manage Saved Rules", "openRulesDialog")
    .addToUi();
}

/**
 * SIMPLE TRIGGER: Runs on edits
 */
function onEdit(e) {
  if (!e || !e.source) return;
  const sh = e.source.getActiveSheet();
  const name = sh.getName();
  
  // 1. Overview Period Change (Instant View Update)
  if (name === "Overview" && e.range.getA1Notation() === "B2") {
    SpreadsheetApp.getActive().toast("Updating...", "View", 0.5);
    SyncEngine().fastRefresh();
  }

  // 2. Settings Change (Data Structure Update)
  if (name === "Settings" && e.range.getRow() >= 8) {
    CategoryEngine().rebuild();
    ValidationEngine().applyToSettings();
    if (typeof updateSettingsFormulas === 'function') updateSettingsFormulas(true);
  }
}

/**
 * INSTALLABLE TRIGGER: Runs on Import, Row Insert/Delete
 * (Must be set up manually in Triggers menu)
 */
function onChange(e) {
  // If rows inserted in Transactions, run repair/rules
  if (e.changeType === 'INSERT_ROW' || e.changeType === 'OTHER') {
    const sh = SpreadsheetApp.getActive().getActiveSheet();
    if (sh.getName() === "Transactions") {
      SyncEngine().afterRuleSave(); // Reuse the rule processing logic
    }
  }
}

/* --- ACTIONS --- */
function RefreshBudgetSystem() { SyncEngine().refreshSystem(); }

/* --- DIALOGS --- */
function showImporterDialog() { openHtml_("Importer", "CSV Importer", 1200, 800); }
function openResolveUnknownsDialog() { openHtml_("ResolveUnknowns", "Resolve Unknowns", 1200, 750); }
function openRenameCategoryDialog() { openHtml_("RenameCategory", "Rename Category", 500, 380); }
function openRulesDialog() { openHtml_("Rules", "Manage Rules", 760, 540); }

function openHtml_(file, title, w, h) {
  activateTransactionsSheet();
  const html = HtmlService.createHtmlOutputFromFile(file).setWidth(w).setHeight(h);
  SpreadsheetApp.getUi().showModalDialog(html, title);
}

/* --- HELPERS --- */
function activateTransactionsSheet() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName("Transactions");
  if(sh) { sh.activate(); SpreadsheetApp.flush(); if(sh.getLastRow()>0) sh.getRange(sh.getLastRow(),1).activate(); }
}

/* --- BRIDGES --- */
function runCsvImport(t, o) { activateTransactionsSheet(); return ImportEngine().importCsv(t, o); }
function resolveUnknownTransactions(list) {
  const eng = RuleEngine();
  let c = 0; list.forEach(r => { eng.save(r.keyword, r.category, r.type, r.direction); c++; });
  activateTransactionsSheet();
  SyncEngine().afterRuleSave();
  return { saved: c };
}
function getImportPresets() { return ImportEngine().getPresets(); }
function saveImportPreset(n, d) { return ImportEngine().savePreset(n, d); }
function deleteImportPreset(n) { return ImportEngine().deletePreset(n); }
function getUnknownTransactions() { return UnknownsEngine().scan(); }
function getCategoriesFromSettings() { return CategoryEngine().getList(); }
function aiCategorizeTransactions(d) { return AI.autoCategorize(d); }
function getSavedRulesBridge() { return RuleEngine().getAll(); }
function deleteRuleBridge(k) { return RuleEngine().deleteOne([k]); }