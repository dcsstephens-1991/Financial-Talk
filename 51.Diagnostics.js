/**
 * Diagnostics.js
 * Rule management and system health checks.
 */

function checkSystemHealth() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();

  const shSettings = ss.getSheetByName('Settings');
  const shTx = ss.getSheetByName('Transactions');
  const shOverview = ss.getSheetByName('Overview');

  let msg = 'Health Check\n\n';

  msg += shSettings ? 'Settings sheet found.\n' : 'Settings sheet missing.\n';
  msg += shTx ? 'Transactions sheet found.\n' : 'Transactions sheet missing.\n';
  msg += shOverview ? 'Overview sheet found.\n' : 'Overview sheet missing.\n';
  
  // Validate categories via CategoryEngine
  if (shSettings) {
    try {
      // FIXED: Correct API call
      const res = CategoryEngine().getList();
      msg += 'Categories loaded: ' + res.flatList.length + '\n';
    } catch (e) {
      msg += 'Error reading categories: ' + e.message + '\n';
    }
  }

  // Check unknown transactions
  if (shTx) {
    try {
      const unknowns = UnknownsEngine().scan() || [];
      msg += 'Unknown transaction groups: ' + unknowns.length + '\n';
    } catch (e) {
      msg += 'Error scanning unknown transactions: ' + e.message + '\n';
    }
  }

  ui.alert(msg);
}