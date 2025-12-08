/** ============================================================================
 * RENAME ENGINE (SAFE MODE)
 * ----------------------------------------------------------------------------
 * Renames categories in Settings & Transactions.
 * Fix: Clears validation before writing to prevent "Violates Rule" errors.
 * ============================================================================
 */

function RenameEngine() {
  return {
    rename: renameCategoryGlobal
  };
}

function renameCategoryGlobal(oldName, newName, newType) {
  oldName = String(oldName || "").trim();
  newName = String(newName || "").trim();

  if (!oldName || !newName) throw new Error("Old and new names required");

  const ss = SpreadsheetApp.getActive();
  const shSet = ss.getSheetByName("Settings");
  const shTx = ss.getSheetByName("Transactions");
  let settingsCount = 0;
  let txCount = 0;

  // 1. Update Settings Sheet
  if (shSet) {
    const lastRow = shSet.getLastRow();
    if (lastRow >= 8) {
      // Columns: D(4), F(6), H(8), J(10), L(12), N(14), P(16), R(18), T(20)
      // Types:   E(5), G(7), I(9), K(11), M(13), O(15), Q(17), S(19), U(21)
      const catCols = [4, 6, 8, 10, 12, 14, 16, 18, 20];
      
      catCols.forEach(col => {
        const rangeCat = shSet.getRange(8, col, lastRow - 7, 1);
        const valuesCat = rangeCat.getValues();
        let changed = false;

        for (let i = 0; i < valuesCat.length; i++) {
          if (String(valuesCat[i][0]).trim() === oldName) {
            valuesCat[i][0] = newName;
            
            // If Type needs updating
            if (newType) {
              const cellType = shSet.getRange(8 + i, col + 1);
              // CRITICAL FIX: Clear validation before writing new type
              cellType.clearDataValidations(); 
              cellType.setValue(newType);
            }
            settingsCount++;
            changed = true;
          }
        }
        if (changed) {
          rangeCat.setValues(valuesCat);
        }
      });
    }
  }

  // 2. Update Transactions Sheet
  if (shTx) {
    const lastRow = shTx.getLastRow();
    if (lastRow >= 5) {
      const range = shTx.getRange(5, 1, lastRow - 4, 16); // A to P
      const data = range.getValues();
      let txChanged = false;

      for (let i = 0; i < data.length; i++) {
        // Left Side (Col F=5, G=6)
        if (String(data[i][5]).trim() === oldName) {
          data[i][5] = newName;
          if (newType) data[i][6] = newType;
          txChanged = true;
          txCount++;
        }
        // Right Side (Col O=14, P=15)
        if (String(data[i][14]).trim() === oldName) {
          data[i][14] = newName;
          if (newType) data[i][15] = newType;
          txChanged = true;
          txCount++;
        }
      }

      if (txChanged) {
        range.setValues(data);
      }
    }
  }

  // 3. Post-Rename Updates
  // Rebuild Master List (so dropdowns have the new name)
  CategoryEngine().rebuild(); 
  
  // Note: We don't run full validation here for speed; 
  // Menu.js triggers will handle the UI refresh.

  return { settingsUpdated: settingsCount, txUpdated: txCount };
}