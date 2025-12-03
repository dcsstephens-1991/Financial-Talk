/** ============================================================================
 * RULE ENGINE (HIGH PERFORMANCE)
 * ----------------------------------------------------------------------------
 * Stores and applies saved categorization rules.
 * Optimization: Includes 'processDataList' for in-memory processing.
 * ============================================================================
 */

function RuleEngine() {
  return {
    getAll: getSavedRules,
    save: saveNewRule,
    deleteOne: deleteSpecificRules,
    deleteAll: deleteAllRules,
    applyToTransaction: applyRuleToTransaction,
    applyAllRules: applyRulesToEntireSheet,
    processDataList: processDataList_ 
  };
}

/** --------------------------- STORAGE HELPERS ------------------------------ */

function _getRuleStore() { return PropertiesService.getDocumentProperties(); }
function _ruleKey(kw, dir) { return kw.toUpperCase().trim() + "|" + dir.toUpperCase().trim(); }

function getSavedRules() {
  const store = _getRuleStore();
  const all = store.getProperties();
  const out = [];
  for (let key in all) {
    const parts = key.split("|");
    if (parts.length !== 2) continue;
    try { 
      const val = JSON.parse(all[key]);
      out.push({ keyword: parts[0], direction: parts[1], category: val.category, type: val.type });
    } catch(e) {}
  }
  return out;
}

function saveNewRule(kw, cat, type, dir) {
  if (!kw) throw new Error("Keyword required");
  const key = _ruleKey(kw, dir || "any");
  _getRuleStore().setProperty(key, JSON.stringify({ category: cat, type: type }));
  return true;
}

function deleteSpecificRules(keys) {
  keys.forEach(k => _getRuleStore().deleteProperty(k));
  return true;
}

function deleteAllRules() {
  _getRuleStore().deleteAllProperties();
  return true;
}

/** --------------------------- APPLYING RULES ------------------------------- */

function applyRuleToTransaction(desc, amt, dir) {
  if (!desc) return { matched:false };
  const kw = desc.toUpperCase().trim();
  const all = _getRuleStore().getProperties();
  
  // Check specific direction first, then 'any'
  const keys = [_ruleKey(kw, dir), _ruleKey(kw, "any")];
  
  for (let key of keys) {
    if (all[key]) {
      try {
        const rule = JSON.parse(all[key]);
        return { matched: true, category: rule.category, type: rule.type };
      } catch(e) {}
    }
  }
  return { matched:false };
}

/**
 * Standard Sheet-Based Apply (Slower - used for manual triggers if needed)
 */
function applyRulesToEntireSheet() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName("Transactions");
  if (!sh) return;
  const last = sh.getLastRow();
  if (last < 5) return;
  
  const range = sh.getRange(5, 1, last - 4, sh.getLastColumn());
  const data = range.getValues();
  
  if (processDataList_(data)) {
    range.setValues(data);
  }
}

/**
 * In-Memory Processor (Fast - Used by SyncEngine)
 * Returns TRUE if data was modified.
 */
function processDataList_(data) {
  let hasChanges = false;
  
  for (let i = 0; i < data.length; i++) {
    // Left Side
    const descL = String(data[i][1] || "");
    if (descL) {
      const amtL = Number(data[i][2] || 0);
      const dirL = amtL > 0 ? "out" : "in";
      const res = applyRuleToTransaction(descL, amtL, dirL);
      if (res.matched && (data[i][5] !== res.category || data[i][6] !== res.type)) {
        data[i][5] = res.category;
        data[i][6] = res.type;
        hasChanges = true;
      }
    }
    
    // Right Side
    const descR = String(data[i][10] || "");
    if (descR) {
      const amtR = Number(data[i][11] || 0);
      const dirR = amtR > 0 ? "in" : "out";
      const res = applyRuleToTransaction(descR, amtR, dirR);
      if (res.matched && (data[i][14] !== res.category || data[i][15] !== res.type)) {
        data[i][14] = res.category;
        data[i][15] = res.type;
        hasChanges = true;
      }
    }
  }
  return hasChanges;
}