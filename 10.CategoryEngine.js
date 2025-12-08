/** ============================================================================
 * CATEGORY ENGINE
 * Central authority for reading category tables from Settings.
 * UPDATED: Writes Helper Column AC (Type) and Master Column AD (Category).
 * ============================================================================
 */

function CategoryEngine() {
  return {
    rebuild: rebuildCategoryList,
    getList: getCategoryData,
    getBlocks: getCategoryBlocks
  };
}

function getCategoryData() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName("Settings");
  if (!sh) throw new Error("Settings sheet missing");

  const lastRow = sh.getLastRow();
  if (lastRow < 8) return { flatList: [], blocks: {} };

  const tables = [
    { name: "INCOME",         colCat: 4, colType: 5 },
    { name: "RESIDENCE",      colCat: 6, colType: 7 },
    { name: "TRANSPORTATION", colCat: 8, colType: 9 },
    { name: "DAILY LIVING",   colCat: 10, colType: 11 },
    { name: "BANKING",        colCat: 12, colType: 13 },
    { name: "HEALTH",         colCat: 14, colType: 15 },
    { name: "VACATION",       colCat: 16, colType: 17 },
    { name: "DEBT",           colCat: 18, colType: 19 },
    { name: "SAVINGS",        colCat: 20, colType: 21 }
  ];

  const flatList = [];
  const blocks = {};

  tables.forEach(t => blocks[t.name] = []);

  tables.forEach(t => {
    const catRange = sh.getRange(8, t.colCat, lastRow - 7, 1).getValues();
    const typeRange = sh.getRange(8, t.colType, lastRow - 7, 1).getValues();

    for (let i = 0; i < catRange.length; i++) {
      const cat = String(catRange[i][0]).trim();
      if (!cat) continue;

      const typ = String(typeRange[i][0] || "Unknown").trim();
      flatList.push({ category: cat, type: typ, table: t.name });

      if (blocks[t.name]) {
        blocks[t.name].push(cat);
      }
    }
  });

  const seen = {};
  const uniqueList = [];
  flatList.forEach(e => {
    const key = e.category.toUpperCase();
    if (!seen[key]) {
      seen[key] = true;
      uniqueList.push(e);
    }
  });

  return { flatList: uniqueList, blocks: blocks };
}

function getCategoryBlocks() {
  return getCategoryData().blocks;
}

function rebuildCategoryList() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName("Settings");
  
  const data = getCategoryData();
  
  // Prepare List: [Type, Category]
  const rows = data.flatList.map(x => [x.type, x.category]);
  
  // Append Summary Types at the bottom [Type, Name]
  // We set Type=Name for these so the formula knows how to treat them.
  const summaryTypes = ["Income", "Need", "Want", "Savings", "Debt"];
  const summaryRows = summaryTypes.map(t => [t, t]);
  
  const fullList = [...rows, ...summaryRows];

  if (!fullList.length) return data;

  const helperCol = 29; // AC
  const startRow = 8;

  // Clear Columns AC and AD
  sh.getRange(startRow, helperCol, sh.getMaxRows(), 2).clearContent();
  
  // Write new list (Col AC=Type, Col AD=Category)
  sh.getRange(startRow, helperCol, fullList.length, 2).setValues(fullList);

  // UPDATE NAMED RANGE
  // Named Range MUST only be Column AD (The Names) for dropdowns to work
  const catRange = sh.getRange(startRow, helperCol + 1, data.flatList.length, 1);
  
  const existingNR = ss.getNamedRanges().find(nr => nr.getName() === "CategoryList_Combined");
  if (existingNR) {
    existingNR.setRange(catRange);
  } else {
    ss.setNamedRange("CategoryList_Combined", catRange);
  }

  return data;
}