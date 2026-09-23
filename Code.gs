/* =========================================================
   SHOPPING HUB - CODE.GS

   Shopping_List
   A = Item
   B = Category
   C = Online Link
   D = Notes
   E = Add to buy
   F = Favorite

   Settings
   A = Category
   B = Icon

   Buy List is derived directly from Shopping_List column E.
   No ID column and no Next_Buy sheet are required.
========================================================= */

function doGet() {
  return HtmlService
    .createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Shopping Hub')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/* =========================================================
   APP DATA - ONE INITIAL LOAD
========================================================= */
function getAppData() {
  const categoryData = getCategoryData();
  const items = getItems();

  return {
    items: items,
    categories: categoryData.map(function (x) { return x.category; }),
    categoryData: categoryData,
    buyList: items.filter(isBuyValue_)
  };
}

/* =========================================================
   SHOPPING ITEMS
========================================================= */
function getItems() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Shopping_List');

  if (!sheet || sheet.getLastRow() < 2) return [];

  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues();

  return values.map(function (row, index) {
    return {
      row: index + 2,
      item: String(row[0] == null ? '' : row[0]).trim(),
      category: String(row[1] == null ? '' : row[1]).trim(),
      link: String(row[2] == null ? '' : row[2]).trim(),
      notes: String(row[3] == null ? '' : row[3]).trim(),
      addToBuy: isBuyValue_(row[4]),
      favorite: isTrueValue_(row[5])
    };
  }).filter(function (item) {
    return item.item !== '';
  });
}

/* =========================================================
   ADD ITEM
========================================================= */
function addItem(item, category, link, notes, addToBuy) {
  const sheet = getShoppingSheet_();
  if (!sheet) return fail_('Shopping_List sheet not found.');

  item = clean_(item);
  category = clean_(category);
  link = clean_(link);
  notes = clean_(notes);
  addToBuy = isTrueValue_(addToBuy);

  if (!item) return fail_('Please enter item name.');
  if (!category) return fail_('Please select category.');

  if (!categoryExists_(category)) {
    return fail_('Selected category does not exist.');
  }

  if (itemExists_(item, 0)) {
    return fail_('Item "' + item + '" already exists. An item can be used only once across the Shopping List.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    // Check once more after locking.
    if (itemExists_(item, 0)) {
      return fail_('Item "' + item + '" already exists. An item can be used only once across the Shopping List.');
    }

    sheet.appendRow([item, category, link, notes, addToBuy, false]);
  } finally {
    lock.releaseLock();
  }

  return successWithData_();
}

/* =========================================================
   UPDATE ITEM
   Column F / Favorite is intentionally preserved.
========================================================= */
function updateItem(row, item, category, link, notes, addToBuy) {
  const sheet = getShoppingSheet_();
  if (!sheet) return fail_('Shopping_List sheet not found.');

  row = Number(row);
  item = clean_(item);
  category = clean_(category);
  link = clean_(link);
  notes = clean_(notes);
  addToBuy = isTrueValue_(addToBuy);

  if (!Number.isInteger(row) || row < 2 || row > sheet.getLastRow()) {
    return fail_('Invalid item row.');
  }
  if (!item) return fail_('Please enter item name.');
  if (!category) return fail_('Please select category.');
  if (!categoryExists_(category)) return fail_('Selected category does not exist.');

  if (itemExists_(item, row)) {
    return fail_('Item "' + item + '" already exists. An item can be used only once across the Shopping List.');
  }

  // A:E only. Favorite in F remains unchanged.
  sheet.getRange(row, 1, 1, 5).setValues([[item, category, link, notes, addToBuy]]);

  return successWithData_();
}

/* =========================================================
   DELETE ITEM
========================================================= */
function deleteItem(row) {
  const sheet = getShoppingSheet_();
  if (!sheet) return fail_('Shopping_List sheet not found.');

  row = Number(row);
  if (!Number.isInteger(row) || row < 2 || row > sheet.getLastRow()) {
    return fail_('Invalid item row.');
  }

  sheet.deleteRow(row);
  return successWithData_();
}

/* =========================================================
   FAVORITE - COLUMN E
========================================================= */
function toggleFavorite(row) {
  const sheet = getShoppingSheet_();
  if (!sheet) return fail_('Shopping_List sheet not found.');

  row = Number(row);
  if (!Number.isInteger(row) || row < 2 || row > sheet.getLastRow()) {
    return fail_('Invalid item row.');
  }

  const cell = sheet.getRange(row, 6);
  const newValue = !isTrueValue_(cell.getValue());
  cell.setValue(newValue);

  return {
    success: true,
    favorite: newValue,
    items: getItems()
  };
}

/* =========================================================
   ADD TO BUY - COLUMN D
========================================================= */
function toggleAddToBuy(row) {
  const sheet = getShoppingSheet_();
  if (!sheet) return fail_('Shopping_List sheet not found.');

  row = Number(row);
  if (!Number.isInteger(row) || row < 2 || row > sheet.getLastRow()) {
    return fail_('Invalid item row.');
  }

  const cell = sheet.getRange(row, 5);
  const newValue = !isTrueValue_(cell.getValue());
  cell.setValue(newValue);

  return {
    success: true,
    addToBuy: newValue,
    items: getItems()
  };
}

// Backward-compatible name if any old frontend code still calls it.
function toggleBuyList(item, add) {
  const items = getItems();
  const wanted = normalize_(item);
  const found = items.find(function (x) { return normalize_(x.item) === wanted; });
  if (!found) return fail_('Item not found.');

  const sheet = getShoppingSheet_();
  sheet.getRange(found.row, 5).setValue(isTrueValue_(add));
  return {
    success: true,
    items: getItems()
  };
}

/* =========================================================
   BOUGHT - REMOVE FROM BUY LIST
========================================================= */
function finishBuying(row) {
  const sheet = getShoppingSheet_();
  if (!sheet) return fail_('Shopping_List sheet not found.');

  row = Number(row);
  if (!Number.isInteger(row) || row < 2 || row > sheet.getLastRow()) {
    return fail_('Invalid item row.');
  }

  sheet.getRange(row, 5).setValue(false);
  return {
    success: true,
    items: getItems()
  };
}

/* =========================================================
   SETTINGS - CATEGORIES
========================================================= */
function getCategories() {
  return getCategoryData().map(function (x) { return x.category; });
}

function getCategoryData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Settings');

  if (!sheet || sheet.getLastRow() < 2) return [];

  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues()
    .map(function (row) {
      return {
        category: clean_(row[0]),
        icon: clean_(row[1]) || '🛒'
      };
    })
    .filter(function (x) { return x.category !== ''; });
}

function addCategory(category, icon) {
  const sheet = getSettingsSheet_();
  if (!sheet) return fail_('Settings sheet not found.');

  category = clean_(category);
  icon = clean_(icon) || '🛒';

  if (!category) return fail_('Please enter a category name.');

  if (categoryExists_(category)) {
    return fail_('Category "' + category + '" already exists.');
  }

  sheet.appendRow([category, icon]);
  return successWithData_();
}

function updateCategory(oldCategory, newCategory, newIcon) {
  const sheet = getSettingsSheet_();
  if (!sheet) return fail_('Settings sheet not found.');

  oldCategory = clean_(oldCategory);
  newCategory = clean_(newCategory);
  newIcon = clean_(newIcon) || '🛒';

  if (!oldCategory) return fail_('Original category was not provided.');
  if (!newCategory) return fail_('Category name cannot be empty.');

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return fail_('No categories found.');

  const data = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  let targetRow = -1;

  for (let i = 0; i < data.length; i++) {
    const existing = clean_(data[i][0]);
    if (normalize_(existing) === normalize_(newCategory) && normalize_(existing) !== normalize_(oldCategory)) {
      return fail_('Category "' + newCategory + '" already exists.');
    }
    if (normalize_(existing) === normalize_(oldCategory)) {
      targetRow = i + 2;
    }
  }

  if (targetRow === -1) return fail_('Category "' + oldCategory + '" not found.');

  sheet.getRange(targetRow, 1, 1, 2).setValues([[newCategory, newIcon]]);
  updateShoppingItemCategory(oldCategory, newCategory);

  return successWithData_();
}

function updateShoppingItemCategory(oldCategory, newCategory) {
  const sheet = getShoppingSheet_();
  if (!sheet || sheet.getLastRow() < 2) return;

  const range = sheet.getRange(2, 2, sheet.getLastRow() - 1, 1);
  const values = range.getValues();

  values.forEach(function (row) {
    if (normalize_(row[0]) === normalize_(oldCategory)) {
      row[0] = newCategory;
    }
  });

  range.setValues(values);
}

function deleteCategory(category) {
  const sheet = getSettingsSheet_();
  if (!sheet) return fail_('Settings sheet not found.');

  category = clean_(category);
  if (!category) return fail_('Category not specified.');

  const itemsInCategory = getItems().filter(function (item) {
    return normalize_(item.category) === normalize_(category);
  });

  if (itemsInCategory.length > 0) {
    return fail_(
      'Cannot delete "' + category + '" because it contains ' +
      itemsInCategory.length +
      (itemsInCategory.length === 1 ? ' item.' : ' items.') +
      ' Move or delete those items first.'
    );
  }

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return fail_('No categories found.');

  const data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();

  for (let i = data.length - 1; i >= 0; i--) {
    if (normalize_(data[i][0]) === normalize_(category)) {
      sheet.deleteRow(i + 2);
      return successWithData_();
    }
  }

  return fail_('Category "' + category + '" not found.');
}

/* =========================================================
   HELPERS
========================================================= */
function getShoppingSheet_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Shopping_List');
}

function getSettingsSheet_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Settings');
}

function categoryExists_(category) {
  return getCategoryData().some(function (x) {
    return normalize_(x.category) === normalize_(category);
  });
}

function itemExists_(item, ignoredRow) {
  const sheet = getShoppingSheet_();
  if (!sheet || sheet.getLastRow() < 2) return false;

  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  const wanted = normalize_(item);

  for (let i = 0; i < values.length; i++) {
    const actualRow = i + 2;
    if (Number(ignoredRow) === actualRow) continue;
    if (normalize_(values[i][0]) === wanted) return true;
  }
  return false;
}

function successWithData_() {
  const categoryData = getCategoryData();
  const items = getItems();
  return {
    success: true,
    items: items,
    categories: categoryData.map(function (x) { return x.category; }),
    categoryData: categoryData,
    buyList: items.filter(isBuyValue_)
  };
}

function fail_(message) {
  return {
    success: false,
    message: message
  };
}

function clean_(value) {
  return String(value == null ? '' : value).trim();
}

function normalize_(value) {
  return clean_(value).toLowerCase();
}

function isTrueValue_(value) {
  return value === true || normalize_(value) === 'true';
}

function isBuyValue_(itemOrValue) {
  if (itemOrValue && typeof itemOrValue === 'object' && 'addToBuy' in itemOrValue) {
    return isTrueValue_(itemOrValue.addToBuy);
  }
  return isTrueValue_(itemOrValue);
}

/* =========================================================
   SPREADSHEET URL
========================================================= */
function getSpreadsheetUrl() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet) throw new Error('Spreadsheet not found.');
  return spreadsheet.getUrl();
}
