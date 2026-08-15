function doGet() {
  return HtmlService
    .createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Shopping Hub');
}

/* ================================
   INCLUDE HTML FILES
================================ */

function include(filename) {
  return HtmlService
    .createHtmlOutputFromFile(filename)
    .getContent();
}


/* ================================
   SHOPPING ITEMS
================================ */

function getItems() {

  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName('Shopping_List');

  const data = sheet.getDataRange().getValues();

  if (data.length <= 1) {
    return [];
  }

  return data.slice(1).map((row, index) => {

    return {
      row: index + 2,
      id: row[0],
      item: row[1],
      category: row[2],
      quantity: row[3],
      price: row[4],
      link: row[5],

      favorite:
        row[6] === true ||
        String(row[6]).toLowerCase() === 'true'
    };

  });

}


/* ================================
   GENERATE LOWEST AVAILABLE ID
================================ */

function generateItemId() {

  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName('Shopping_List');

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return 'SH0001';
  }

  const ids = sheet
    .getRange(2, 1, lastRow - 1, 1)
    .getValues()
    .flat();

  const usedNumbers = [];

  ids.forEach(function(id) {

    const match =
      String(id).match(/^SH(\d+)$/);

    if (match) {

      usedNumbers.push(
        parseInt(match[1], 10)
      );

    }

  });

  let number = 1;

  while (usedNumbers.includes(number)) {
    number++;
  }

  return 'SH' +
    String(number).padStart(4, '0');

}


/* ================================
   ADD ITEM
================================ */

function addItem(
  item,
  category,
  quantity,
  price,
  link
) {

  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName('Shopping_List');

  item = String(item).trim();

  /* DUPLICATE CHECK */

  const lastRow = sheet.getLastRow();

  if (lastRow >= 2) {

    const existingItems =
      sheet
        .getRange(2, 2, lastRow - 1, 1)
        .getValues()
        .flat();

    const duplicate =
      existingItems.some(function(existingItem) {

        return String(existingItem)
          .trim()
          .toLowerCase() ===
          item.toLowerCase();

      });

    if (duplicate) {

      return {
        success: false,
        message:
          'Item already exists in Shopping List.'
      };

    }

  }

  /* CREATE LOWEST AVAILABLE ID */

  const id = generateItemId();

  sheet.appendRow([
    id,
    item,
    category,
    quantity,
    price,
    link,
    false
  ]);

  return {
    success: true,
    items: getItems()
  };

}


/* ================================
   UPDATE ITEM
================================ */

function updateItem(
  row,
  item,
  category,
  quantity,
  price,
  link
) {

  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName('Shopping_List');

  item = String(item).trim();

  /* DUPLICATE CHECK */

  const lastRow = sheet.getLastRow();

  if (lastRow >= 2) {

    const existingItems =
      sheet
        .getRange(2, 2, lastRow - 1, 1)
        .getValues()
        .flat();

    const duplicate =
      existingItems.some(function(existingItem, index) {

        const actualRow = index + 2;

        if (actualRow === Number(row)) {
          return false;
        }

        return String(existingItem)
          .trim()
          .toLowerCase() ===
          item.toLowerCase();

      });

    if (duplicate) {

      return {
        success: false,
        message:
          'Item already exists in Shopping List.'
      };

    }

  }

  /* UPDATE B:F */

  sheet
    .getRange(row, 2, 1, 5)
    .setValues([[
      item,
      category,
      quantity,
      price,
      link
    ]]);

  return {
    success: true,
    items: getItems()
  };

}


/* ================================
   DELETE ITEM
================================ */

function deleteItem(row) {

  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName('Shopping_List');

  sheet.deleteRow(row);

  return getItems();

}


/* ================================
   FAVORITE
================================ */

function toggleFavorite(row) {

  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getSheetByName('Shopping_List');

  const cell =
    sheet.getRange(row, 7);

  const current =
    cell.getValue() === true ||
    String(cell.getValue()).toLowerCase() === 'true';

  cell.setValue(!current);

  return getItems();

}


/* ================================
   SETTINGS - CATEGORIES
================================ */

function getCategories() {

  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('Settings');

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return [];
  }

  return sheet
    .getRange(2, 1, lastRow - 1, 1)
    .getValues()
    .flat()
    .filter(function(category) {

      return String(category).trim() !== '';

    });

}


/* ================================
   ADD CATEGORY
================================ */

function addCategory(category) {

  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('Settings');

  category = String(category).trim();

  if (!category) {
    return getCategories();
  }

  const categories = getCategories();

  const exists =
    categories.some(function(existing) {

      return String(existing)
        .trim()
        .toLowerCase() ===
        category.toLowerCase();

    });

  if (!exists) {
    sheet.appendRow([category]);
  }

  return getCategories();

}


/* ================================
   DELETE CATEGORY
================================ */

function deleteCategory(category) {

  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('Settings');

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return getCategories();
  }

  const data =
    sheet
      .getRange(2, 1, lastRow - 1, 1)
      .getValues();

  for (let i = data.length - 1; i >= 0; i--) {

    if (
      String(data[i][0]).trim() ===
      String(category).trim()
    ) {

      sheet.deleteRow(i + 2);

      break;

    }

  }

  return getCategories();

}


/* ================================
   NEXT BUY
================================ */

function getNextBuy() {

  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('Next_Buy');

  if (!sheet) {
    return [];
  }

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return [];
  }

  const names =
    sheet
      .getRange(2, 1, lastRow - 1, 1)
      .getValues()
      .flat()
      .filter(function(item) {

        return String(item).trim() !== '';

      });

  const shoppingItems = getItems();

  return names
    .map(function(name) {

      return shoppingItems.find(function(item) {

        return String(item.item).trim().toLowerCase() ===
          String(name).trim().toLowerCase();

      });

    })
    .filter(function(item) {

      return item !== undefined;

    });

}


/* ================================
   ADD TO NEXT BUY
================================ */

function addToNextBuy(item) {

  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('Next_Buy');

  if (!sheet) {
    return [];
  }

  const existing =
    getNextBuy()
      .map(function(existingItem) {

        return String(existingItem.item)
          .trim()
          .toLowerCase();

      });

  const itemName =
    String(item).trim();

  if (
    !existing.includes(
      itemName.toLowerCase()
    )
  ) {

    sheet.appendRow([
      itemName
    ]);

  }

  return getNextBuy();

}


/* ================================
   REMOVE FROM NEXT BUY
================================ */

function removeFromNextBuy(item) {

  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('Next_Buy');

  if (!sheet) {
    return [];
  }

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return [];
  }

  const data =
    sheet
      .getRange(2, 1, lastRow - 1, 1)
      .getValues();

  for (let i = data.length - 1; i >= 0; i--) {

    if (
      String(data[i][0]).trim().toLowerCase() ===
      String(item).trim().toLowerCase()
    ) {

      sheet.deleteRow(i + 2);

      break;

    }

  }

  return getNextBuy();

}