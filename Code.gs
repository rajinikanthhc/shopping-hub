function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Shopping Hub');
}


/* ================================
   SHOPPING ITEMS
================================ */

function getItems() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName('Shopping_List');

  const data = sheet.getDataRange().getValues();

  if (data.length <= 1) return [];

  return data.slice(1).map((row, index) => ({
    row: index + 2,
    item: row[0],
    category: row[1],
    quantity: row[2],
    price: row[3],
    link: row[4]
  }));
}


function addItem(item, category, quantity, price, link) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName('Shopping_List');

  sheet.appendRow([
    item,
    category,
    quantity,
    price,
    link
  ]);

  return getItems();
}


function updateItem(row, item, category, quantity, price, link) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName('Shopping_List');

  sheet.getRange(row, 1, 1, 5).setValues([[
    item,
    category,
    quantity,
    price,
    link
  ]]);

  return getItems();
}


function deleteItem(row) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName('Shopping_List');

  sheet.deleteRow(row);

  return getItems();
}


/* ================================
   SETTINGS - CATEGORIES
================================ */

function getCategories() {

  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName('Settings');

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return [];
  }

  return sheet
    .getRange(2, 1, lastRow - 1, 1)
    .getValues()
    .flat()
    .filter(category => category !== "");
}


function addCategory(category) {

  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName('Settings');

  category = category.trim();

  if (!category) {
    return getCategories();
  }

  const categories = getCategories();

  if (!categories.includes(category)) {
    sheet.appendRow([category]);
  }

  return getCategories();
}


function deleteCategory(category) {

  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName('Settings');

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return getCategories();
  }

  const data =
    sheet.getRange(2, 1, lastRow - 1, 1).getValues();

  for (let i = data.length - 1; i >= 0; i--) {

    if (data[i][0] === category) {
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
    SpreadsheetApp.getActiveSpreadsheet()
      .getSheetByName('Next_Buy');

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return [];
  }

  const items = sheet
    .getRange(2, 1, lastRow - 1, 1)
    .getValues()
    .flat()
    .filter(item => item !== "");

  const shoppingItems = getItems();

  return items.map(nextItem => {

    const found =
      shoppingItems.find(
        item => item.item === nextItem
      );

    if (!found) {
      return null;
    }

    return found;

  }).filter(item => item !== null);
}


function addToNextBuy(item) {

  const sheet =
    SpreadsheetApp.getActiveSpreadsheet()
      .getSheetByName('Next_Buy');

  const existing =
    getNextBuy().map(item => item.item);

  if (!existing.includes(item)) {
    sheet.appendRow([item]);
  }

  return getNextBuy();
}


function removeFromNextBuy(item) {

  const sheet =
    SpreadsheetApp.getActiveSpreadsheet()
      .getSheetByName('Next_Buy');

  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return [];
  }

  const data =
    sheet.getRange(2, 1, lastRow - 1, 1).getValues();

  for (let i = data.length - 1; i >= 0; i--) {

    if (data[i][0] === item) {

      sheet.deleteRow(i + 2);

      break;
    }

  }

  return getNextBuy();
}