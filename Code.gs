function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Shopping Hub');
}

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