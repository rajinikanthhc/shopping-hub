/* =========================================================
   SHOPPING HUB - CODE.GS
   CURRENT SHEET STRUCTURE

   Shopping_List
   A = Item
   B = Category
   C = Online Link
   D = Add to buy
   E = Favorite

   Settings
   A = Category
   B = Icon

   Next_Buy
   A = Item
========================================================= */


/* =========================================================
   WEB APP
========================================================= */

function doGet() {

  return HtmlService
    .createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Shopping Hub')
    .setXFrameOptionsMode(
      HtmlService.XFrameOptionsMode.ALLOWALL
    );

}


/* =========================================================
   INCLUDE HTML FILES
========================================================= */

function include(filename) {

  return HtmlService
    .createHtmlOutputFromFile(filename)
    .getContent();

}


/* =========================================================
   LOAD EVERYTHING ON APP START
========================================================= */

function getAppData() {

  return {

    items: getItems(),

    categories: getCategories(),

    categoryData: getCategoryData(),

    buyList: getNextBuy()

  };

}


/* =========================================================
   GET SHOPPING ITEMS
========================================================= */

function getItems() {

  const ss =
    SpreadsheetApp.getActiveSpreadsheet();

  const sheet =
    ss.getSheetByName('Shopping_List');


  if (!sheet) {
    return [];
  }


  const lastRow =
    sheet.getLastRow();


  if (lastRow < 2) {
    return [];
  }


  /*
     A:E

     A Item
     B Category
     C Online Link
     D Add to buy
     E Favorite
  */

  const data =
    sheet
      .getRange(
        2,
        1,
        lastRow - 1,
        5
      )
      .getValues();


  return data

    .map(function(row, index) {

      return {

        /*
           Actual Google Sheet row.
           This is used for editing/toggling.
        */

        row:
          index + 2,


        /*
           Keep an ID property for frontend
           compatibility.
        */

        id:
          'SH' +
          String(index + 1)
            .padStart(4, '0'),


        item:
          String(
            row[0] || ''
          ).trim(),


        category:
          String(
            row[1] || ''
          ).trim(),


        link:
          String(
            row[2] || ''
          ).trim(),


        addToBuy:
          row[3] === true ||
          String(
            row[3]
          ).toLowerCase() === 'true',


        favorite:
          row[4] === true ||
          String(
            row[4]
          ).toLowerCase() === 'true'


      };

    })


    .filter(function(item) {

      return item.item !== '';

    });

}


/* =========================================================
   GENERATE LOWEST AVAILABLE ID
   KEPT FOR FRONTEND COMPATIBILITY
========================================================= */

function generateItemId() {

  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName(
        'Shopping_List'
      );


  if (!sheet) {
    return 'SH0001';
  }


  const lastRow =
    sheet.getLastRow();


  if (lastRow < 2) {
    return 'SH0001';
  }


  /*
     Since the current sheet does not store IDs,
     generate the next ID from the number of
     existing rows.
  */

  return (
    'SH' +
    String(lastRow)
      .padStart(4, '0')
  );

}


/* =========================================================
   ADD ITEM
   ONE ITEM NAME CAN EXIST ONLY ONCE
   ACROSS ALL CATEGORIES
========================================================= */

function addItem(
  item,
  category,
  link,
  addToBuy
) {

  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('Shopping_List');


  if (!sheet) {

    return {

      success: false,

      message:
        'Shopping_List sheet not found.'

    };

  }


  /* -----------------------------------------
     CLEAN INPUT
  ----------------------------------------- */

  item =
    String(
      item || ''
    )
      .trim();


  category =
    String(
      category || ''
    )
      .trim();


  link =
    String(
      link || ''
    )
      .trim();


  const buy =
    addToBuy === true ||
    String(addToBuy).toLowerCase() === 'true';


  /* -----------------------------------------
     VALIDATION
  ----------------------------------------- */

  if (!item) {

    return {

      success: false,

      message:
        'Please enter an item name.'

    };

  }


  if (!category) {

    return {

      success: false,

      message:
        'Please select a category.'

    };

  }


  /* -----------------------------------------
     DUPLICATE CHECK
     
     IMPORTANT:
     Check COLUMN A = Item
     
     This checks the ENTIRE Shopping_List,
     regardless of category.
  ----------------------------------------- */

  const lastRow =
    sheet.getLastRow();


  if (lastRow >= 2) {

    const existingItems =
      sheet
        .getRange(
          2,
          1,
          lastRow - 1,
          1
        )
        .getValues()
        .flat();


    const normalizedNewItem =
      item.toLowerCase();


    const duplicate =
      existingItems.some(
        function(existingItem) {

          return String(
            existingItem || ''
          )
            .trim()
            .toLowerCase() ===
          normalizedNewItem;

        }
      );


    if (duplicate) {

      return {

        success: false,

        message:
          'Item "' +
          item +
          '" already exists in another category or in the Shopping List.'

      };

    }

  }


  /* -----------------------------------------
     ADD ROW
     
     A = Item
     B = Category
     C = Online Link
     D = Add to buy
     E = Favorite
  ----------------------------------------- */

  sheet.appendRow([

    item,

    category,

    link,

    buy,

    false

  ]);


  /* -----------------------------------------
     BUY LIST
  ----------------------------------------- */

  if (buy) {

    addToNextBuy(item);

  }


  return {

    success: true,

    items:
      getItems(),

    categories:
      getCategories(),

    categoryData:
      getCategoryData(),

    buyList:
      getNextBuy()

  };

}


/* =========================================================
   UPDATE ITEM
   ONE ITEM NAME CAN EXIST ONLY ONCE
   ACROSS ALL CATEGORIES
========================================================= */

function updateItem(
  row,
  item,
  category,
  link,
  addToBuy
) {

  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName('Shopping_List');


  if (!sheet) {

    return {

      success: false,

      message:
        'Shopping_List sheet not found.'

    };

  }


  /* -----------------------------------------
     CLEAN INPUT
  ----------------------------------------- */

  row =
    Number(row);


  item =
    String(
      item || ''
    )
      .trim();


  category =
    String(
      category || ''
    )
      .trim();


  link =
    String(
      link || ''
    )
      .trim();


  const buy =
    addToBuy === true ||
    String(addToBuy).toLowerCase() === 'true';


  /* -----------------------------------------
     VALIDATE ROW
  ----------------------------------------- */

  if (
    row < 2 ||
    row > sheet.getLastRow()
  ) {

    return {

      success: false,

      message:
        'Invalid item row.'

    };

  }


  /* -----------------------------------------
     VALIDATE ITEM
  ----------------------------------------- */

  if (!item) {

    return {

      success: false,

      message:
        'Please enter an item name.'

    };

  }


  /* -----------------------------------------
     VALIDATE CATEGORY
  ----------------------------------------- */

  if (!category) {

    return {

      success: false,

      message:
        'Please select a category.'

    };

  }


  /* -----------------------------------------
     DUPLICATE CHECK
     
     Check ALL rows in Column A.
     
     Ignore the row currently being edited.
  ----------------------------------------- */

  const lastRow =
    sheet.getLastRow();


  if (lastRow >= 2) {

    const data =
      sheet
        .getRange(
          2,
          1,
          lastRow - 1,
          1
        )
        .getValues();


    const normalizedNewItem =
      item.toLowerCase();


    for (
      let i = 0;
      i < data.length;
      i++
    ) {

      const actualRow =
        i + 2;


      /*
         Ignore the current item itself
      */

      if (
        actualRow === row
      ) {

        continue;

      }


      const existingItem =
        String(
          data[i][0] || ''
        )
          .trim()
          .toLowerCase();


      /*
         Same item name anywhere
         in the Shopping_List = duplicate
      */

      if (
        existingItem ===
        normalizedNewItem
      ) {

        return {

          success: false,

          message:
            'Item "' +
            item +
            '" already exists in another category or in the Shopping List.'

        };

      }

    }

  }


  /* -----------------------------------------
     REMEMBER OLD ITEM NAME
  ----------------------------------------- */

  const oldItem =
    sheet
      .getRange(
        row,
        1
      )
      .getValue();


  /* -----------------------------------------
     UPDATE A:D
     
     E = Favorite
     remains unchanged
  ----------------------------------------- */

  sheet
    .getRange(
      row,
      1,
      1,
      4
    )
    .setValues([[
      item,
      category,
      link,
      buy
    ]]);


  /* -----------------------------------------
     SYNCHRONIZE BUY LIST
  ----------------------------------------- */

  removeFromNextBuy(
    oldItem
  );


  if (buy) {

    addToNextBuy(
      item
    );

  }


  return {

    success: true,

    items:
      getItems(),

    categories:
      getCategories(),

    categoryData:
      getCategoryData(),

    buyList:
      getNextBuy()

  };

}

/* =========================================================
   DELETE ITEM
========================================================= */

function deleteItem(row) {

  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName(
        'Shopping_List'
      );


  if (!sheet) {

    return {

      success: false,

      message:
        'Shopping_List sheet not found.'

    };

  }


  row =
    Number(row);


  if (
    row < 2 ||
    row > sheet.getLastRow()
  ) {

    return {

      success: false,

      message:
        'Invalid item row.'

    };

  }


  /*
     Get item before deleting
  */

  const item =
    sheet
      .getRange(
        row,
        1
      )
      .getValue();


  /*
     Delete sheet row
  */

  sheet.deleteRow(
    row
  );


  /*
     Remove from Buy List
  */

  removeFromNextBuy(
    item
  );


  return {

    success: true,

    items:
      getItems(),

    categories:
      getCategories(),

    categoryData:
      getCategoryData(),

    buyList:
      getNextBuy()

  };

}


/* =========================================================
   FAVORITE
========================================================= */

function toggleFavorite(row) {

  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName(
        'Shopping_List'
      );


  if (!sheet) {

    return {

      success: false,

      message:
        'Shopping_List sheet not found.'

    };

  }


  row =
    Number(row);


  if (
    row < 2 ||
    row > sheet.getLastRow()
  ) {

    return {

      success: false,

      message:
        'Invalid item row.'

    };

  }


  /*
     Favorite = Column E
  */

  const cell =
    sheet.getRange(
      row,
      5
    );


  const current =
    cell.getValue() === true ||
    String(
      cell.getValue()
    ).toLowerCase() === 'true';


  const newValue =
    !current;


  cell.setValue(
    newValue
  );


  return {

    success: true,

    favorite:
      newValue,

    items:
      getItems()

  };

}


/* =========================================================
   BUY LIST TOGGLE
========================================================= */

function toggleBuyList(
  item,
  add
) {

  const shouldAdd =
    add === true ||
    String(
      add
    ).toLowerCase() === 'true';


  if (shouldAdd) {

    return addToNextBuy(
      item
    );

  }


  return removeFromNextBuy(
    item
  );

}


/* =========================================================
   GET NEXT BUY
========================================================= */

function getNextBuy() {

  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName(
        'Next_Buy'
      );


  if (!sheet) {
    return [];
  }


  const lastRow =
    sheet.getLastRow();


  if (lastRow < 2) {
    return [];
  }


  const values =
    sheet
      .getRange(
        2,
        1,
        lastRow - 1,
        1
      )
      .getValues()
      .flat();


  const shoppingItems =
    getItems();


  return values

    .filter(function(value) {

      return String(
        value || ''
      ).trim() !== '';

    })

    .map(function(nextItem) {

      return shoppingItems.find(
        function(item) {

          return String(
            item.item || ''
          )
            .trim()
            .toLowerCase() ===
          String(
            nextItem || ''
          )
            .trim()
            .toLowerCase();

        }
      );

    })

    .filter(function(item) {

      return item !== undefined;

    });

}


/* =========================================================
   ADD TO BUY LIST
========================================================= */

function addToNextBuy(
  item
) {

  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName(
        'Next_Buy'
      );


  if (!sheet) {
    return [];
  }


  item =
    String(
      item || ''
    ).trim();


  if (!item) {
    return getNextBuy();
  }


  const lastRow =
    sheet.getLastRow();


  let existing = [];


  if (lastRow >= 2) {

    existing =
      sheet
        .getRange(
          2,
          1,
          lastRow - 1,
          1
        )
        .getValues()
        .flat();

  }


  const exists =
    existing.some(
      function(value) {

        return String(
          value || ''
        )
          .trim()
          .toLowerCase() ===
        item.toLowerCase();

      }
    );


  if (!exists) {

    sheet.appendRow([
      item
    ]);

  }


  return getNextBuy();

}


/* =========================================================
   REMOVE FROM BUY LIST
========================================================= */

function removeFromNextBuy(
  item
) {

  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName(
        'Next_Buy'
      );


  if (!sheet) {
    return [];
  }


  const lastRow =
    sheet.getLastRow();


  if (lastRow < 2) {
    return [];
  }


  const data =
    sheet
      .getRange(
        2,
        1,
        lastRow - 1,
        1
      )
      .getValues();


  for (
    let i = data.length - 1;
    i >= 0;
    i--
  ) {

    if (
      String(
        data[i][0] || ''
      )
        .trim()
        .toLowerCase() ===
      String(
        item || ''
      )
        .trim()
        .toLowerCase()
    ) {

      sheet.deleteRow(
        i + 2
      );

    }

  }


  return getNextBuy();

}


/* =========================================================
   SETTINGS - GET CATEGORIES
========================================================= */

function getCategories() {

  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName(
        'Settings'
      );


  if (!sheet) {
    return [];
  }


  const lastRow =
    sheet.getLastRow();


  if (lastRow < 2) {
    return [];
  }


  return sheet

    .getRange(
      2,
      1,
      lastRow - 1,
      1
    )

    .getValues()

    .flat()

    .map(function(category) {

      return String(
        category || ''
      ).trim();

    })

    .filter(function(category) {

      return category !== '';

    });

}


/* =========================================================
   GET CATEGORY DATA
   Settings:
   A = Category
   B = Icon
========================================================= */

function getCategoryData() {

  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName(
        'Settings'
      );


  if (!sheet) {
    return [];
  }


  const lastRow =
    sheet.getLastRow();


  if (lastRow < 2) {
    return [];
  }


  const lastColumn =
    Math.max(
      2,
      sheet.getLastColumn()
    );


  const data =
    sheet
      .getRange(
        2,
        1,
        lastRow - 1,
        lastColumn
      )
      .getValues();


  return data

    .filter(function(row) {

      return String(
        row[0] || ''
      ).trim() !== '';

    })

    .map(function(row) {

      return {

        category:
          String(
            row[0] || ''
          ).trim(),

        icon:
          String(
            row[1] || '🛒'
          ).trim() || '🛒'

      };

    });

}


/* =========================================================
   ADD CATEGORY
========================================================= */

function addCategory(
  category,
  icon
) {

  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName(
        'Settings'
      );


  if (!sheet) {

    return {

      success: false,

      message:
        'Settings sheet not found.'

    };

  }


  category =
    String(
      category || ''
    ).trim();


  icon =
    String(
      icon || '🛒'
    ).trim();


  if (!category) {

    return {

      success: false,

      message:
        'Please enter a category name.'

    };

  }


  if (!icon) {
    icon = '🛒';
  }


  /*
     Duplicate category check
  */

  const categories =
    getCategories();


  const duplicate =
    categories.some(
      function(existing) {

        return String(
          existing || ''
        )
          .trim()
          .toLowerCase() ===
        category.toLowerCase();

      }
    );


  if (duplicate) {

    return {

      success: false,

      message:
        'Category "' +
        category +
        '" already exists.'

    };

  }


  /*
     Save category and icon
  */

  sheet.appendRow([

    category,

    icon

  ]);


  return {

    success: true,

    categories:
      getCategories(),

    categoryData:
      getCategoryData(),

    items:
      getItems()

  };

}


/* =========================================================
   UPDATE CATEGORY
========================================================= */

function updateCategory(
  oldCategory,
  newCategory,
  newIcon
) {

  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName(
        'Settings'
      );


  if (!sheet) {

    return {

      success: false,

      message:
        'Settings sheet not found.'

    };

  }


  oldCategory =
    String(
      oldCategory || ''
    ).trim();


  newCategory =
    String(
      newCategory || ''
    ).trim();


  newIcon =
    String(
      newIcon || '🛒'
    ).trim();


  if (!newCategory) {

    return {

      success: false,

      message:
        'Category name cannot be empty.'

    };

  }


  if (!newIcon) {
    newIcon = '🛒';
  }


  const lastRow =
    sheet.getLastRow();


  if (lastRow < 2) {

    return {

      success: false,

      message:
        'No categories found.'

    };

  }


  const data =
    sheet
      .getRange(
        2,
        1,
        lastRow - 1,
        2
      )
      .getValues();


  /*
     Duplicate check
  */

  for (
    let i = 0;
    i < data.length;
    i++
  ) {

    const existing =
      String(
        data[i][0] || ''
      ).trim();


    if (
      existing.toLowerCase() ===
      newCategory.toLowerCase() &&

      existing.toLowerCase() !==
      oldCategory.toLowerCase()
    ) {

      return {

        success: false,

        message:
          'Category "' +
          newCategory +
          '" already exists.'

      };

    }

  }


  /*
     Find old category
  */

  for (
    let i = 0;
    i < data.length;
    i++
  ) {

    const existing =
      String(
        data[i][0] || ''
      ).trim();


    if (
      existing.toLowerCase() ===
      oldCategory.toLowerCase()
    ) {

      /*
         Update Settings
      */

      sheet
        .getRange(
          i + 2,
          1,
          1,
          2
        )
        .setValues([[
          newCategory,
          newIcon
        ]]);


      /*
         Update all shopping items
         belonging to old category
      */

      updateShoppingItemCategory(
        oldCategory,
        newCategory
      );


      return {

        success: true,

        categories:
          getCategories(),

        categoryData:
          getCategoryData(),

        items:
          getItems(),

        buyList:
          getNextBuy()

      };

    }

  }


  return {

    success: false,

    message:
      'Category "' +
      oldCategory +
      '" not found.'

  };

}


/* =========================================================
   UPDATE SHOPPING ITEM CATEGORY
========================================================= */

function updateShoppingItemCategory(
  oldCategory,
  newCategory
) {

  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName(
        'Shopping_List'
      );


  if (!sheet) {
    return;
  }


  const lastRow =
    sheet.getLastRow();


  if (lastRow < 2) {
    return;
  }


  /*
     Category = Column B
  */

  const range =
    sheet.getRange(
      2,
      2,
      lastRow - 1,
      1
    );


  const values =
    range.getValues();


  values.forEach(
    function(row) {

      if (
        String(
          row[0] || ''
        )
          .trim()
          .toLowerCase() ===
        String(
          oldCategory || ''
        )
          .trim()
          .toLowerCase()
      ) {

        row[0] =
          newCategory;

      }

    }
  );


  range.setValues(
    values
  );

}


/* =========================================================
   DELETE CATEGORY
========================================================= */

function deleteCategory(
  category
) {

  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getSheetByName(
        'Settings'
      );


  if (!sheet) {

    return {

      success: false,

      message:
        'Settings sheet not found.'

    };

  }


  const lastRow =
    sheet.getLastRow();


  if (lastRow < 2) {

    return {

      success: false,

      message:
        'No categories found.'

    };

  }


  const data =
    sheet
      .getRange(
        2,
        1,
        lastRow - 1,
        1
      )
      .getValues();


  for (
    let i = data.length - 1;
    i >= 0;
    i--
  ) {

    const existing =
      String(
        data[i][0] || ''
      ).trim();


    if (
      existing.toLowerCase() ===
      String(
        category || ''
      )
        .trim()
        .toLowerCase()
    ) {

      sheet.deleteRow(
        i + 2
      );


      return {

        success: true,

        categories:
          getCategories(),

        categoryData:
          getCategoryData(),

        items:
          getItems(),

        buyList:
          getNextBuy()

      };

    }

  }


  return {

    success: false,

    message:
      'Category "' +
      category +
      '" not found.'

  };

}

/* =========================================================
   GET SPREADSHEET URL
========================================================= */

function getSpreadsheetUrl() {

  const spreadsheet =
    SpreadsheetApp.getActiveSpreadsheet();


  if (!spreadsheet) {

    throw new Error(
      'Spreadsheet not found.'
    );

  }


  return spreadsheet.getUrl();

}