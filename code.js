const SPREADSHEET_ID = '1IDsDllyQof8UmXGCjKWN4QDioWwL7IYFGrQfVjxObnY';
const PRODUCTS_SHEET = 'Products';
const SALES_SHEET = 'SalesLog';

// =====================================================
// WEB APP ENTRY
// =====================================================
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Gallon Sales Monitor')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// =====================================================
// PRODUCTS FETCHER
// =====================================================
function getProducts() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(PRODUCTS_SHEET);

  if (!sheet) sheet = ss.insertSheet(PRODUCTS_SHEET);

  let data = sheet.getDataRange().getValues();

  // =====================================================
  // INIT DEFAULT DATA IF EMPTY
  // =====================================================
  if (data.length <= 1) {
    sheet.clear();

    sheet.appendRow(['id', 'name', 'size', 'price', 'imageUrl', 'category']);

    // FIXED: Use Google Drive thumbnail link (most reliable for Apps Script)
    const yourImage =
      'https://drive.google.com/thumbnail?id=16Q4iczzsGy-BaVGp0Ffb8WzOUDBYGITF&sz=w1000';

    sheet.appendRow([1, '5 Gallon', '5 Liters', 45, yourImage, 'gallon']);
    sheet.appendRow([2, '5 Gallon Blue', '5 Liters', 48, yourImage, 'gallon']);
    sheet.appendRow([3, '1 Gallon', '1 Liter', 12, yourImage, 'gallon']);
    sheet.appendRow([4, '3 Gallon', '3 Liters', 30, yourImage, 'gallon']);
    sheet.appendRow([5, '20L Container', '20 Liters', 85, yourImage, 'gallon']);
    sheet.appendRow([6, 'Blue Cap', 'Standard', 3, yourImage, 'cap']);
    sheet.appendRow([7, 'White Cap', 'Standard', 2.5, yourImage, 'cap']);
  }

  // Reload after initialization
  data = sheet.getDataRange().getValues();

  const headers = data[0];

  const getIndex = (name) => headers.indexOf(name);

  const products = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0]) continue;

    products.push({
      id: row[getIndex('id')],
      name: row[getIndex('name')],
      size: row[getIndex('size')],
      price: Number(row[getIndex('price')]),
      imageUrl: row[getIndex('imageUrl')],
      category: row[getIndex('category')]
    });
  }

  return products;
}

// =====================================================
// SAVE SALES
// =====================================================
function saveSale(cartObj) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

  let salesSheet = ss.getSheetByName(SALES_SHEET);

  if (!salesSheet) {
    salesSheet = ss.insertSheet(SALES_SHEET);
    salesSheet.appendRow(['Timestamp', 'Items', 'Total', 'Details']);
  }

  let total = 0;
  let details = [];

  Object.values(cartObj).forEach(item => {
    const itemTotal = item.price * item.qty;
    total += itemTotal;
    details.push(`${item.name} x${item.qty}`);
  });

  salesSheet.appendRow([
    new Date(),
    details.join(', '),
    total.toFixed(2),
    JSON.stringify(cartObj)
  ]);

  return {
    success: true,
    message: 'Sale saved successfully!'
  };
}