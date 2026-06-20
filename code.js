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
// PRODUCTS FETCHER - WITH CORRECT IMAGES
// =====================================================
function getProducts() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(PRODUCTS_SHEET);

  if (!sheet) sheet = ss.insertSheet(PRODUCTS_SHEET);

  let data = sheet.getDataRange().getValues();

  // Initialize if empty
  if (data.length <= 1) {
    sheet.clear();
    sheet.appendRow(['id', 'name', 'size', 'price', 'imageUrl', 'category']);

    const fiveGalImage = 'https://drive.google.com/thumbnail?id=16Q4iczzsGy-BaVGp0Ffb8WzOUDBYGITF&sz=w1000';
    const blueCapImage = 'https://drive.google.com/thumbnail?id=11rIFSxS9mw7Fz22xpEU-Uc4KSZChhfc1&sz=w1000';

    sheet.appendRow([1, '5 Gallon', '5 Liters', 45, fiveGalImage, 'gallon']);
    sheet.appendRow([2, '5 Gallon Blue', '5 Liters', 48, fiveGalImage, 'gallon']);
    sheet.appendRow([3, '1 Gallon', '1 Liter', 12, fiveGalImage, 'gallon']);
    sheet.appendRow([4, '3 Gallon', '3 Liters', 30, fiveGalImage, 'gallon']);
    sheet.appendRow([5, '20L Container', '20 Liters', 85, fiveGalImage, 'gallon']);
    
    sheet.appendRow([6, 'Blue Cap', 'Standard', 3, blueCapImage, 'cap']);
    sheet.appendRow([7, 'White Cap', 'Standard', 2.5, blueCapImage, 'cap']);

    console.info("✅ Products initialized with correct images");
  } 
  else {
    // Update images in existing data
    updateProductImages(sheet);
  }

  // Load current data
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

/**
 * Update images for existing products (runs once)
 */
function updateProductImages(sheet) {
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const nameCol = headers.indexOf('name');
  const imageCol = headers.indexOf('imageUrl');

  if (nameCol === -1 || imageCol === -1) return;

  const fiveGalImage = 'https://drive.google.com/thumbnail?id=16Q4iczzsGy-BaVGp0Ffb8WzOUDBYGITF&sz=w1000';
  const blueCapImage = 'https://drive.google.com/thumbnail?id=11rIFSxS9mw7Fz22xpEU-Uc4KSZChhfc1&sz=w1000';

  let updated = false;

  for (let i = 1; i < data.length; i++) {
    const name = data[i][nameCol];
    
    if (name === 'Blue Cap' || name === 'White Cap') {
      if (data[i][imageCol] !== blueCapImage) {
        sheet.getRange(i + 1, imageCol + 1).setValue(blueCapImage);
        updated = true;
      }
    } else {
      if (data[i][imageCol] !== fiveGalImage) {
        sheet.getRange(i + 1, imageCol + 1).setValue(fiveGalImage);
        updated = true;
      }
    }
  }

  if (updated) console.info("✅ Product images updated successfully");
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