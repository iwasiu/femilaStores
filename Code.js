/**
 * E-COMMERCE WEB APP - SERVER SIDE
 * Spreadsheet: "eCommerceDB"
 * Root Folder: "E - COMMERCE"
 */

const ROOT_FOLDER_NAME = 'E - COMMERCE';
const SPREADSHEET_NAME = 'eCommerceDB';
const PAYSTACK_PUBLIC_KEY = 'pk_test_8b424c597215d7f8aca0c5b9b52e7d003661937c';
const PAYSTACK_SECRET_KEY = 'sk_test_aaa25436c9c566abbbc6681069f3fd6a78cc9f43';
const MY_CLIENT_DB_SHEET = 'myClientDB'; // or 'MyClientDB' — case doesn't matter now

const ADMIN_EMAIL = 'iwasiu460@gmail.com';
const ADMIN_PASSWORD = 'femi_12';
const ADMIN_WHATSAPP = '2348062642624'; // +234 806 264 2624 (no spaces, no plus)

// ==================== WEB APP ENTRY ====================
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('E-Commerce Store')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ==================== DATABASE HELPERS ====================

// Paste your actual ID here (from Step 1)
const SPREADSHEET_ID = '1cxayPMVk7w9Ub7LZ81Z_PShPfC4qyiXjzbEUNKwYTeU';

function getSpreadsheet_() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    return ss;
  } catch (err) {
    throw new Error(
      'Cannot open eCommerceDB by ID "' + SPREADSHEET_ID + '". ' +
      'Verify: (1) the ID is correct, (2) the web app runs as the account that owns the file, ' +
      '(3) you redeployed after editing. Original error: ' + err.message
    );
  }
}

// function getSheet_(name) {
//   const ss = getSpreadsheet_();
//   let sheet = ss.getSheetByName(name);
//   if (!sheet) {
//     sheet = ss.insertSheet(name);
//     const headers = {
//       idAndURL: ['KEY', 'VALUE'],
//       productDB: ['SN', 'EMAIL ADDRESS', 'WHATSAPP NO.', 'CATEGORY', 'PRODUCT NAME',
//                   'PRODUCT DESCRIPTIONS', 'PRODUCT PRICE', 'IMAGE 1 ID ADDRESS',
//                   'IMAGE 2 ID ADDRESS', 'IMAGE 3 ID ADDRESS', 'DATE'],
//       paymentDB: ['SN', 'REFERENCE', 'EMAIL', 'PRODUCT CODE', 'PRODUCT NAME',
//                   'AMOUNT (KOBO)', 'CURRENCY', 'STATUS', 'CHANNEL', 'PAID AT',
//                   'CREATED AT', 'PAYSTACK ID', 'GATEWAY RESPONSE'],   
//       clientDB: ['SN', 'USER NAME', 'EMAIL ADDRESS', 'PASSWORD',
//                  'BANK NAME', 'ACCOUNT NO.', 'WHATSAPP NO.'],
//       myClientDB: ['SN', 'USER NAME', 'EMAIL ADDRESS','PERMISSION.' ], 
//       categoryDB: ['SN', 'CATEGORY']
//     };
//     if (headers[name]) sheet.appendRow(headers[name]);
//   }
//   return sheet;
// }

function getSheet_(name) {
  const ss = getSpreadsheet_();

  // ---- Case-insensitive lookup: try exact first, then scan ----
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    const wanted = String(name).toLowerCase();
    const all = ss.getSheets();
    for (let i = 0; i < all.length; i++) {
      if (all[i].getName().toLowerCase() === wanted) {
        sheet = all[i];
        break;
      }
    }
  }

  if (!sheet) {
    sheet = ss.insertSheet(name);
    const headers = {
      idAndURL:    ['KEY', 'VALUE'],
      productDB:   ['SN', 'EMAIL ADDRESS', 'WHATSAPP NO.', 'CATEGORY', 'PRODUCT ID',
                    'PRODUCT NAME', 'PRODUCT DESCRIPTIONS', 'PRODUCT PRICE',
                    'IMAGE 1 ID ADDRESS', 'IMAGE 2 ID ADDRESS', 'IMAGE 3 ID ADDRESS', 'QTY','DATE'],
      soldProductDB:   ['SN', 'EMAIL ADDRESS', 'WHATSAPP NO.', 'CATEGORY', 'PRODUCT ID',
                    'PRODUCT NAME', 'PRODUCT DESCRIPTIONS', 'PRODUCT PRICE',
                    'IMAGE 1 ID ADDRESS', 'IMAGE 2 ID ADDRESS', 'IMAGE 3 ID ADDRESS',
                    'QTY BOUGHT','SOLD AT', 'REFERENCE'], 
      paymentDB:   ['SN', 'REFERENCE', 'EMAIL', 'PRODUCT CODE', 'PRODUCT NAME',
                    'AMOUNT (KOBO)', 'CURRENCY', 'STATUS', 'CHANNEL', 'PAID AT',
                    'CREATED AT', 'PAYSTACK ID', 'GATEWAY RESPONSE'],
      clientDB:    ['SN', 'USER NAME', 'EMAIL ADDRESS', 'PASSWORD',
                    'BANK NAME', 'ACCOUNT NO.', 'WHATSAPP NO.'],
      myClientDB:  ['SN', 'USER NAME', 'EMAIL ADDRESS', 'PERMISSION'],
      categoryDB:  ['SN', 'CATEGORY']
    };
    if (headers[name]) sheet.appendRow(headers[name]);
  }
  return sheet;
}

// Ensure required sheets and root folder exist on first run
function setupDatabase() {
  getSheet_('idAndURL');
  getSheet_('productDB');
  getSheet_('soldProductDB');
  getSheet_('clientDB');
  getSheet_('categoryDB');
  getSheet_('paymentDB');
  getSheet_('myClientDB');
  getRootFolder_();
  return 'Setup complete';
}

function getRootFolder_() {
  const folders = DriveApp.getFoldersByName(ROOT_FOLDER_NAME);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(ROOT_FOLDER_NAME);
}

function getClientFolder_(email) {
  const root = getRootFolder_();
  const safeName = email.replace(/[^a-zA-Z0-9@._-]/g, '_');
  const folders = root.getFoldersByName(safeName);
  if (folders.hasNext()) return folders.next();
  return root.createFolder(safeName);
}

// ==================== CLIENT (ACCOUNT) ====================
function createClient(userData) {
  // ---- Existing: clientDB check + insert ----
  const clientSheet = getSheet_('clientDB');
  const clientData = clientSheet.getDataRange().getValues();

  for (let i = 1; i < clientData.length; i++) {
    if (String(clientData[i][2]).toLowerCase() === userData.email.toLowerCase()) {
      return { success: false, message: 'Email already registered.' };
    }
  }

  clientSheet.appendRow([
    clientData.length,
    userData.username,
    userData.email,
    userData.password,
    '', '', ''
  ]);

  // ---- NEW: also insert into MyClientDB with default PERMISSION = Client ----
  const mySheet = getSheet_('myClientDB');
  const myData = mySheet.getDataRange().getValues();

  // Avoid duplicates (defensive — clientDB check already passed)
  let alreadyInMy = false;
  for (let i = 1; i < myData.length; i++) {
    if (String(myData[i][2]).toLowerCase() === userData.email.toLowerCase()) {
      alreadyInMy = true;
      break;
    }
  }

  if (!alreadyInMy) {
    mySheet.appendRow([
      myData.length,        // SN (next row index)
      userData.username,
      userData.email,
      'NO'              // default PERMISSION
    ]);
  }

  // ---- Folder creation (existing) ----
  getClientFolder_(userData.email);

  return { success: true, message: 'Account created.' };
}

/**
 * Validates a client's email + password against clientDB, then reads the
 * client's PERMISSION from myClientDB (case-insensitive sheet lookup).
 * Returns { success, username, email, bankName, accountNo, whatsappNo, permission }.
 */
function validateClientPassword(email, password) {
  const targetEmail = String(email || '').trim().toLowerCase();
  if (!targetEmail || !password) {
    return { success: false, message: 'Email and password required.' };
  }

  // ---- 1. Check clientDB ----
  let clientInfo = null;
  try {
    const clientSheet = getSheet_('clientDB');
    const lastRow = clientSheet.getLastRow();
    if (lastRow >= 2) {
      const data = clientSheet.getRange(2, 1, lastRow - 1, 7).getValues();
      for (let i = 0; i < data.length; i++) {
        const rowEmail = String(data[i][2] || '').trim().toLowerCase();
        const rowPass  = String(data[i][3] || '');
        if (rowEmail === targetEmail && rowPass === String(password)) {
          clientInfo = {
            username:   String(data[i][1] || ''),
            email:      String(data[i][2] || ''),
            bankName:   String(data[i][4] || ''),
            accountNo:  String(data[i][5] || ''),
            whatsappNo: String(data[i][6] || '')
          };
          break;
        }
      }
    }
  } catch (err) {
    Logger.log('validateClientPassword: clientDB read failed — ' + err.message);
    return { success: false, message: 'Server error. Try again.' };
  }

  if (!clientInfo) {
    return { success: false, message: 'Invalid email or password.' };
  }

  // ---- 2. Read PERMISSION from myClientDB (case-insensitive) ----
  let permission = 'NO';
  try {
    const mySheet = getExistingSheet_(MY_CLIENT_DB_SHEET);
    if (mySheet) {
      const myLast = mySheet.getLastRow();
      if (myLast >= 2) {
        const myData = mySheet.getRange(2, 1, myLast - 1, 4).getValues();
        for (let j = 0; j < myData.length; j++) {
          if (String(myData[j][2] || '').trim().toLowerCase() === targetEmail) {
            permission = String(myData[j][3] || 'NO').trim().toUpperCase();
            break;
          }
        }
      }
    }
    // If mySheet is null, permission stays 'NO' — fail-safe
  } catch (err) {
    Logger.log('validateClientPassword: myClientDB read failed — ' + err.message);
    permission = 'NO'; // fail-safe
  }

  return {
    success: true,
    username:   clientInfo.username,
    email:      clientInfo.email,
    bankName:   clientInfo.bankName,
    accountNo:  clientInfo.accountNo,
    whatsappNo: clientInfo.whatsappNo,
    permission: permission
  };
}

function updateClientPaymentInfo(email, bankName, accountNo, whatsappNo) {
  const sheet = getSheet_('clientDB');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][2]).toLowerCase() === email.toLowerCase()) {
      sheet.getRange(i + 1, 5).setValue(bankName);
      sheet.getRange(i + 1, 6).setValue(accountNo);
      sheet.getRange(i + 1, 7).setValue(whatsappNo);
      return { success: true };
    }
  }
  return { success: false, message: 'Client not found.' };
}

// ==================== CATEGORIES ====================
function getCategories() {
  const sheet = getSheet_('categoryDB');
  const data = sheet.getDataRange().getValues();
  const cats = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][1]) cats.push(String(data[i][1]));
  }
  return cats;
}

function addCategory(name) {
  if (!name || !name.trim()) return { success: false };
  const sheet = getSheet_('categoryDB');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][1]).toLowerCase() === name.trim().toLowerCase()) {
      return { success: true, existed: true };
    }
  }
  sheet.appendRow([data.length, name.trim()]);
  return { success: true, existed: false };
}

// ==================== PRODUCTS ====================
function addProduct(productData) {
  // ⚠️ Enforce permission server-side
  const caller = String(productData.email || '').trim().toLowerCase();
  let permission = 'NO';

  const mySheet = getExistingSheet_(MY_CLIENT_DB_SHEET);
  if (!mySheet) {
    return { success: false, message: 'Permissions sheet missing. Contact admin.' };
  }

  const myLast = mySheet.getLastRow();
  if (myLast >= 2) {
    const myData = mySheet.getRange(2, 1, myLast - 1, 4).getValues();
    for (let j = 0; j < myData.length; j++) {
      if (String(myData[j][2]).toLowerCase() === caller) {
        permission = String(myData[j][3] || 'NO').trim().toUpperCase();
        break;
      }
    }
  }

  if (permission !== 'YES') {
    return { success: false, message: 'Your account is not permitted to add products.' };
  }

  try {
    const clientFolder = getClientFolder_(productData.email);
    const imageUrls = [];

    for (let i = 0; i < 3; i++) {
      const b64 = productData.images[i];
      if (!b64) { imageUrls.push(''); continue; }
      const parts = b64.split(',');
      const contentType = parts[0].match(/:(.*?);/)[1];
      const bytes = Utilities.base64Decode(parts[1]);
      if (bytes.length > 2 * 1024 * 1024) {
        return { success: false, message: 'Image ' + (i + 1) + ' exceeds 2MB.' };
      }
      const blob = Utilities.newBlob(bytes, contentType,
        'prod_' + Date.now() + '_' + i + '.' + contentType.split('/')[1]);
      const file = clientFolder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      imageUrls.push('https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1000');
    }

    const sheet = getSheet_('productDB');

    const existingIds = new Set();
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const idCol = sheet.getRange(2, 5, lastRow - 1, 1).getValues();
      idCol.forEach(r => {
        const v = String(r[0] || '').trim();
        if (v) existingIds.add(v);
      });
    }

    const productId = generateUniqueProductId_(existingIds);

    const qtyValue = productData.qty === '' || productData.qty == null
      ? 0
      : Math.max(0, Math.floor(Number(productData.qty)) || 0);

    sheet.appendRow([
      lastRow,                                 // A: SN
      productData.email,                       // B: EMAIL ADDRESS
      productData.whatsapp,                    // C: WHATSAPP NO.
      productData.category,                    // D: CATEGORY
      productId,                               // E: PRODUCT ID
      productData.name,                        // F: PRODUCT NAME
      productData.description,                 // G: PRODUCT DESCRIPTIONS
      Number(productData.price),               // H: PRODUCT PRICE
      imageUrls[0],                            // I: IMAGE 1
      imageUrls[1],                            // J: IMAGE 2
      imageUrls[2],                            // K: IMAGE 3
      qtyValue,                                // L: QTY               ← NEW
      new Date()                               // M: DATE              (shifted)
    ]);

    // sheet.appendRow([
    //   lastRow,
    //   productData.email,
    //   productData.whatsapp,
    //   productData.category,
    //   productId,
    //   productData.name,
    //   productData.description,
    //   Number(productData.price),
    //   imageUrls[0],
    //   imageUrls[1],
    //   imageUrls[2],
    //   new Date()
    // ]);

    return { success: true, message: 'Product added.' };
  } catch (err) {
    Logger.log('addProduct error: ' + err.message + '\n' + err.stack);
    return { success: false, message: err.toString() };
  }
}

function getExistingSheet_(name) {
  const ss = getSpreadsheet_();
  const wanted = String(name).toLowerCase();
  const all = ss.getSheets();
  for (let i = 0; i < all.length; i++) {
    if (all[i].getName().toLowerCase() === wanted) {
      return all[i];
    }
  }
  return null;
}

function getAllProducts() {
  const sheet = getSheet_('productDB');
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  // 12 columns now (was 11)
  const data = sheet.getRange(2, 1, lastRow - 1, 12).getValues();

  return data.map(function(row) {
    return {
      id:          String(row[0] || ''),
      email:       String(row[1] || ''),
      whatsapp:    String(row[2] || ''),
      category:    String(row[3] || ''),
      productId:   String(row[4] || ''),
      name:        String(row[5] || ''),
      description: String(row[6] || ''),
      price:       String(row[7] || '0'),
      image1:      toThumbnail_(row[8]),
      image2:      toThumbnail_(row[9]),
      image3:      toThumbnail_(row[10]),
      qty:         Number(row[11] || 0),       
      date:        String(row[12] || '')
    };
  });
}

function getProductsByCategory(category) {
  return getAllProducts().filter(function(p) {
    return p.category === category;
  });
}

// function getRandomHomeProducts() {
//   const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
//   const sheet = ss.getSheetByName('productDB');
//   const lastRow = sheet.getLastRow();
//   Logger.log('Direct: lastRow=' + lastRow);

//   if (lastRow < 2) return [];

//   const data = sheet.getRange(2, 1, lastRow - 1, 12).getValues();  // 12 now
//   Logger.log('Direct: read ' + data.length + ' rows');

//   const all = data.map(function(row) {
//     return {
//       id:          String(row[0] || ''),
//       email:       String(row[1] || ''),
//       whatsapp:    String(row[2] || ''),
//       category:    String(row[3] || ''),
//       productId:   String(row[4] || ''),   // ← NEW
//       name:        String(row[5] || ''),   // ← shifted
//       description: String(row[6] || ''),
//       price:       String(row[7] || '0'),
//       image1:      toThumbnail_(row[8]),
//       image2:      toThumbnail_(row[9]),
//       image3:      toThumbnail_(row[10]),
//       date:        String(row[11] || '')
//     };
//   });

//   const byCat = {};
//   all.forEach(function(p) {
//     const k = p.category || 'general';
//     if (!byCat[k]) byCat[k] = [];
//     byCat[k].push(p);
//   });

//   const result = Object.keys(byCat).map(function(k) {
//     const arr = byCat[k];
//     return arr[Math.floor(Math.random() * arr.length)];
//   });

//   Logger.log('Direct: returning ' + result.length + ' picks');
//   return result;
// }

function getRandomHomeProducts() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('productDB');
  const lastRow = sheet.getLastRow();
  Logger.log('Direct: lastRow=' + lastRow);

  if (lastRow < 2) return [];

  const data = sheet.getRange(2, 1, lastRow - 1, 13).getValues();  // 13 cols now
  Logger.log('Direct: read ' + data.length + ' rows');

  const all = data.map(function(row) {
    return {
      id:          String(row[0] || ''),
      email:       String(row[1] || ''),
      whatsapp:    String(row[2] || ''),
      category:    String(row[3] || ''),
      productId:   String(row[4] || ''),
      name:        String(row[5] || ''),
      description: String(row[6] || ''),
      price:       String(row[7] || '0'),
      image1:      toThumbnail_(row[8]),
      image2:      toThumbnail_(row[9]),
      image3:      toThumbnail_(row[10]),
      qty:         Number(row[11] || 0), 
      date:        String(row[12] || '') 
    };
  });

  Logger.log('Direct: mapped ' + all.length + ' products');

  // One random pick per category
  const byCat = {};
  all.forEach(function(p) {
    const k = p.category || 'general';
    if (!byCat[k]) byCat[k] = [];
    byCat[k].push(p);
  });

  const result = Object.keys(byCat).map(function(k) {
    const arr = byCat[k];
    return arr[Math.floor(Math.random() * arr.length)];
  });

  Logger.log('Direct: returning ' + result.length + ' picks');
  return result;
}

/**
 * Converts any Drive image URL to a thumbnail URL that renders in <img>.
 * Handles:
 *   - https://drive.google.com/uc?export=view&id=FILEID
 *   - https://drive.google.com/uc?id=FILEID
 *   - https://drive.google.com/file/d/FILEID/view?...
 *   - https://drive.google.com/open?id=FILEID
 *   - https://lh3.googleusercontent.com/d/FILEID (already OK, kept as-is)
 * Returns '' if no file ID can be extracted.
 */
function toThumbnail_(url) {
  if (!url) return '';
  const s = String(url).trim();
  if (!s) return '';

  // Already a thumbnail or lh3 URL — keep as-is
  if (s.indexOf('/thumbnail') !== -1) return s;
  if (s.indexOf('lh3.googleusercontent.com') !== -1) return s;

  // Extract file ID from common patterns
  let fileId = '';

  // ?id=FILEID  or  &id=FILEID
  const idMatch = s.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (idMatch) fileId = idMatch[1];

  // /file/d/FILEID/
  if (!fileId) {
    const dMatch = s.match(/\/file\/d\/([a-zA-Z0-9_-]+)/);
    if (dMatch) fileId = dMatch[1];
  }

  // /d/FILEID/  (also matches /d/e/...)
  if (!fileId) {
    const plainMatch = s.match(/\/d\/([a-zA-Z0-9_-]+)/);
    if (plainMatch) fileId = plainMatch[1];
  }

  if (!fileId) {
    Logger.log('toThumbnail_: could not extract ID from "' + s + '"');
    return s; // return original — client has onerror fallback
  }

  // Use thumbnail endpoint — serves real image bytes, public if file shared
  return 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w1000';
}

// ==================== CONFIG FOR CLIENT ====================
function getAppConfig() {
  return { paystackPublicKey: PAYSTACK_PUBLIC_KEY };
}

/**
 * ONE-TIME MIGRATION:
 * Inserts a PRODUCT ID column between CATEGORY (col D) and PRODUCT NAME (col E).
 * Backfills 6-digit codes for existing rows.
 * Safe to re-run — detects the new layout and exits.
 */
function migrateAddProductIdColumn() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('productDB');
  if (!sheet) throw new Error('productDB sheet not found');

  const headerRow = sheet.getRange(1, 1, 1, 12).getValues()[0];
  const currentE = String(headerRow[4] || '').trim().toUpperCase();

  if (currentE === 'PRODUCT ID') {
    Logger.log('✅ Migration already applied — PRODUCT ID is in column E.');
    return;
  }

  Logger.log('Migration: current headers =', headerRow.slice(0, 11));

  // Shift columns E..K → F..L (insert blank column at E)
  sheet.insertColumnBefore(5);

  // Set the new header
  sheet.getRange(1, 5).setValue('PRODUCT ID');

  // Verify final headers
  const finalHeaders = sheet.getRange(1, 1, 1, 12).getValues()[0];
  Logger.log('Migration: new headers =', finalHeaders);

  // Backfill 6-digit codes for existing data rows
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    Logger.log('No data rows to backfill.');
    return;
  }

  const existingIds = new Set();
  // First pass: gather any already-present IDs (in case of partial run)
  const idCol = sheet.getRange(2, 5, lastRow - 1, 1).getValues();
  idCol.forEach(row => {
    const v = String(row[0] || '').trim();
    if (v) existingIds.add(v);
  });

  // Second pass: assign codes to empty cells
  const newIds = [];
  for (let i = 0; i < idCol.length; i++) {
    const current = String(idCol[i][0] || '').trim();
    if (current) {
      newIds.push([current]);
      continue;
    }
    let code = '';
    let attempts = 0;
    do {
      code = generateUniqueProductId_(existingIds);
      attempts++;
      if (attempts > 100) throw new Error('Could not generate unique ID after 100 attempts');
    } while (!code);
    existingIds.add(code);
    newIds.push([code]);
  }

  sheet.getRange(2, 5, newIds.length, 1).setValues(newIds);
  Logger.log('Migration complete. Backfilled ' + newIds.length + ' rows.');
}

/**
 * Generates a unique 6-digit code not already in `usedSet`.
 * Purely random — no pattern, no collisions.
 */
function generateUniqueProductId_(usedSet) {
  const set = usedSet || new Set();
  for (let i = 0; i < 200; i++) {
    const code = String(Math.floor(100000 + Math.random() * 900000));
    if (!set.has(code)) return code;
  }
  throw new Error('generateUniqueProductId_: exhausted attempts');
}

/**
 * Called from the client BEFORE opening the Paystack popup.
 * Acquires lock, verifies the product still exists in productDB.
 * Returns the product data so the client can confirm amount.
 */
// function beginCheckout(productId, email) {
//   const lock = LockService.getScriptLock();
//   try {
//     lock.waitLock(15000); // 15 seconds max wait
//   } catch (e) {
//     return { ok: false, reason: 'lock_timeout', message: 'System busy. Try again.' };
//   }

//   try {
//     if (!productId) return { ok: false, reason: 'no_product_id' };

//     const sheet = getSheet_('productDB');
//     const lastRow = sheet.getLastRow();
//     if (lastRow < 2) return { ok: false, reason: 'sold_out' };

//     const data = sheet.getRange(2, 1, lastRow - 1, 12).getValues();

//     // Product ID is column E (index 4)
//     for (let i = 0; i < data.length; i++) {
//       const row = data[i];
//       const rowProductId = String(row[4] || '').trim();
//       if (rowProductId === String(productId).trim()) {
//         return {
//           ok: true,
//           product: {
//             productId: rowProductId,
//             name: String(row[5] || ''),
//             price: String(row[7] || '0'),
//             email: String(row[1] || ''),
//             category: String(row[3] || '')
//           }
//         };
//       }
//     }

//     return { ok: false, reason: 'sold_out', message: 'Product is no longer available.' };
//   } catch (err) {
//     Logger.log('beginCheckout error: ' + err.message);
//     return { ok: false, reason: 'server_error', message: err.message };
//   } finally {
//     lock.releaseLock();
//   }
// }

/**
 * Called from the client BEFORE opening the Paystack popup.
 * - Acquires lock
 * - Verifies product exists in productDB
 * - Verifies requested quantity <= stock qty
 * - Returns the amount to charge (unit price × qty, in kobo)
 */
// function beginCheckout(productId, email, qtyToBuy) {
//   const lock = LockService.getScriptLock();
//   try {
//     lock.waitLock(15000);
//   } catch (e) {
//     return { ok: false, reason: 'lock_timeout', message: 'System busy. Try again.' };
//   }

//   try {
//     if (!productId) return { ok: false, reason: 'no_product_id' };

//     const qty = Math.max(1, Math.floor(Number(qtyToBuy) || 1));

//     const sheet = getSheet_('productDB');
//     const lastRow = sheet.getLastRow();
//     if (lastRow < 2) return { ok: false, reason: 'sold_out' };

//     const data = sheet.getRange(2, 1, lastRow - 1, 13).getValues();

//     for (let i = 0; i < data.length; i++) {
//       const row = data[i];
//       const rowProductId = String(row[4] || '').trim();
//       if (rowProductId !== String(productId).trim()) continue;

//       const stockQty  = Number(row[11] || 0);          // column L = QTY
//       const unitPrice = Number(row[7] || 0);           // column H = PRICE
//       const amountKobo = Math.round(unitPrice * qty * 100); // kobo (×100)

//       if (stockQty <= 0) {
//         return { ok: false, reason: 'sold_out', message: 'This product is out of stock.' };
//       }
//       if (qty > stockQty) {
//         return {
//           ok: false,
//           reason: 'insufficient_stock',
//           message: 'Only ' + stockQty + ' unit(s) available. You asked for ' + qty + '.'
//         };
//       }

//       return {
//         ok: true,
//         product: {
//           productId: rowProductId,
//           name:      String(row[5] || ''),
//           price:     String(row[7] || '0'),
//           email:     String(row[1] || ''),
//           category:  String(row[3] || ''),
//           stockQty:  stockQty,
//           qtyToBuy:  qty,
//           unitPrice: unitPrice,
//           amountKobo: amountKobo,
//           amountNGN: unitPrice * qty
//         }
//       };
//     }

//     return { ok: false, reason: 'sold_out', message: 'Product is no longer available.' };
//   } catch (err) {
//     Logger.log('beginCheckout error: ' + err.message);
//     return { ok: false, reason: 'server_error', message: err.message };
//   } finally {
//     lock.releaseLock();
//   }
// }

function beginCheckout(productId, email, qtyToBuy) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
  } catch (e) {
    return { ok: false, reason: 'lock_timeout', message: 'System busy. Try again.' };
  }

  try {
    if (!productId) return { ok: false, reason: 'no_product_id' };

    const qty = Math.max(1, Math.floor(Number(qtyToBuy) || 1));

    const sheet = getSheet_('productDB');
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { ok: false, reason: 'sold_out' };

    const data = sheet.getRange(2, 1, lastRow - 1, 13).getValues();

    for (let i = 0; i < data.length; i++) {
      const row = data[i];
      const rowProductId = String(row[4] || '').trim();
      if (rowProductId !== String(productId).trim()) continue;

      const stockQty   = Number(row[11] || 0);              // column L = QTY
      const unitPrice  = Number(row[7] || 0);               // column H = PRICE
      const amountKobo = Math.round(unitPrice * qty * 100); // ← multiplied, in kobo

      if (stockQty <= 0) {
        return { ok: false, reason: 'sold_out', message: 'This product is out of stock.' };
      }
      if (qty > stockQty) {
        return {
          ok: false,
          reason: 'insufficient_stock',
          message: 'Only ' + stockQty + ' unit(s) available. You asked for ' + qty + '.'
        };
      }

      return {
        ok: true,
        product: {
          productId:  rowProductId,
          name:       String(row[5] || ''),
          price:      String(row[7] || '0'),
          email:      String(row[1] || ''),
          category:   String(row[3] || ''),
          stockQty:   stockQty,
          qtyToBuy:   qty,
          unitPrice:  unitPrice,
          amountKobo: amountKobo,           // ← returned to client
          amountNGN:  unitPrice * qty
        }
      };
    }

    return { ok: false, reason: 'sold_out', message: 'Product is no longer available.' };
  } catch (err) {
    Logger.log('beginCheckout error: ' + err.message);
    return { ok: false, reason: 'server_error', message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Lightweight stock check — does NOT compute amount.
 * Returns { ok: true, stockQty, unitPrice } on success.
 */
function verifyStockOnly(productId, qtyToBuy) {
  try {
    if (!productId) return { ok: false, message: 'Missing product ID.' };

    const qty = Math.max(1, Math.floor(Number(qtyToBuy) || 1));

    const sheet = getSheet_('productDB');
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { ok: false, message: 'No products available.' };

    const data = sheet.getRange(2, 1, lastRow - 1, 13).getValues();

    for (let i = 0; i < data.length; i++) {
      const row = data[i];
      if (String(row[4] || '').trim() !== String(productId).trim()) continue;

      const stockQty  = Number(row[11] || 0);
      const unitPrice = Number(row[7] || 0);

      if (stockQty <= 0) {
        return { ok: false, message: 'This product is out of stock.' };
      }
      if (qty > stockQty) {
        return {
          ok: false,
          message: 'Only ' + stockQty + ' unit(s) available. You asked for ' + qty + '.'
        };
      }

      // Return the stock info — the caller can cross-check if needed,
      // but the AMOUNT comes from the client-side multiplication.
      return { ok: true, stockQty: stockQty, unitPrice: unitPrice };
    }

    return { ok: false, message: 'Product no longer available.' };
  } catch (err) {
    Logger.log('verifyStockOnly error: ' + err.message);
    return { ok: false, message: err.message };
  }
}

/**
 * Called from the client AFTER Paystack returns a reference.
 * 1. Verifies with Paystack (server-to-server)
 * 2. Writes to paymentDB
 * 3. Deletes product images from client folder
 * 4. Deletes product row from productDB + re-numbers SN
 */
function verifyAndFinalize(reference, productId, email, qtyToBuy) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
  } catch (e) {
    return { ok: false, message: 'System busy. Payment may have succeeded — contact support with reference: ' + reference };
  }

  try {
    if (!reference || !productId) {
      return { ok: false, message: 'Missing reference or product ID.' };
    }

    // ---- 1. Verify with Paystack ----
    const verifyUrl = 'https://api.paystack.co/transaction/verify/' +
      encodeURIComponent(reference);

    const verifyResp = UrlFetchApp.fetch(verifyUrl, {
      method: 'get',
      headers: {
        'Authorization': 'Bearer ' + PAYSTACK_SECRET_KEY,
        'Content-Type': 'application/json'
      },
      muteHttpExceptions: true
    });

    const verifyCode = verifyResp.getResponseCode();
    const verifyBody = verifyResp.getContentText();
    let verifyJson;
    try { verifyJson = JSON.parse(verifyBody); }
    catch (e) { return { ok: false, message: 'Invalid Paystack response: ' + verifyBody }; }

    if (verifyCode !== 200 || !verifyJson.status || !verifyJson.data) {
      return { ok: false, message: 'Verification failed: ' + (verifyJson.message || 'unknown') };
    }

    const tx = verifyJson.data;
    const paystackStatus = String(tx.status || '').toLowerCase();
    const paystackAmountKobo = Number(tx.amount || 0);

    // ---- 2. Confirm product still exists + amount matches ----
    const sheet = getSheet_('productDB');
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return { ok: false, message: 'Product no longer exists. Payment reference: ' + reference };
    }

    const data = sheet.getRange(2, 1, lastRow - 1, 12).getValues();
    let productRowIndex = -1;
    let productRow = null;

    for (let i = 0; i < data.length; i++) {
      if (String(data[i][4] || '').trim() === String(productId).trim()) {
        productRowIndex = i + 2;
        productRow = data[i];
        break;
      }
    }

    if (productRowIndex < 0) {
      return { ok: false, message: 'Product already sold or removed. Payment reference: ' + reference };
    }

    // const expectedAmountKobo = Math.round(Number(productRow[7] || 0) * 100);
    // if (paystackAmountKobo !== expectedAmountKobo) {
    //   return { ok: false, message: 'Amount mismatch: paid ' + paystackAmountKobo +
    //     ' kobo, expected ' + expectedAmountKobo + ' kobo. Reference: ' + reference };
    // }

    const qtyBought     = Math.max(1, Math.floor(Number(qtyToBuy) || 1));
    const unitPrice     = Number(productRow[7] || 0);
    const expectedAmountKobo = Math.round(unitPrice * qtyBought * 100);
    if (paystackAmountKobo !== expectedAmountKobo) {
      return { ok: false, message: 'Amount mismatch: paid ' + paystackAmountKobo +
        ' kobo, expected ' + expectedAmountKobo + ' kobo. Reference: ' + reference };
    }

    // Optional: decrement stock by qtyBought instead of deleting the whole row
    // See "Stock handling" below for the two options


    if (paystackStatus !== 'success') {
      return { ok: false, message: 'Payment status is "' + paystackStatus + '", not success. Reference: ' + reference };
    }

    // ---- 3. Write to paymentDB ----
    const paySheet = setupPaymentDB_();
    const payLastRow = paySheet.getLastRow();
    paySheet.appendRow([
      payLastRow,
      String(tx.reference || reference),
      String(tx.customer && tx.customer.email || email || ''),
      String(productRow[4] || ''),
      String(productRow[5] || ''),
      paystackAmountKobo,
      String(tx.currency || 'NGN'),
      paystackStatus,
      String(tx.channel || ''),
      String(tx.paid_at || ''),
      String(tx.created_at || ''),
      String(tx.id || ''),
      String(tx.gateway_response || '')
    ]);

    // ---- 4. ARCHIVE full product record to soldProductDB ----
    // (Replaces the old image-deletion block. Images stay in Drive.)
    const soldSheet = getSheet_('soldProductDB');
    const soldLastRow = soldSheet.getLastRow();

    soldSheet.appendRow([
      soldLastRow,                                 // SN
      String(productRow[1] || ''),                 // EMAIL ADDRESS
      String(productRow[2] || ''),                 // WHATSAPP NO.
      String(productRow[3] || ''),                 // CATEGORY
      String(productRow[4] || ''),                 // PRODUCT ID
      String(productRow[5] || ''),                 // PRODUCT NAME
      String(productRow[6] || ''),                 // PRODUCT DESCRIPTIONS
      Number(productRow[7] || 0),                  // PRODUCT PRICE(unit price)
      String(productRow[8] || ''),                 // IMAGE 1 URL
      String(productRow[9] || ''),                 // IMAGE 2 URL
      String(productRow[10] || ''),                // IMAGE 3 URL
      qtyBought,                                 // ← QTY BOUGHT
      new Date(),                                  // SOLD AT
      String(tx.reference || reference)            // REFERENCE
    ]);

    // ---- 5. Delete product row + re-number SN in productDB ----
    // sheet.deleteRow(productRowIndex);

    // const newLastRow = sheet.getLastRow();
    // if (newLastRow >= 2) {
    //   const numRows = newLastRow - 1;
    //   const snValues = [];
    //   for (let i = 1; i <= numRows; i++) {
    //     snValues.push([i]);
    //   }
    //   sheet.getRange(2, 1, numRows, 1).setValues(snValues);
    // }

    // ---- 5. Decrement stock instead of deleting ----
    const newQty = Math.max(0, Number(productRow[11] || 0) - qtyBought);
    pSheet.getRange(rowIndex, 12).setValue(newQty);   // column L

    // If stock hits zero, optionally delete the row + re-number
    if (newQty === 0) {
      pSheet.deleteRow(rowIndex);
      const newLastRow = pSheet.getLastRow();
      if (newLastRow >= 2) {
        const numRows = newLastRow - 1;
        const snValues = [];
        for (let i = 1; i <= numRows; i++) snValues.push([i]);
        pSheet.getRange(2, 1, numRows, 1).setValues(snValues);
      }
    }

    return {
      ok: true,
      message: 'Payment confirmed. Product archived to soldProductDB.',
      reference: String(tx.reference || reference),
      amount: paystackAmountKobo,
      currency: String(tx.currency || 'NGN')
    };

  } catch (err) {
    Logger.log('verifyAndFinalize error: ' + err.message + '\n' + err.stack);
    return { ok: false, message: 'Finalize error: ' + err.message + '. Reference: ' + reference };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Validates admin credentials. Returns success only for the configured admin.
 */
function adminValidate(email, password) {
  if (!email || !password) {
    return { success: false, message: 'Email and password required.' };
  }
  if (String(email).trim().toLowerCase() !== ADMIN_EMAIL.toLowerCase()) {
    return { success: false, message: 'Invalid credentials.' };
  }
  if (String(password) !== ADMIN_PASSWORD) {
    return { success: false, message: 'Invalid credentials.' };
  }
  return { success: true };
}

/**
 * Returns all clients from myClientDB as an array of objects.
 * Only callable after admin validation (client still enforces the gate).
 */
function adminGetClients() {
  const sheet = getSheet_('myClientDB');
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const data = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
  return data.map(function(row, i) {
    return {
      sn: i + 1,                                   // re-numbered by position, not raw SN
      username: String(row[1] || ''),
      email: String(row[2] || ''),
      permission: String(row[3] || 'NO')
    };
  });
}

/**
 * Updates the PERMISSION for a given email in myClientDB.
 * Accepts 'YES' / 'NO' (case-insensitive). Writes canonical uppercase.
 * Uses case-insensitive sheet lookup, no auto-create.
 */
function adminSetPermission(email, permission) {
  const targetEmail = String(email || '').trim().toLowerCase();
  if (!targetEmail) {
    return { success: false, message: 'Email required.' };
  }

  const normalized = String(permission || '').trim().toUpperCase();
  const allowed = ['YES', 'NO'];
  if (allowed.indexOf(normalized) === -1) {
    return { success: false, message: 'Invalid permission value.' };
  }

  const sheet = getExistingSheet_(MY_CLIENT_DB_SHEET);
  if (!sheet) {
    return { success: false, message: 'myClientDB sheet not found.' };
  }

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return { success: false, message: 'No clients found.' };
  }

  const data = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][2] || '').trim().toLowerCase() === targetEmail) {
      sheet.getRange(i + 2, 4).setValue(normalized);
      return { success: true, message: 'Permission updated to ' + normalized + '.' };
    }
  }
  return { success: false, message: 'Client not found in myClientDB.' };
}

/**
 * Validates a client's credentials and checks PERMISSION = YES.
 * On success, returns the list of categories that client has products in.
 */
function updateValidateClient(email, password) {
  const targetEmail = String(email || '').trim().toLowerCase();
  if (!targetEmail || !password) {
    return { success: false, message: 'Email and password required.' };
  }

  // Step 1: verify credentials in clientDB
  let clientInfo = null;
  try {
    const clientSheet = getSheet_('clientDB');
    const lastRow = clientSheet.getLastRow();
    if (lastRow >= 2) {
      const data = clientSheet.getRange(2, 1, lastRow - 1, 7).getValues();
      for (let i = 0; i < data.length; i++) {
        const rowEmail = String(data[i][2] || '').trim().toLowerCase();
        const rowPass  = String(data[i][3] || '');
        if (rowEmail === targetEmail && rowPass === String(password)) {
          clientInfo = { username: String(data[i][1] || ''), email: String(data[i][2] || '') };
          break;
        }
      }
    }
  } catch (err) {
    return { success: false, message: 'Server error reading clientDB.' };
  }

  if (!clientInfo) {
    return { success: false, message: 'Invalid email or password.' };
  }

  // Step 2: PERMISSION must be YES
  let permission = 'NO';
  try {
    const mySheet = getExistingSheet_('myClientDB');
    if (mySheet) {
      const myLast = mySheet.getLastRow();
      if (myLast >= 2) {
        const myData = mySheet.getRange(2, 1, myLast - 1, 4).getValues();
        for (let j = 0; j < myData.length; j++) {
          if (String(myData[j][2] || '').trim().toLowerCase() === targetEmail) {
            permission = String(myData[j][3] || 'NO').trim().toUpperCase();
            break;
          }
        }
      }
    }
  } catch (e) {
    permission = 'NO';
  }

  if (permission !== 'YES') {
    return { success: false, message: 'Your account is not permitted to update products.' };
  }

  // Step 3: categories the client has products in
  const categoriesInUse = [];
  try {
    const pSheet = getSheet_('productDB');
    const pLast = pSheet.getLastRow();
    if (pLast >= 2) {
      const pData = pSheet.getRange(2, 1, pLast - 1, 12).getValues();
      const seen = new Set();
      pData.forEach(function(r) {
        if (String(r[1] || '').trim().toLowerCase() === targetEmail) {
          const cat = String(r[3] || '').trim();
          if (cat && !seen.has(cat)) {
            seen.add(cat);
            categoriesInUse.push(cat);
          }
        }
      });
    }
  } catch (e) {
    Logger.log('updateValidateClient category scan error: ' + e.message);
  }

  return {
    success: true,
    username: clientInfo.username,
    email: clientInfo.email,
    categories: categoriesInUse
  };
}

/**
 * Returns all product summaries (id, name, image URLs, description)
 * matching (email, category) in productDB.
 */
function getProductsForClientCategory(email, category) {
  const targetEmail = String(email || '').trim().toLowerCase();
  const targetCat   = String(category || '').trim();

  const pSheet = getSheet_('productDB');
  const pLast = pSheet.getLastRow();
  if (pLast < 2) return [];

  const data = pSheet.getRange(2, 1, pLast - 1, 13).getValues();
  const out = [];
  data.forEach(function(r, i) {
    if (String(r[1] || '').trim().toLowerCase() !== targetEmail) return;
    if (String(r[3] || '').trim() !== targetCat) return;

    out.push({
      rowIndex: i + 2,
      productId: String(r[4] || ''),
      name: String(r[5] || ''),
      description: String(r[6] || ''),
      price: Number(r[7] || 0),
      image1: toThumbnail_(r[8]),
      image2: toThumbnail_(r[9]),
      image3: toThumbnail_(r[10]),
      qty: Number(r[11] || 0)     
    });
  });
  return out;
}

function getAllCategories() {
  return getCategories(); // existing helper
}

/**
 * Updates a product in productDB by PRODUCT ID.
 *
 * productData:
 *   email           — client email (ownership + permission check)
 *   productId       — the product being edited (identity key)
 *   newName         — '' / undefined = keep; non-empty = rename
 *   newDescription  — '' / undefined = keep; non-empty = change description
 *   newPrice        — null / undefined = keep; number = set price
 *   images: {       // each slot:
 *     //   undefined  → no change
 *     //   ''         → clear
 *     //   "base64..." → replace with new upload
 *     image1, image2, image3
 *   }
 */
function updateProduct(productData) {
  // ---- Permission gate ----
  const targetEmail = String(productData.email || '').trim().toLowerCase();
  let permission = 'NO';

  try {
    const mySheet = getExistingSheet_('myClientDB');
    if (mySheet) {
      const myLast = mySheet.getLastRow();
      if (myLast >= 2) {
        const myData = mySheet.getRange(2, 1, myLast - 1, 4).getValues();
        for (let j = 0; j < myData.length; j++) {
          if (String(myData[j][2] || '').trim().toLowerCase() === targetEmail) {
            permission = String(myData[j][3] || 'NO').trim().toUpperCase();
            break;
          }
        }
      }
    }
  } catch (e) { permission = 'NO'; }

  if (permission !== 'YES') {
    return { success: false, message: 'Your account is not permitted to update products.' };
  }

  // try {
  //   // ---- Locate the product row (email + productId ownership check) ----
  //   const pSheet = getSheet_('productDB');
  //   const pLast = pSheet.getLastRow();
  //   if (pLast < 2) return { success: false, message: 'No products found.' };

  //   const data = pSheet.getRange(2, 1, pLast - 1, 12).getValues();

  //   let rowIndex = -1;
  //   for (let i = 0; i < data.length; i++) {
  //     const rowPid = String(data[i][4] || '').trim();
  //     const rowEmail = String(data[i][1] || '').trim().toLowerCase();
  //     if (rowPid === String(productData.productId).trim() &&
  //         rowEmail === targetEmail) {
  //       rowIndex = i + 2;
  //       break;
  //     }
  //   }

  //   if (rowIndex < 0) {
  //     return { success: false, message: 'Product not found or does not belong to you.' };
  //   }

  //   // ---- Field updates ----
  //   // Name (col F)
  //   if (productData.newName !== undefined && String(productData.newName).trim()) {
  //     pSheet.getRange(rowIndex, 6).setValue(String(productData.newName).trim());
  //   }

  //   // Description (col G)
  //   if (productData.newDescription !== undefined && String(productData.newDescription).trim()) {
  //     pSheet.getRange(rowIndex, 7).setValue(String(productData.newDescription).trim());
  //   }

  //   // Price (col H) — only when a number was provided
  //   if (productData.newPrice !== undefined &&
  //       productData.newPrice !== null &&
  //       productData.newPrice !== '') {
  //     const num = Number(productData.newPrice);
  //     if (isNaN(num) || num < 0) {
  //       return { success: false, message: 'Invalid price value.' };
  //     }
  //     pSheet.getRange(rowIndex, 8).setValue(num);
  //   }

  //   // ---- Image slots (unchanged behavior) ----
  //   const clientFolder = getClientFolder_(targetEmail);

  //   function processImageSlot(slotKey, colIndex) {
  //     const val = productData.images ? productData.images[slotKey] : undefined;
  //     if (val === undefined) return null;

  //     if (val === '') {
  //       pSheet.getRange(rowIndex, colIndex).setValue('');
  //       return 'cleared';
  //     }

  //     try {
  //       const parts = val.split(',');
  //       const contentType = parts[0].match(/:(.*?);/)[1];
  //       const bytes = Utilities.base64Decode(parts[1]);
  //       if (bytes.length > 2 * 1024 * 1024) return 'too_big';

  //       const blob = Utilities.newBlob(bytes, contentType,
  //         'prod_' + Date.now() + '_' + slotKey + '.' + contentType.split('/')[1]);
  //       const file = clientFolder.createFile(blob);
  //       file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  //       const url = 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1000';
  //       pSheet.getRange(rowIndex, colIndex).setValue(url);
  //       return 'replaced';
  //     } catch (e) {
  //       return 'error:' + e.message;
  //     }
  //   }

  //   const r1 = processImageSlot('image1', 9);
  //   const r2 = processImageSlot('image2', 10);
  //   const r3 = processImageSlot('image3', 11);

  //   if (r1 === 'too_big' || r2 === 'too_big' || r3 === 'too_big') {
  //     return { success: false, message: 'One of the new images exceeded 2MB.' };
  //   }

  //   return { success: true, message: 'Product updated.' };

  // } catch (err) {
  //   Logger.log('updateProduct error: ' + err.message + '\n' + err.stack);
  //   return { success: false, message: err.toString() };
  // }
  

  try {
    const pSheet = getSheet_('productDB');
    const pLast = pSheet.getLastRow();
    if (pLast < 2) return { success: false, message: 'No products found.' };
    const data = pSheet.getRange(2, 1, pLast - 1, 13).getValues();   // 13 now

    let rowIndex = -1;
    for (let i = 0; i < data.length; i++) {
      if (String(data[i][4] || '').trim() === String(productData.productId).trim() &&
          String(data[i][1] || '').trim().toLowerCase() === targetEmail) {
        rowIndex = i + 2;
        break;
      }
    }
    if (rowIndex < 0) return { success: false, message: 'Product not found or does not belong to you.' };

    // Name (col F = 6)
    if (productData.newName !== undefined && String(productData.newName).trim()) {
      pSheet.getRange(rowIndex, 6).setValue(String(productData.newName).trim());
    }
    // Description (col G = 7)
    if (productData.newDescription !== undefined && String(productData.newDescription).trim()) {
      pSheet.getRange(rowIndex, 7).setValue(String(productData.newDescription).trim());
    }
    // Price (col H = 8)
    if (productData.newPrice !== undefined && productData.newPrice !== null && productData.newPrice !== '') {
      const num = Number(productData.newPrice);
      if (isNaN(num) || num < 0) return { success: false, message: 'Invalid price value.' };
      pSheet.getRange(rowIndex, 8).setValue(num);
    }
    // QTY (col L = 12) — only if a value is provided
    if (productData.newQty !== undefined && productData.newQty !== null && productData.newQty !== '') {
      const q = Number(productData.newQty);
      if (isNaN(q) || q < 0) return { success: false, message: 'Invalid quantity value.' };
      pSheet.getRange(rowIndex, 12).setValue(Math.floor(q));
    }

    // Images (unchanged, columns I/J/K = 9/10/11)
    const clientFolder = getClientFolder_(targetEmail);
    function processImageSlot(slotKey, colIndex) {
      const val = productData.images ? productData.images[slotKey] : undefined;
      if (val === undefined) return null;
      if (val === '') { pSheet.getRange(rowIndex, colIndex).setValue(''); return 'cleared'; }
      try {
        const parts = val.split(',');
        const contentType = parts[0].match(/:(.*?);/)[1];
        const bytes = Utilities.base64Decode(parts[1]);
        if (bytes.length > 2 * 1024 * 1024) return 'too_big';
        const blob = Utilities.newBlob(bytes, contentType,
          'prod_' + Date.now() + '_' + slotKey + '.' + contentType.split('/')[1]);
        const file = clientFolder.createFile(blob);
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        const url = 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1000';
        pSheet.getRange(rowIndex, colIndex).setValue(url);
        return 'replaced';
      } catch (e) { return 'error:' + e.message; }
    }
    const r1 = processImageSlot('image1', 9);
    const r2 = processImageSlot('image2', 10);
    const r3 = processImageSlot('image3', 11);
    if (r1 === 'too_big' || r2 === 'too_big' || r3 === 'too_big') {
      return { success: false, message: 'One of the new images exceeded 2MB.' };
    }

    return { success: true, message: 'Product updated.' };
  } catch (err) {
    Logger.log('updateProduct error: ' + err.message);
    return { success: false, message: err.toString() };
  }

}

/**
 * Deletes a product from productDB by PRODUCT ID + email ownership.
 * Also archives a tombstone to soldProductDB (optional — comment out if not wanted).
 * Returns { success, message, productId, category } on success.
 */
function deleteProduct(productData) {
  const targetEmail = String(productData.email || '').trim().toLowerCase();
  const targetProductId = String(productData.productId || '').trim();

  if (!targetEmail || !targetProductId) {
    return { success: false, message: 'Missing email or product ID.' };
  }

  // ---- Permission gate (repeat server-side) ----
  let permission = 'NO';
  try {
    const mySheet = getExistingSheet_('myClientDB');
    if (mySheet) {
      const myLast = mySheet.getLastRow();
      if (myLast >= 2) {
        const myData = mySheet.getRange(2, 1, myLast - 1, 4).getValues();
        for (let j = 0; j < myData.length; j++) {
          if (String(myData[j][2] || '').trim().toLowerCase() === targetEmail) {
            permission = String(myData[j][3] || 'NO').trim().toUpperCase();
            break;
          }
        }
      }
    }
  } catch (e) { permission = 'NO'; }

  if (permission !== 'YES') {
    return { success: false, message: 'Your account is not permitted to delete products.' };
  }

  try {
    const pSheet = getSheet_('productDB');
    const pLast = pSheet.getLastRow();
    if (pLast < 2) return { success: false, message: 'No products found.' };

    const data = pSheet.getRange(2, 1, pLast - 1, 13).getValues();

    let rowIndex = -1;
    let row = null;
    for (let i = 0; i < data.length; i++) {
      if (String(data[i][4] || '').trim() === targetProductId &&
          String(data[i][1] || '').trim().toLowerCase() === targetEmail) {
        rowIndex = i + 2;
        row = data[i];
        break;
      }
    }

    if (rowIndex < 0) {
      return { success: false, message: 'Product not found or does not belong to you.' };
    }

    const deletedCategory = String(row[3] || '');
    const deletedName     = String(row[5] || '');

    // ---- Delete the row ----
    pSheet.deleteRow(rowIndex);

    // ---- Re-number SN column ----
    const newLastRow = pSheet.getLastRow();
    if (newLastRow >= 2) {
      const numRows = newLastRow - 1;
      const snValues = [];
      for (let i = 1; i <= numRows; i++) snValues.push([i]);
      pSheet.getRange(2, 1, numRows, 1).setValues(snValues);
    }

    // ---- Optional: archive tombstone to soldProductDB ----
    // (uncomment if you want a record of deletions)
    /*
    try {
      const soldSheet = getSheet_('soldProductDB');
      const soldLast = soldSheet.getLastRow();
      soldSheet.appendRow([
        soldLast,
        String(row[1] || ''),
        String(row[2] || ''),
        String(row[3] || ''),
        String(row[4] || ''),
        String(row[5] || ''),
        'DELETED BY USER',
        Number(row[7] || 0),
        String(row[8] || ''),
        String(row[9] || ''),
        String(row[10] || ''),
        0,
        new Date(),
        'DELETED'
      ]);
    } catch (e) { Logger.log('Archive tombstone failed: ' + e.message); }
    */

    return {
      success: true,
      message: 'Product deleted.',
      productId: targetProductId,
      category: deletedCategory,
      name: deletedName
    };
  } catch (err) {
    Logger.log('deleteProduct error: ' + err.message + '\n' + err.stack);
    return { success: false, message: err.toString() };
  }
}

function migrateAddQtyColumn() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName('productDB');
  if (!sheet) throw new Error('productDB sheet not found');

  const headerRow = sheet.getRange(1, 1, 1, 13).getValues()[0];
  const currentL = String(headerRow[11] || '').trim().toUpperCase();

  if (currentL === 'QTY') {
    Logger.log('✅ QTY column already exists at L.');
    return;
  }

  // If DATE is at column L (index 11), insert QTY before it
  const currentM = String(headerRow[12] || '').trim().toUpperCase();
  if (String(headerRow[11]).toUpperCase() === 'DATE') {
    sheet.insertColumnBefore(12);            // insert at L
    sheet.getRange(1, 12).setValue('QTY');   // L1 = QTY
    Logger.log('✅ Inserted QTY at L; DATE moved to M.');

    // Default all existing rows' QTY to 1 (safer than 0 — products presumably had stock)
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const numRows = lastRow - 1;
      const defaults = [];
      for (let i = 0; i < numRows; i++) defaults.push([1]);
      sheet.getRange(2, 12, numRows, 1).setValues(defaults);
      Logger.log('✅ Defaulted QTY = 1 for ' + numRows + ' existing products.');
    }
    return;
  }

  // Fallback: append QTY at the end
  const lastCol = sheet.getLastColumn();
  sheet.getRange(1, lastCol + 1).setValue('QTY');
  Logger.log('⚠️ DATE not found at L — appended QTY at column ' + (lastCol + 1));
}

function DIAG_getAllProducts() {
  const all = getAllProducts();
  Logger.log('getAllProducts returned: ' + all.length + ' products');

  if (all.length > 0) {
    Logger.log('First product: ' + JSON.stringify(all[0], null, 2));
    Logger.log('Last product: ' + JSON.stringify(all[all.length - 1], null, 2));
  }

  // Cross-check against the raw sheet
  const sheet = getSheet_('productDB');
  const lastRow = sheet.getLastRow();
  Logger.log('productDB lastRow: ' + lastRow);
  Logger.log('Expected product count (lastRow - 1): ' + (lastRow - 1));
}