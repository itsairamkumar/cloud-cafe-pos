/**
 * ============================================================================
 * ADVANCED RETAIL POS SYSTEM BY A SAIRAM KUMAR PATRO
 * ============================================================================
 * Protocol: REST-style JSON API via doGet(e) and doPost(e)
 * Security: Constant-time API key auth, authoritative server-side pricing/tax,
 *           formula-injection neutralization, prototype-safe maps, LockService
 * ============================================================================
 */

const SHEET_NAMES = {
  PRODUCTS: 'Products',
  SALES: 'Sales',
  SETTINGS: 'Settings',
  TRANSACTIONS: 'Transactions'
};

const HEADERS = {
  PRODUCTS: ['Barcode', 'Name', 'Category', 'Price', 'Stock', 'ImageURL', 'UpdatedAt'],
  SALES: [
    'SaleID',
    'Date',
    'Timestamp',
    'ItemsTotal',
    'DiscountPct',
    'TaxAmount',
    'TotalAmount',
    'PaymentMethod',
    'CashReceived',
    'ChangeDue',
    'Operator',
    'ItemsJSON'
  ],
  SETTINGS: ['Key', 'Value'],
  TRANSACTIONS: ['Timestamp', 'Barcode', 'Type', 'Qty', 'PreStock', 'PostStock', 'SaleID', 'Notes']
};

const DEFAULT_SETTINGS = [
  ['shop_name', 'Demo Shop'],
  ['currency', 'INR'],
  ['tax_rate', '5'],
  ['upi_id', ''],
  ['api_key', 'DEMO_POS_SECRET_123']
];

const ALLOWED_PAYMENT_METHODS = ['Cash', 'Card', 'UPI / Mobile'];
const LOCK_TIMEOUT_MS = 10000;
const MAX_PAYLOAD_BYTES = 100000;

/**
 * Handles HTTP GET requests.
 * Supports query parameters: action, apiKey, startDate, endDate, payload.
 */
function doGet(e) {
  try {
    const params = sanitizePlainObject((e && e.parameter) ? e.parameter : {});
    let payload = Object.create(null);

    if (params.payload) {
      if (String(params.payload).length > MAX_PAYLOAD_BYTES) {
        return jsonResponse({ success: false, message: 'Payload too large.' });
      }
      try {
        const parsed = JSON.parse(params.payload);
        if (!isPlainObject(parsed)) {
          return jsonResponse({ success: false, message: 'Payload must be a JSON object.' });
        }
        payload = sanitizePlainObject(parsed);
      } catch (parseErr) {
        return jsonResponse({
          success: false,
          message: 'Invalid JSON in payload query parameter.'
        });
      }
    }

    const request = mergeSafeObjects(params, payload);
    if (!request.action) {
      request.action = 'ping';
    }

    return routeRequest(request);
  } catch (err) {
    return jsonResponse({
      success: false,
      message: 'GET Error: ' + safeErrorMessage(err)
    });
  }
}

/**
 * Handles HTTP POST requests.
 * Supports Content-Type "application/json" and "text/plain" containing JSON strings.
 */
function doPost(e) {
  try {
    const params = sanitizePlainObject((e && e.parameter) ? e.parameter : {});
    let body = Object.create(null);

    if (e && e.postData && e.postData.contents) {
      const raw = String(e.postData.contents).trim();
      if (raw.length > MAX_PAYLOAD_BYTES) {
        return jsonResponse({ success: false, message: 'Request body exceeds maximum size.' });
      }
      if (raw.length > 0) {
        try {
          const parsed = JSON.parse(raw);
          if (!isPlainObject(parsed)) {
            return jsonResponse({ success: false, message: 'JSON request body must be an object.' });
          }
          body = sanitizePlainObject(parsed);
        } catch (parseErr) {
          return jsonResponse({
            success: false,
            message: 'Invalid JSON request body.'
          });
        }
      }
    }

    const request = mergeSafeObjects(params, body);
    if (!request.action) {
      return jsonResponse({
        success: false,
        message: 'Missing required "action" parameter.'
      });
    }

    return routeRequest(request);
  } catch (err) {
    return jsonResponse({
      success: false,
      message: 'POST Error: ' + safeErrorMessage(err)
    });
  }
}

/**
 * Central API action router with strict API key enforcement.
 */
function routeRequest(request) {
  const action = String(request.action || '').trim().toLowerCase();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const existingSettings = getSettingsMap(ss, true);
  const isInitialized = Boolean(ss.getSheetByName(SHEET_NAMES.PRODUCTS) && ss.getSheetByName(SHEET_NAMES.SETTINGS));

  if (action === 'ping' || action === 'health') {
    const authed = Boolean(existingSettings.api_key && isAuthorized(request, existingSettings));
    const response = {
      success: true,
      message: 'POS Apps Script API is online.',
      timestamp: new Date().toISOString(),
      initialized: isInitialized
    };
    if (authed) {
      response.spreadsheetName = ss.getName();
      response.settings = sanitizeSettingsForClient(existingSettings);
    }
    return jsonResponse(response);
  }

  if (action === 'setup') {
    // Enforce API key when database is already initialized with an api_key,
    // or against default key on first-time setup if provided/missing safely
    if (isInitialized && existingSettings.api_key && !isAuthorized(request, existingSettings)) {
      return jsonResponse({
        success: false,
        message: 'Unauthorized: Invalid or missing API key.'
      });
    }
    if (!isInitialized) {
      // Even before Settings exists, verify against default bootstrap key if caller sent one, or require default key
      const provided = String(request.apiKey || request.api_key || '').trim();
      if (provided && !constantTimeEquals(provided, 'DEMO_POS_SECRET_123')) {
        return jsonResponse({
          success: false,
          message: 'Unauthorized: Invalid bootstrap API key.'
        });
      }
    }
    return handleSetup(request);
  }

  // Enforce API key on all operational endpoints
  if (existingSettings.api_key && !isAuthorized(request, existingSettings)) {
    return jsonResponse({
      success: false,
      message: 'Unauthorized: Invalid or missing API key.'
    });
  }

  switch (action) {
    case 'get_data':
      return handleGetData();
    case 'checkout':
      return handleCheckout(request);
    case 'add_product':
      return handleAddProduct(request);
    case 'edit_product':
      return handleEditProduct(request);
    case 'delete_product':
      return handleDeleteProduct(request);
    case 'get_sales':
      return handleGetSales(request);
    case 'update_settings':
      return handleUpdateSettings(request);
    default:
      return jsonResponse({
        success: false,
        message: 'Unknown action: ' + action.slice(0, 40)
      });
  }
}

/**
 * Builds standard JSON ContentService response.
 */
function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Constant-time string comparison to avoid timing side-channels.
 */
function constantTimeEquals(a, b) {
  const strA = String(a || '');
  const strB = String(b || '');
  const maxLen = Math.max(strA.length, strB.length);
  let diff = strA.length ^ strB.length;
  for (let i = 0; i < maxLen; i++) {
    const codeA = i < strA.length ? strA.charCodeAt(i) : 0;
    const codeB = i < strB.length ? strB.charCodeAt(i) : 0;
    diff |= codeA ^ codeB;
  }
  return diff === 0;
}

/**
 * Checks request apiKey against Settings.api_key.
 */
function isAuthorized(request, settingsMap) {
  const configuredKey = String(settingsMap.api_key || '').trim();
  if (!configuredKey) return true;
  const providedKey = String(request.apiKey || request.api_key || '').trim();
  if (!providedKey) return false;
  return constantTimeEquals(providedKey, configuredKey);
}

/**
 * Strips sensitive keys (api_key) before returning settings in read payloads.
 */
function sanitizeSettingsForClient(settingsMap) {
  const copy = Object.assign({}, settingsMap);
  delete copy.api_key;
  return copy;
}

/**
 * Ensures all 4 sheets exist with proper headers and seeds demo items if Products is empty.
 * Action: "setup"
 */
function handleSetup(request) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(LOCK_TIMEOUT_MS)) {
    return jsonResponse({
      success: false,
      message: 'Server busy. Could not acquire lock within 10 seconds.'
    });
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const reset = Boolean(request && request.reset === true);
    const nowIso = new Date().toISOString();

    const productsSheet = ensureSheet(ss, SHEET_NAMES.PRODUCTS, HEADERS.PRODUCTS);
    const salesSheet = ensureSheet(ss, SHEET_NAMES.SALES, HEADERS.SALES);
    const settingsSheet = ensureSheet(ss, SHEET_NAMES.SETTINGS, HEADERS.SETTINGS);
    const transactionsSheet = ensureSheet(ss, SHEET_NAMES.TRANSACTIONS, HEADERS.TRANSACTIONS);

    // Format Barcode & ID columns as plain text
    productsSheet.getRange('A:A').setNumberFormat('@');
    transactionsSheet.getRange('B:B').setNumberFormat('@');
    salesSheet.getRange('A:B').setNumberFormat('@');

    if (reset) {
      clearSheetDataRows(productsSheet);
      clearSheetDataRows(salesSheet);
      clearSheetDataRows(transactionsSheet);
      clearSheetDataRows(settingsSheet);
    }

    // Seed default Settings if missing
    const currentSettings = getSettingsMap(ss, false);
    const missingSettings = [];
    for (let i = 0; i < DEFAULT_SETTINGS.length; i++) {
      const key = DEFAULT_SETTINGS[i][0];
      const val = DEFAULT_SETTINGS[i][1];
      if (!Object.prototype.hasOwnProperty.call(currentSettings, key)) {
        missingSettings.push([key, val]);
      }
    }
    if (missingSettings.length > 0) {
      const startRow = settingsSheet.getLastRow() + 1;
      settingsSheet.getRange(startRow, 1, missingSettings.length, 2).setValues(missingSettings);
    }

    // Seed 20 demo items if Products is empty
    let seededCount = 0;
    if (productsSheet.getLastRow() <= 1) {
      const demoRows = [];
      const txRows = [];
      for (let i = 1; i <= 20; i++) {
        const barcode = String(100000 + i);
        const name = 'Item ' + i;
        demoRows.push([barcode, name, 'General', 500, 20, '', nowIso]);
        txRows.push([nowIso, barcode, 'INITIAL_STOCK', 20, 0, 20, 'SETUP', 'Initial demo seed']);
      }
      productsSheet.getRange(2, 1, demoRows.length, HEADERS.PRODUCTS.length).setValues(demoRows);
      productsSheet.getRange(2, 1, demoRows.length, 1).setNumberFormat('@');

      const txStart = transactionsSheet.getLastRow() + 1;
      transactionsSheet.getRange(txStart, 1, txRows.length, HEADERS.TRANSACTIONS.length).setValues(txRows);
      transactionsSheet.getRange(txStart, 2, txRows.length, 1).setNumberFormat('@');
      seededCount = demoRows.length;
    }

    SpreadsheetApp.flush();

    const finalSettings = getSettingsMap(ss, false);
    const products = readAllProducts(productsSheet);

    return jsonResponse({
      success: true,
      message: seededCount > 0
        ? 'Database initialized and seeded with ' + seededCount + ' demo products.'
        : 'Database verified. All sheets and headers are ready.',
      seededProducts: seededCount,
      settings: sanitizeSettingsForClient(finalSettings),
      products: products,
      timestamp: nowIso
    });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Retrieves settings, all products, and Today's Dashboard summary metrics.
 * Action: "get_data"
 */
function handleGetData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const productsSheet = ss.getSheetByName(SHEET_NAMES.PRODUCTS);
  const salesSheet = ss.getSheetByName(SHEET_NAMES.SALES);
  const settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);

  if (!productsSheet || !salesSheet || !settingsSheet) {
    return jsonResponse({
      success: false,
      needsSetup: true,
      message: 'Database sheets are not initialized yet. Run setup first.'
    });
  }

  const settings = getSettingsMap(ss, false);
  const products = readAllProducts(productsSheet);
  const tz = ss.getSpreadsheetTimeZone();
  const allSales = readAllSales(salesSheet, tz, settings);

  const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');

  let todayRevenue = 0;
  let todayItemsSold = 0;
  let todayTransactions = 0;

  const hourlyBuckets = [];
  for (let h = 0; h < 24; h++) {
    hourlyBuckets.push({ hour: h, revenue: 0, count: 0 });
  }

  for (let i = 0; i < allSales.length; i++) {
    const sale = allSales[i];
    if (sale.date === todayStr) {
      todayRevenue += Number(sale.totalAmount || 0);
      todayTransactions += 1;

      const items = Array.isArray(sale.items) ? sale.items : [];
      for (let j = 0; j < items.length; j++) {
        todayItemsSold += Number(items[j].qty || 0);
      }

      const saleDateObj = sale.timestamp ? new Date(sale.timestamp) : null;
      if (saleDateObj && !isNaN(saleDateObj.getTime())) {
        const hourIdx = Number(Utilities.formatDate(saleDateObj, tz, 'H'));
        if (hourIdx >= 0 && hourIdx < 24) {
          hourlyBuckets[hourIdx].revenue += Number(sale.totalAmount || 0);
          hourlyBuckets[hourIdx].count += 1;
        }
      }
    }
  }

  const lowStockProducts = products.filter(function (p) {
    return Number(p.stock) < 5;
  });

  const sortedSales = allSales.slice().sort(function (a, b) {
    const ta = a.timestamp ? new Date(a.timestamp).getTime() : 0;
    const tb = b.timestamp ? new Date(b.timestamp).getTime() : 0;
    return (isNaN(tb) ? 0 : tb) - (isNaN(ta) ? 0 : ta);
  });
  const recentSales = sortedSales.slice(0, 10);

  return jsonResponse({
    success: true,
    message: 'Data loaded successfully.',
    timestamp: new Date().toISOString(),
    settings: sanitizeSettingsForClient(settings),
    products: products,
    sales: sortedSales.slice(0, 500),
    dashboard: {
      todayDate: todayStr,
      todayRevenue: roundCurrency(todayRevenue),
      todayItemsSold: todayItemsSold,
      todayTransactions: todayTransactions,
      lowStockCount: lowStockProducts.length,
      lowStockProducts: lowStockProducts,
      recentSales: recentSales,
      hourlySales: hourlyBuckets
    }
  });
}

/**
 * Concurrency-safe, price-authoritative, idempotent checkout endpoint.
 * Action: "checkout"
 */
function handleCheckout(request) {
  const rawItems = request.items;
  if (!Array.isArray(rawItems) || rawItems.length === 0 || rawItems.length > 500) {
    return jsonResponse({
      success: false,
      message: 'Cart is empty or exceeds maximum line items.'
    });
  }

  // Merge duplicate barcodes using a prototype-safe dictionary and enforce integer quantities
  const mergedMap = Object.create(null);
  for (let i = 0; i < rawItems.length; i++) {
    const entry = rawItems[i];
    if (!isPlainObject(entry)) {
      return jsonResponse({ success: false, message: 'Invalid cart item entry.' });
    }
    const barcode = validateBarcode(entry.barcode);
    const qty = Number(entry.qty);

    if (!barcode || !isFinite(qty) || qty <= 0 || Math.floor(qty) !== qty || qty > 100000) {
      return jsonResponse({
        success: false,
        message: 'Invalid cart item payload (valid barcode and positive integer qty required).'
      });
    }

    if (!mergedMap[barcode]) {
      mergedMap[barcode] = { barcode: barcode, qty: 0 };
    }
    mergedMap[barcode].qty += qty;
  }
  const cartItems = Object.keys(mergedMap).map(function (k) { return mergedMap[k]; });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(LOCK_TIMEOUT_MS)) {
    return jsonResponse({
      success: false,
      message: 'Checkout busy: could not acquire inventory lock within 10 seconds. Please retry.'
    });
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const productsSheet = ss.getSheetByName(SHEET_NAMES.PRODUCTS);
    const salesSheet = ss.getSheetByName(SHEET_NAMES.SALES);
    const transactionsSheet = ss.getSheetByName(SHEET_NAMES.TRANSACTIONS) ||
      ensureSheet(ss, SHEET_NAMES.TRANSACTIONS, HEADERS.TRANSACTIONS);

    if (!productsSheet || !salesSheet) {
      return jsonResponse({
        success: false,
        message: 'Database not initialized. Run setup first.'
      });
    }

    const tz = ss.getSpreadsheetTimeZone();
    const now = new Date();
    const nowIso = now.toISOString();
    const dateStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
    const settings = getSettingsMap(ss, false);

    // Optional idempotency check for offline queue retries
    const clientSaleId = sanitizeIdentifier(request.clientSaleId || '');
    if (clientSaleId) {
      const existingSale = findSaleByClientId(transactionsSheet, salesSheet, tz, settings, clientSaleId);
      if (existingSale) {
        return jsonResponse({
          success: true,
          deduplicated: true,
          message: 'Sale already processed.',
          saleId: existingSale.saleId,
          timestamp: existingSale.timestamp,
          receipt: existingSale,
          products: readAllProducts(productsSheet)
        });
      }
    }

    // Load all products for atomic validation
    const lastRow = productsSheet.getLastRow();
    const productRows = lastRow > 1
      ? productsSheet.getRange(2, 1, lastRow - 1, HEADERS.PRODUCTS.length).getValues()
      : [];

    const productIndexByBarcode = Object.create(null);
    for (let r = 0; r < productRows.length; r++) {
      const b = String(productRows[r][0]).trim();
      if (b) {
        productIndexByBarcode[b] = {
          rowNumber: r + 2,
          barcode: b,
          name: String(productRows[r][1]),
          category: String(productRows[r][2]),
          price: Number(productRows[r][3]),
          stock: Number(productRows[r][4])
        };
      }
    }

    // Step 1: Validate every item BEFORE any mutation using authoritative server price
    let itemsTotal = 0;
    const validatedLines = [];

    for (let i = 0; i < cartItems.length; i++) {
      const reqItem = cartItems[i];
      const prod = productIndexByBarcode[reqItem.barcode];

      if (!prod) {
        return jsonResponse({
          success: false,
          message: 'Product not found for barcode: ' + reqItem.barcode
        });
      }

      if (prod.stock < reqItem.qty) {
        return jsonResponse({
          success: false,
          message: 'Insufficient stock for ' + prod.name + ' (Available: ' + prod.stock + ')'
        });
      }

      // Security: Always charge authoritative price stored in Products sheet
      const unitPrice = roundCurrency(Math.max(0, Number(prod.price || 0)));
      const lineTotal = roundCurrency(unitPrice * reqItem.qty);
      itemsTotal += lineTotal;

      validatedLines.push({
        rowNumber: prod.rowNumber,
        barcode: prod.barcode,
        name: prod.name,
        category: prod.category,
        qty: reqItem.qty,
        price: unitPrice,
        lineTotal: lineTotal,
        preStock: prod.stock,
        postStock: prod.stock - reqItem.qty
      });
    }

    itemsTotal = roundCurrency(itemsTotal);
    const rawDiscount = Number(request.discountPct || 0);
    if (!isFinite(rawDiscount) || rawDiscount < 0 || rawDiscount > 100) {
      return jsonResponse({
        success: false,
        message: 'Discount percentage must be between 0 and 100.'
      });
    }
    const discountPct = clampNumber(rawDiscount, 0, 100);

    // Security: Always use authoritative tax_rate configured in Settings sheet
    const taxPct = clampNumber(Number(settings.tax_rate !== undefined ? settings.tax_rate : 5), 0, 100);

    const discountAmount = roundCurrency(itemsTotal * (discountPct / 100));
    const discountedSubtotal = roundCurrency(Math.max(0, itemsTotal - discountAmount));
    const taxAmount = roundCurrency(discountedSubtotal * (taxPct / 100));
    const totalAmount = roundCurrency(discountedSubtotal + taxAmount);

    const paymentMethod = normalizePaymentMethod(request.paymentMethod);
    let cashReceived = request.cashReceived !== undefined && request.cashReceived !== ''
      ? Number(request.cashReceived)
      : totalAmount;
    let changeDue = 0;

    if (paymentMethod === 'Cash') {
      if (!isFinite(cashReceived) || cashReceived < 0) {
        return jsonResponse({
          success: false,
          message: 'Invalid cash received amount.'
        });
      }
      if (cashReceived + 0.001 < totalAmount) {
        return jsonResponse({
          success: false,
          message: 'Insufficient cash received for total amount (' + totalAmount + ').'
        });
      }
      cashReceived = roundCurrency(cashReceived);
      changeDue = roundCurrency(Math.max(0, cashReceived - totalAmount));
    } else {
      cashReceived = totalAmount;
      changeDue = 0;
    }

    const operator = sanitizeSheetText(request.operator || 'Admin', 60) || 'Admin';

    // Step 2: Generate unique Sale ID (POS-YYYYMMDD-XXXX)
    const saleId = generateUniqueSaleId(salesSheet, now, tz);

    // Step 3: Deduct stock row by row in Products sheet and prepare Transactions log
    const txRows = [];
    const clientRefNote = clientSaleId ? ' [ref:' + clientSaleId + ']' : '';
    for (let i = 0; i < validatedLines.length; i++) {
      const line = validatedLines[i];
      productsSheet.getRange(line.rowNumber, 5).setValue(line.postStock);
      productsSheet.getRange(line.rowNumber, 7).setValue(nowIso);

      txRows.push([
        nowIso,
        line.barcode,
        'SALE',
        -line.qty,
        line.preStock,
        line.postStock,
        saleId,
        sanitizeSheetText('Sold via ' + paymentMethod + ' by ' + operator + clientRefNote, 200)
      ]);
    }

    // Step 4: Log stock deductions in Transactions sheet
    if (txRows.length > 0) {
      const txStart = transactionsSheet.getLastRow() + 1;
      transactionsSheet.getRange(txStart, 1, txRows.length, HEADERS.TRANSACTIONS.length).setValues(txRows);
      transactionsSheet.getRange(txStart, 2, txRows.length, 1).setNumberFormat('@');
    }

    // Step 5: Append record to Sales sheet
    const receiptItems = validatedLines.map(function (l) {
      return {
        barcode: l.barcode,
        name: l.name,
        category: l.category,
        qty: l.qty,
        price: l.price,
        total: l.lineTotal
      };
    });

    const itemsJson = JSON.stringify(receiptItems);
    const saleRow = [
      saleId,
      dateStr,
      nowIso,
      itemsTotal,
      discountPct,
      taxAmount,
      totalAmount,
      paymentMethod,
      cashReceived,
      changeDue,
      operator,
      itemsJson
    ];
    const nextSaleRow = salesSheet.getLastRow() + 1;
    salesSheet.getRange(nextSaleRow, 1, 1, HEADERS.SALES.length).setValues([saleRow]);
    salesSheet.getRange(nextSaleRow, 1, 1, 2).setNumberFormat('@');

    SpreadsheetApp.flush();

    const receipt = {
      saleId: saleId,
      date: dateStr,
      timestamp: nowIso,
      shopName: settings.shop_name || 'Demo Shop',
      currency: settings.currency || 'INR',
      operator: operator,
      paymentMethod: paymentMethod,
      items: receiptItems,
      itemsTotal: itemsTotal,
      discountPct: discountPct,
      discountAmount: discountAmount,
      taxPct: taxPct,
      taxAmount: taxAmount,
      totalAmount: totalAmount,
      cashReceived: cashReceived,
      changeDue: changeDue
    };

    return jsonResponse({
      success: true,
      message: 'Sale completed successfully.',
      saleId: saleId,
      timestamp: nowIso,
      receipt: receipt,
      products: readAllProducts(productsSheet)
    });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Adds a new product after verifying barcode uniqueness.
 * Action: "add_product"
 */
function handleAddProduct(request) {
  const product = isPlainObject(request.product) ? request.product : request;
  const barcode = validateBarcode(product.barcode);
  const name = sanitizeSheetText(product.name, 120);
  const category = sanitizeSheetText(product.category || 'General', 60) || 'General';
  const price = Number(product.price);
  const stock = Number(product.stock);
  const imageUrl = sanitizeImageUrl(product.imageUrl);

  if (!barcode || !name) {
    return jsonResponse({ success: false, message: 'Valid Barcode and Product Name are required.' });
  }
  if (!isFinite(price) || price < 0 || price > 100000000) {
    return jsonResponse({ success: false, message: 'Price must be a valid non-negative number.' });
  }
  if (!isFinite(stock) || stock < 0 || Math.floor(stock) !== stock || stock > 10000000) {
    return jsonResponse({ success: false, message: 'Stock must be a valid non-negative whole number.' });
  }
  if (product.imageUrl && String(product.imageUrl).trim() !== '' && !imageUrl) {
    return jsonResponse({ success: false, message: 'ImageURL must be a valid http(s) URL.' });
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(LOCK_TIMEOUT_MS)) {
    return jsonResponse({ success: false, message: 'Server busy. Please retry.' });
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const productsSheet = ss.getSheetByName(SHEET_NAMES.PRODUCTS);
    const transactionsSheet = ss.getSheetByName(SHEET_NAMES.TRANSACTIONS) ||
      ensureSheet(ss, SHEET_NAMES.TRANSACTIONS, HEADERS.TRANSACTIONS);

    if (!productsSheet) {
      return jsonResponse({ success: false, message: 'Products sheet not found. Run setup first.' });
    }

    const existing = readAllProducts(productsSheet);
    for (let i = 0; i < existing.length; i++) {
      if (existing[i].barcode === barcode) {
        return jsonResponse({
          success: false,
          message: 'A product with barcode "' + barcode + '" already exists.'
        });
      }
    }

    const nowIso = new Date().toISOString();
    const nextRow = productsSheet.getLastRow() + 1;
    productsSheet.getRange(nextRow, 1, 1, HEADERS.PRODUCTS.length).setValues([
      [barcode, name, category, roundCurrency(price), Math.floor(stock), imageUrl, nowIso]
    ]);
    productsSheet.getRange(nextRow, 1).setNumberFormat('@');

    const txRow = transactionsSheet.getLastRow() + 1;
    transactionsSheet.getRange(txRow, 1, 1, HEADERS.TRANSACTIONS.length).setValues([
      [nowIso, barcode, 'ADD_PRODUCT', Math.floor(stock), 0, Math.floor(stock), 'INV', sanitizeSheetText('Added product: ' + name, 200)]
    ]);
    transactionsSheet.getRange(txRow, 2).setNumberFormat('@');

    SpreadsheetApp.flush();

    return jsonResponse({
      success: true,
      message: 'Product "' + name + '" added.',
      product: {
        barcode: barcode,
        name: name,
        category: category,
        price: roundCurrency(price),
        stock: Math.floor(stock),
        imageUrl: imageUrl,
        updatedAt: nowIso
      },
      products: readAllProducts(productsSheet)
    });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Updates an existing product by originalBarcode (or barcode).
 * Action: "edit_product"
 */
function handleEditProduct(request) {
  const product = isPlainObject(request.product) ? request.product : request;
  const originalBarcode = validateBarcode(request.originalBarcode || product.originalBarcode || product.barcode);
  const newBarcode = validateBarcode(product.barcode || originalBarcode);
  const name = sanitizeSheetText(product.name, 120);
  const category = sanitizeSheetText(product.category || 'General', 60) || 'General';
  const price = Number(product.price);
  const stock = Number(product.stock);
  const hasImageUrl = Object.prototype.hasOwnProperty.call(product, 'imageUrl') && product.imageUrl !== undefined;
  const parsedImageUrl = hasImageUrl ? sanitizeImageUrl(product.imageUrl) : '';

  if (!originalBarcode || !newBarcode || !name) {
    return jsonResponse({ success: false, message: 'Valid Barcode and Product Name are required.' });
  }
  if (!isFinite(price) || price < 0 || price > 100000000) {
    return jsonResponse({ success: false, message: 'Price must be a valid non-negative number.' });
  }
  if (!isFinite(stock) || stock < 0 || Math.floor(stock) !== stock || stock > 10000000) {
    return jsonResponse({ success: false, message: 'Stock must be a valid non-negative whole number.' });
  }
  if (hasImageUrl && String(product.imageUrl).trim() !== '' && !parsedImageUrl) {
    return jsonResponse({ success: false, message: 'ImageURL must be a valid http(s) URL.' });
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(LOCK_TIMEOUT_MS)) {
    return jsonResponse({ success: false, message: 'Server busy. Please retry.' });
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const productsSheet = ss.getSheetByName(SHEET_NAMES.PRODUCTS);
    const transactionsSheet = ss.getSheetByName(SHEET_NAMES.TRANSACTIONS) ||
      ensureSheet(ss, SHEET_NAMES.TRANSACTIONS, HEADERS.TRANSACTIONS);

    if (!productsSheet) {
      return jsonResponse({ success: false, message: 'Products sheet not found. Run setup first.' });
    }

    const lastRow = productsSheet.getLastRow();
    if (lastRow <= 1) {
      return jsonResponse({ success: false, message: 'Product not found: ' + originalBarcode });
    }

    const rows = productsSheet.getRange(2, 1, lastRow - 1, HEADERS.PRODUCTS.length).getValues();
    let targetRowNum = -1;
    let oldStock = 0;

    for (let i = 0; i < rows.length; i++) {
      const rowBarcode = String(rows[i][0]).trim();
      if (rowBarcode === originalBarcode) {
        targetRowNum = i + 2;
        oldStock = Number(rows[i][4] || 0);
      } else if (newBarcode !== originalBarcode && rowBarcode === newBarcode) {
        return jsonResponse({
          success: false,
          message: 'Another product already uses barcode "' + newBarcode + '".'
        });
      }
    }

    if (targetRowNum === -1) {
      return jsonResponse({ success: false, message: 'Product not found for barcode: ' + originalBarcode });
    }

    const nowIso = new Date().toISOString();
    const nextStock = Math.floor(stock);
    const finalImageUrl = hasImageUrl ? parsedImageUrl : String(rows[targetRowNum - 2][5] || '');

    productsSheet.getRange(targetRowNum, 1, 1, HEADERS.PRODUCTS.length).setValues([
      [newBarcode, name, category, roundCurrency(price), nextStock, finalImageUrl, nowIso]
    ]);
    productsSheet.getRange(targetRowNum, 1).setNumberFormat('@');

    if (nextStock !== oldStock) {
      const delta = nextStock - oldStock;
      const txRow = transactionsSheet.getLastRow() + 1;
      transactionsSheet.getRange(txRow, 1, 1, HEADERS.TRANSACTIONS.length).setValues([
        [nowIso, newBarcode, 'STOCK_ADJUST', delta, oldStock, nextStock, 'INV', sanitizeSheetText('Product edited: ' + name, 200)]
      ]);
      transactionsSheet.getRange(txRow, 2).setNumberFormat('@');
    }

    SpreadsheetApp.flush();

    return jsonResponse({
      success: true,
      message: 'Product "' + name + '" updated.',
      product: {
        barcode: newBarcode,
        name: name,
        category: category,
        price: roundCurrency(price),
        stock: nextStock,
        imageUrl: finalImageUrl,
        updatedAt: nowIso
      },
      products: readAllProducts(productsSheet)
    });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Deletes a product row by barcode.
 * Action: "delete_product"
 */
function handleDeleteProduct(request) {
  const barcode = validateBarcode(request.barcode);
  if (!barcode) {
    return jsonResponse({ success: false, message: 'Valid barcode is required to delete a product.' });
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(LOCK_TIMEOUT_MS)) {
    return jsonResponse({ success: false, message: 'Server busy. Please retry.' });
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const productsSheet = ss.getSheetByName(SHEET_NAMES.PRODUCTS);
    const transactionsSheet = ss.getSheetByName(SHEET_NAMES.TRANSACTIONS) ||
      ensureSheet(ss, SHEET_NAMES.TRANSACTIONS, HEADERS.TRANSACTIONS);

    if (!productsSheet) {
      return jsonResponse({ success: false, message: 'Products sheet not found.' });
    }

    const lastRow = productsSheet.getLastRow();
    if (lastRow <= 1) {
      return jsonResponse({ success: false, message: 'Product not found: ' + barcode });
    }

    const rows = productsSheet.getRange(2, 1, lastRow - 1, HEADERS.PRODUCTS.length).getValues();
    let deleteRowNum = -1;
    let deletedName = '';
    let oldStock = 0;

    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][0]).trim() === barcode) {
        deleteRowNum = i + 2;
        deletedName = String(rows[i][1] || '');
        oldStock = Number(rows[i][4] || 0);
        break;
      }
    }

    if (deleteRowNum === -1) {
      return jsonResponse({ success: false, message: 'Product not found for barcode: ' + barcode });
    }

    productsSheet.deleteRow(deleteRowNum);

    const nowIso = new Date().toISOString();
    const txRow = transactionsSheet.getLastRow() + 1;
    transactionsSheet.getRange(txRow, 1, 1, HEADERS.TRANSACTIONS.length).setValues([
      [nowIso, barcode, 'DELETE', -oldStock, oldStock, 0, 'INV', sanitizeSheetText('Deleted product: ' + deletedName, 200)]
    ]);
    transactionsSheet.getRange(txRow, 2).setNumberFormat('@');

    SpreadsheetApp.flush();

    return jsonResponse({
      success: true,
      message: 'Product "' + (deletedName || barcode) + '" deleted.',
      deletedBarcode: barcode,
      products: readAllProducts(productsSheet)
    });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Returns sales matching optional startDate and endDate (YYYY-MM-DD).
 * Action: "get_sales"
 */
function handleGetSales(request) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const salesSheet = ss.getSheetByName(SHEET_NAMES.SALES);
  if (!salesSheet) {
    return jsonResponse({
      success: false,
      message: 'Sales sheet not found. Run setup first.'
    });
  }

  const startDate = String(request.startDate || '').trim();
  const endDate = String(request.endDate || '').trim();
  const tz = ss.getSpreadsheetTimeZone();
  const settings = getSettingsMap(ss, false);

  const allSales = readAllSales(salesSheet, tz, settings);
  const filtered = allSales.filter(function (sale) {
    if (startDate && sale.date < startDate) return false;
    if (endDate && sale.date > endDate) return false;
    return true;
  });

  filtered.sort(function (a, b) {
    const ta = a.timestamp ? new Date(a.timestamp).getTime() : 0;
    const tb = b.timestamp ? new Date(b.timestamp).getTime() : 0;
    return (isNaN(tb) ? 0 : tb) - (isNaN(ta) ? 0 : ta);
  });

  return jsonResponse({
    success: true,
    message: 'Loaded ' + filtered.length + ' sales records.',
    sales: filtered
  });
}

/**
 * Updates Settings sheet values (shop_name, currency, tax_rate, etc.).
 * Action: "update_settings"
 */
function handleUpdateSettings(request) {
  const updates = isPlainObject(request.settings) ? request.settings : request;
  const allowedKeys = ['shop_name', 'currency', 'tax_rate', 'shop_address', 'shop_phone', 'upi_id', 'api_key'];
  const allowedCurrencies = ['INR', 'USD', 'EUR', 'GBP'];

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(LOCK_TIMEOUT_MS)) {
    return jsonResponse({ success: false, message: 'Server busy. Please retry.' });
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const settingsSheet = ensureSheet(ss, SHEET_NAMES.SETTINGS, HEADERS.SETTINGS);
    const lastRow = settingsSheet.getLastRow();
    const rows = lastRow > 1 ? settingsSheet.getRange(2, 1, lastRow - 1, 2).getValues() : [];

    const rowIndexByKey = Object.create(null);
    for (let i = 0; i < rows.length; i++) {
      const k = String(rows[i][0]).trim();
      if (k) rowIndexByKey[k] = i + 2;
    }

    for (let i = 0; i < allowedKeys.length; i++) {
      const key = allowedKeys[i];
      if (Object.prototype.hasOwnProperty.call(updates, key) && updates[key] !== undefined && updates[key] !== null) {
        let val = String(updates[key]).trim();
        if (key === 'api_key') {
          if (val === '') continue;
          if (val.length < 8 || val.length > 128) {
            return jsonResponse({ success: false, message: 'API key must be between 8 and 128 characters.' });
          }
        }
        if (key === 'currency') {
          val = val.toUpperCase();
          if (allowedCurrencies.indexOf(val) === -1) {
            return jsonResponse({ success: false, message: 'Unsupported currency code.' });
          }
        }
        if (key === 'tax_rate') {
          const num = Number(val);
          if (!isFinite(num) || num < 0 || num > 100) {
            return jsonResponse({ success: false, message: 'Tax rate must be between 0 and 100.' });
          }
          val = String(roundCurrency(num));
        }
        if (key === 'shop_name' || key === 'shop_address' || key === 'shop_phone') {
          val = sanitizeSheetText(val, 150);
          if (key === 'shop_name' && !val) {
            return jsonResponse({ success: false, message: 'Shop name cannot be empty.' });
          }
        }
        if (key === 'upi_id') {
          val = sanitizeSheetText(val, 100).replace(/\s+/g, '');
          if (val && !/^[a-zA-Z0-9._-]{2,64}(@[a-zA-Z0-9.-]{2,32})?$/.test(val)) {
            return jsonResponse({ success: false, message: 'Invalid UPI ID or UPI number format.' });
          }
        }

        if (rowIndexByKey[key]) {
          settingsSheet.getRange(rowIndexByKey[key], 2).setValue(val);
        } else {
          const newRow = settingsSheet.getLastRow() + 1;
          settingsSheet.getRange(newRow, 1, 1, 2).setValues([[key, val]]);
          rowIndexByKey[key] = newRow;
        }
      }
    }

    SpreadsheetApp.flush();

    const updated = getSettingsMap(ss, false);
    return jsonResponse({
      success: true,
      message: 'Settings updated successfully.',
      settings: sanitizeSettingsForClient(updated)
    });
  } finally {
    lock.releaseLock();
  }
}

/* ============================================================================
 * SECURITY & INTERNAL HELPER FUNCTIONS
 * ============================================================================ */

function isPlainObject(val) {
  return Boolean(val) && typeof val === 'object' && !Array.isArray(val);
}

function sanitizePlainObject(obj) {
  const out = Object.create(null);
  if (!isPlainObject(obj)) return out;
  const keys = Object.keys(obj);
  for (let i = 0; i < keys.length; i++) {
    const k = keys[i];
    if (k === '__proto__' || k === 'constructor' || k === 'prototype') continue;
    out[k] = obj[k];
  }
  return out;
}

function mergeSafeObjects(a, b) {
  const out = Object.create(null);
  const srcA = sanitizePlainObject(a);
  const srcB = sanitizePlainObject(b);
  Object.keys(srcA).forEach(function (k) { out[k] = srcA[k]; });
  Object.keys(srcB).forEach(function (k) { out[k] = srcB[k]; });
  return out;
}

function validateBarcode(raw) {
  const s = String(raw === undefined || raw === null ? '' : raw)
    .replace(/[\r\n\t\x00-\x1F\x7F]/g, '')
    .trim();
  if (!s || s.length > 64) return '';
  if (s === '__proto__' || s === 'constructor' || s === 'prototype') return '';
  // Prevent formula injection if barcode starts with formula trigger
  if (/^[=+\-@]/.test(s)) return '';
  return s;
}

function sanitizeIdentifier(raw) {
  const s = String(raw || '').trim();
  if (!s || s.length > 64) return '';
  return /^[A-Za-z0-9_-]+$/.test(s) ? s : '';
}

/**
 * Prevents spreadsheet formula injection (CWE-1236) and strips control chars.
 */
function sanitizeSheetText(raw, maxLen) {
  let s = String(raw === undefined || raw === null ? '' : raw)
    .replace(/[\r\n\t\x00-\x1F\x7F]/g, ' ')
    .trim();
  if (maxLen && s.length > maxLen) {
    s = s.slice(0, maxLen);
  }
  if (/^[=+\-@]/.test(s)) {
    s = "'" + s;
  }
  return s;
}

function sanitizeImageUrl(raw) {
  const s = String(raw === undefined || raw === null ? '' : raw).trim();
  if (!s) return '';
  if (s.length > 500) return '';
  return /^https?:\/\/[^\s"'<>]+$/i.test(s) ? s : '';
}

function normalizePaymentMethod(raw) {
  const s = String(raw || 'Cash').trim();
  for (let i = 0; i < ALLOWED_PAYMENT_METHODS.length; i++) {
    if (ALLOWED_PAYMENT_METHODS[i].toLowerCase() === s.toLowerCase()) {
      return ALLOWED_PAYMENT_METHODS[i];
    }
  }
  return 'Cash';
}

function safeErrorMessage(err) {
  const msg = err && err.message ? String(err.message) : String(err || 'Unknown error');
  return msg.replace(/[\r\n]/g, ' ').slice(0, 200);
}

function ensureSheet(ss, sheetName, headerRow) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headerRow.length).setValues([headerRow]);
    sheet.getRange(1, 1, 1, headerRow.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function clearSheetDataRows(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.deleteRows(2, lastRow - 1);
  }
}

function getSettingsMap(ss, safeIfMissing) {
  const sheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  if (!sheet) {
    return safeIfMissing ? Object.create(null) : {
      shop_name: 'Demo Shop',
      currency: 'INR',
      tax_rate: '5',
      api_key: 'DEMO_POS_SECRET_123'
    };
  }
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return Object.create(null);
  const rows = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  const map = Object.create(null);
  for (let i = 0; i < rows.length; i++) {
    const key = String(rows[i][0]).trim();
    if (key && key !== '__proto__' && key !== 'constructor' && key !== 'prototype') {
      map[key] = String(rows[i][1] === undefined || rows[i][1] === null ? '' : rows[i][1]);
    }
  }
  return map;
}

function readAllProducts(productsSheet) {
  const lastRow = productsSheet.getLastRow();
  if (lastRow <= 1) return [];
  const rows = productsSheet.getRange(2, 1, lastRow - 1, HEADERS.PRODUCTS.length).getValues();
  const list = [];
  for (let i = 0; i < rows.length; i++) {
    const barcode = String(rows[i][0]).trim();
    if (!barcode) continue;
    list.push({
      barcode: barcode,
      name: String(rows[i][1] || ''),
      category: String(rows[i][2] || 'General'),
      price: Number(rows[i][3] || 0),
      stock: Number(rows[i][4] || 0),
      imageUrl: String(rows[i][5] || ''),
      updatedAt: rows[i][6] instanceof Date ? rows[i][6].toISOString() : String(rows[i][6] || '')
    });
  }
  return list;
}

function readAllSales(salesSheet, tz, settings) {
  const lastRow = salesSheet.getLastRow();
  if (lastRow <= 1) return [];
  const rows = salesSheet.getRange(2, 1, lastRow - 1, HEADERS.SALES.length).getValues();
  const list = [];
  for (let i = 0; i < rows.length; i++) {
    const saleId = String(rows[i][0]).trim();
    if (!saleId) continue;

    const rawDate = rows[i][1];
    const dateStr = rawDate instanceof Date
      ? Utilities.formatDate(rawDate, tz, 'yyyy-MM-dd')
      : String(rawDate || '').slice(0, 10);

    const rawTs = rows[i][2];
    const tsStr = rawTs instanceof Date ? rawTs.toISOString() : String(rawTs || '');

    const itemsJson = String(rows[i][11] || '[]');
    let parsedItems = [];
    try {
      parsedItems = JSON.parse(itemsJson);
    } catch (e) {
      parsedItems = [];
    }

    const itemsTotal = Number(rows[i][3] || 0);
    const discountPct = Number(rows[i][4] || 0);
    const discountAmount = roundCurrency(itemsTotal * (discountPct / 100));
    const discountedSub = Math.max(0, itemsTotal - discountAmount);
    const taxAmount = Number(rows[i][5] || 0);
    const totalAmount = Number(rows[i][6] || 0);
    const taxPct = discountedSub > 0
      ? roundCurrency((taxAmount / discountedSub) * 100)
      : Number((settings && settings.tax_rate) || 5);

    list.push({
      saleId: saleId,
      date: dateStr,
      timestamp: tsStr,
      shopName: (settings && settings.shop_name) || 'Demo Shop',
      currency: (settings && settings.currency) || 'INR',
      itemsTotal: itemsTotal,
      discountPct: discountPct,
      discountAmount: discountAmount,
      taxPct: taxPct,
      taxAmount: taxAmount,
      totalAmount: totalAmount,
      paymentMethod: String(rows[i][7] || 'Cash'),
      cashReceived: Number(rows[i][8] || 0),
      changeDue: Number(rows[i][9] || 0),
      operator: String(rows[i][10] || 'Admin'),
      itemsJson: itemsJson,
      items: Array.isArray(parsedItems) ? parsedItems : []
    });
  }
  return list;
}

function findSaleByClientId(transactionsSheet, salesSheet, tz, settings, clientSaleId) {
  const txLast = transactionsSheet.getLastRow();
  if (txLast <= 1) return null;
  const marker = '[ref:' + clientSaleId + ']';
  const txRows = transactionsSheet.getRange(2, 7, txLast - 1, 2).getValues();
  let matchedSaleId = '';
  for (let i = txRows.length - 1; i >= 0; i--) {
    const notes = String(txRows[i][1] || '');
    if (notes.indexOf(marker) !== -1) {
      matchedSaleId = String(txRows[i][0] || '').trim();
      break;
    }
  }
  if (!matchedSaleId) return null;
  const allSales = readAllSales(salesSheet, tz, settings);
  for (let j = allSales.length - 1; j >= 0; j--) {
    if (allSales[j].saleId === matchedSaleId) {
      return allSales[j];
    }
  }
  return null;
}

function generateUniqueSaleId(salesSheet, now, tz) {
  const datePart = Utilities.formatDate(now, tz, 'yyyyMMdd');
  const prefix = 'POS-' + datePart + '-';
  const lastRow = salesSheet.getLastRow();
  const existingIds = Object.create(null);
  let maxSeq = 0;

  if (lastRow > 1) {
    const ids = salesSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      const id = String(ids[i][0]).trim();
      if (id) {
        existingIds[id] = true;
        if (id.indexOf(prefix) === 0) {
          const parsedSeq = parseInt(id.slice(prefix.length), 10);
          if (!isNaN(parsedSeq) && parsedSeq > maxSeq) {
            maxSeq = parsedSeq;
          }
        }
      }
    }
  }

  let seq = maxSeq + 1;
  let candidate = prefix + padZero(seq, 4);
  while (existingIds[candidate]) {
    seq += 1;
    candidate = prefix + padZero(seq, 4);
  }
  return candidate;
}

function padZero(num, size) {
  let s = String(num);
  while (s.length < size) s = '0' + s;
  return s;
}

function roundCurrency(val) {
  return Math.round((Number(val) + Number.EPSILON) * 100) / 100;
}

function clampNumber(val, min, max) {
  if (isNaN(val)) return min;
  return Math.min(max, Math.max(min, val));
}
