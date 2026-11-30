/**
 * =====================================================
 * RETAC AR SYSTEM - LEGACY DATA IMPORT
 * Source: Bedair system Sep 2026
 * =====================================================
 *
 * IMPORTANT:
 * - Run setupSystemEndpoint_() first.
 * - The source file must be a GOOGLE SHEET, not only an XLSM file in Drive.
 * - This importer is safe to re-run: it replaces imported operational data.
 */

const LEGACY_SOURCE_SPREADSHEET_ID = '1WtFtzXD6msgKyVTcUb0ucxlmbOUo1HN5';


/**
 * =====================================================
 * MAIN IMPORT FUNCTION
 * =====================================================
 * Run this function from Apps Script.
 */
function importLegacySystemEndpoint_() {

  const startedAt = new Date();
  const source = openLegacySource_();

  validateLegacySource_(source);

  // Prevent duplicates if the import is run again.
  clearLegacyImportedData_();

  const customerResult = importLegacyCustomers_(source);
  const customerIndex = buildCustomerIndex_();

  const agingResult = importLegacyARAging_(source, customerIndex);
  const paymentResult = importLegacyPayments_(source, customerIndex);
  const depositResult = importLegacyDeposits_(source, customerIndex);
  const followUpResult = importLegacyFollowUps_(source, customerIndex);
  const historyResult = importLegacyHistory_(source);
  const exclusionResult = importLegacyExclusions_(source);

  SpreadsheetApp.flush();

  const summary = [
    'Customers: ' + customerResult.imported,
    'AR Aging: ' + agingResult.imported,
    'Payments: ' + paymentResult.imported,
    'Deposits: ' + depositResult.imported,
    'Follow Ups: ' + followUpResult.imported,
    'AR History: ' + historyResult.imported,
    'Exclusions: ' + exclusionResult.imported
  ].join(' | ');

  logActivity_(
    'Legacy Migration',
    'System',
    summary
  );

  const elapsedSeconds = Math.round((new Date() - startedAt) / 1000);

  const result = {
    success: true,
    sourceName: source.getName(),
    customers: customerResult.imported,
    aging: agingResult.imported,
    payments: paymentResult.imported,
    deposits: depositResult.imported,
    followUps: followUpResult.imported,
    history: historyResult.imported,
    exclusions: exclusionResult.imported,
    elapsedSeconds: elapsedSeconds
  };

  Logger.log(JSON.stringify(result, null, 2));

  return (
    'Import completed successfully.\n\n' +
    'Customers: ' + result.customers + '\n' +
    'AR Aging: ' + result.aging + '\n' +
    'Payments: ' + result.payments + '\n' +
    'Deposits: ' + result.deposits + '\n' +
    'Follow Ups: ' + result.followUps + '\n' +
    'AR History: ' + result.history + '\n' +
    'Exclusions: ' + result.exclusions + '\n\n' +
    'Time: ' + result.elapsedSeconds + ' sec'
  );
}


/**
 * =====================================================
 * OPEN / VALIDATE SOURCE
 * =====================================================
 */
function openLegacySource_() {

  try {

    return SpreadsheetApp.openById(
      LEGACY_SOURCE_SPREADSHEET_ID
    );

  } catch (error) {

    throw new Error(
      'Unable to open the old file. ' +
      'Make sure the ID belongs to a Google Sheet and that your account has access to it.\n\n' +
      error.message
    );

  }
}


function validateLegacySource_(source) {

  const requiredSheets = [
    'Customer',
    'AR Aging',
    'Statement',
    'Deposits',
    'Notes DB',
    'Exclusions'
  ];

  const missing = requiredSheets.filter(function (sheetName) {
    return !source.getSheetByName(sheetName);
  });

  if (missing.length) {

    throw new Error(
      'The source file is missing these sheets: ' +
      missing.join(', ')
    );

  }
}


/**
 * =====================================================
 * CLEAR PREVIOUS IMPORTED DATA
 * =====================================================
 */
function clearLegacyImportedData_() {

  const sheetsToClear = [
    APP_CONFIG.SHEETS.CUSTOMERS,
    APP_CONFIG.SHEETS.PAYMENTS,
    APP_CONFIG.SHEETS.DEPOSITS,
    APP_CONFIG.SHEETS.FOLLOWUPS,
    APP_CONFIG.SHEETS.AR_AGING,
    APP_CONFIG.SHEETS.AR_HISTORY,
    APP_CONFIG.SHEETS.EXCLUSIONS
  ];

  sheetsToClear.forEach(function (sheetName) {

    const sheet = getSheet_(sheetName);
    const lastRow = sheet.getLastRow();

    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn())
        .clearContent();
    }

  });
}


/**
 * =====================================================
 * CUSTOMERS
 * Old sheet: Customer
 * Header row: 5
 * Data starts: E6:J
 * =====================================================
 */
function importLegacyCustomers_(source) {

  const sourceSheet = source.getSheetByName('Customer');
  const rowCount = Math.max(0, sourceSheet.getLastRow() - 5);

  if (!rowCount) {
    return { imported: 0 };
  }

  const rows = sourceSheet
    .getRange(6, 5, rowCount, 6)
    .getValues();

  const now = new Date();
  const user = currentUser_();
  const output = [];

  rows.forEach(function (row) {

    const customerName = cleanText_(row[0]);

    if (!customerName) {
      return;
    }

    const phone = cleanPhone_(row[3]);
    const emailWhatsApp = cleanText_(row[5]);

    output.push([
      Utilities.getUuid(),              // Customer_ID
      customerName,                     // Customer_Name
      cleanCode_(row[1]),               // Customer_Code
      cleanText_(row[2]),               // Contact_Person
      phone,                             // Phone
      extractEmail_(emailWhatsApp),      // Email
      extractWhatsApp_(emailWhatsApp, phone), // WhatsApp
      cleanText_(row[4]),               // Notes
      'Active',                          // Status
      now,                               // Created_At
      user,                              // Created_By
      now,                               // Updated_At
      user                               // Updated_By
    ]);

  });

  writeRows_(
    APP_CONFIG.SHEETS.CUSTOMERS,
    output
  );

  return { imported: output.length };
}


/**
 * =====================================================
 * CUSTOMER LOOKUP INDEX
 * =====================================================
 */
function buildCustomerIndex_() {

  const customers = tableToObjects_(
    APP_CONFIG.SHEETS.CUSTOMERS
  );

  const index = {
    byName: {},
    byCode: {}
  };

  customers.forEach(function (customer) {

    const nameKey = normalizeName_(customer.Customer_Name);
    const codeKey = cleanCode_(customer.Customer_Code);

    if (nameKey && !index.byName[nameKey]) {
      index.byName[nameKey] = customer.Customer_ID;
    }

    if (codeKey) {

      if (!index.byCode[codeKey]) {
        index.byCode[codeKey] = [];
      }

      index.byCode[codeKey].push(customer.Customer_ID);
    }

  });

  return index;
}


function findCustomerId_(customerIndex, name, code) {

  const nameKey = normalizeName_(name);
  const codeKey = cleanCode_(code);

  // Name is safer than code in the old workbook because some codes repeat.
  if (nameKey && customerIndex.byName[nameKey]) {
    return customerIndex.byName[nameKey];
  }

  // Only use a code when it uniquely identifies one customer.
  if (
    codeKey &&
    customerIndex.byCode[codeKey] &&
    customerIndex.byCode[codeKey].length === 1
  ) {
    return customerIndex.byCode[codeKey][0];
  }

  return '';
}


/**
 * =====================================================
 * AR AGING
 * Old sheet: AR Aging
 * Header row: 5
 * Data starts: E6:P
 * =====================================================
 */
function importLegacyARAging_(source, customerIndex) {

  const sourceSheet = source.getSheetByName('AR Aging');
  const rowCount = Math.max(0, sourceSheet.getLastRow() - 5);

  if (!rowCount) {
    return { imported: 0 };
  }

  const rows = sourceSheet
    .getRange(6, 5, rowCount, 12)
    .getValues();

  const output = [];
  const asOfDate = new Date();

  rows.forEach(function (row) {

    const customerName = cleanText_(row[0]);
    const customerCode = cleanCode_(row[1]);

    if (!customerName) {
      return;
    }

    const lastContact = normalizeDate_(row[11]);

    output.push([
      findCustomerId_(customerIndex, customerName, customerCode),
      customerCode,
      customerName,
      cleanNumber_(row[2]),
      cleanNumber_(row[3]),
      cleanNumber_(row[4]),
      cleanNumber_(row[5]),
      cleanNumber_(row[6]),
      cleanNumber_(row[7]),
      cleanNumber_(row[8]),
      cleanText_(row[9]),
      lastContact || '',
      calculateDaysSince_(lastContact),
      cleanText_(row[10]),
      asOfDate
    ]);

  });

  writeRows_(
    APP_CONFIG.SHEETS.AR_AGING,
    output
  );

  return { imported: output.length };
}


/**
 * =====================================================
 * PAYMENTS
 * Old sheet: Statement
 * Header row: 5
 * Data starts: E6:L
 * =====================================================
 */
function importLegacyPayments_(source, customerIndex) {

  const sourceSheet = source.getSheetByName('Statement');
  const rowCount = Math.max(0, sourceSheet.getLastRow() - 5);

  if (!rowCount) {
    return { imported: 0 };
  }

  const rows = sourceSheet
    .getRange(6, 5, rowCount, 8)
    .getValues();

  const now = new Date();
  const user = currentUser_();
  const output = [];

  rows.forEach(function (row) {

    const legacyId = cleanText_(row[0]);
    const customerName = cleanText_(row[1]);

    if (!legacyId && !customerName && !cleanNumber_(row[2])) {
      return;
    }

    output.push([
      legacyId || Utilities.getUuid(),
      findCustomerId_(customerIndex, customerName, ''),
      cleanNumber_(row[2]),
      normalizeDate_(row[3]) || '',
      cleanText_(row[4]),
      cleanText_(row[5]),
      cleanText_(row[6]),
      cleanText_(row[7]),
      now,
      user
    ]);

  });

  writeRows_(
    APP_CONFIG.SHEETS.PAYMENTS,
    output
  );

  return { imported: output.length };
}


/**
 * =====================================================
 * DEPOSITS
 * Old sheet: Deposits
 * Header row: 5
 * Data starts: E6:J
 * =====================================================
 */
function importLegacyDeposits_(source, customerIndex) {

  const sourceSheet = source.getSheetByName('Deposits');
  const rowCount = Math.max(0, sourceSheet.getLastRow() - 5);

  if (!rowCount) {
    return { imported: 0 };
  }

  const rows = sourceSheet
    .getRange(6, 5, rowCount, 6)
    .getValues();

  const now = new Date();
  const user = currentUser_();
  const output = [];

  rows.forEach(function (row) {

    const legacyId = cleanText_(row[0]);
    const customerName = cleanText_(row[1]);

    if (!legacyId && !customerName && !cleanNumber_(row[2])) {
      return;
    }

    output.push([
      legacyId || Utilities.getUuid(),
      findCustomerId_(customerIndex, customerName, ''),
      cleanNumber_(row[2]),
      normalizeDate_(row[3]) || '',
      cleanText_(row[4]),
      cleanText_(row[5]),
      '',
      '',
      'Legacy customer: ' + customerName,
      now,
      user
    ]);

  });

  writeRows_(
    APP_CONFIG.SHEETS.DEPOSITS,
    output
  );

  return { imported: output.length };
}


/**
 * =====================================================
 * FOLLOW UPS / NOTES
 * Old sheet: Notes DB
 * Header row: 2
 * Data starts: A3:G
 * =====================================================
 */
function importLegacyFollowUps_(source, customerIndex) {

  const sourceSheet = source.getSheetByName('Notes DB');
  const rowCount = Math.max(0, sourceSheet.getLastRow() - 2);

  if (!rowCount) {
    return { imported: 0 };
  }

  const rows = sourceSheet
    .getRange(3, 1, rowCount, 7)
    .getValues();

  const now = new Date();
  const user = currentUser_();
  const output = [];

  rows.forEach(function (row) {

    const customerName = cleanText_(row[0]);
    const customerCode = cleanCode_(row[1]);
    const notes = cleanText_(row[2]);
    const lastFollowUp = normalizeDate_(row[3]);
    const nextAction = cleanText_(row[4]);
    const collectorNotes = cleanText_(row[5]);
    const expectedPayment = cleanNumberOrBlank_(row[6]);

    const hasUsefulData =
      notes ||
      lastFollowUp ||
      nextAction ||
      collectorNotes ||
      expectedPayment !== '';

    if (!customerName || !hasUsefulData) {
      return;
    }

    output.push([
      Utilities.getUuid(),
      findCustomerId_(customerIndex, customerName, customerCode),
      lastFollowUp || '',
      '',
      '',
      notes,
      collectorNotes,
      expectedPayment,
      nextAction,
      '',
      user,
      now
    ]);

  });

  writeRows_(
    APP_CONFIG.SHEETS.FOLLOWUPS,
    output
  );

  return { imported: output.length };
}


/**
 * =====================================================
 * AR HISTORY
 * Old sheet: History Log
 * Header row: 2
 * Data starts: B3:J
 * Invalid #REF rows are skipped.
 * =====================================================
 */
function importLegacyHistory_(source) {

  const sourceSheet = source.getSheetByName('History Log');

  if (!sourceSheet) {
    return { imported: 0 };
  }

  const rowCount = Math.max(0, sourceSheet.getLastRow() - 2);

  if (!rowCount) {
    return { imported: 0 };
  }

  const rows = sourceSheet
    .getRange(3, 2, rowCount, 9)
    .getValues();

  const output = [];

  rows.forEach(function (row) {

    const snapshotDate = normalizeDate_(row[0]);
    const totalAR = cleanNumberOrBlank_(row[1]);

    // Skip broken legacy rows such as #REF! or blank snapshots.
    if (!snapshotDate || totalAR === '') {
      return;
    }

    output.push([
      Utilities.getUuid(),
      snapshotDate,
      totalAR,
      cleanNumber_(row[2]),
      cleanNumber_(row[3]),
      cleanNumber_(row[4]),
      cleanNumber_(row[5]),
      cleanNumber_(row[6]),
      cleanNumber_(row[7]),
      cleanNumber_(row[8])
    ]);

  });

  writeRows_(
    APP_CONFIG.SHEETS.AR_HISTORY,
    output
  );

  return { imported: output.length };
}


/**
 * =====================================================
 * EXCLUSIONS
 * Old sheet: Exclusions
 * Header row: 2
 * Data starts: B3:C
 * =====================================================
 */
function importLegacyExclusions_(source) {

  const sourceSheet = source.getSheetByName('Exclusions');
  const rowCount = Math.max(0, sourceSheet.getLastRow() - 2);

  if (!rowCount) {
    return { imported: 0 };
  }

  const rows = sourceSheet
    .getRange(3, 2, rowCount, 2)
    .getValues();

  const now = new Date();
  const user = currentUser_();
  const output = [];

  rows.forEach(function (row) {

    const keyword = cleanText_(row[0]);

    if (!keyword) {
      return;
    }

    output.push([
      Utilities.getUuid(),
      keyword,
      cleanText_(row[1]),
      true,
      now,
      user
    ]);

  });

  writeRows_(
    APP_CONFIG.SHEETS.EXCLUSIONS,
    output
  );

  return { imported: output.length };
}


/**
 * =====================================================
 * BULK WRITE
 * Much faster than appendRow() in a loop.
 * =====================================================
 */
function writeRows_(sheetName, rows) {

  if (!rows || !rows.length) {
    return;
  }

  const sheet = getSheet_(sheetName);
  const expectedColumns = sheet.getLastColumn();

  rows.forEach(function (row, index) {

    if (row.length !== expectedColumns) {
      throw new Error(
        'Column count mismatch in ' + sheetName +
        ' at import row ' + (index + 1) +
        '. Expected ' + expectedColumns +
        ', received ' + row.length + '.'
      );
    }

  });

  sheet
    .getRange(2, 1, rows.length, expectedColumns)
    .setValues(rows);
}


/**
 * =====================================================
 * CLEANING HELPERS
 * =====================================================
 */
function cleanText_(value) {

  if (
    value === null ||
    value === undefined ||
    value === ''
  ) {
    return '';
  }

  return String(value).trim();
}


function cleanCode_(value) {

  if (
    value === null ||
    value === undefined ||
    value === ''
  ) {
    return '';
  }

  let code = String(value).trim();

  // Google Sheets may return numeric customer codes without leading zeros.
  if (/^\d+$/.test(code) && code.length < 5) {
    code = code.padStart(5, '0');
  }

  return code;
}


function cleanPhone_(value) {

  if (
    value === null ||
    value === undefined ||
    value === ''
  ) {
    return '';
  }

  let phone = String(value).trim();

  if (/^\d+(\.0)?$/.test(phone)) {
    phone = phone.replace(/\.0$/, '');
  }

  // Most Egyptian mobile numbers in the legacy file lost the first zero in Excel.
  if (/^1\d{9}$/.test(phone)) {
    phone = '0' + phone;
  }

  return phone;
}


function cleanNumber_(value) {

  if (
    value === null ||
    value === undefined ||
    value === ''
  ) {
    return 0;
  }

  if (typeof value === 'number') {
    return isFinite(value) ? value : 0;
  }

  const cleaned = String(value)
    .replace(/,/g, '')
    .trim();

  const number = Number(cleaned);

  return isFinite(number) ? number : 0;
}


function cleanNumberOrBlank_(value) {

  if (
    value === null ||
    value === undefined ||
    value === ''
  ) {
    return '';
  }

  if (typeof value === 'number') {
    return isFinite(value) ? value : '';
  }

  const cleaned = String(value)
    .replace(/,/g, '')
    .trim();

  if (!cleaned || cleaned.indexOf('#') === 0) {
    return '';
  }

  const number = Number(cleaned);

  return isFinite(number) ? number : '';
}


function normalizeDate_(value) {

  if (!value) {
    return null;
  }

  if (
    Object.prototype.toString.call(value) === '[object Date]' &&
    !isNaN(value.getTime())
  ) {
    return value;
  }

  // Handles Excel serial numbers if they survive conversion as numbers.
  if (typeof value === 'number' && value > 20000 && value < 100000) {

    const excelEpoch = new Date(Date.UTC(1899, 11, 30));

    return new Date(
      excelEpoch.getTime() +
      value * 24 * 60 * 60 * 1000
    );
  }

  const parsed = new Date(value);

  if (!isNaN(parsed.getTime())) {
    return parsed;
  }

  return null;
}


function calculateDaysSince_(dateValue) {

  if (!dateValue) {
    return '';
  }

  const today = new Date();
  const start = new Date(dateValue);

  today.setHours(0, 0, 0, 0);
  start.setHours(0, 0, 0, 0);

  const days = Math.floor(
    (today.getTime() - start.getTime()) /
    (1000 * 60 * 60 * 24)
  );

  return days >= 0 ? days : 0;
}


function normalizeName_(value) {

  return cleanText_(value)
    .toLowerCase()
    .replace(/[أإآا]/g, 'ا')
    .replace(/ة/g, 'ه')
    .replace(/ى/g, 'ي')
    .replace(/[\s._\-()\/]+/g, '')
    .replace(/[^a-z0-9\u0600-\u06FF]/g, '');
}


function extractEmail_(value) {

  const text = cleanText_(value);

  if (!text) {
    return '';
  }

  const match = text.match(
    /[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/i
  );

  return match ? match[0] : '';
}


function extractWhatsApp_(value, fallbackPhone) {

  const text = cleanText_(value);

  if (!text) {
    return fallbackPhone || '';
  }

  // If the old Email & WhatsApp column contains a phone number.
  const digits = text.replace(/\D/g, '');

  if (digits.length >= 10 && digits.length <= 15) {
    return cleanPhone_(digits);
  }

  return fallbackPhone || '';
}


/**
 * =====================================================
 * OPTIONAL CHECK
 * Run this first if you only want to verify the source.
 * It DOES NOT import or delete anything.
 * =====================================================
 */
function testLegacySourceEndpoint_() {

  const source = openLegacySource_();
  validateLegacySource_(source);

  const names = source
    .getSheets()
    .map(function (sheet) {
      return sheet.getName();
    });

  Logger.log(
    'Connected to: ' + source.getName() + '\n' +
    'Sheets: ' + names.join(', ')
  );

  return 'Source connected successfully: ' + source.getName();
}
