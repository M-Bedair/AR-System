/**
 * RETAC AR - Invoice Management V4.7
 * Standalone extension for Google Apps Script.
 */

var RETAC_INVOICE_SHEET = 'Invoices';
var RETAC_INVOICE_FOLDER = 'RETAC AR Invoice Documents';
var RETAC_INVOICE_HEADERS = [
  'Invoice_ID', 'Customer_ID', 'Customer_Name', 'Invoice_Number',
  'Invoice_Date', 'Amount', 'Due_Basis', 'Credit_Days',
  'Manual_Due_Date', 'Due_Date', 'Sent_Date', 'Delivery_Method',
  'Receiver_Name', 'Actual_Receipt_Date', 'Invoice_File_Name',
  'Invoice_File_URL', 'Receipt_File_Name', 'Receipt_File_URL',
  'Missing_Documents', 'Status', 'Notes', 'Created_By', 'Created_At',
  'Updated_By', 'Updated_At'
];

function setupInvoiceManagementEndpoint_() {
  var sheet = getInvoiceSheet_();
  return {sheet: sheet.getName(), rows: Math.max(0, sheet.getLastRow() - 1)};
}

function getInvoicesEndpoint_() {
  var sheet = getInvoiceSheet_();
  if (sheet.getLastRow() < 2) return [];
  var headers = sheet.getRange(1, 1, 1, RETAC_INVOICE_HEADERS.length).getValues()[0];
  var values = sheet.getRange(2, 1, sheet.getLastRow() - 1, headers.length).getValues();
  return values.filter(function (row) { return String(row[0] || '').trim(); }).map(function (row) {
    var item = {};
    headers.forEach(function (header, index) {
      item[header] = invoiceOutputValue_(header, row[index]);
    });
    return item;
  }).sort(function (a, b) {
    return String(b.Invoice_Date || '').localeCompare(String(a.Invoice_Date || '')) ||
      String(b.Created_At || '').localeCompare(String(a.Created_At || ''));
  });
}

function saveInvoiceEndpoint_(payload) {
  requireWritePermission_();
  payload = payload || {};
  var lock = suiteWriteLock_();
  lock.waitLock(30000);
  try {
    var customerId = String(payload.Customer_ID || '').trim();
    var customerName = String(payload.Customer_Name || '').trim();
    var invoiceDate = invoiceParseDate_(payload.Invoice_Date, 'تاريخ الفاتورة');
    var amount = Number(payload.Amount || 0);
    var amountDetails = Array.isArray(payload.Amount_Details) ? payload.Amount_Details.map(Number).filter(function (value) {
      return value > 0;
    }).slice(0, 30) : [];
    if (!amountDetails.length && amount > 0) amountDetails = [amount];
    amount = amountDetails.reduce(function (sum, value) { return sum + value; }, 0);
    var approvedCustomer = getMasterCustomerForPaymentV44_(customerId);
    if (!approvedCustomer) throw new Error('برجاء اختيار العميل من قائمة العملاء المعتمدة.');
    customerName = approvedCustomer.Customer_Name;
    if (!invoiceDate) throw new Error('برجاء إدخال تاريخ الفاتورة.');
    if (!(amount > 0)) throw new Error('برجاء إدخال مبلغ صحيح أكبر من صفر.');

    var sheet = getInvoiceSheet_();
    var existing = invoiceFindRow_(sheet, String(payload.Invoice_ID || '').trim());
    var now = new Date();
    var user = currentUser_();
    var invoiceId = existing ? existing.values[0] : Utilities.getUuid();
    var invoiceNumber = existing ? existing.values[3] : 'INV-' + String(invoiceId).slice(0, 8).toUpperCase();
    var status = existing && existing.values[19] === 'Received' ? 'Received' : 'Not Sent';
    var invoiceFileName = existing ? existing.values[14] : '';
    var invoiceFileUrl = existing ? existing.values[15] : '';
    var receiptFileName = existing ? existing.values[16] : '';
    var receiptFileUrl = existing ? existing.values[17] : '';

    if (payload.Invoice_File && payload.Invoice_File.data) {
      var invoiceFile = invoiceSaveFile_(invoiceId, invoiceNumber, 'Invoice', payload.Invoice_File);
      invoiceFileName = invoiceFile.name;
      invoiceFileUrl = invoiceFile.url;
    }
    if (payload.Receipt_File && payload.Receipt_File.data) {
      var receiptFile = invoiceSaveFile_(invoiceId, invoiceNumber, 'Receipt', payload.Receipt_File);
      receiptFileName = receiptFile.name;
      receiptFileUrl = receiptFile.url;
    }

    var row = [
      invoiceId, customerId, customerName, invoiceNumber, invoiceDate, amount,
      '', '', '', '', '', '', '', '', invoiceFileName, invoiceFileUrl, receiptFileName,
      receiptFileUrl, '', status, JSON.stringify({amounts: amountDetails}),
      existing ? existing.values[21] : user, existing ? existing.values[22] : now,
      user, now
    ];
    var rowNumber = existing ? existing.rowNumber : sheet.getLastRow() + 1;
    sheet.getRange(rowNumber, 1, 1, row.length).setValues([row]);
    invoiceFormatRow_(sheet, rowNumber);
    SpreadsheetApp.flush();
    return getInvoicesEndpoint_();
  } finally {
    lock.releaseLock();
  }
}

function updateInvoiceStatusEndpoint_(invoiceId, status) {
  requireWritePermission_();
  invoiceId = String(invoiceId || '').trim();
  status = status === 'Received' ? 'Received' : 'Not Sent';
  var lock = suiteWriteLock_();
  lock.waitLock(30000);
  try {
    var sheet = getInvoiceSheet_();
    var existing = invoiceFindRow_(sheet, invoiceId);
    if (!existing) throw new Error('الفاتورة غير موجودة.');
    sheet.getRange(existing.rowNumber, 20).setValue(status);
    sheet.getRange(existing.rowNumber, 24).setValue(currentUser_());
    sheet.getRange(existing.rowNumber, 25).setValue(new Date());
    SpreadsheetApp.flush();
    return getInvoicesEndpoint_();
  } finally {
    lock.releaseLock();
  }
}

function getInvoiceSheet_() {
  var ss = suiteSpreadsheet_('ar');
  if (!ss) throw new Error('تعذر الوصول إلى ملف Google Sheets المرتبط بالنظام.');
  var sheet = ss.getSheetByName(RETAC_INVOICE_SHEET);
  if (!sheet) sheet = ss.insertSheet(RETAC_INVOICE_SHEET);
  var current = sheet.getLastColumn() ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0] : [];
  var needsHeaders = RETAC_INVOICE_HEADERS.some(function (header, index) { return current[index] !== header; });
  if (needsHeaders) {
    if (sheet.getLastRow() <= 1) {
      if (sheet.getMaxColumns() < RETAC_INVOICE_HEADERS.length) {
        sheet.insertColumnsAfter(sheet.getMaxColumns(), RETAC_INVOICE_HEADERS.length - sheet.getMaxColumns());
      }
      sheet.getRange(1, 1, 1, sheet.getMaxColumns()).clearContent();
    } else {
      sheet = migrateInvoiceSheet_(ss, sheet, current);
    }
    sheet.getRange(1, 1, 1, RETAC_INVOICE_HEADERS.length).setValues([RETAC_INVOICE_HEADERS]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, RETAC_INVOICE_HEADERS.length).setBackground('#0b2942').setFontColor('#e4b246').setFontWeight('bold');
  }
  return sheet;
}

function migrateInvoiceSheet_(ss, oldSheet, oldHeaders) {
  var oldValues = oldSheet.getDataRange().getValues();
  var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Africa/Cairo', 'yyyyMMdd_HHmmss');
  var backupName = 'Invoices_Backup_' + stamp;
  oldSheet.setName(backupName);
  var newSheet = ss.insertSheet(RETAC_INVOICE_SHEET);
  if (newSheet.getMaxColumns() < RETAC_INVOICE_HEADERS.length) {
    newSheet.insertColumnsAfter(newSheet.getMaxColumns(), RETAC_INVOICE_HEADERS.length - newSheet.getMaxColumns());
  }
  newSheet.getRange(1, 1, 1, RETAC_INVOICE_HEADERS.length).setValues([RETAC_INVOICE_HEADERS]);

  var oldIndex = {};
  oldHeaders.forEach(function (header, index) {
    var name = String(header || '').trim();
    if (name) oldIndex[name] = index;
  });
  var migrated = oldValues.slice(1).filter(function (row) {
    return row.some(function (value) { return String(value || '').trim(); });
  }).map(function (oldRow) {
    return RETAC_INVOICE_HEADERS.map(function (header) {
      return oldIndex[header] === undefined ? '' : oldRow[oldIndex[header]];
    });
  });
  if (migrated.length) {
    newSheet.getRange(2, 1, migrated.length, RETAC_INVOICE_HEADERS.length).setValues(migrated);
  }
  return newSheet;
}

function invoiceFindRow_(sheet, invoiceId) {
  if (!invoiceId || sheet.getLastRow() < 2) return null;
  var ids = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === invoiceId) {
      return {rowNumber: i + 2, values: sheet.getRange(i + 2, 1, 1, RETAC_INVOICE_HEADERS.length).getValues()[0]};
    }
  }
  throw new Error('الفاتورة المطلوب تعديلها غير موجودة. حدّث الصفحة وحاول مرة أخرى.');
}

function invoiceAssertUniqueNumber_(sheet, invoiceNumber, ignoredRow) {
  if (sheet.getLastRow() < 2) return;
  var numbers = sheet.getRange(2, 4, sheet.getLastRow() - 1, 1).getDisplayValues();
  var normalized = invoiceNumber.toLowerCase();
  for (var i = 0; i < numbers.length; i++) {
    if (i + 2 !== ignoredRow && String(numbers[i][0]).trim().toLowerCase() === normalized) {
      throw new Error('رقم الفاتورة مسجل بالفعل: ' + invoiceNumber);
    }
  }
}

function invoiceCalculateDueDate_(basis, invoiceDate, receiptDate, manualDate, days) {
  if (basis === 'Manual') {
    if (!manualDate) throw new Error('برجاء إدخال تاريخ الاستحقاق اليدوي.');
    return manualDate;
  }
  var base = basis === 'ReceiptDate' ? receiptDate : invoiceDate;
  if (!base) return '';
  var result = new Date(base.getTime());
  result.setDate(result.getDate() + Number(days || 0));
  return result;
}

function invoiceDeriveStatus_(sentDate, receiptDate, missingDocuments) {
  if (missingDocuments) return 'Documents Missing';
  if (receiptDate) return 'Received';
  if (sentDate) return 'Sent - Awaiting Receipt';
  return 'Not Sent';
}

function invoiceParseDate_(value, label) {
  if (!value) return '';
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) return value;
  var match = String(value).trim().match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!match) throw new Error((label || 'التاريخ') + ' غير صحيح.');
  var date = new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]), 12, 0, 0);
  if (isNaN(date.getTime())) throw new Error((label || 'التاريخ') + ' غير صحيح.');
  return date;
}

function invoiceOutputValue_(header, value) {
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) {
    var format = ['Created_At', 'Updated_At'].indexOf(header) !== -1 ? 'yyyy-MM-dd HH:mm:ss' : 'yyyy-MM-dd';
    return Utilities.formatDate(value, Session.getScriptTimeZone() || 'Africa/Cairo', format);
  }
  return value === null || value === undefined ? '' : value;
}

function invoiceSaveFile_(invoiceId, invoiceNumber, kind, fileData) {
  var bytes;
  try { bytes = Utilities.base64Decode(String(fileData.data || '')); }
  catch (error) { throw new Error('المرفق غير صالح أو تعذر قراءته.'); }
  if (bytes.length > 5 * 1024 * 1024) throw new Error('الحد الأقصى لكل مرفق هو 5 ميجابايت.');
  var root = invoiceGetOrCreateFolder_(DriveApp.getRootFolder(), RETAC_INVOICE_FOLDER);
  var folderName = String(invoiceNumber || invoiceId).replace(/[\\/:*?"<>|]/g, '-').slice(0, 80);
  var folder = invoiceGetOrCreateFolder_(root, folderName);
  var safeName = kind + '_' + String(fileData.name || 'document').replace(/[\\/:*?"<>|]/g, '-');
  var blob = Utilities.newBlob(bytes, String(fileData.mimeType || 'application/octet-stream'), safeName);
  var file = folder.createFile(blob);
  return {name: file.getName(), url: file.getUrl()};
}

function invoiceGetOrCreateFolder_(parent, name) {
  var folders = parent.getFoldersByName(name);
  return folders.hasNext() ? folders.next() : parent.createFolder(name);
}

function invoiceFormatRow_(sheet, rowNumber) {
  sheet.getRange(rowNumber, 5).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(rowNumber, 6).setNumberFormat('#,##0.00');
  sheet.getRange(rowNumber, 9, 1, 2).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(rowNumber, 11).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(rowNumber, 14).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(rowNumber, 23, 1, 3).setNumberFormat('yyyy-mm-dd hh:mm:ss');
}
