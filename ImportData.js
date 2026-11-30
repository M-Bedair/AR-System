/* =====================================================
   DAILY IMPORT ENGINE
   ===================================================== */


/* =====================================================
   AR AGING IMPORT
   ===================================================== */

function importARAgingRowsEndpoint_(payload) {

  requireWritePermission_();

  if (!payload || !Array.isArray(payload.rows)) {
    throw new Error('بيانات AR Aging غير صالحة.');
  }

  const rows = payload.rows.filter(function (row) {
    return !isARAgingSummaryRowServer_(
      row.Customer_Name,
      row.Customer_Code
    );
  });

  const sourceFile = String(payload.sourceFile || '');
  const asOfDate = payload.asOfDate
    ? new Date(payload.asOfDate)
    : new Date();

  if (!rows.length) {
    throw new Error('لم يتم العثور على بيانات AR Aging داخل الملف.');
  }

  const sh = getSheet_(APP_CONFIG.SHEETS.AR_AGING);

  // Preserve manual follow-up fields before replacing today's aging.
  const previous = tableToObjects_(APP_CONFIG.SHEETS.AR_AGING);
  const manualByCode = {};

  previous.forEach(function (row) {

    const code = normalizeText_(row.Customer_Code);

    if (!code) {
      return;
    }

    manualByCode[code] = {
      Customer_ID: row.Customer_ID || '',
      Status: row.Status || '',
      Last_Contact: row.Last_Contact || '',
      Days_Since_Contact: row.Days_Since_Contact || '',
      Notes: row.Notes || ''
    };

  });

  // Create/update Customer Master automatically.
  const customerMap = syncCustomersFromAging_(rows);

  const batchId = Utilities.getUuid();

  const output = rows.map(function (row) {

    const code = normalizeText_(row.Customer_Code);
    const old = manualByCode[code] || {};
    const customerId = customerMap[code] || old.Customer_ID || '';

    const month5 = toNumber_(row.Month_5_Plus);

    return [
      customerId,
      row.Customer_Code || '',
      row.Customer_Name || '',
      toNumber_(row.On_Hold_Balance),
      toNumber_(row.Month_1),
      toNumber_(row.Month_2),
      toNumber_(row.Month_3),
      toNumber_(row.Month_4),
      month5,
      toNumber_(row.Total_Balance),
      old.Status || autoAgingStatus_(month5),
      old.Last_Contact || '',
      old.Days_Since_Contact || '',
      old.Notes || '',
      asOfDate,
      batchId,
      sourceFile
    ];

  });

  pvArchiveAging_(getARAgingRowsEndpoint_());
  clearDataRows_(sh);

  if (output.length) {
    sh.getRange(2, 1, output.length, DB_SCHEMA.AR_Aging.length)
      .setValues(output);
  }

  appendAgingHistory_(output, asOfDate);
  pvArchiveAging_(getARAgingRowsEndpoint_());

  logActivity_(
    'Import AR Aging',
    'AR Aging',
    output.length + ' customers imported from ' + sourceFile
  );

  clearAppCache_();

  return {
    ok: true,
    imported: output.length,
    batchId: batchId
  };
}


/* =====================================================
   BANK STATEMENT IMPORT
   ===================================================== */

function importBankStatementRowsEndpoint_(payload) {

  requireWritePermission_();

  if (!payload || !Array.isArray(payload.rows)) {
    throw new Error('بيانات كشف الحساب غير صالحة.');
  }

  const rows = payload.rows;
  const sourceFile = String(payload.sourceFile || '');

  if (!rows.length) {
    throw new Error('لم يتم العثور على حركات دائنة داخل كشف الحساب.');
  }

  const existing = tableToObjects_(APP_CONFIG.SHEETS.PAYMENTS);
  const existingRefs = new Set(
    existing
      .map(function (row) {
        return String(row.Reference_No || '');
      })
      .filter(Boolean)
  );

  const batchId = Utilities.getUuid();
  const now = new Date();
  const user = currentUser_();

  let added = 0;
  let skipped = 0;
  // Reviewed sender aliases are persistent metadata, not financial instructions.
  // Read once per import; the existing arRpc financial lease serializes imports/saves.
  const metadata = bankReadMetadata_();
  const senderIndex = metadata.senders;

  rows.forEach(function (row) {

    const amount = toNumber_(row.Amount);

    if (!amount) {
      return;
    }

    const paymentDate = normalizeIncomingDate_(row.Payment_Date);
    const description = String(row.Description || '').trim();
    const paymentType = classifyBankTransaction_(description);

    const fingerprint = paymentFingerprint_(
      amount,
      paymentDate,
      description
    );

    if (existingRefs.has(fingerprint)) {
      skipped++;
      return;
    }

    const senderMatch = paymentType === 'Customer Collection'
      ? bankMatchCounterparty_(description, senderIndex)
      : {status: 'unknown', customer: null};
    const knownCustomer = senderMatch.status === 'known' ? senderMatch.customer : null;

    appendObject_(APP_CONFIG.SHEETS.PAYMENTS, {
      Payment_ID: Utilities.getUuid(),

      // Identity only. Classification/allocation and all financial amounts retain
      // their existing import behavior, including Unassigned customer collections.
      Customer_Name: knownCustomer ? knownCustomer.Customer_Name : '',

      Customer_ID: knownCustomer ? knownCustomer.Customer_ID : '',
      Amount: amount,
      Payment_Date: paymentDate,
      Description: description,
      Payment_Type: paymentType,
      Status: paymentType === 'Customer Collection'
        ? 'Unassigned'
        : 'Classified',
      Comment: '',
      Reference_No: fingerprint,
      Import_Batch_ID: batchId,
      Source_File: sourceFile,
      Created_At: now,
      Created_By: user
    });

    existingRefs.add(fingerprint);
    added++;

  });

  logActivity_(
    'Import Bank Statement',
    'Payments',
    added + ' added, ' + skipped + ' duplicate(s) skipped from ' + sourceFile
  );

  clearAppCache_();
  SpreadsheetApp.flush();

  return {
    ok: true,
    added: added,
    skipped: skipped,
    counterpartyUnavailable: metadata.sendersUnavailable,
    batchId: batchId,
    payments: getPaymentsEndpoint_()
  };
}


/* =====================================================
   PAYMENT / BANK STATEMENT VIEW
   ===================================================== */

function getPaymentsEndpoint_() {

  ensurePaymentAllocationV6_();

  const rows =
    tableToObjects_(
      APP_CONFIG.SHEETS.PAYMENTS
    );
  const metadata = bankReadMetadata_();
  const senderIndex = metadata.senders;
  const bankNotes = metadata.notes;

  return rows
    .map(function (row) {

      const description =
        String(
          row.Description || ''
        ).trim();

      const type =
        row.Payment_Type ||
        classifyBankTransaction_(
          description
        );

      return {
        Payment_ID:
          String(row.Payment_ID || ''),

        Customer_Name:
          String(row.Customer_Name || ''),

        Customer_ID:
          String(row.Customer_ID || ''),

        Amount:
          toNumber_(row.Amount),

        Allocation_Status:
          String(row.Allocation_Status || ''),

        Paid_Amount:
          toNumber_(row.Paid_Amount),

        Deposit_Amount:
          toNumber_(row.Deposit_Amount),

        Payment_Date:
          browserSafeDate_(
            row.Payment_Date
          ),

        Description:
          description,

        Payment_Type:
          type,

        Status:
          String(
            row.Status ||
            (
              type ===
              'Customer Collection'
                ? 'Unassigned'
                : 'Classified'
            )
          ),

        Comment:
          bankComment_(row, bankNotes),

        Comment_Unavailable:
          metadata.notesUnavailable,

        Counterparty_Match:
          metadata.sendersUnavailable
            ? {status: 'unavailable', aliases: [], customer: null}
            : type === 'Customer Collection'
            ? bankMatchCounterparty_(description, senderIndex)
            : {status: 'unknown', aliases: [], customer: null},

        Reference_No:
          String(row.Reference_No || ''),

        Import_Batch_ID:
          String(row.Import_Batch_ID || ''),

        Source_File:
          String(row.Source_File || ''),

        Created_At:
          browserSafeDate_(
            row.Created_At
          ),

        Created_By:
          String(row.Created_By || '')
      };

    })
    .sort(function (a, b) {

      return (
        new Date(b.Payment_Date) -
        new Date(a.Payment_Date)
      );

    });
}


function browserSafeDate_(value) {

  if (
    value === '' ||
    value === null ||
    typeof value === 'undefined'
  ) {
    return '';
  }

  const date =
    value instanceof Date
      ? value
      : new Date(value);

  if (
    isNaN(date.getTime())
  ) {
    return String(value);
  }

  return Utilities.formatDate(
    date,
    APP_CONFIG.TZ,
    "yyyy-MM-dd'T'HH:mm:ss"
  );
}


/* =====================================================
   CUSTOMER SYNC
   ===================================================== */

function syncCustomersFromAging_(agingRows) {

  const existing = tableToObjects_(APP_CONFIG.SHEETS.CUSTOMERS);
  const map = {};

  existing.forEach(function (customer) {

    const code = normalizeText_(customer.Customer_Code);

    if (code) {
      map[code] = customer.Customer_ID;
    }

  });

  agingRows.forEach(function (row) {

    const code = normalizeText_(row.Customer_Code);
    const name = String(row.Customer_Name || '').trim();

    if (!code || !name) {
      return;
    }

    if (map[code]) {

      updateObjectById_(
        APP_CONFIG.SHEETS.CUSTOMERS,
        'Customer_ID',
        map[code],
        {
          Customer_Name: name,
          Customer_Code: row.Customer_Code || '',
          Updated_At: new Date(),
          Updated_By: currentUser_()
        }
      );

      return;
    }

    const id = Utilities.getUuid();

    appendObject_(APP_CONFIG.SHEETS.CUSTOMERS, {
      Customer_ID: id,
      Customer_Name: name,
      Customer_Code: row.Customer_Code || '',
      Contact_Person: '',
      Phone: '',
      Email: '',
      WhatsApp: '',
      Notes: '',
      Status: 'Active',
      Created_At: new Date(),
      Created_By: currentUser_(),
      Updated_At: new Date(),
      Updated_By: currentUser_()
    });

    map[code] = id;

  });

  return map;
}


/* =====================================================
   AR HISTORY
   ===================================================== */

function appendAgingHistory_(rows, snapshotDate) {

  const sumCol = function (index) {

    return rows.reduce(function (sum, row) {
      return sum + toNumber_(row[index]);
    }, 0);

  };

  appendObject_(APP_CONFIG.SHEETS.AR_HISTORY, {
    Snapshot_ID: Utilities.getUuid(),
    Snapshot_Date: snapshotDate,
    Total_AR: sumCol(9),
    On_Hold_Balance: sumCol(3),
    Month_1: sumCol(4),
    Month_2: sumCol(5),
    Month_3: sumCol(6),
    Month_4: sumCol(7),
    Month_5_Plus: sumCol(8),
    Collected_Today: 0
  });
}


/* =====================================================
   HELPERS
   ===================================================== */

function clearDataRows_(sheet) {

  const lastRow = sheet.getLastRow();

  if (lastRow > 1) {
    sheet.getRange(
      2,
      1,
      lastRow - 1,
      sheet.getLastColumn()
    ).clearContent();
  }
}


function toNumber_(value) {

  if (typeof value === 'number') {
    return isFinite(value) ? value : 0;
  }

  let text = String(value || '')
    .trim()
    .replace(/,/g, '')
    .replace(/\s/g, '');

  if (!text) {
    return 0;
  }

  // Accounting negatives: (1,000.00)
  if (/^\(.*\)$/.test(text)) {
    text = '-' + text.slice(1, -1);
  }

  const number = Number(text);

  return isFinite(number) ? number : 0;
}


function normalizeText_(value) {

  return String(value || '')
    .trim()
    .replace(/\s+/g, ' ')
    .toLowerCase();
}


function normalizeIncomingDate_(value) {

  if (value instanceof Date) {
    return value;
  }

  if (typeof value === 'number') {

    // Excel serial date.
    const utcDays = Math.floor(value - 25569);
    const utcValue = utcDays * 86400;
    const dateInfo = new Date(utcValue * 1000);

    const fractionalDay = value - Math.floor(value);
    let totalSeconds = Math.floor(86400 * fractionalDay);

    const seconds = totalSeconds % 60;
    totalSeconds -= seconds;

    const hours = Math.floor(totalSeconds / (60 * 60));
    const minutes = Math.floor(totalSeconds / 60) % 60;

    return new Date(
      dateInfo.getFullYear(),
      dateInfo.getMonth(),
      dateInfo.getDate(),
      hours,
      minutes,
      seconds
    );
  }

  const parsed = new Date(value);

  if (!isNaN(parsed.getTime())) {
    return parsed;
  }

  return new Date();
}


function paymentFingerprint_(
  amount,
  paymentDate,
  description
) {

  const dateKey = Utilities.formatDate(
    new Date(paymentDate),
    APP_CONFIG.TZ,
    'yyyy-MM-dd'
  );

  const raw = [
    Number(amount).toFixed(2),
    dateKey,
    normalizeText_(description)
  ].join('|');

  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    raw,
    Utilities.Charset.UTF_8
  );

  return digest.map(function (byte) {
    const value = (byte + 256) % 256;
    return ('0' + value.toString(16)).slice(-2);
  }).join('');
}


function autoAgingStatus_(month5Plus) {

  return Number(month5Plus) > 0
    ? 'Critical'
    : 'Normal';
}


/* =====================================================
   SUMMARY ROW PROTECTION
   ===================================================== */

function isARAgingSummaryRowServer_(
  customerName,
  customerCode
) {

  const customer =
    normalizeText_(customerName);

  const code =
    normalizeText_(customerCode);

  const summaryNames = [
    'city ledger hotel',
    'total',
    'grand total',
    'sub total',
    'subtotal'
  ];

  if (
    summaryNames.indexOf(customer) !== -1
  ) {
    return true;
  }

  if (
    customer.indexOf('total') === 0
  ) {
    return true;
  }

  if (
    code === 'total' ||
    code === 'grand total' ||
    code === '90120020'
  ) {
    return true;
  }

  return false;
}



/* =====================================================
   BANK TRANSACTION CLASSIFICATION
   ===================================================== */

function classifyBankTransaction_(description) {

  const text = String(description || '').trim();
  const english = text.toLowerCase();

  // Card / Visa settlements
  if (english.indexOf('batch number') !== -1) {
    return 'Visa';
  }

  // Vodafone Cash / mobile payment settlements
  if (english.indexOf('total mobil payment') !== -1) {
    return 'Vodafone Cash';
  }

  // Hotel cash revenue deposited by treasury employee Fayez
  if (text.indexOf('فايز') !== -1) {
    return 'Hotel Revenue';
  }

  // Everything else is treated as customer collection
  return 'Customer Collection';
}


/* =====================================================
   AR AGING DETAILS
   ===================================================== */

function getARAgingRowsEndpoint_() {

  return tableToObjects_(
    APP_CONFIG.SHEETS.AR_AGING
  )
    .map(function (row) {

      const safe = {};

      Object.keys(row).forEach(
        function (key) {

          const value = row[key];

          if (value instanceof Date) {

            safe[key] =
              Utilities.formatDate(
                value,
                APP_CONFIG.TZ,
                "yyyy-MM-dd'T'HH:mm:ss"
              );

          } else {

            safe[key] = value;

          }

        }
      );

      return safe;

    })
    .sort(
      function (a, b) {

        return (
          Number(b.Total_Balance || 0) -
          Number(a.Total_Balance || 0)
        );

      }
    );
}


/* =====================================================
   ONE-TIME CLEANUP FOR CITY LEDGER HOTEL
   ===================================================== */

function cleanupCityLedger90120020Endpoint_() {

  const targetCode = '90120020';
  const targetName = 'city ledger hotel';

  let removedAging = 0;
  let removedCustomers = 0;

  const agingSheet =
    getSheet_(
      APP_CONFIG.SHEETS.AR_AGING
    );

  const agingData =
    agingSheet.getDataRange().getValues();

  if (agingData.length > 1) {

    const headers = agingData[0];
    const codeCol =
      headers.indexOf('Customer_Code');
    const nameCol =
      headers.indexOf('Customer_Name');

    for (
      let r = agingData.length - 1;
      r >= 1;
      r--
    ) {

      const code =
        String(
          agingData[r][codeCol] || ''
        ).trim();

      const name =
        String(
          agingData[r][nameCol] || ''
        ).trim().toLowerCase();

      if (
        code === targetCode ||
        name === targetName
      ) {
        agingSheet.deleteRow(r + 1);
        removedAging++;
      }
    }
  }

  const customerSheet =
    getSheet_(
      APP_CONFIG.SHEETS.CUSTOMERS
    );

  const customerData =
    customerSheet
      .getDataRange()
      .getValues();

  if (customerData.length > 1) {

    const headers =
      customerData[0];

    const codeCol =
      headers.indexOf('Customer_Code');

    const nameCol =
      headers.indexOf('Customer_Name');

    for (
      let r = customerData.length - 1;
      r >= 1;
      r--
    ) {

      const code =
        String(
          customerData[r][codeCol] || ''
        ).trim();

      const name =
        String(
          customerData[r][nameCol] || ''
        ).trim().toLowerCase();

      if (
        code === targetCode ||
        name === targetName
      ) {
        customerSheet.deleteRow(r + 1);
        removedCustomers++;
      }
    }
  }

  SpreadsheetApp.flush();

  return {
    removedFromARAging:
      removedAging,
    removedFromCustomers:
      removedCustomers
  };
}
