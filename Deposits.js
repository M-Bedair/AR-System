/**
 * RETAC AR - PAYMENT ALLOCATION & DEPOSITS V6
 * Keeps the bank receipt in Payments and tracks only the unused balance in Deposits.
 */

function setupPaymentAllocationV6Endpoint_() {
  ensurePaymentAllocationV6_();
  SpreadsheetApp.flush();
  return 'Paid / Deposit / Split workflow is ready.';
}

function ensurePaymentAllocationV6_() {
  ensureColumnsV6_(APP_CONFIG.SHEETS.PAYMENTS, [
    'Allocation_Status', 'Paid_Amount', 'Deposit_Amount'
  ]);

  ensureColumnsV6_(APP_CONFIG.SHEETS.DEPOSITS, [
    'Customer_Name', 'Original_Amount', 'Remaining_Amount',
    'Applied_Amount', 'Source_Payment_ID', 'Updated_At', 'Updated_By'
  ]);
}

function ensureColumnsV6_(sheetName, columns) {
  if (sheetName === APP_CONFIG.SHEETS.PAYMENTS) return paymentsEnsureHeaders_(columns);
  const ss = suiteSpreadsheet_('ar');
  let sh = ss.getSheetByName(sheetName);

  if (!sh) {
    sh = ss.insertSheet(sheetName);
    const schema = DB_SCHEMA[sheetName] || columns;
    sh.getRange(1, 1, 1, schema.length).setValues([schema]);
    sh.setFrozenRows(1);
  }

  let lastColumn = Math.max(sh.getLastColumn(), 1);
  let headers = sh.getRange(1, 1, 1, lastColumn).getValues()[0].map(String);

  columns.forEach(function (column) {
    if (headers.indexOf(column) === -1) {
      lastColumn++;
      sh.getRange(1, lastColumn).setValue(column);
      headers.push(column);
    }
  });

  sh.getRange(1, 1, 1, lastColumn)
    .setFontWeight('bold')
    .setBackground('#0B1730')
    .setFontColor('#D8B45A');
}

function findDepositRowBySourcePayment_(raw, paymentId) {
  const sourceCol = raw.headers.indexOf('Source_Payment_ID');
  const matchedCol = raw.headers.indexOf('Matched_Payment_ID');
  const target = String(paymentId || '').trim();
  for (let r = 1; r < raw.values.length; r++) {
    const source = String(
      (sourceCol >= 0 ? raw.values[r][sourceCol] : '') ||
      (matchedCol >= 0 ? raw.values[r][matchedCol] : '') || ''
    ).trim();
    if (source === target) return r;
  }
  return -1;
}

function savePaymentAllocationEndpoint_(paymentId, allocationStatus, paidAmount, depositAmount, suppressResponse) {
  requireWritePermission_();
  const lock = suiteWriteLock_();
  lock.waitLock(30000);

  try {
    ensurePaymentAllocationV6_();

    paymentId = String(paymentId || '').trim();
    allocationStatus = String(allocationStatus || '').trim();

    if (!paymentId) throw new Error('Payment ID is required.');
    if (['Paid', 'Deposit', 'Split'].indexOf(allocationStatus) === -1) {
      throw new Error('برجاء اختيار Paid أو Deposit أو Split.');
    }

    // Single read of Payments + single read of Deposits instead of the
    // previous tableToObjects_/updateObjectById_ combo, which re-read
    // each sheet in full on every step (3-6 full reads per click).
    const paymentsRaw = readSheetRaw_(APP_CONFIG.SHEETS.PAYMENTS);
    const paymentRow = findRowIndexById_(paymentsRaw, 'Payment_ID', paymentId);
    if (paymentRow === -1) throw new Error('حركة الدفع غير موجودة.');
    const payment = rowToObject_(paymentsRaw, paymentRow);

    if (!String(payment.Customer_ID || '').trim()) {
      throw new Error('اختار العميل واحفظه أولًا قبل تحديد حالة المبلغ.');
    }

    const depositsRaw = readSheetRaw_(APP_CONFIG.SHEETS.DEPOSITS);
    const existingDepositRow = findDepositRowBySourcePayment_(depositsRaw, paymentId);
    const existingDeposit = existingDepositRow !== -1 ? rowToObject_(depositsRaw, existingDepositRow) : null;
    const previouslyApplied = existingDeposit ? moneyV6_(existingDeposit.Applied_Amount) : 0;

    const total = moneyV6_(payment.Amount);
    let paid = moneyV6_(paidAmount);
    let remaining = moneyV6_(depositAmount);

    if (allocationStatus === 'Paid') {
      paid = total;
      remaining = 0;
    } else if (allocationStatus === 'Deposit') {
      paid = previouslyApplied;
      remaining = moneyV6_(total - previouslyApplied);
    }

    if (paid < 0 || remaining < 0) throw new Error('المبالغ لا يمكن أن تكون سالبة.');
    if (paid < previouslyApplied) {
      throw new Error('جزء Paid لا يمكن أن يقل عن الديبوزت المستخدم بالفعل.');
    }
    if (allocationStatus === 'Split' && (paid <= 0 || remaining <= 0)) {
      throw new Error('في حالة Split لازم يكون جزء Paid وجزء Deposit أكبر من صفر.');
    }
    if (Math.abs(moneyV6_(paid + remaining) - total) > 0.009) {
      throw new Error('إجمالي Paid + Deposit لازم يساوي قيمة الحركة: ' + total.toFixed(2));
    }

    const originalDeposit = moneyV6_(remaining + previouslyApplied);
    const now = new Date();
    const user = currentUser_();

    writeRowFields_(paymentsRaw, paymentRow, {
      Allocation_Status: allocationStatus,
      Paid_Amount: paid,
      Deposit_Amount: remaining
    });

    if (remaining > 0) {
      const depositData = {
        Customer_ID: String(payment.Customer_ID || ''),
        Customer_Name: String(payment.Customer_Name || ''),
        Amount: remaining,
        Original_Amount: originalDeposit,
        Remaining_Amount: remaining,
        Applied_Amount: previouslyApplied,
        Deposit_Date: payment.Payment_Date || now,
        Description: payment.Description || '',
        Status: remaining > 0 ? (previouslyApplied > 0 ? 'Partial' : 'Deposit') : 'Paid',
        Source_Payment_ID: paymentId,
        Matched_Payment_ID: paymentId,
        Reference_No: payment.Reference_No || '',
        Notes: existingDeposit ? existingDeposit.Notes || '' : '',
        Updated_At: now,
        Updated_By: user
      };

      if (existingDeposit) {
        writeRowFields_(depositsRaw, existingDepositRow, depositData);
      } else {
        depositData.Deposit_ID = Utilities.getUuid();
        depositData.Created_At = now;
        depositData.Created_By = user;
        appendRowObject_(depositsRaw, depositData);
      }
    } else if (existingDeposit) {
      writeRowFields_(depositsRaw, existingDepositRow, {
        Amount: 0,
        Remaining_Amount: 0,
        Applied_Amount: moneyV6_(existingDeposit.Original_Amount || existingDeposit.Amount),
        Status: 'Paid',
        Updated_At: now,
        Updated_By: user
      });
    }

    logActivity_('Allocate Payment', 'Payments', paymentId + ' -> ' + allocationStatus +
      ' | Paid: ' + paid + ' | Deposit: ' + remaining);
    clearAppCache_();
    SpreadsheetApp.flush();

    if (suppressResponse) return { ok: true };
    return { ok: true, payments: getPaymentsEndpoint_(), deposits: getDepositsEndpoint_() };
  } finally {
    lock.releaseLock();
  }
}

function savePaymentBatchV61Endpoint_(changes) {
  requireWritePermission_();
  if (!Array.isArray(changes) || !changes.length) {
    throw new Error('لا توجد تعديلات للحفظ.');
  }
  const lock = suiteWriteLock_();
  lock.waitLock(30000);

  try {
    ensurePaymentAllocationV6_();
    const ss = suiteSpreadsheet_('ar');
    const paymentSheet = ss.getSheetByName(APP_CONFIG.SHEETS.PAYMENTS);
    const depositSheet = ss.getSheetByName(APP_CONFIG.SHEETS.DEPOSITS);
    const paymentRaw = readSheetRaw_(APP_CONFIG.SHEETS.PAYMENTS);
    const paymentValues = paymentRaw.values;
    const depositValues = depositSheet.getDataRange().getValues();
    const paymentHeaders = paymentRaw.headers;
    const depositHeaders = depositValues[0].map(String);
    const paymentIdCol = paymentHeaders.indexOf('Payment_ID');
    const sourcePaymentCol = depositHeaders.indexOf('Source_Payment_ID');
    const matchedPaymentCol = depositHeaders.indexOf('Matched_Payment_ID');
    const now = new Date();
    const user = currentUser_();

    if (paymentIdCol === -1) throw new Error('Payment_ID column not found.');

    const paymentRows = {};
    for (let r = 1; r < paymentValues.length; r++) {
      paymentRows[String(paymentValues[r][paymentIdCol] || '').trim()] = r;
    }

    const depositRows = {};
    for (let d = 1; d < depositValues.length; d++) {
      const sourceId = String(
        (sourcePaymentCol >= 0 ? depositValues[d][sourcePaymentCol] : '') ||
        (matchedPaymentCol >= 0 ? depositValues[d][matchedPaymentCol] : '') || ''
      ).trim();
      if (sourceId) depositRows[sourceId] = d;
    }

    function paymentValue(rowIndex, field) {
      const col = paymentHeaders.indexOf(field);
      return col >= 0 ? paymentValues[rowIndex][col] : '';
    }

    function setPaymentValue(rowIndex, field, value) {
      const col = paymentHeaders.indexOf(field);
      if (col >= 0) paymentValues[rowIndex][col] = value;
    }

    function depositValue(rowIndex, field) {
      const col = depositHeaders.indexOf(field);
      return col >= 0 ? depositValues[rowIndex][col] : '';
    }

    function setDepositObject(rowIndex, data) {
      Object.keys(data).forEach(function (field) {
        const col = depositHeaders.indexOf(field);
        if (col >= 0) depositValues[rowIndex][col] = data[field];
      });
    }

    changes.forEach(function (change) {
      const paymentId = String(change.paymentId || '').trim();
      const customerId = String(change.customerId || '').trim();
      const requestedName = String(change.customerName || '').trim();
      const allocationStatus = String(change.allocationStatus || '').trim();
      const rowIndex = paymentRows[paymentId];
      const customer = getMasterCustomerForPaymentV44_(customerId);

      if (!paymentId || typeof rowIndex === 'undefined') {
        throw new Error('إحدى حركات التحصيل غير موجودة. حدّث الصفحة وحاول مرة أخرى.');
      }
      if (!customerId || !requestedName || !customer) {
        throw new Error('اختار العميل من القائمة المعتمدة في كل صف تم تعديله.');
      }
      if (allocationStatus && ['Paid', 'Deposit', 'Split'].indexOf(allocationStatus) === -1) {
        throw new Error('برجاء اختيار Paid أو Deposit أو Split.');
      }

      const customerName = customer.Customer_Name;
      setPaymentValue(rowIndex, 'Customer_ID', customerId);
      setPaymentValue(rowIndex, 'Customer_Name', customerName);

      const existingDepositRow = depositRows[paymentId];
      if (!allocationStatus) {
        if (typeof existingDepositRow !== 'undefined') {
          setDepositObject(existingDepositRow, {
            Customer_ID: customerId,
            Customer_Name: customerName,
            Updated_At: now,
            Updated_By: user
          });
        }
        return;
      }

      const total = moneyV6_(paymentValue(rowIndex, 'Amount'));
      const previouslyApplied = typeof existingDepositRow === 'undefined'
        ? 0
        : moneyV6_(depositValue(existingDepositRow, 'Applied_Amount'));
      let paid = moneyV6_(change.paidAmount);
      let remaining = moneyV6_(change.depositAmount);

      if (allocationStatus === 'Paid') {
        paid = total;
        remaining = 0;
      } else if (allocationStatus === 'Deposit') {
        paid = previouslyApplied;
        remaining = moneyV6_(total - previouslyApplied);
      }

      if (paid < 0 || remaining < 0) throw new Error('المبالغ لا يمكن أن تكون سالبة.');
      if (paid < previouslyApplied) throw new Error('جزء Paid لا يمكن أن يقل عن الديبوزت المستخدم بالفعل.');
      if (allocationStatus === 'Split' && (paid <= 0 || remaining <= 0)) {
        throw new Error('في حالة Split لازم يكون جزء Paid وجزء Deposit أكبر من صفر.');
      }
      if (Math.abs(moneyV6_(paid + remaining) - total) > 0.009) {
        throw new Error('إجمالي Paid + Deposit لازم يساوي قيمة الحركة: ' + total.toFixed(2));
      }

      setPaymentValue(rowIndex, 'Allocation_Status', allocationStatus);
      setPaymentValue(rowIndex, 'Paid_Amount', paid);
      setPaymentValue(rowIndex, 'Deposit_Amount', remaining);

      if (remaining > 0) {
        const originalDeposit = moneyV6_(remaining + previouslyApplied);
        const depositData = {
          Customer_ID: customerId,
          Customer_Name: customerName,
          Amount: remaining,
          Original_Amount: originalDeposit,
          Remaining_Amount: remaining,
          Applied_Amount: previouslyApplied,
          Deposit_Date: paymentValue(rowIndex, 'Payment_Date') || now,
          Description: paymentValue(rowIndex, 'Description') || '',
          Status: previouslyApplied > 0 ? 'Partial' : 'Deposit',
          Source_Payment_ID: paymentId,
          Matched_Payment_ID: paymentId,
          Reference_No: paymentValue(rowIndex, 'Reference_No') || '',
          Updated_At: now,
          Updated_By: user
        };

        if (typeof existingDepositRow !== 'undefined') {
          setDepositObject(existingDepositRow, depositData);
        } else {
          depositData.Deposit_ID = Utilities.getUuid();
          depositData.Created_At = now;
          depositData.Created_By = user;
          const newRow = depositHeaders.map(function (header) {
            return Object.prototype.hasOwnProperty.call(depositData, header) ? depositData[header] : '';
          });
          depositValues.push(newRow);
          depositRows[paymentId] = depositValues.length - 1;
        }
      } else if (typeof existingDepositRow !== 'undefined') {
        setDepositObject(existingDepositRow, {
          Amount: 0,
          Remaining_Amount: 0,
          Applied_Amount: moneyV6_(depositValue(existingDepositRow, 'Original_Amount') || depositValue(existingDepositRow, 'Amount')),
          Status: 'Paid',
          Customer_ID: customerId,
          Customer_Name: customerName,
          Updated_At: now,
          Updated_By: user
        });
      }
    });

    if (paymentValues.length > 1) {
      paymentSheet.getRange(2, 1, paymentValues.length - 1, paymentHeaders.length)
        .setValues(paymentValues.slice(1));
    }
    if (depositValues.length > 1) {
      depositSheet.getRange(2, 1, depositValues.length - 1, depositHeaders.length)
        .setValues(depositValues.slice(1));
    }

    logActivity_('Batch Allocate Payments', 'Payments', changes.length + ' payment changes saved');
    clearAppCache_();
    SpreadsheetApp.flush();

    return {
      ok: true,
      saved: changes.length,
      payments: getPaymentsEndpoint_(),
      deposits: getDepositsEndpoint_()
    };
  } finally {
    lock.releaseLock();
  }
}

function getDepositsEndpoint_() {
  ensurePaymentAllocationV6_();

  return tableToObjects_(APP_CONFIG.SHEETS.DEPOSITS)
    .map(function (row) {
      const original = moneyV6_(row.Original_Amount || row.Amount);
      const applied = moneyV6_(row.Applied_Amount);
      const remaining = row.Remaining_Amount === '' || row.Remaining_Amount === null ||
        typeof row.Remaining_Amount === 'undefined'
        ? moneyV6_(original - applied)
        : moneyV6_(row.Remaining_Amount);

      return {
        Deposit_ID: String(row.Deposit_ID || ''),
        Customer_ID: String(row.Customer_ID || ''),
        Customer_Name: String(row.Customer_Name || ''),
        Original_Amount: original,
        Applied_Amount: applied,
        Remaining_Amount: remaining,
        Deposit_Date: browserSafeDate_(row.Deposit_Date),
        Description: String(row.Description || ''),
        Status: String(row.Status || 'Deposit'),
        Source_Payment_ID: String(row.Source_Payment_ID || row.Matched_Payment_ID || ''),
        Reference_No: String(row.Reference_No || ''),
        Notes: String(row.Notes || '')
      };
    })
    .filter(function (row) {
      return row.Remaining_Amount > 0 && row.Status !== 'Paid';
    })
    .sort(function (a, b) {
      return new Date(b.Deposit_Date) - new Date(a.Deposit_Date);
    });
}

function applyDepositToPaidEndpoint_(depositId, amount) {
  requireWritePermission_();
  const lock = suiteWriteLock_();
  lock.waitLock(30000);

  try {
    ensurePaymentAllocationV6_();
    depositId = String(depositId || '').trim();

    // Single read of Deposits, single read of Payments (only if needed),
    // instead of 4 full-sheet reads + 2 full-row rewrites as before.
    const depositsRaw = readSheetRaw_(APP_CONFIG.SHEETS.DEPOSITS);
    const depositRow = findRowIndexById_(depositsRaw, 'Deposit_ID', depositId);
    if (depositRow === -1) throw new Error('الديبوزت غير موجود.');
    const deposit = rowToObject_(depositsRaw, depositRow);

    const original = moneyV6_(deposit.Original_Amount || deposit.Amount);
    const oldApplied = moneyV6_(deposit.Applied_Amount);
    const oldRemaining = deposit.Remaining_Amount === '' || deposit.Remaining_Amount === null ||
      typeof deposit.Remaining_Amount === 'undefined'
      ? moneyV6_(original - oldApplied)
      : moneyV6_(deposit.Remaining_Amount);
    const used = amount === '' || amount === null || typeof amount === 'undefined'
      ? oldRemaining
      : moneyV6_(amount);

    if (used <= 0) throw new Error('اكتب مبلغًا أكبر من صفر.');
    if (used > oldRemaining) throw new Error('المبلغ أكبر من رصيد الديبوزت المتاح.');

    const newApplied = moneyV6_(oldApplied + used);
    const newRemaining = moneyV6_(oldRemaining - used);
    const now = new Date();
    const user = currentUser_();

    writeRowFields_(depositsRaw, depositRow, {
      Amount: newRemaining,
      Applied_Amount: newApplied,
      Remaining_Amount: newRemaining,
      Status: newRemaining > 0 ? 'Partial' : 'Paid',
      Updated_At: now,
      Updated_By: user
    });

    const paymentId = String(deposit.Source_Payment_ID || deposit.Matched_Payment_ID || '');
    if (paymentId) {
      const paymentsRaw = readSheetRaw_(APP_CONFIG.SHEETS.PAYMENTS);
      const paymentRow = findRowIndexById_(paymentsRaw, 'Payment_ID', paymentId);
      if (paymentRow !== -1) {
        const payment = rowToObject_(paymentsRaw, paymentRow);
        writeRowFields_(paymentsRaw, paymentRow, {
          Allocation_Status: newRemaining > 0 ? 'Split' : 'Paid',
          Paid_Amount: moneyV6_(moneyV6_(payment.Paid_Amount) + used),
          Deposit_Amount: newRemaining
        });
      }
    }

    logActivity_('Apply Deposit', 'Deposits', depositId + ' | Applied: ' + used +
      ' | Remaining: ' + newRemaining);
    clearAppCache_();
    SpreadsheetApp.flush();

    return { ok: true, payments: getPaymentsEndpoint_(), deposits: getDepositsEndpoint_() };
  } finally {
    lock.releaseLock();
  }
}

function moneyV6_(value) {
  return Math.round((Number(value) || 0) * 100) / 100;
}
