/**
 * =====================================================
 * RETAC AR - BANK PAYMENT CUSTOMER LINK V4.4
 * =====================================================
 * Saves the selected APPROVED master customer into Payments.
 * Stores:
 * - Customer_ID = A/R No.
 * - Customer_Name = approved customer name
 */

function savePaymentCustomerV44Endpoint_(
  paymentId,
  customerId,
  customerName
) {

  requireWritePermission_();

  const lock = suiteWriteLock_();
  lock.waitLock(30000);
  try {
    return savePaymentCustomerV44_(paymentId, customerId, customerName);
  } finally {
    lock.releaseLock();
  }
}

function savePaymentCustomerV44_(
  paymentId,
  customerId,
  customerName
) {

  paymentId =
    String(
      paymentId || ''
    ).trim();

  customerId =
    String(
      customerId || ''
    ).trim();

  if (!paymentId) {
    throw new Error(
      'Payment ID is required.'
    );
  }

  if (!customerId) {
    throw new Error(
      'برجاء اختيار العميل من القائمة المعتمدة.'
    );
  }

  var customer =
    getMasterCustomerForPaymentV44_(
      customerId
    );

  if (!customer) {
    throw new Error(
      'العميل المختار غير موجود في قائمة العملاء المعتمدة.'
    );
  }

  customerName =
    customer.Customer_Name;

  var ss =
    suiteSpreadsheet_('ar');

  var sh =
    ss.getSheetByName(
      'Payments'
    );

  if (!sh) {
    throw new Error(
      'Payments sheet not found.'
    );
  }

  // One shared schema path: never guess between differing Payment_ID columns.
  paymentsEnsureHeaders_(['Customer_Name','Customer_ID']);
  var paymentRaw = readSheetRaw_(APP_CONFIG.SHEETS.PAYMENTS);
  var values = paymentRaw.values;
  var headers = paymentRaw.headers;
  var paymentIdCol = headers.indexOf('Payment_ID');
  var customerNameCol = headers.indexOf('Customer_Name');
  var customerIdCol = headers.indexOf('Customer_ID');
  if (paymentIdCol < 0) throw new Error('Payment_ID column not found.');

  var foundRow = -1;

  for (
    var r = 1;
    r < values.length;
    r++
  ) {

    if (
      String(
        values[r][paymentIdCol] ||
        ''
      ).trim() === paymentId
    ) {
      foundRow = r + 1;
      break;
    }
  }

  if (foundRow === -1) {
    throw new Error(
      'Payment transaction not found.'
    );
  }

  // Combined into rectangular writes instead of two separate
  // getRange/setValue round-trips when the columns are adjacent.
  if (customerIdCol + 1 === customerNameCol) {
    sh.getRange(foundRow, customerIdCol + 1, 1, 2)
      .setValues([[customerId, customerName]]);
  } else if (customerNameCol + 1 === customerIdCol) {
    sh.getRange(foundRow, customerNameCol + 1, 1, 2)
      .setValues([[customerName, customerId]]);
  } else {
    sh.getRange(foundRow, customerNameCol + 1).setValue(customerName);
    sh.getRange(foundRow, customerIdCol + 1).setValue(customerId);
  }

  SpreadsheetApp.flush();

  return {
    ok: true,
    Payment_ID: paymentId,
    Customer_ID: customerId,
    Customer_Name: customerName
  };
}
