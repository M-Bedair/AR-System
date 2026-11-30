function prepareDailyImportSystemEndpoint_() {

  const ss = suiteSpreadsheet_('ar');

  if (!ss) {
    throw new Error('افتح Google Sheet الخاص بالسيستم ثم شغّل الدالة.');
  }

  // Validate Payments before any legacy preparation can touch another table.
  paymentsEnsureHeaders_(DB_SCHEMA.Payments);

  upgradeSheetHeaders_(
    APP_CONFIG.SHEETS.AR_AGING,
    DB_SCHEMA.AR_Aging,
    true
  );

  upgradeSheetHeaders_(
    APP_CONFIG.SHEETS.PAYMENTS,
    DB_SCHEMA.Payments,
    true
  );

  upgradeSheetHeaders_(
    APP_CONFIG.SHEETS.AR_HISTORY,
    DB_SCHEMA.AR_History,
    true
  );

  logActivity_(
    'Prepare Daily Import',
    'System',
    'AR Aging and Payments prepared for fresh daily import workflow'
  );

  SpreadsheetApp.flush();

  return 'Daily import system is ready.';
}


function upgradeSheetHeaders_(sheetName, headers, clearOldData) {

  // Payments upgrades are additive; never clear or rebuild financial history.
  if (sheetName === APP_CONFIG.SHEETS.PAYMENTS) return paymentsEnsureHeaders_(headers);

  const ss = suiteSpreadsheet_('ar');

  let sh = ss.getSheetByName(sheetName);

  if (!sh) {
    sh = ss.insertSheet(sheetName);
  }

  if (clearOldData) {
    sh.clear();
  } else {
    sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), headers.length))
      .clearContent();
  }

  sh.getRange(1, 1, 1, headers.length)
    .setValues([headers])
    .setFontWeight('bold')
    .setBackground('#0B1730')
    .setFontColor('#D8B45A');

  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, headers.length);
}


function upgradeBankClassificationV3Endpoint_() {
  // Retain the entry point without reclassifying or rewriting historical rows.
  paymentsEnsureHeaders_(DB_SCHEMA.Payments);
  SpreadsheetApp.flush();
  return 'Payments schema checked; existing data and classification are unchanged.';
}
