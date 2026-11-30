/** Owner-invoked live repair only. Never called by setup, imports, UI or arRpc. */
var PAYMENTS_REPAIR_PLAN_ = 'PAYMENTS_ID_REPAIR_PLAN_V1';
var PAYMENTS_REPAIR_TTL_ = 10*60*1000;

function paymentsRepairJson_(value) {
  if (Array.isArray(value)) return '['+value.map(paymentsRepairJson_).join(',')+']';
  if (value && typeof value === 'object') return '{'+Object.keys(value).sort().map(function(key) {
    return JSON.stringify(key)+':'+paymentsRepairJson_(value[key]);
  }).join(',')+'}';
  return JSON.stringify(value);
}

// Sheets can emit empty CellData differently after a literal cell is filled.
// Compare actual formula/structure metadata, not those incidental placeholders.
function paymentsRepairBookJson_(book,excludedSheetId) {
  var copy = JSON.parse(JSON.stringify(book));
  copy.sheets = (copy.sheets || []).filter(function(sheet) { return sheet.properties.sheetId !== excludedSheetId; });
  if (excludedSheetId !== undefined) {
    if (copy.namedRanges) copy.namedRanges = copy.namedRanges.filter(function(named) { return !named.range || named.range.sheetId !== excludedSheetId; });
    if (copy.developerMetadata) copy.developerMetadata = copy.developerMetadata.filter(function(metadata) {
      var location = metadata.location || {};
      return location.sheetId !== excludedSheetId && (!location.dimensionRange || location.dimensionRange.sheetId !== excludedSheetId);
    });
  }
  copy.sheets.forEach(function(sheet) {
    var cells = [];
    (sheet.data || []).forEach(function(block) {
      (block.rowData || []).forEach(function(row,r) {
        (row.values || []).forEach(function(cell,c) {
          var value = {};
          if (cell.userEnteredValue && typeof cell.userEnteredValue.formulaValue === 'string') value.formula = cell.userEnteredValue.formulaValue;
          ['pivotTable','dataValidation','dataSourceFormula'].forEach(function(key) { if (cell[key]) value[key] = cell[key]; });
          if (Object.keys(value).length) cells.push({row:(block.startRow || 0)+r,column:(block.startColumn || 0)+c,value:value});
        });
      });
    });
    cells.sort(function(a,b) { return a.row-b.row || a.column-b.column; });
    delete sheet.data; sheet.repairAuditCells = cells;
  });
  return paymentsRepairJson_(copy);
}

function paymentsRepairRead_() {
  if (typeof Sheets === 'undefined') throw new Error('فعّل خدمة Google Sheets API في محرر Apps Script أولًا؛ لم تتغير البيانات.');
  var ss = suiteSpreadsheet_('ar'), sh = ss.getSheetByName(APP_CONFIG.SHEETS.PAYMENTS);
  if (!sh) throw new Error('Payments source missing; no sheet was created.');
  var id = ss.getId(), gid = sh.getSheetId();
  // Only formula/structure metadata from other sheets, never their literal data.
  var fields = 'spreadsheetId,namedRanges,developerMetadata,sheets(properties,developerMetadata,basicFilter,filterViews,protectedRanges,merges,conditionalFormats,charts,slicers,bandedRanges,tables,data(startRow,startColumn,rowData(values(userEnteredValue(formulaValue),pivotTable,dataValidation,dataSourceFormula))))';
  var book = Sheets.Spreadsheets.get(id,{includeGridData:true,fields:fields});
  var target = (book.sheets || []).filter(function(sheet) { return sheet.properties.sheetId === gid; })[0];
  if (book.spreadsheetId !== id || !target || target.properties.title !== APP_CONFIG.SHEETS.PAYMENTS) {
    throw new Error('Payments source changed; no data changed.');
  }
  var response = Sheets.Spreadsheets.Values.get(id,"'Payments'",{valueRenderOption:'UNFORMATTED_VALUE',dateTimeRenderOption:'SERIAL_NUMBER'});
  var input = response.values || [], width = Math.max(1,input.reduce(function(max,row) { return Math.max(max,row.length); },0));
  var values = input.map(function(row) { return Array.from({length:width},function(_,column) { return row[column] === undefined ? '' : row[column]; }); });
  return {id:id,gid:gid,sheet:sh,book:book,values:values,url:'https://docs.google.com/spreadsheets/d/'+id+'/edit#gid='+gid};
}

function paymentsRepairAnalyze_(snapshot) {
  var values = snapshot.values, headers = values[0] || [], schema = paymentsSchema_(), seen = Object.create(null);
  var normalized = headers.map(function(value) { return String(value).trim().toLowerCase(); });
  if (normalized[0] !== 'payment_id' || normalized[1] !== 'payment_id' || normalized.filter(function(h) { return h === 'payment_id'; }).length !== 2) {
    throw new Error('Repair requires exactly two Payment_ID headers at A1 and B1. No data changed.');
  }
  normalized.forEach(function(key,index) {
    var name = schema.names[key]; if (!name || name === 'Payment_ID') return;
    if (seen[name]) throw new Error('Duplicate payment column '+name+' at '+seen[name]+','+(index+1)+'. No data changed.');
    seen[name] = index+1;
  });
  var fillRows = [], conflicts = [], missing = [], duplicates = [], invalid = [], used = Object.create(null), count = 0;
  function valid(value) { return (typeof value === 'string' && value.trim() && value.length <= 100 && !/[\x00-\x1f\x7f]/.test(value)) || (typeof value === 'number' && isFinite(value)); }
  for (var r=1;r<values.length;r++) {
    var row = values[r]; if (!row.some(function(v) { return v !== '' && v !== null; })) continue;
    count++; var a = row[0], b = row[1], aBlank = a === '' || a === null, bBlank = b === '' || b === null;
    if (bBlank) missing.push(r+1);
    else if (!valid(b) || (!aBlank && !valid(a))) invalid.push(r+1);
    else if (!aBlank && a !== b) conflicts.push(r+1);
    else if (aBlank) fillRows.push(r+1);
    if (!bBlank && valid(b)) {
      var key = String(b).trim();
      if (Object.prototype.hasOwnProperty.call(used,key)) { duplicates.push(used[key]); duplicates.push(r+1); }
      else used[key] = r+1;
    }
  }
  var blockers = paymentsRepairDependencies_(snapshot.book,snapshot.gid);
  return {canApply:!conflicts.length && !missing.length && !duplicates.length && !invalid.length && !blockers.length,
    sourceId:snapshot.id,sheetId:snapshot.gid,sourceUrl:snapshot.url,scannedRows:Math.max(0,values.length-1),populatedRows:count,
    fillRows:fillRows,conflictRows:conflicts,missingBRows:missing,invalidIdRows:invalid,
    duplicateIdRows:duplicates.filter(function(row,index,list) { return list.indexOf(row) === index; }),dependencyBlockers:blockers};
}

function paymentsRepairFingerprint_(snapshot) {
  return suiteHash_(paymentsRepairJson_({id:snapshot.id,gid:snapshot.gid,values:snapshot.values,book:paymentsRepairBookJson_(snapshot.book)}));
}

/** Fresh full live scan. Stores only approval metadata, never payment values. */
function previewPaymentsIdRepair() {
  suiteOwner_(); var lock = suiteWriteLock_(); lock.waitLock(10000);
  try {
    suiteOwner_(); var props = PropertiesService.getScriptProperties(); props.deleteProperty(PAYMENTS_REPAIR_PLAN_);
    var snapshot = paymentsRepairRead_(), report = paymentsRepairAnalyze_(snapshot);
    if (report.canApply) {
      var code = Utilities.getUuid(), expires = Date.now()+PAYMENTS_REPAIR_TTL_;
      props.setProperty(PAYMENTS_REPAIR_PLAN_,JSON.stringify({owner:Session.getActiveUser().getEmail(),sourceId:snapshot.id,
        sheetId:snapshot.gid,fingerprint:paymentsRepairFingerprint_(snapshot),code:code,expires:expires}));
      report.confirmationCode = code; report.expiresAt = new Date(expires).toISOString();
    }
    report.status = report.canApply ? 'ready_for_manual_confirmation' : 'blocked';
    report.requiresExternalDependencyReview = true; report.requiresMaintenanceWindow = true;
    var result = {
      scannedRows:report.scannedRows,
      differenceCount:snapshot.values.slice(1).filter(function(row) { return row[0] !== row[1]; }).length,
      fillableRowsCount:report.fillRows.length,
      conflictRowsCount:report.conflictRows.length,
      missingBRowsCount:report.missingBRows.length,missingBRows:report.missingBRows,
      invalidIdRowsCount:report.invalidIdRows.length,invalidIdRows:report.invalidIdRows,
      duplicateIdRowsCount:report.duplicateIdRows.length,duplicateIdRows:report.duplicateIdRows,
      dependencyBlockers:report.dependencyBlockers,
      blockingReasons:[
        report.conflictRows.length ? 'CONFLICTING_IDS' : '',
        report.missingBRows.length ? 'MISSING_B_ID' : '',
        report.invalidIdRows.length ? 'INVALID_ID' : '',
        report.duplicateIdRows.length ? 'DUPLICATE_IDS_ACROSS_ROWS' : '',
        report.dependencyBlockers.length ? 'DEPENDENCY_BLOCKERS' : ''
      ].filter(function(reason) { return reason !== ''; }),
      canApply:report.canApply,status:report.status,
      requiresExternalDependencyReview:report.requiresExternalDependencyReview,
      requiresMaintenanceWindow:report.requiresMaintenanceWindow
    };
    console.log(JSON.stringify(result));
    return report;
  } finally { lock.releaseLock(); }
}

function paymentsRepairBatch_(snapshot,requests,phase) {
  try { return Sheets.Spreadsheets.batchUpdate({requests:requests},snapshot.id); }
  catch (error) {
    // Never retry a mutation automatically: a lost response can mean it committed.
    throw new Error('تعذر تأكيد مرحلة '+phase+'. لا تكرر التأكيد القديم؛ افحص المصدر والنسخة الاحتياطية ثم ابدأ معاينة جديدة. / Repair result unconfirmed; inspect live state before retrying.');
  }
}

/** Explicit owner confirmation only. No defaults, automatic calls or UI prompts. */
function confirmPaymentsIdRepair(confirmation) {
  suiteOwner_();
  var keys = ['confirmationCode','sourceId','externalDependenciesReviewed','maintenanceWindowConfirmed','backupConfirmed','requireIdenticalIds'];
  if (!confirmation || Object.keys(confirmation).some(function(key) { return keys.indexOf(key)<0; }) ||
      typeof confirmation.confirmationCode !== 'string' || typeof confirmation.sourceId !== 'string' ||
      confirmation.externalDependenciesReviewed !== true || confirmation.maintenanceWindowConfirmed !== true || confirmation.backupConfirmed !== true ||
      (Object.prototype.hasOwnProperty.call(confirmation,'requireIdenticalIds') && confirmation.requireIdenticalIds !== true)) {
    throw new Error('Manual source, external-dependency, maintenance-window and backup confirmations are required. No data changed.');
  }
  var lock = suiteWriteLock_(); lock.waitLock(10000);
  try {
    suiteOwner_(); var props = PropertiesService.getScriptProperties(), stored = props.getProperty(PAYMENTS_REPAIR_PLAN_);
    if (!stored) throw new Error('No current repair preview; run previewPaymentsIdRepair first.');
    var plan = JSON.parse(stored);
    if (plan.owner !== Session.getActiveUser().getEmail() || plan.expires <= Date.now() || plan.code !== confirmation.confirmationCode || plan.sourceId !== confirmation.sourceId) {
      throw new Error('Repair confirmation expired or does not match owner/source. No data changed.');
    }
    var before = paymentsRepairRead_(), report = paymentsRepairAnalyze_(before);
    if (!report.canApply || before.id !== plan.sourceId || before.gid !== plan.sheetId || paymentsRepairFingerprint_(before) !== plan.fingerprint) {
      throw new Error('Live data or dependencies changed; run a fresh preview. No data changed.');
    }
    if (confirmation.requireIdenticalIds === true && (report.fillRows.length || before.values.slice(1).some(function(row) { return row[0] !== row[1]; }))) {
      throw new Error('Removal-only confirmation requires identical A/B IDs in every row; A will not be backfilled. No data changed.');
    }
    var backupId, occupied = before.book.sheets.map(function(sheet) { return sheet.properties.sheetId; });
    do { backupId = Math.floor(Math.random()*2000000000)+1; } while (occupied.indexOf(backupId)>=0);
    var backupName = 'Payments_Backup_'+Date.now()+'_'+Utilities.getUuid().slice(0,8);
    var requests = [{duplicateSheet:{sourceSheetId:before.gid,newSheetId:backupId,newSheetName:backupName,insertSheetIndex:before.book.sheets.length}}];
    var expected = before.values.map(function(row) { return row.slice(); });
    report.fillRows.forEach(function(row) {
      var id = before.values[row-1][1], entered = typeof id === 'number' ? {numberValue:id} : {stringValue:id};
      expected[row-1][0] = id;
      requests.push({updateCells:{start:{sheetId:before.gid,rowIndex:row-1,columnIndex:0},rows:[{values:[{userEnteredValue:entered}]}],fields:'userEnteredValue'}});
    });
    // Backup plus A-only fills are one atomic batch; nothing else is rewritten.
    props.deleteProperty(PAYMENTS_REPAIR_PLAN_);
    paymentsRepairBatch_(before,requests,'backup_and_fill_A');
    var synced = paymentsRepairRead_();
    var syncedReport = paymentsRepairAnalyze_(synced);
    if (!syncedReport.canApply || syncedReport.fillRows.length || synced.id !== before.id || synced.gid !== before.gid ||
        paymentsRepairJson_(synced.values) !== paymentsRepairJson_(expected) || paymentsRepairBookJson_(synced.book,backupId) !== paymentsRepairBookJson_(before.book)) {
      throw new Error('Post-fill verification changed; B was NOT removed. Inspect '+before.url+' and backup '+backupName+'.');
    }
    paymentsValidateRaw_({sheet:synced.sheet,headers:synced.values[0].map(String),values:synced.values});
    // Native structural deletion adjusts normal references to surviving C+ columns.
    paymentsRepairBatch_(synced,[{deleteDimension:{range:{sheetId:before.gid,dimension:'COLUMNS',startIndex:1,endIndex:2}}}],'delete_duplicate_B');
    var after = paymentsRepairRead_(), finalExpected = expected.map(function(row) { return [row[0]].concat(row.slice(2)); });
    if (after.id !== before.id || after.gid !== before.gid || paymentsRepairJson_(after.values) !== paymentsRepairJson_(finalExpected)) {
      throw new Error('Deletion result needs manual verification. Do not rerun; inspect source and backup '+backupName+'.');
    }
    paymentsValidateRaw_({sheet:after.sheet,headers:after.values[0].map(String),values:after.values});
    clearAppCache_();
    return {ok:true,status:'repaired',sourceUrl:after.url,scannedRows:report.scannedRows,copiedRows:report.fillRows,
      removedColumn:'B',backupSheet:backupName,backupUrl:'https://docs.google.com/spreadsheets/d/'+before.id+'/edit#gid='+backupId};
  } finally { lock.releaseLock(); }
}
