/** Payments schema guard. It never rewrites, deletes or moves existing cells. */
function paymentsSchema_() {
  var names = Object.create(null), headers = [];
  DB_SCHEMA.Payments.forEach(function(value) {
    var name = String(value == null ? '' : value).trim(), key = name.toLowerCase();
    if (!name || Object.prototype.hasOwnProperty.call(names,key)) {
      throw new Error('Invalid Payments schema: empty or duplicate field '+name+'; No data changed.');
    }
    names[key] = name; headers.push(name);
  });
  return {names:names,headers:headers};
}

/** Keep every physical index, including both proven-compatible ID mirrors. */
function paymentsValidateRaw_(raw) {
  var schema = paymentsSchema_(), original = raw.headers.slice(), seen = Object.create(null), ids = [];
  var diagnostic = {sheet:raw.sheet,headers:original};
  var headers = original.map(function(value,index) {
    var text = String(value == null ? '' : value), name = schema.names[text.trim().toLowerCase()];
    if (!name) return text;
    if (Object.prototype.hasOwnProperty.call(seen,name) && name !== 'Payment_ID') {
      throw bankPaymentColumnError_(diagnostic,name,seen[name],index+1);
    }
    if (name === 'Payment_ID') ids.push(index+1);
    if (!Object.prototype.hasOwnProperty.call(seen,name)) seen[name] = index+1;
    return name;
  });
  if (!ids.length && raw.values.slice(1).some(function(row) {
    return row.some(function(value) { return value !== '' && value !== null && value !== undefined; });
  })) throw new Error('Missing payment column: Payment_ID; populated Payments requires manual source review. No data changed.');
  if (ids.length > 1) {
    var invalid = [], used = Object.create(null), first = ids[0]-1;
    for (var r=1;r<raw.values.length;r++) {
      var row = raw.values[r];
      if (!row.some(function(v) { return v !== '' && v !== null && v !== undefined; })) continue;
      var value = row[first], validType = typeof value === 'string' || (typeof value === 'number' && isFinite(value));
      var key = validType ? String(value).trim() : '';
      var equal = validType && key && ids.every(function(column) { return row[column-1] === value; });
      if (!equal) invalid.push(r+1);
      if (key) {
        if (Object.prototype.hasOwnProperty.call(used,key)) { invalid.push(used[key]); invalid.push(r+1); }
        else used[key] = r+1;
      }
    }
    if (invalid.length) {
      var rows = invalid.filter(function(row,index,list) { return list.indexOf(row) === index; }).sort(function(a,b) { return a-b; });
      var error = bankPaymentColumnError_(diagnostic,'Payment_ID',ids[0],ids[1]);
      throw new Error(error.message+' Conflicting or missing IDs / duplicate payment rows: '+rows.slice(0,20).join(',')+
        (rows.length>20?' (and '+(rows.length-20)+' more)':'')+'. Review the original source; no column was changed.');
    }
    raw.paymentIdMirrorColumns = ids;
  } else {
    delete raw.paymentIdMirrorColumns;
  }
  raw.headers = headers;
  return raw;
}

/** All Payments header creation/migration callers share the same native lock. */
function paymentsEnsureHeaders_(required) {
  var schema = paymentsSchema_(), needed = [], requested = Object.create(null);
  if (!Array.isArray(required)) throw new Error('Invalid Payments required columns; No data changed.');
  required.forEach(function(value) {
    var name = schema.names[String(value == null ? '' : value).trim().toLowerCase()];
    if (!name || Object.prototype.hasOwnProperty.call(requested,name)) {
      throw new Error('Invalid Payments required columns: unknown or duplicate field; No data changed.');
    }
    requested[name] = true; needed.push(name);
  });
  var lock = suiteWriteLock_(); lock.waitLock(30000);
  try {
    var ss = suiteSpreadsheet_('ar'), sh = ss.getSheetByName(APP_CONFIG.SHEETS.PAYMENTS);
    if (!sh) {
      sh = ss.insertSheet(APP_CONFIG.SHEETS.PAYMENTS);
      paymentsGrowColumns_(sh,schema.headers.length);
      sh.getRange(1,1,1,schema.headers.length).setValues([schema.headers]);
      sh.setFrozenRows(1);
      return sh;
    }
    var values = sh.getDataRange().getValues();
    var raw = paymentsValidateRaw_({sheet:sh,headers:values.length?values[0].map(String):[],values:values});
    var empty = !sh.getLastRow() && !sh.getLastColumn();
    var missing = (empty ? schema.headers : needed).filter(function(name) { return raw.headers.indexOf(name)<0; });
    if (missing.length) {
      // Physical width, rather than a filtered list, preserves all unrelated cells.
      var start = Math.max(sh.getLastColumn(),raw.headers.length)+1;
      // Sheets reports an empty sheet's data range as A1. Start a truly empty one at A.
      if (!sh.getLastRow() && !sh.getLastColumn()) start = 1;
      paymentsGrowColumns_(sh,start+missing.length-1);
      sh.getRange(1,start,1,missing.length).setValues([missing]);
    }
    return sh;
  } finally { lock.releaseLock(); }
}

function paymentsGrowColumns_(sheet,count) {
  if (sheet.getMaxColumns && sheet.insertColumnsAfter) {
    var maximum = sheet.getMaxColumns();
    if (count>maximum) sheet.insertColumnsAfter(maximum,count-maximum);
  }
}

/** Owner editor diagnostic: source/header metadata only, never payment values. */
function inspectPaymentsSchema() {
  suiteOwner_();
  var sh = getSheet_(APP_CONFIG.SHEETS.PAYMENTS), values = sh.getDataRange().getValues();
  var raw = paymentsValidateRaw_({sheet:sh,headers:values.length?values[0].map(String):[],values:values});
  if (raw.headers.indexOf('Payment_ID') < 0) throw new Error('Missing payment column: Payment_ID; No data changed.');
  var parent = sh.getParent ? sh.getParent() : null;
  var id = parent && parent.getId ? parent.getId() : '';
  var gid = sh.getSheetId ? sh.getSheetId() : '';
  return {status:raw.paymentIdMirrorColumns?'mirrored_compatible':'unique',sheet:APP_CONFIG.SHEETS.PAYMENTS,
    paymentIdColumns:raw.paymentIdMirrorColumns || raw.headers.reduce(function(out,name,index) { if(name==='Payment_ID') out.push(index+1); return out; },[]),
    rowCount:values.slice(1).filter(function(row) { return row.some(function(v) { return v!=='' && v!==null && v!==undefined; }); }).length,
    columns:raw.headers.map(function(name,index) { return {column:index+1,header:name}; }),
    sourceUrl:id?'https://docs.google.com/spreadsheets/d/'+id+'/edit#gid='+gid:''};
}
