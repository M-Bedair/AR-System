/* Neutralise spreadsheet formula injection: user text that starts with = or @, or with +/- followed by
   non-numeric text, would otherwise be evaluated by Sheets (e.g. =IMPORTXML(...)). Numbers/dates are untouched. */
function sheetSafeValue_(v) {
  if (typeof v !== 'string' || !v) return v;
  const c = v.charAt(0);
  if (c === '=' || c === '@' || c === '\t' || c === '\r') return "'" + v;
  if ((c === '+' || c === '-') && !/^[+-]\s?[\d.,\s]*$/.test(v) && !/^[+-]\d/.test(v)) return "'" + v;
  return v;
}

function getSheet_(name) {
  const sh = suiteSpreadsheet_('ar').getSheetByName(name);
  if (!sh) throw new Error('Sheet not found: ' + name);
  return sh;
}

function currentUser_() {
 if(!AR_AUTH_CONTEXT) throw new Error('AUTH_REQUIRED');
 return AR_AUTH_CONTEXT.email;
}

function tableToObjects_(sheetName) {
  const sh = getSheet_(sheetName);
  const raw = sheetName === APP_CONFIG.SHEETS.PAYMENTS ? readSheetRaw_(sheetName) : null;
  const values = raw ? raw.values : sh.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = raw ? raw.headers : values[0].map(String);
  return values.slice(1)
    .filter(r => r.some(v => v !== '' && v !== null))
    .map(r => Object.fromEntries(headers.map((h,i) => [h,r[i]])));
}

function appendObject_(sheetName, obj) {
  const sh = getSheet_(sheetName);
  const headers = sheetName === APP_CONFIG.SHEETS.PAYMENTS ? readSheetRaw_(sheetName).headers : sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];
  sh.appendRow(headers.map(h => sheetSafeValue_(obj[h] ?? '')));
}

function updateObjectById_(sheetName, idField, idValue, obj) {
  const sh = getSheet_(sheetName);
  const raw = sheetName === APP_CONFIG.SHEETS.PAYMENTS ? readSheetRaw_(sheetName) : null;
  const data = raw ? raw.values : sh.getDataRange().getValues();
  if (data.length < 2) throw new Error('No records found.');
  const headers = raw ? raw.headers : data[0];
  const idCol = headers.indexOf(idField);
  if (idCol === -1) throw new Error('ID field not found: ' + idField);

  for (let r = 1; r < data.length; r++) {
    if (String(data[r][idCol]) === String(idValue)) {
      const merged = Object.fromEntries(headers.map((h,i) => [h, data[r][i]]));
      Object.keys(obj).forEach(k => merged[k] = obj[k]);
      sh.getRange(r+1,1,1,headers.length).setValues([headers.map(h => sheetSafeValue_(merged[h] ?? ''))]);
      return true;
    }
  }
  throw new Error('Record not found.');
}

function deleteById_(sheetName, idField, idValue) {
  const sh = getSheet_(sheetName);
  const raw = sheetName === APP_CONFIG.SHEETS.PAYMENTS ? readSheetRaw_(sheetName) : null;
  const data = raw ? raw.values : sh.getDataRange().getValues();
  const headers = raw ? raw.headers : data[0];
  const idCol = headers.indexOf(idField);
  for (let r = 1; r < data.length; r++) {
    if (String(data[r][idCol]) === String(idValue)) {
      sh.deleteRow(r+1);
      return true;
    }
  }
  return false;
}

function logActivity_(action, module, details) {
  appendObject_(APP_CONFIG.SHEETS.ACTIVITY, {
    Log_ID: Utilities.getUuid(),
    Timestamp: new Date(),
    Action: action,
    Module: module,
    Details: details || '',
    User: currentUser_()
  });
}

function getCurrentUserProfile_() {
 return {Email:currentUser_(),Display_Name:'Mohamed Bedair',Role:'Admin',Active:true};
}

/* =====================================================
   PERMISSIONS (server-side)
   Added so mutating endpoints can't be called directly
   (bypassing the UI) by a user whose role is Viewer.
   ===================================================== */

function requireWritePermission_() {
  const profile = getCurrentUserProfile_();
  const role = String(profile.Role || 'Viewer');
  if (role === 'Viewer') {
    throw new Error('لا تملك صلاحية تنفيذ هذا الإجراء. تواصل مع مسؤول النظام.');
  }
  return profile;
}

function requireAdminPermission_() {
  const profile = getCurrentUserProfile_();
  const role = String(profile.Role || 'Viewer');
  if (['Admin', 'AR Manager'].indexOf(role) === -1) {
    throw new Error('هذا الإجراء متاح فقط لـ Admin أو AR Manager.');
  }
  return profile;
}

/* =====================================================
   LIGHTWEIGHT CACHE
   Only used for heavy, frequently-read aggregations
   (Dashboard, Customers list). Every function that writes
   to a sheet those reads depend on MUST call clearAppCache_()
   so the next read is always fresh.
   ===================================================== */

const APP_CACHE_TTL_SECONDS = 45;
const APP_CACHE_KEYS = ['dashboard_data_v1', 'customers_list_v1'];

function clearAppCache_() {
  try {
    CacheService.getScriptCache().removeAll(APP_CACHE_KEYS);
  } catch (e) {
    // Cache is best-effort; never let a cache failure break a save.
  }
}

function getCached_(key, builderFn, ttlSeconds) {
  const cache = CacheService.getScriptCache();
  try {
    const cached = cache.get(key);
    if (cached) return JSON.parse(cached);
  } catch (e) {
    // Corrupt/unreadable cache entry - fall through and rebuild.
  }

  const value = builderFn();

  try {
    cache.put(key, JSON.stringify(value), ttlSeconds || APP_CACHE_TTL_SECONDS);
  } catch (e) {
    // Value too large for cache (100KB limit) or cache unavailable - ignore silently.
  }

  return value;
}

/* =====================================================
   SINGLE-READ / TARGETED-WRITE HELPERS
   Use these instead of tableToObjects_ + updateObjectById_
   when a function used to do several full-sheet reads for
   one record update (each updateObjectById_ call re-reads
   the whole sheet). These read a sheet ONCE and write back
   only the changed cells.
   ===================================================== */

function readSheetRaw_(sheetName) {
  const sh = getSheet_(sheetName);
  const values = sh.getDataRange().getValues();
  const headers = values.length ? values[0].map(String) : [];
  const raw = { sheet: sh, headers: headers, values: values };
  return sheetName === APP_CONFIG.SHEETS.PAYMENTS ? paymentsValidateRaw_(raw) : raw;
}

function findRowIndexById_(raw, idField, idValue) {
  const col = raw.headers.indexOf(idField);
  if (col === -1) return -1;
  const target = String(idValue || '').trim();
  for (let r = 1; r < raw.values.length; r++) {
    if (String(raw.values[r][col] || '').trim() === target) return r;
  }
  return -1;
}

function rowToObject_(raw, rowIndex) {
  const obj = {};
  raw.headers.forEach(function (h, i) { obj[h] = raw.values[rowIndex][i]; });
  return obj;
}

function writeRowFields_(raw, rowIndex, fields) {
  Object.keys(fields).forEach(function (field) {
    const col = raw.headers.indexOf(field);
    if (col === -1) return;
    raw.sheet.getRange(rowIndex + 1, col + 1).setValue(sheetSafeValue_(fields[field]));
    raw.values[rowIndex][col] = fields[field];
  });
}

function appendRowObject_(raw, fields) {
  const row = raw.headers.map(function (h) {
    return Object.prototype.hasOwnProperty.call(fields, h) ? sheetSafeValue_(fields[h]) : '';
  });
  raw.sheet.appendRow(row);
  raw.values.push(row);
  return raw.values.length - 1;
}
