var SUITE_CONTRACTS = (function(){
/*******************************************************
 * RETAC CONTRACT MANAGEMENT SYSTEM — Simple Edition
 * Backend: Google Apps Script
 *
 * Sheets:
 *  - Contracts   : the contract + its detailed rate table in one row
 *  - History     : every change (feeds Notifications + History page)
 *  - Users       : Username / Password(hashed) / Role / Active / per-user
 *                  permission overrides
 *  - Permissions : Role -> default permissions for that role. Editable
 *                  from inside the app now (Users -> Roles & Permissions),
 *                  no need to touch the sheet by hand.
 *
 * CONTRACT DATA MODEL (v2 — detailed hotel-style agreement)
 * ----------------------------------------------------------
 * A contract now mirrors the real printed agreement:
 *   - Company info + contract no + validity dates + an optional free-text
 *     "validity note" for wording like "valid from the date of your
 *     acceptance till December 31st 2026".
 *   - RoomRatesJSON: an array of room-type blocks, each with Single /
 *     Double / Triple occupancy rows, each row carrying Rack / Foreigner /
 *     Egyptian-Resident rates. Fully flexible — a contract can have one
 *     room type or many.
 *       [{ roomType:'Standard Room', occupancy:[
 *           { type:'Single', rack:130, foreigner:100, egyptian:2700 }, ... ]}]
 *   - Lunch/Dinner supplements, each split Egyptian (EGP) / Foreigner (USD).
 *   - NotesJSON / BenefitsJSON / AvailabilityJSON: each a plain array of
 *     bullet-point strings, shown as their own section on the contract
 *     document (matching "Notes", "<Company> benefits", "Room availability"
 *     on the printed agreement).
 *   - AttachmentFileId / AttachmentFileName / AttachmentUrl: an optional
 *     PDF of the actual signed contract, stored in Google Drive. These
 *     three columns are updated ONLY by uploadContractFile /
 *     removeContractAttachment — never by addContract/updateContract —
 *     so a normal contract save never wipes out an attached file.
 *
 * PERMISSIONS MODEL
 * ------------------
 * 1) Every user has a Role (admin / sales / reservations / accounts).
 *    Each role has DEFAULT permissions, stored in the "Permissions" sheet
 *    and editable from the Roles & Permissions tab in the app.
 * 2) On top of that, any individual user can have PERSONAL OVERRIDES
 *    (e.g. "Ahmed is 'reservations' but should also be able to delete
 *    contracts"). Overrides win over the role default. No override =
 *    the user just follows their role's default.
 *
 * AUTH MODEL
 * ----------
 * Custom username/password login (not tied to a Google account).
 * On login the server creates a short-lived session token (kept in
 * CacheService, 6h) and the browser keeps that token in
 * sessionStorage. Every server call that reads/writes data passes
 * that token, and the server re-checks it (and the user's current
 * role/permissions/overrides) on every single call.
 *
 * NOTE: The UI (Index/CSS/JS) is bilingual (English/Arabic) with a
 * client-side toggle. This backend stays language-agnostic on
 * purpose — statuses, roles, etc. are returned as stable English
 * keys ('Active', 'admin', ...) and the front-end JS translates
 * them for display. Don't localize anything here.
 *
 * IMPORTANT — WHY addContract READS HEADERS FROM THE SHEET:
 * -----------------------------------------------------------
 * If a sheet already existed before some of the headers below were
 * added to CONTRACT_HEADERS, ensureSheet_() appends the missing
 * headers at the END of the header row — it never reorders existing
 * columns, to avoid disturbing existing data. That means the actual
 * column order in a live spreadsheet can differ from the order of
 * CONTRACT_HEADERS in this file. addContract() therefore builds each
 * new row by reading the sheet's REAL header row and mapping every
 * value to the column with the matching header name — never by
 * assuming positional order matches CONTRACT_HEADERS. (updateContract
 * already worked this way via headers.indexOf(); addContract now does
 * the same.)
 *******************************************************/

const APP_NAME = 'RETAC Contract Management System';

const CONTRACTS_SHEET   = 'Contracts';
const HISTORY_SHEET     = 'History';
const USERS_SHEET       = 'ContractUsers';
const PERMISSIONS_SHEET = 'Permissions';

const CONTRACT_HEADERS = [
  'ID','CompanyName','ContractNo','StartDate','EndDate','ValidityNote',
  'RoomRatesJSON','LunchEgyptian','LunchForeigner','DinnerEgyptian','DinnerForeigner',
  'NotesJSON','BenefitsJSON','AvailabilityJSON',
  'CreatedAt','CreatedBy','UpdatedAt','UpdatedBy',
  'AttachmentFileId','AttachmentFileName','AttachmentUrl'
];

// key (payload/front-end name) -> { col: sheet column header, type: text|number|json }
// Order here does not matter — CONTRACT_HEADERS controls the actual sheet
// column order for BRAND NEW sheets only. This map just tells
// addContract/updateContract how to read/compare/store each field.
//
// NOTE: AttachmentFileId / AttachmentFileName / AttachmentUrl are
// deliberately NOT in this map. They are managed exclusively by
// uploadContractFile() / removeContractAttachment() so that a normal
// addContract/updateContract call never overwrites an attached file.
const CONTRACT_FIELD_MAP = {
  companyName:     { col: 'CompanyName',      type: 'text'   },
  contractNo:      { col: 'ContractNo',       type: 'text'   },
  startDate:       { col: 'StartDate',        type: 'text'   },
  endDate:         { col: 'EndDate',          type: 'text'   },
  validityNote:    { col: 'ValidityNote',     type: 'text'   },
  roomRates:       { col: 'RoomRatesJSON',    type: 'json'   },
  lunchEgyptian:   { col: 'LunchEgyptian',    type: 'number' },
  lunchForeigner:  { col: 'LunchForeigner',   type: 'number' },
  dinnerEgyptian:  { col: 'DinnerEgyptian',   type: 'number' },
  dinnerForeigner: { col: 'DinnerForeigner',  type: 'number' },
  notes:           { col: 'NotesJSON',        type: 'json'   },
  benefits:        { col: 'BenefitsJSON',     type: 'json'   },
  availability:    { col: 'AvailabilityJSON', type: 'json'   }
};

const HISTORY_HEADERS = ['ID','ContractID','CompanyName','Type','Timestamp','User','ChangesJSON'];

const USERS_HEADERS = [
  'ID','Username','PasswordHash','Salt','DisplayName','Role',
  'Active','SeenHistoryJSON','PermissionOverridesJSON','CreatedAt','CreatedBy'
];

const PERMISSIONS_HEADERS = ['Role','CanAdd','CanEdit','CanDelete','CanManageUsers'];

const PERM_KEYS = ['canAdd','canEdit','canDelete','canManageUsers'];

// Default roles & what they can do out of the box. Change these later
// from the "Roles & Permissions" tab in the app (Users page) — no code
// changes needed.
const DEFAULT_PERMISSIONS = [
  ['admin',        true,  true,  true,  true],
  ['sales',        true,  true,  true,  false],
  ['reservations', false, false, false, false],
  ['accounts',     false, false, false, false]
];

const ROLE_ORDER  = ['admin', 'sales', 'reservations', 'accounts'];
const ROLE_LABELS = { admin: 'Admin', sales: 'Sales', reservations: 'Reservations', accounts: 'Accounts' };

const SESSION_TTL_SECONDS = 6 * 60 * 60; // 6 hours

// Name of the Google Drive folder where uploaded contract PDFs are stored.
const ATTACHMENTS_FOLDER_NAME = 'RETAC Contract Attachments';

// Max PDF size accepted by uploadContractFile (bytes). Keep in sync with
// the client-side check in JS.html (15 MB there too).
const MAX_ATTACHMENT_BYTES = 15 * 1024 * 1024;


/* ===================== serving the web app ===================== */






/* ===================== sheet bootstrap ===================== */

function ensureSheets_(){ const ss=suiteSpreadsheet_('contracts'); ensureSheet_(ss,CONTRACTS_SHEET,CONTRACT_HEADERS);ensureSheet_(ss,HISTORY_SHEET,HISTORY_HEADERS); }

// Creates the sheet with the given headers if it doesn't exist yet.
// If it already exists (e.g. from an older version of this app), any
// headers that are missing get appended as new columns automatically —
// existing data and columns are never touched, removed or reordered.
// (Old columns from the v1 flat rate model — Single/Double/Triple/Lunch/
// Dinner/Notes — are simply left in place and ignored by the code below;
// see migrateOldFlatContractsToDetailedFormat() to carry their data over.)
//
// Because this function never reorders columns, the sheet's real header
// order can end up different from CONTRACT_HEADERS above once headers
// have been appended incrementally over time. addContract() is written
// to be safe for that (see the big comment at the top of this file).
function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    return sh;
  }
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const existingHeaders = sh.getRange(1, 1, 1, lastCol).getValues()[0].filter(h => h !== '');
  const missing = headers.filter(h => existingHeaders.indexOf(h) === -1);
  if (missing.length) {
    const startCol = existingHeaders.length + 1;
    sh.getRange(1, startCol, 1, missing.length).setValues([missing]);
    sh.getRange(1, startCol, 1, missing.length).setFontWeight('bold');
  }
  return sh;
}

function getSheet_(name) {
  return suiteSpreadsheet_('contracts').getSheetByName(name);
}

function sheetToObjects_(sheet) {
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0];
  return values.slice(1)
    .filter(r => r[0] !== '' && r[0] !== null)
    .map(row => {
      const obj = {};
      headers.forEach((h, i) => obj[h] = row[i]);
      return obj;
    });
}

function toIso_(v) {
  return v instanceof Date ? v.toISOString() : (v || '');
}

function toBool_(v) {
  return v === true || String(v).toUpperCase() === 'TRUE';
}

// Generic safe JSON parse with a fallback value (used for every
// RoomRatesJSON / NotesJSON / BenefitsJSON / AvailabilityJSON column).
function safeParseJson_(str, fallback) {
  if (!str) return fallback;
  try {
    const parsed = JSON.parse(str);
    return parsed === null || parsed === undefined ? fallback : parsed;
  } catch (err) {
    return fallback;
  }
}


/* ===================== password hashing ===================== */

function hashPassword_(password, salt) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(password) + '::' + String(salt)
  );
  return bytes.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
}


/* ===================== permissions (role defaults) ===================== */

function getPermissionsMap_() {
  const rows = sheetToObjects_(getSheet_(PERMISSIONS_SHEET));
  const map = {};
  rows.forEach(r => {
    map[String(r.Role).toLowerCase().trim()] = {
      canAdd: toBool_(r.CanAdd),
      canEdit: toBool_(r.CanEdit),
      canDelete: toBool_(r.CanDelete),
      canManageUsers: toBool_(r.CanManageUsers)
    };
  });
  return map;
}

function permissionsForRole_(role) {
  const map = getPermissionsMap_();
  return map[role] || { canAdd: false, canEdit: false, canDelete: false, canManageUsers: false };
}

function getRolePermissionsList_() {
  const map = getPermissionsMap_();
  return ROLE_ORDER.map(role => Object.assign(
    { role: role, label: ROLE_LABELS[role] },
    map[role] || { canAdd: false, canEdit: false, canDelete: false, canManageUsers: false }
  ));
}

function updateRolePermissions(token, role, perms) {
  requirePermission_(token, 'canManageUsers');
  role = String(role || '').toLowerCase().trim();
  if (!ROLE_LABELS[role]) throw new Error('Unknown role.');

  const sheet = getSheet_(PERMISSIONS_SHEET);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const roleCol = headers.indexOf('Role');
  const rowValues = [role, !!perms.canAdd, !!perms.canEdit, !!perms.canDelete, !!perms.canManageUsers];

  let rowIndex = -1;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][roleCol]).toLowerCase().trim() === role) { rowIndex = i; break; }
  }
  if (rowIndex === -1) {
    sheet.appendRow(rowValues);
  } else {
    sheet.getRange(rowIndex + 1, 1, 1, rowValues.length).setValues([rowValues]);
  }
  return getBootstrap(token);
}


/* ===================== per-user permission overrides ===================== */

function parseOverrides_(json) {
  let overrides = {};
  try { overrides = JSON.parse(json || '{}'); } catch (err) { overrides = {}; }
  const clean = {};
  PERM_KEYS.forEach(k => {
    if (Object.prototype.hasOwnProperty.call(overrides, k)) clean[k] = !!overrides[k];
  });
  return clean;
}

function sanitizeOverridesInput_(overrides) {
  const clean = {};
  if (!overrides) return clean;
  PERM_KEYS.forEach(k => {
    if (Object.prototype.hasOwnProperty.call(overrides, k) && overrides[k] !== null && overrides[k] !== undefined) {
      clean[k] = !!overrides[k];
    }
  });
  return clean;
}

// Role default, with this specific user's personal overrides applied on top.
function effectivePermissions_(role, overrides) {
  const base = permissionsForRole_(role);
  const eff = {};
  PERM_KEYS.forEach(k => {
    eff[k] = Object.prototype.hasOwnProperty.call(overrides, k) ? overrides[k] : base[k];
  });
  return eff;
}


/* ===================== sessions / auth ===================== */

function newToken_() {
  return Utilities.getUuid() + Utilities.getUuid();
}

function getUserByUsername_(username) {
  const users = sheetToObjects_(getSheet_(USERS_SHEET));
  return users.find(u => String(u.Username).toLowerCase().trim() === String(username).toLowerCase().trim());
}

function login(username, password) {
  ensureSheets_();
  if (!username || !password) {
    return { ok: false, error: 'Please enter a username and password.' };
  }
  const user = getUserByUsername_(username);
  if (!user) {
    return { ok: false, error: 'Incorrect username or password.' };
  }
  if (!toBool_(user.Active)) {
    return { ok: false, error: 'This account has been disabled. Contact an administrator.' };
  }
  const computed = hashPassword_(password, user.Salt);
  if (computed !== user.PasswordHash) {
    return { ok: false, error: 'Incorrect username or password.' };
  }

  const token = newToken_();
  CacheService.getScriptCache().put(
    'session_' + token,
    JSON.stringify({ username: user.Username }),
    SESSION_TTL_SECONDS
  );

  return { ok: true, token: token, user: publicUser_(user) };
}

function logout(token) {
  if (token) CacheService.getScriptCache().remove('session_' + token);
  return { ok: true };
}

function publicUser_(user) {
  const role = String(user.Role || '').toLowerCase().trim();
  const overrides = parseOverrides_(user.PermissionOverridesJSON);
  return {
    id: user.ID,
    username: user.Username,
    displayName: user.DisplayName || user.Username,
    role: role,
    label: ROLE_LABELS[role] || role,
    permissions: effectivePermissions_(role, overrides),
    overrides: overrides
  };
}

// Validates the token and returns the *current* user record (fresh from
// the sheet, so a role/permission change takes effect immediately — no
// need to wait for the token to expire).
function requireSession_(token){var u=SUITE_OPERATION_ACTOR;if(!u)throw new Error('Sign in required');return {raw:{ID:u.username,SeenHistoryJSON:'[]'},pub:{id:u.username,username:u.username,displayName:u.name,role:u.admin?'admin':'user',permissions:{canAdd:suiteCan_(u,'contracts','contracts','add'),canEdit:suiteCan_(u,'contracts','contracts','edit'),canDelete:suiteCan_(u,'contracts','contracts','delete'),canManageUsers:false}}};}

function requirePermission_(token,key){return requireSession_(token);}


/* ===================== status logic ===================== */

function getContractStatus_(startDate, endDate) {
  const start = startDate ? new Date(startDate) : null;
  const end = endDate ? new Date(endDate) : null;
  if (!start || !end || isNaN(start) || isNaN(end)) return 'Unknown';
  const today = new Date(); today.setHours(0,0,0,0);
  start.setHours(0,0,0,0); end.setHours(0,0,0,0);
  if (today < start) return 'Upcoming';
  if (today > end) return 'Expired';
  return 'Active';
}


/* ===================== reads ===================== */

function getBootstrap(token) {
  const session = requireSession_(token);
  const contracts = getContracts_();
  const stats = { total: contracts.length, active: 0, upcoming: 0, expired: 0 };
  contracts.forEach(c => {
    if (c.status === 'Active') stats.active++;
    else if (c.status === 'Upcoming') stats.upcoming++;
    else if (c.status === 'Expired') stats.expired++;
  });

  let seenIds = JSON.parse(PropertiesService.getScriptProperties().getProperty('SUITE_CONTRACT_SEEN')||'[]');
  

  const canManageUsers = session.pub.permissions.canManageUsers;

  return {
    user: session.pub,
    contracts: contracts,
    history: getHistory_(),
    seenIds: seenIds,
    stats: stats,
    canManageUsers: canManageUsers,
    users: canManageUsers ? listUsers(token) : [],
    rolePermissions: canManageUsers ? getRolePermissionsList_() : []
  };
}

function getContracts_() {
  return sheetToObjects_(getSheet_(CONTRACTS_SHEET)).map(c => ({
    id: c.ID,
    companyName: c.CompanyName,
    contractNo: c.ContractNo,
    startDate: toIso_(c.StartDate), endDate: toIso_(c.EndDate),
    validityNote: c.ValidityNote || '',
    roomRates: safeParseJson_(c.RoomRatesJSON, []),
    lunchEgyptian: Number(c.LunchEgyptian) || 0,
    lunchForeigner: Number(c.LunchForeigner) || 0,
    dinnerEgyptian: Number(c.DinnerEgyptian) || 0,
    dinnerForeigner: Number(c.DinnerForeigner) || 0,
    notes: safeParseJson_(c.NotesJSON, []),
    benefits: safeParseJson_(c.BenefitsJSON, []),
    availability: safeParseJson_(c.AvailabilityJSON, []),
    createdAt: toIso_(c.CreatedAt), createdBy: c.CreatedBy,
    updatedAt: toIso_(c.UpdatedAt), updatedBy: c.UpdatedBy,
    status: getContractStatus_(c.StartDate, c.EndDate),
    attachmentFileId: c.AttachmentFileId || '',
    attachmentFileName: c.AttachmentFileName || '',
    attachmentUrl: c.AttachmentUrl || ''
  }));
}

// Maps one raw {Header: value} row object (as produced by
// sheetToObjects_ / manual header->value mapping) into the same public
// contract shape used by getContracts_. Used by getContractById_ so a
// single-contract lookup (e.g. after uploadContractFile) doesn't need to
// re-scan/re-map the whole Contracts sheet via getBootstrap().
function mapContractRow_(c) {
  return {
    id: c.ID,
    companyName: c.CompanyName,
    contractNo: c.ContractNo,
    startDate: toIso_(c.StartDate), endDate: toIso_(c.EndDate),
    validityNote: c.ValidityNote || '',
    roomRates: safeParseJson_(c.RoomRatesJSON, []),
    lunchEgyptian: Number(c.LunchEgyptian) || 0,
    lunchForeigner: Number(c.LunchForeigner) || 0,
    dinnerEgyptian: Number(c.DinnerEgyptian) || 0,
    dinnerForeigner: Number(c.DinnerForeigner) || 0,
    notes: safeParseJson_(c.NotesJSON, []),
    benefits: safeParseJson_(c.BenefitsJSON, []),
    availability: safeParseJson_(c.AvailabilityJSON, []),
    createdAt: toIso_(c.CreatedAt), createdBy: c.CreatedBy,
    updatedAt: toIso_(c.UpdatedAt), updatedBy: c.UpdatedBy,
    status: getContractStatus_(c.StartDate, c.EndDate),
    attachmentFileId: c.AttachmentFileId || '',
    attachmentFileName: c.AttachmentFileName || '',
    attachmentUrl: c.AttachmentUrl || ''
  };
}

// Returns a single contract in the same public shape as getContracts_,
// without reading/mapping the Users/Permissions/History sheets. Used
// after uploadContractFile so the client only has to transfer the one
// contract that actually changed, instead of the full getBootstrap()
// payload (all contracts + history + users + role permissions).
function getContractById_(contractId) {
  const sheet = getSheet_(CONTRACTS_SHEET);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const idCol = headers.indexOf('ID');
  for (let i = 1; i < data.length; i++) {
    if (data[i][idCol] === contractId) {
      const obj = {};
      headers.forEach((h, idx) => obj[h] = data[i][idx]);
      return mapContractRow_(obj);
    }
  }
  return null;
}

function getHistory_() {
  return sheetToObjects_(getSheet_(HISTORY_SHEET)).map(h => ({
    id: h.ID, contractId: h.ContractID, companyName: h.CompanyName,
    type: h.Type, timestamp: toIso_(h.Timestamp), user: h.User,
    changes: h.ChangesJSON ? JSON.parse(h.ChangesJSON) : {}
  })).sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));
}


/* ===================== writes (permission-gated) ===================== */

function serializeContractField_(type, val) {
  if (type === 'json') return JSON.stringify(Array.isArray(val) ? val : []);
  if (type === 'number') return Number(val) || 0;
  return val === undefined || val === null ? '' : val;
}

function fieldKeyForColumn_(col) {
  return Object.keys(CONTRACT_FIELD_MAP).find(k => CONTRACT_FIELD_MAP[k].col === col);
}

// Reads the sheet's REAL header row (not the CONTRACT_HEADERS constant)
// so a new row always lines up correctly, even on a sheet whose columns
// were appended incrementally over time and are no longer in the same
// order as CONTRACT_HEADERS. See the big comment at the top of this file.
function addContract(token, payload) {
  const session = requirePermission_(token, 'canAdd');
  const sheet = getSheet_(CONTRACTS_SHEET);

  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];

  const id = Utilities.getUuid();
  const now = new Date();

  const row = headers.map(h => {
    if (h === 'ID') return id;
    if (h === 'CreatedAt' || h === 'UpdatedAt') return now;
    if (h === 'CreatedBy' || h === 'UpdatedBy') return session.pub.displayName;
    const key = fieldKeyForColumn_(h);
    if (!key) return ''; // legacy/unknown column (old Single/Double/Triple/etc., or
                          // AttachmentFileId/FileName/Url which are set separately
                          // by uploadContractFile) — leave blank on creation
    return serializeContractField_(CONTRACT_FIELD_MAP[key].type, payload[key]);
  });

  sheet.getRange(sheet.getLastRow() + 1, 1, 1, row.length).setValues([row]);
  logHistory_(id, payload.companyName, 'created', session.pub.displayName, {});

  // newId lets the client immediately upload a PDF attachment for the
  // contract it just created, without having to re-scan the bootstrap
  // for "the row I just added".
  return Object.assign(getBootstrap(token), { newId: id });
}

function updateContract(token, id, payload) {
  const session = requirePermission_(token, 'canEdit');
  const sheet = getSheet_(CONTRACTS_SHEET);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const idCol = headers.indexOf('ID');

  for (let i = 1; i < data.length; i++) {
    if (data[i][idCol] !== id) continue;
    const rowNum = i + 1;
    const existing = {};
    headers.forEach((h, idx) => existing[h] = data[i][idx]);
    const changes = {};

    Object.keys(CONTRACT_FIELD_MAP).forEach(key => {
      const meta = CONTRACT_FIELD_MAP[key];
      const colIndex = headers.indexOf(meta.col);
      if (colIndex === -1) return; // sheet hasn't picked up this column yet — open the app once first
      const oldRaw = existing[meta.col];

      if (meta.type === 'json') {
        const oldCmp = oldRaw ? String(oldRaw) : '[]';
        const newArr = Array.isArray(payload[key]) ? payload[key] : [];
        const newCmp = JSON.stringify(newArr);
        if (oldCmp !== newCmp) {
          changes[key] = { old: safeParseJson_(oldCmp, []), new: newArr };
          sheet.getRange(rowNum, colIndex + 1).setValue(newCmp);
        }
      } else if (meta.type === 'number') {
        const oldNum = Number(oldRaw) || 0;
        const newNum = Number(payload[key]) || 0;
        if (oldNum !== newNum) {
          changes[key] = { old: oldNum, new: newNum };
          sheet.getRange(rowNum, colIndex + 1).setValue(newNum);
        }
      } else {
        const oldCmp = oldRaw instanceof Date ? oldRaw.toISOString().slice(0, 10) : String(oldRaw || '');
        const newVal = payload[key];
        if (oldCmp !== String(newVal || '')) {
          changes[key] = { old: oldCmp, new: newVal };
          sheet.getRange(rowNum, colIndex + 1).setValue(newVal);
        }
      }
    });

    const now = new Date();
    sheet.getRange(rowNum, headers.indexOf('UpdatedAt') + 1).setValue(now);
    sheet.getRange(rowNum, headers.indexOf('UpdatedBy') + 1).setValue(session.pub.displayName);
    if (Object.keys(changes).length > 0) {
      logHistory_(id, payload.companyName, 'updated', session.pub.displayName, changes);
    }
    break;
  }
  return getBootstrap(token);
}

function deleteContract(token, id) {
  const session = requirePermission_(token, 'canDelete');
  const sheet = getSheet_(CONTRACTS_SHEET);
  const data = sheet.getDataRange().getValues();
  const idCol = data[0].indexOf('ID');
  const companyCol = data[0].indexOf('CompanyName');
  const fileIdCol = data[0].indexOf('AttachmentFileId');
  for (let i = 1; i < data.length; i++) {
    if (data[i][idCol] !== id) continue;
    const companyName = data[i][companyCol];
    // clean up the attached PDF (if any) so files don't pile up in Drive
    if (fileIdCol !== -1) {
      const fileId = data[i][fileIdCol];
      if (fileId) { try { DriveApp.getFileById(fileId).setTrashed(true); } catch (err) {} }
    }
    sheet.deleteRow(i + 1);
    logHistory_(id, companyName, 'deleted', session.pub.displayName, {});
    break;
  }
  return getBootstrap(token);
}

function logHistory_(contractId, companyName, type, user, changes) {
  getSheet_(HISTORY_SHEET).appendRow([
    Utilities.getUuid(), contractId, companyName, type, new Date(), user, JSON.stringify(changes)
  ]);
}


/* ===================== contract PDF attachment ===================== */

// Returns (creating if necessary) the single shared Drive folder that
// holds every uploaded contract PDF.
function getAttachmentsFolder_() {
  const folders = DriveApp.getFoldersByName(ATTACHMENTS_FOLDER_NAME);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(ATTACHMENTS_FOLDER_NAME);
}

// Locates a contract's row by ID using the sheet's real (current) header
// order — same reasoning as addContract(), see the top-of-file comment.
function findContractRow_(sheet, headers, contractId) {
  const data = sheet.getDataRange().getValues();
  const idCol = headers.indexOf('ID');
  for (let i = 1; i < data.length; i++) {
    if (data[i][idCol] === contractId) return { rowNum: i + 1, rowData: data[i] };
  }
  return null;
}

// Uploads (or replaces) the PDF attached to a contract.
// base64Data: raw base64 of the PDF bytes (no "data:...;base64," prefix).
//
// NOTE: this returns just the single updated contract (via
// getContractById_) instead of the full getBootstrap() payload — a file
// upload only ever changes one contract row, so there's no need to also
// ship back every other contract, the full history, the users list and
// the role-permissions list on every upload. The client merges this one
// contract into its local state.
function uploadContractFile(token, contractId, base64Data, fileName, mimeType) {
  const session = requirePermission_(token, 'canEdit');
  if (!contractId) throw new Error('Missing contract id.');
  if (!base64Data || !fileName) throw new Error('No file provided.');
  if (mimeType !== 'application/pdf') throw new Error('Only PDF files are allowed.');

  const sheet = getSheet_(CONTRACTS_SHEET);
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const found = findContractRow_(sheet, headers, contractId);
  if (!found) throw new Error('Contract not found.');

  const bytes = Utilities.base64Decode(base64Data);
  if (bytes.length > MAX_ATTACHMENT_BYTES) {
    throw new Error('File is too large (max ' + Math.floor(MAX_ATTACHMENT_BYTES / (1024 * 1024)) + 'MB).');
  }

  // remove the previous file (if any) so replacing a PDF doesn't leave
  // orphaned copies behind in Drive
  const oldFileIdCol = headers.indexOf('AttachmentFileId');
  if (oldFileIdCol !== -1) {
    const oldFileId = found.rowData[oldFileIdCol];
    if (oldFileId) {
      try { DriveApp.getFileById(oldFileId).setTrashed(true); } catch (err) {}
    }
  }

  const blob = Utilities.newBlob(bytes, mimeType, fileName);
  const file = getAttachmentsFolder_().createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  const fileIdCol = headers.indexOf('AttachmentFileId');
  const fileNameCol = headers.indexOf('AttachmentFileName');
  const urlCol = headers.indexOf('AttachmentUrl');
  if (fileIdCol !== -1)   sheet.getRange(found.rowNum, fileIdCol + 1).setValue(file.getId());
  if (fileNameCol !== -1) sheet.getRange(found.rowNum, fileNameCol + 1).setValue(fileName);
  if (urlCol !== -1)      sheet.getRange(found.rowNum, urlCol + 1).setValue(file.getUrl());

  const companyCol = headers.indexOf('CompanyName');
  logHistory_(contractId, found.rowData[companyCol], 'updated', session.pub.displayName,
    { attachment: { old: '', new: fileName } });

  return getContractById_(contractId);
}

// Removes whatever PDF is currently attached to a contract (Drive file +
// the three sheet columns), if any.
function removeContractAttachment(token, contractId) {
  const session = requirePermission_(token, 'canEdit');
  if (!contractId) throw new Error('Missing contract id.');

  const sheet = getSheet_(CONTRACTS_SHEET);
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const found = findContractRow_(sheet, headers, contractId);
  if (!found) throw new Error('Contract not found.');

  const fileIdCol = headers.indexOf('AttachmentFileId');
  const fileNameCol = headers.indexOf('AttachmentFileName');
  const urlCol = headers.indexOf('AttachmentUrl');
  const fileId = fileIdCol !== -1 ? found.rowData[fileIdCol] : '';
  if (fileId) { try { DriveApp.getFileById(fileId).setTrashed(true); } catch (err) {} }

  if (fileIdCol !== -1)   sheet.getRange(found.rowNum, fileIdCol + 1).setValue('');
  if (fileNameCol !== -1) sheet.getRange(found.rowNum, fileNameCol + 1).setValue('');
  if (urlCol !== -1)      sheet.getRange(found.rowNum, urlCol + 1).setValue('');

  const companyCol = headers.indexOf('CompanyName');
  logHistory_(contractId, found.rowData[companyCol], 'updated', session.pub.displayName,
    { attachment: { old: found.rowData[fileNameCol] || '', new: '' } });

  return getBootstrap(token);
}


/* ===================== per-user "seen notifications" ===================== */

function markNotificationSeen(token,id){const p=PropertiesService.getScriptProperties();const seen=JSON.parse(p.getProperty('SUITE_CONTRACT_SEEN')||'[]');if(seen.indexOf(id)<0)seen.push(id);p.setProperty('SUITE_CONTRACT_SEEN',JSON.stringify(seen.slice(-1000)));return seen;}


/* ===================== user management (canManageUsers only) ===================== */

function listUsers(token) {
  requirePermission_(token, 'canManageUsers');
  return sheetToObjects_(getSheet_(USERS_SHEET)).map(u => {
    const role = String(u.Role || '').toLowerCase().trim();
    const overrides = parseOverrides_(u.PermissionOverridesJSON);
    return {
      id: u.ID,
      username: u.Username,
      displayName: u.DisplayName,
      role: role,
      label: ROLE_LABELS[role] || u.Role,
      active: toBool_(u.Active),
      createdAt: toIso_(u.CreatedAt),
      overrides: overrides,
      hasCustomPermissions: Object.keys(overrides).length > 0,
      effectivePermissions: effectivePermissions_(role, overrides)
    };
  });
}

function addUser(token, payload) {
  const session = requirePermission_(token, 'canManageUsers');
  if (!payload.username || !payload.password || !payload.displayName || !payload.role) {
    throw new Error('Username, password, display name and role are all required.');
  }
  if (getUserByUsername_(payload.username)) {
    throw new Error('That username is already taken.');
  }
  if (!ROLE_LABELS[payload.role]) {
    throw new Error('Unknown role.');
  }
  const sheet = getSheet_(USERS_SHEET);
  const salt = Utilities.getUuid();
  const overrides = sanitizeOverridesInput_(payload.overrides);
  sheet.appendRow([
    Utilities.getUuid(), payload.username.trim(), hashPassword_(payload.password, salt), salt,
    payload.displayName.trim(), payload.role, true, '[]', JSON.stringify(overrides),
    new Date(), session.pub.displayName
  ]);
  return getBootstrap(token);
}

function updateUser(token, id, payload) {
  requirePermission_(token, 'canManageUsers');
  const sheet = getSheet_(USERS_SHEET);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const idCol = headers.indexOf('ID');
  for (let i = 1; i < data.length; i++) {
    if (data[i][idCol] !== id) continue;
    const rowNum = i + 1;
    if (payload.displayName) sheet.getRange(rowNum, headers.indexOf('DisplayName') + 1).setValue(payload.displayName.trim());
    if (payload.role) {
      if (!ROLE_LABELS[payload.role]) throw new Error('Unknown role.');
      sheet.getRange(rowNum, headers.indexOf('Role') + 1).setValue(payload.role);
    }
    if (typeof payload.active === 'boolean') {
      sheet.getRange(rowNum, headers.indexOf('Active') + 1).setValue(payload.active);
    }
    if (payload.overrides !== undefined) {
      const overrides = sanitizeOverridesInput_(payload.overrides);
      sheet.getRange(rowNum, headers.indexOf('PermissionOverridesJSON') + 1).setValue(JSON.stringify(overrides));
    }
    break;
  }
  return getBootstrap(token);
}

function resetPassword(token, id, newPassword) {
  requirePermission_(token, 'canManageUsers');
  if (!newPassword || newPassword.length < 4) {
    throw new Error('New password must be at least 4 characters.');
  }
  const sheet = getSheet_(USERS_SHEET);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const idCol = headers.indexOf('ID');
  for (let i = 1; i < data.length; i++) {
    if (data[i][idCol] !== id) continue;
    const rowNum = i + 1;
    const salt = Utilities.getUuid();
    sheet.getRange(rowNum, headers.indexOf('Salt') + 1).setValue(salt);
    sheet.getRange(rowNum, headers.indexOf('PasswordHash') + 1).setValue(hashPassword_(newPassword, salt));
    break;
  }
  return { ok: true };
}


/* ===================== one-time migration from the old flat-rate model ===================== */

// Run this ONCE, manually, from the Apps Script editor (select this
// function in the toolbar dropdown and click Run) if you already have
// contracts saved under the old model (single Single/Double/Triple/
// Lunch/Dinner/Notes columns). It leaves already-migrated contracts
// (ones that already have RoomRatesJSON) untouched, and is safe to run
// more than once.
//
// Because the old model only had ONE rate per room size, this puts that
// rate into a single "Standard Room" block and uses the same number for
// Rack / Foreigner / Egyptian — open the contract afterwards and correct
// each column with the real breakdown from the printed agreement.
function migrateOldFlatContractsToDetailedFormat() {
  ensureSheets_();
  const sheet = getSheet_(CONTRACTS_SHEET);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);

  const roomRatesCol = col('RoomRatesJSON');
  const notesCol = col('NotesJSON');
  if (roomRatesCol === -1 || notesCol === -1) {
    throw new Error('New columns not found yet — open the app once (or run ensureSheets_) so they get created, then re-run this.');
  }
  const singleCol = col('Single'), doubleCol = col('Double'), tripleCol = col('Triple');
  const lunchCol = col('Lunch'), dinnerCol = col('Dinner'), oldNotesCol = col('Notes');
  const lunchEgCol = col('LunchEgyptian'), dinnerEgCol = col('DinnerEgyptian');

  if (singleCol === -1) {
    Logger.log('No old-format columns (Single/Double/Triple) found — nothing to migrate.');
    return;
  }

  let migrated = 0;
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const alreadyMigrated = row[roomRatesCol] && String(row[roomRatesCol]).trim() && String(row[roomRatesCol]).trim() !== '[]';
    if (alreadyMigrated) continue;

    const single = Number(row[singleCol]) || 0;
    const double = Number(row[doubleCol]) || 0;
    const triple = Number(row[tripleCol]) || 0;
    if (!single && !double && !triple) continue;

    const roomRates = [{
      roomType: 'Standard Room',
      occupancy: [
        { type: 'Single', rack: single, foreigner: single, egyptian: single },
        { type: 'Double', rack: double, foreigner: double, egyptian: double },
        { type: 'Triple', rack: triple, foreigner: triple, egyptian: triple }
      ]
    }];
    sheet.getRange(i + 1, roomRatesCol + 1).setValue(JSON.stringify(roomRates));

    if (lunchCol !== -1 && lunchEgCol !== -1) sheet.getRange(i + 1, lunchEgCol + 1).setValue(Number(row[lunchCol]) || 0);
    if (dinnerCol !== -1 && dinnerEgCol !== -1) sheet.getRange(i + 1, dinnerEgCol + 1).setValue(Number(row[dinnerCol]) || 0);
    if (oldNotesCol !== -1 && row[oldNotesCol]) {
      sheet.getRange(i + 1, notesCol + 1).setValue(JSON.stringify([String(row[oldNotesCol])]));
    }
    migrated++;
  }
  Logger.log('Migrated ' + migrated + ' old-format contract(s) into the new detailed format. Please review the Rack/Foreigner/Egyptian columns for each — they were all set to the same old flat number.');
}


/* ===================== demo seeds (optional, run manually once) ===================== */

// Matches the printed "Ministry of Health" agreement exactly — good for
// trying out the new contract document view end to end.
function seedMinistryOfHealthContract() {
  ensureSheets_();
  const now = new Date();
  const id = Utilities.getUuid();

  const roomRates = [
    { roomType: 'Standard Room', occupancy: [
      { type: 'Single', rack: 130, foreigner: 100, egyptian: 2700 },
      { type: 'Double', rack: 160, foreigner: 120, egyptian: 3000 },
      { type: 'Triple', rack: 190, foreigner: 160, egyptian: 4200 }
    ]},
    { roomType: 'Superior Room', occupancy: [
      { type: 'Single', rack: 160, foreigner: 120, egyptian: 3200 },
      { type: 'Double', rack: 190, foreigner: 150, egyptian: 3500 },
      { type: 'Triple', rack: 220, foreigner: 180, egyptian: 4700 }
    ]}
  ];
  const notes = [
    "The above-mentioned rates are per room per night, net non-commissionable subject to service charge, all applicable tax respectively based on Bed & Breakfast basis.",
    "The above special corporate rates aren't applicable during city-wide events, high occupancy periods, or public holidays, where the hotel reserves the right to apply the hotel's best available rate at the time of the reservation.",
    "Valid to Ministry of Health only according to reservation done from your esteemed office."
  ];
  const benefits = [
    "Priority for reservation will be given to your requests during the periods of high occupancy.",
    "Late check out until 4:00 pm instead of 12:00 noon at no extra charge, subject to hotel availability."
  ];
  const availability = [
    "All reservations will be handled as per hotel availability.",
    "Group booking (10 rooms and above) will be subject to group terms and conditions.",
    "Nonsmoking, triple and handicapped rooms are available upon requests."
  ];

  getSheet_(CONTRACTS_SHEET).appendRow([
    id, 'Ministry of Health', 'CTR-2026-MOH', '2026-01-01', '2026-12-31',
    'This Contract is valid from the date of your acceptance till December 31st 2026.',
    JSON.stringify(roomRates),
    600, 15, 650, 15,
    JSON.stringify(notes), JSON.stringify(benefits), JSON.stringify(availability),
    now, 'Sales', now, 'Sales'
  ]);
  logHistory_(id, 'Ministry of Health', 'created', 'Sales', {});
}

// A smaller, single-room-type example.
function seedEgyptAirContract() {
  ensureSheets_();
  const now = new Date();
  const id = Utilities.getUuid();

  const roomRates = [
    { roomType: 'Standard Room', occupancy: [
      { type: 'Single', rack: 2400, foreigner: 2400, egyptian: 2000 },
      { type: 'Double', rack: 3400, foreigner: 3400, egyptian: 3000 },
      { type: 'Triple', rack: 4400, foreigner: 4400, egyptian: 4000 }
    ]}
  ];

  getSheet_(CONTRACTS_SHEET).appendRow([
    id, 'مصر للطيران', 'CTR-2026-001', '2026-09-01', '2027-08-31',
    '', JSON.stringify(roomRates), 600, 15, 650, 15,
    JSON.stringify(['Includes breakfast for all room types.']),
    JSON.stringify([]), JSON.stringify([]),
    now, 'Sales', now, 'Sales'
  ]);
  logHistory_(id, 'مصر للطيران', 'created', 'Sales', {});
}
return {setup:ensureSheets_, methods:{"getBootstrap":getBootstrap,"addContract":addContract,"updateContract":updateContract,"deleteContract":deleteContract,"uploadContractFile":uploadContractFile,"removeContractAttachment":removeContractAttachment,"markNotificationSeen":markNotificationSeen}};

})();
