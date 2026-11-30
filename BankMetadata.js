/** Bank notes and reviewed sender identities. No allocation, deposit or posting calls. */
var BANK_LINK_SHEET_ = 'Bank_Counterparty_Links';
var BANK_LINK_HEADERS_ = ['Alias_Key','Alias_Name','Customer_ID','Customer_Name','Revision','Previous_Version','Action','Updated_At','Updated_By'];
var BANK_NOTE_SHEET_ = 'Bank_Payment_Notes';
var BANK_NOTE_HEADERS_ = ['Payment_ID','Comment_JSON','Revision','Updated_At','Updated_By'];

function bankPayload_(value, allowed, required) {
  if (!value || Object.prototype.toString.call(value) !== '[object Object]' ||
      Object.keys(value).some(function(k) { return allowed.indexOf(k) < 0; }) ||
      required.some(function(k) { return !Object.prototype.hasOwnProperty.call(value,k); })) {
    throw new Error('بيانات الطلب غير صالحة / Invalid request');
  }
  return value;
}

function bankId_(value) {
  if (typeof value !== 'string' || !value.trim() || value.length > 100 || /[\x00-\x1f\x7f]/.test(value)) {
    throw new Error('معرّف السجل غير صالح / Invalid record identifier');
  }
  return value.trim();
}

/** Only source/header metadata: never include payment values in diagnostics. */
function bankPaymentColumnError_(raw,name,first,second) {
  function cell(column) {
    var label = '';
    for (var n=column;n>0;n=Math.floor((n-1)/26)) label = String.fromCharCode(65+(n-1)%26)+label;
    return label+'1';
  }
  var sheet = raw.sheet, sheetName = sheet.getName ? sheet.getName() : APP_CONFIG.SHEETS.PAYMENTS;
  var parent = sheet.getParent ? sheet.getParent() : null;
  var fileId = parent && parent.getId ? parent.getId() : '';
  var gid = sheet.getSheetId ? sheet.getSheetId() : '';
  var cells = cell(first)+','+cell(second);
  var titles = [raw.headers[first-1],raw.headers[second-1]].map(function(value) { return String(value).slice(0,70); });
  var source = fileId ? 'https://docs.google.com/spreadsheets/d/'+fileId+'/edit#gid='+gid+'&range='+cell(first)+':'+cell(second) : 'spreadsheet ID unavailable';
  return new Error('Duplicate payment columns: '+name+' (columns '+first+' and '+second+'); '+
    'source=AR / '+sheetName+'; cells='+cells+'; raw headers='+JSON.stringify(titles)+'; '+
    'duplicate '+(raw.headers[first-1] === raw.headers[second-1] ? 'in source' : 'after normalization')+'; '+
    source+'; لم تتغير البيانات / No data changed.');
}

/** Read-only projection: retain physical indexes; never rewrite the Payments header. */
function bankPaymentHeaders_(headers,raw) {
  var names = Object.create(null), seen = Object.create(null);
  DB_SCHEMA.Payments.forEach(function(name) { names[name.toLowerCase()] = name; });
  return headers.map(function(value,index) {
    // trim includes boundary BOM/NBSP. No fuzzy aliases or punctuation changes.
    var name = names[String(value == null ? '' : value).trim().toLowerCase()];
    // Empty/extra columns are not payment fields and cannot overwrite their data.
    if (!name) return '';
    if (Object.prototype.hasOwnProperty.call(seen,name)) {
      // Legacy duplicate ID columns remain physically untouched. Data.gs has
      // verified exact row-by-row equality before any reader may use them.
      if (name === 'Payment_ID' && raw.paymentIdMirrorColumns &&
          raw.paymentIdMirrorColumns.indexOf(seen[name]) >= 0 && raw.paymentIdMirrorColumns.indexOf(index+1) >= 0) return name;
      throw bankPaymentColumnError_(raw,name,seen[name],index+1);
    }
    seen[name] = index+1;
    return name;
  });
}

function bankPayment_(paymentId) {
  var raw = readSheetRaw_(APP_CONFIG.SHEETS.PAYMENTS);
  // readSheetRaw_ performs one getDataRange().getValues(); diagnostics use that
  // same snapshot, not a second read or a guessed first/last duplicate column.
  raw.headers = bankPaymentHeaders_(raw.headers,raw);
  ['Payment_ID','Comment','Payment_Date','Description','Customer_ID','Customer_Name'].forEach(function(k) {
    if (raw.headers.indexOf(k) < 0) throw new Error('Missing payment column: '+k);
  });
  var col = raw.headers.indexOf('Payment_ID'), matches = [];
  for (var r=1;r<raw.values.length;r++) {
    if (String(raw.values[r][col] || '').trim() === paymentId) matches.push(r);
  }
  if (matches.length !== 1) throw new Error('تعذر تحديد حركة فريدة؛ حدّث الصفحة / Payment is missing or duplicated');
  var data = {};
  raw.headers.forEach(function(name,index) { if (name) data[name] = raw.values[matches[0]][index]; });
  return {raw:raw,row:matches[0],data:data};
}

function bankWriteActor_(token) {
  var actor = suiteRequire_(token,'ar');
  suiteAssert_(actor,'ar','payments','edit');
  return actor;
}

function bankCheckPeriod_(payment) {
  finAssertDates_('ar',[deskToday_(),payment.Payment_Date]);
}

function bankNoteIndex_() {
  var sheet = bankNotesSheet_(false), notes = Object.create(null);
  if (!sheet || sheet.getLastRow() < 2) return notes;
  sheet.getRange(2,1,sheet.getLastRow()-1,BANK_NOTE_HEADERS_.length).getValues().forEach(function(row) {
    if (!row.some(function(v) {return v !== '' && v !== null;})) return;
    var id = bankId_(String(row[0] || '')), note;
    try {note = JSON.parse(String(row[1] || ''));} catch(e) {throw new Error('ملاحظات بنكية محفوظة بصيغة غير صالحة / Invalid stored bank notes');}
    if (!note || typeof note.comment !== 'string' || Object.keys(note).join(',') !== 'comment' || note.comment.length > 1000) {
      throw new Error('ملاحظات بنكية محفوظة بصيغة غير صالحة / Invalid stored bank notes');
    }
    notes[id] = note.comment;
  });
  return notes;
}

function bankComment_(payment,notes) {
  var id = String(payment.Payment_ID || '');
  return Object.prototype.hasOwnProperty.call(notes,id) ? notes[id] : String(payment.Comment || '');
}

function bankReadMetadata_() {
  // Optional features must never turn a completed legacy financial save into an
  // apparent RPC failure. Their own review/save endpoints remain strict.
  var result = {notes:Object.create(null),senders:Object.create(null),notesUnavailable:false,sendersUnavailable:false};
  try {result.notes = bankNoteIndex_();} catch(e) {result.notesUnavailable = true;}
  try {result.senders = bankCounterpartyIndex_();} catch(e) {result.sendersUnavailable = true;}
  return result;
}

function bankSaveComment(token,payload) {
  bankWriteActor_(token);
  var p = bankPayload_(payload,['paymentId','comment','expectedComment'],['paymentId','comment','expectedComment']);
  var id = bankId_(p.paymentId);
  if (typeof p.comment !== 'string' || p.comment.length > 1000 || typeof p.expectedComment !== 'string' ||
      p.expectedComment.length > 1000 || /[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]/.test(p.comment)) {
    throw new Error('الملاحظات نص بحد أقصى 1000 حرف / Notes must be text, up to 1000 characters');
  }
  var lock = suiteWriteLock_();lock.waitLock(10000);
  try {
    var actor = bankWriteActor_(token);
    var payment = bankPayment_(id), old = bankComment_(payment.data,bankNoteIndex_());
    bankCheckPeriod_(payment.data);
    if (old !== p.expectedComment) throw new Error('تغيرت الملاحظات؛ حدّث الصفحة قبل الحفظ / Notes changed; refresh before saving');
    if (old !== p.comment) {
      // Keep new note text OUT of Payments: legacy allocation saves rewrite its
      // complete rows. JSON starts with '{', so even '=...' notes remain data.
      bankNotesSheet_(true).appendRow([id,JSON.stringify({comment:p.comment}),Utilities.getUuid(),new Date().toISOString(),actor.username].map(bankLiteral_));
    }
    return {ok:true,Payment_ID:id,Comment:p.comment};
  } finally {lock.releaseLock();}
}

function bankNormalizeSender_(value) {
  var text = String(value || '').normalize('NFKC').toLowerCase();
  return text.replace(/[\u064b-\u065f\u0670\u06d6-\u06ed\u0640]/g,'')
    .replace(/[أإآٱ]/g,'ا').replace(/ى/g,'ي')
    .replace(/[^\p{L}\p{N}\s]/gu,' ').replace(/\s+/g,' ').trim();
}

function bankSenderAlias_(value) {
  if (typeof value !== 'string' || value.length > 160 || /[\x00-\x1f\x7f]/.test(value)) {
    throw new Error('اكتب اسم المحوّل فقط بحد أقصى 160 حرفًا / Enter the sender name, up to 160 characters');
  }
  var name = value.trim(), key = bankNormalizeSender_(name), tokens = key.split(' ');
  var generic = ['ايداع','نقدي','نقدى','تحويل','بنكي','حواله','حوالة','شيك','مبلغ','وارد','دائن','مدين','توريد',
    'الشركه','الشركة','شركه','شركة','مؤسسة','موسسة','بنك','البنك','حساب','العميل','عميل','باسم','اسم','من','الي','الي',
    'السيد','السادة','الساده','الاستاذ','استاذ','نقد','نقدا','نقدية','المحول','المحوّل',
    'bank','cash','deposit','transfer','payment','received','from','to','name','mr','company','ref','reference','account'];
  var significant = tokens.filter(function(t) { return generic.indexOf(t) < 0 && /\p{L}/u.test(t) && t.length >= 3; });
  var count = significant.join('').replace(/[^\p{L}]/gu,'').length;
  if (!key || significant.length === 0 || count < 6 || (significant.length === 1 && significant[0].length < 6)) {
    throw new Error('الاسم قصير أو عام؛ اكتب اسم الشركة أو الشخص كاملًا / Use a distinctive full sender name');
  }
  return {alias:name,key:key};
}

function bankPhraseInDescription_(key,description) {
  return (' '+bankNormalizeSender_(description)+' ').indexOf(' '+key+' ') >= 0;
}

function bankLinksSheet_(create) {
  return bankMetadataSheet_(BANK_LINK_SHEET_,BANK_LINK_HEADERS_,create);
}

function bankNotesSheet_(create) {
  return bankMetadataSheet_(BANK_NOTE_SHEET_,BANK_NOTE_HEADERS_,create);
}

function bankLiteral_(value) {
  return typeof value === 'string' && value !== '' ? "'"+value : value;
}

function bankMetadataSheet_(name,headers,create) {
  var ss = suiteSpreadsheet_('ar'), sheet = ss.getSheetByName(name);
  if (!sheet && create) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
  }
  if (sheet && (sheet.getLastColumn() !== headers.length ||
      JSON.stringify(sheet.getRange(1,1,1,headers.length).getValues()[0]) !== JSON.stringify(headers))) {
    throw new Error('ترتيب أعمدة بيانات البنك غير متوقع؛ لا تعدّل البيانات / Unexpected bank metadata columns: '+name);
  }
  return sheet;
}

/** Optional editor-only setup; normal first reviewed save also creates the empty registry. */
function setupBankMetadata() {
  suiteOwner_();
  var lock = suiteWriteLock_();lock.waitLock(10000);
  try {bankLinksSheet_(true);bankNotesSheet_(true);return {ok:true,sheets:[BANK_LINK_SHEET_,BANK_NOTE_SHEET_]};}
  finally {lock.releaseLock();}
}

function bankCustomer_(id) {
  var customer = getMasterCustomerForPaymentV44_(id);
  // Preserve exact approved IDs: 0002 and 00002 can name DIFFERENT customers.
  return customer && String(customer.Customer_ID) === String(id)
    ? {Customer_ID:String(customer.Customer_ID),Customer_Name:String(customer.Customer_Name)} : null;
}

function bankCounterpartyIndex_() {
  var sheet = bankLinksSheet_(false), index = Object.create(null), customers = Object.create(null);
  if (!sheet || sheet.getLastRow() < 2) return index;
  var rows = sheet.getRange(2,1,sheet.getLastRow()-1,BANK_LINK_HEADERS_.length).getValues();
  rows.forEach(function(row) {
    if (!row.some(function(v) {return v !== '' && v !== null;})) return;
    var key = String(row[0] || ''), name = String(row[1] || ''), alias;
    try {alias = bankSenderAlias_(name);} catch(e) {throw new Error('اسم غير صالح في سجل المحوّلين؛ راجعه قبل التعرف التلقائي / Invalid sender registry entry');}
    if (alias.key !== key) throw new Error('اسم ومفتاح غير متطابقين في سجل المحوّلين / Sender registry key mismatch');
    var state = index[key] || (index[key] = {key:key,alias:name,version:'',candidates:[],conflict:false,history:[]});
    var previous = state.version, customerId = String(row[2] || '');
    if (!Object.prototype.hasOwnProperty.call(customers,customerId)) customers[customerId] = bankCustomer_(customerId);
    var customer = customers[customerId];
    var first = state.history.length === 0, revision = String(row[4] || ''), prev = String(row[5] || ''), action = String(row[6] || '');
    var validRevision = /^[a-zA-Z0-9-]{16,100}$/.test(revision) && !state.history.some(function(x) {return x[4] === revision;});
    // A correction is accepted only when its recorded predecessor matches the complete
    // state. Divergent/manual duplicate bindings remain ambiguous, never last-row-wins.
    var validEvent = validRevision && ((first && action === 'bind' && prev === '') ||
      (!first && action === 'replace' && prev === previous));
    state.history.push(row.slice(0,7).map(String));
    state.version = suiteHash_(JSON.stringify(state.history));
    state.alias = name;
    if (validEvent && customer) {
      state.candidates = [customer];state.conflict = false;
    } else {
      state.conflict = true;
      if (customer && !state.candidates.some(function(x) {return x.Customer_ID === customer.Customer_ID;})) state.candidates.push(customer);
    }
  });
  return index;
}

function bankPublicAlias_(state,alias) {
  return {alias:state ? state.alias : alias.alias,key:state ? state.key : alias.key,
    version:state ? state.version : '',conflict:state ? state.conflict : false,candidates:state ? state.candidates.map(function(c) {
      return {Customer_ID:c.Customer_ID,Customer_Name:c.Customer_Name};
    }) : []};
}

function bankMatchCounterparty_(description,index) {
  var normalized = ' '+bankNormalizeSender_(description)+' ';
  var matched = Object.keys(index).filter(function(key) {return normalized.indexOf(' '+key+' ') >= 0;}).map(function(key) {return index[key];});
  if (!matched.length) return {status:'unknown',aliases:[],customer:null};
  var text = normalized.trim(), prefix = matched.length === 1 ? text.slice(0,text.indexOf(matched[0].key)).trim() : '';
  // Exact text alone cannot distinguish a sender from the beneficiary or an
  // invoice reference. These explicit contexts must never preselect a customer
  // in a later import, even when only one reviewed alias happens to occur.
  var referenced = /(?:^| )(?:الي|لصالح|لحساب|لشركة|لشركه|المستفيد|مستفيد|beneficiary|payee|recipient|to)(?: |$)/.test(text) ||
    /(?:^| )(?:فاتورة|فاتوره|invoice|مرجع|reference|ref|بخصوص|مقابل|شراء|خدمات)(?: |$)/.test(prefix) ||
    /^(?:ايداع(?: نقدي| نقدى)? باسم|تحويل(?: بنكي)? من|حواله من|حوالة من|اسم المحول|اسم المودع|cash deposit (?:by|from)|transfer from|received from|sender(?: name)?|depositor(?: name)?|from) .+/.test(prefix);
  var known = matched.length === 1 && !referenced && !matched[0].conflict && matched[0].candidates.length === 1;
  return {status:known ? 'known' : 'ambiguous',aliases:matched.map(function(s) {return bankPublicAlias_(s);}),
    customer:known ? {Customer_ID:matched[0].candidates[0].Customer_ID,Customer_Name:matched[0].candidates[0].Customer_Name} : null};
}

function bankGetCounterparty(token,payload) {
  suiteRequire_(token,'ar');
  var p = bankPayload_(payload,['paymentId','alias'],['paymentId']);
  var payment = bankPayment_(bankId_(p.paymentId)), index = bankCounterpartyIndex_();
  var result = {ok:true,Payment_ID:String(payment.data.Payment_ID),Description:String(payment.data.Description || ''),
    Customer_ID:String(payment.data.Customer_ID || ''),Customer_Name:String(payment.data.Customer_Name || ''),
    match:bankMatchCounterparty_(payment.data.Description,index)};
  if (Object.prototype.hasOwnProperty.call(p,'alias')) {
    var alias = bankSenderAlias_(p.alias);
    if (!bankPhraseInDescription_(alias.key,payment.data.Description)) throw new Error('الاسم يجب أن يكون عبارة كاملة من بيان الحركة / Sender name must appear as a complete phrase in this transaction');
    result.aliasState = bankPublicAlias_(index[alias.key],alias);
  }
  suiteRequire_(token,'ar');
  return result;
}

function bankSaveCounterparty(token,payload) {
  bankWriteActor_(token);
  var p = bankPayload_(payload,['paymentId','alias','customerId','expectedVersion','replaceConfirmed'],
    ['paymentId','alias','customerId','expectedVersion','replaceConfirmed']);
  var paymentId = bankId_(p.paymentId), customerId = bankId_(p.customerId), alias = bankSenderAlias_(p.alias);
  if (typeof p.expectedVersion !== 'string' || p.expectedVersion.length > 100 || typeof p.replaceConfirmed !== 'boolean') throw new Error('بيانات مراجعة الربط غير صالحة / Invalid link review');
  var lock = suiteWriteLock_();lock.waitLock(10000);
  try {
    var actor = bankWriteActor_(token), payment = bankPayment_(paymentId);
    bankCheckPeriod_(payment.data);
    var type = payment.data.Payment_Type || classifyBankTransaction_(payment.data.Description);
    if (type !== 'Customer Collection') throw new Error('تذكّر الأسماء متاح لتحصيلات العملاء فقط / Sender links are for customer collections only');
    if (!bankPhraseInDescription_(alias.key,payment.data.Description)) throw new Error('الاسم يجب أن يكون عبارة كاملة من بيان الحركة / Sender name must appear in this transaction');
    var customer = bankCustomer_(customerId);
    if (!customer) throw new Error('العميل غير موجود أو معرّفه ملتبس بالقائمة المعتمدة / Choose an exact approved customer');
    var index = bankCounterpartyIndex_(), old = index[alias.key];
    if ((old ? old.version : '') !== p.expectedVersion) throw new Error('تغيّر ربط الاسم؛ أعد المعاينة قبل الحفظ / Sender link changed; preview again');
    var unchanged = old && !old.conflict && old.candidates.length === 1 && old.candidates[0].Customer_ID === customerId;
    if (old && !unchanged && !p.replaceConfirmed) throw new Error('الاسم مربوط أو ملتبس؛ أكّد تصحيح الربط صراحة / Confirm replacement of this sender link');
    if (!unchanged) {
      var sheet = bankLinksSheet_(true), revision = Utilities.getUuid();
      sheet.appendRow([alias.key,alias.alias,customer.Customer_ID,customer.Customer_Name,revision,p.expectedVersion,old?'replace':'bind',new Date().toISOString(),actor.username].map(bankLiteral_));
      index = bankCounterpartyIndex_();
    }
    return {ok:true,aliasState:bankPublicAlias_(index[alias.key],alias),match:bankMatchCounterparty_(payment.data.Description,index)};
  } finally {lock.releaseLock();}
}

/**
 * Extract identity only from a reviewed exact alias, an explicit sender label,
 * or a company name at the beginning of a statement. This is deliberately not
 * a general-purpose name recognizer: uncertain prose produces no new link.
 */
function bankAutoSender_(description,index) {
  var skip = function(reason) {return {status:reason || 'unconfident'};};
  if (typeof description !== 'string' || !description.trim() || description.length > 2000 ||
      /[\x00-\x1f\x7f\u200b-\u200f\u202a-\u202e\u2066-\u2069]/.test(description) ||
      /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?:^|[^\uD800-\uDBFF])[\uDC00-\uDFFF]/.test(description)) return skip();
  var text = bankNormalizeSender_(description);
  // Recipient references and multiple parties are not a trustworthy sender.
  if (/(?:^| )(?:الي|لصالح|لحساب|لشركة|لشركه|المستفيد|مستفيد|beneficiary|payee|recipient|to)(?: |$)/.test(text) ||
      /[;&|/\\]/.test(description) || /(?:^| )(?:و|and|or|او)(?: |$)/.test(text)) return skip('ambiguous');
  var marker = /(?:^| )(?:ايداع(?: نقدي| نقدى)? باسم|تحويل(?: بنكي)? من|حواله من|حوالة من|اسم المحول|اسم المودع|cash deposit (?:by|from)|transfer from|received from|sender(?: name)?|depositor(?: name)?|from)(?= |$)/g;
  var cues = text.match(marker) || [];
  var companies = text.match(/(?:^| )(?:و)?(?:الشركة|الشركه|شركة|شركه|مؤسسة|مؤسسه)(?= |$)/g) || [];
  if (cues.length > 1 || companies.length > 1) return skip('ambiguous');
  var matched = bankMatchCounterparty_(text,index);
  if (matched.aliases.length > 1) return skip('ambiguous');
  if (matched.aliases.length === 1) {
    var known = matched.aliases[0], position = text.indexOf(known.key);
    var prefix = text.slice(0,position).trim(), suffix = text.slice(position+known.key.length).trim();
    // A reviewed name mentioned elsewhere is still not proof of a sender.
    // Never correct 'Company X' merely because it occurs as a recipient or
    // invoice reference after somebody else's explicit sender identity.
    var senderPrefix = /^(?:ايداع(?: نقدي| نقدى)? باسم|تحويل(?: بنكي)? من|حواله من|حوالة من|اسم المحول|اسم المودع|cash deposit (?:by|from)|transfer from|received from|sender(?: name)?|depositor(?: name)?|from)$/;
    var metadataSuffix = /^(?:(?:رقم|مرجع|reference|ref|amount|مبلغ|بتاريخ|تاريخ|date|فاتورة|فاتوره|invoice) \p{N}|(?:فرع|branch) \p{L})/u;
    if ((prefix && !senderPrefix.test(prefix)) || (suffix && !metadataSuffix.test(suffix))) return skip();
    return {status:'candidate',alias:bankSenderAlias_(known.alias),source:'reviewed'};
  }
  // A complete reviewed identity may legitimately contain conjunctions. New
  // unreviewed prose with attached conjunctions has no trusted name boundary.
  if (text.split(' ').some(function(w) {return /^و./.test(w) && ['وائل','وليد','وفاء','وسام','واصف','وجيه','وحيد','وديع','وادي'].indexOf(w) < 0;})) return skip('ambiguous');
  var start = /^(?:ايداع(?: نقدي| نقدى)? باسم|تحويل(?: بنكي)? من|حواله من|حوالة من|اسم المحول|اسم المودع|cash deposit (?:by|from)|transfer from|received from|sender(?: name)?|depositor(?: name)?|from) /.exec(text);
  var company = /^(?:الشركة|الشركه|شركة|شركه|مؤسسة|مؤسسه) /.test(text);
  if (!start && !company) return skip();
  var name = start ? text.slice(start[0].length) : text;
  var isCompany = /^(?:الشركة|الشركه|شركة|شركه|مؤسسة|مؤسسه) /.test(name);
  if (companies.length && !isCompany) return skip('ambiguous');
  var words = name.split(' '), stop = words.length;
  var numbered = /^(?:رقم|مرجع|reference|ref|amount|مبلغ|بتاريخ|تاريخ|date)$/;
  for (var i=0;i<words.length;i++) {
    if (numbered.test(words[i])) {
      // A word such as 'reference' can itself occur in prose. It becomes a
      // boundary only when immediately followed by an actual numeric value.
      if (!words[i+1] || !/^\p{N}/u.test(words[i+1])) return skip();
      stop=i;break;
    }
    if (/^(?:فرع|branch)$/.test(words[i])) {
      // Branches can distinguish company identities: never broaden a company
      // into a common prefix by stripping its branch. Person labels are explicit.
      if (isCompany || !words[i+1]) return skip();
      stop=i;break;
    }
    if (/^(?:فاتورة|فاتوره|invoice)$/.test(words[i])) return skip();
  }
  var parts = words.slice(0,stop);
  // No guessed boundary, substring stem, loose name similarity or arbitrary
  // word limit truncation is ever used to create a permanent identity.
  if (!parts.length || parts.length > 12 || parts.some(function(w) {return !/^\p{L}+$/u.test(w);}) ||
      parts.some(function(w) {return /^(?:ايداع|نقدي|نقدى|تحويل|بنكي|حوالة|حواله|شيك|شيكات|سداد|دفعة|دفعات|قسط|عمولة|عموله|رسوم|حساب|حجز|وصول|تخص|مستحق|خصم|سحب|بطاقة|رصيد|تسوية|تسويه|قيد|مقابل|مقابلها|بخصوص|عن|باسم|لدي|لدى|لعميل|للعميل|لحساب|لصالح|bank|cash|deposit|transfer|payment|account|balance|credit|debit|fee|fees|booking|arrival|refund)$/.test(w);})) return skip();
  if (!isCompany && parts.length < 2) return skip();
  // A fresh company needs at least two name words in addition to its legal
  // prefix. Shorter identities remain available through previously reviewed links.
  if (isCompany && parts.length < 3) return skip();
  try {return {status:'candidate',alias:bankSenderAlias_(parts.join(' ')),source:'extracted'};}
  catch(e) {return skip();}
}

/** A compare-and-swap fingerprint, not an authorization credential. */
function bankAutoConfirmation_(paymentId,customerId,description,aliasKey,version,actor) {
  return suiteHash_(JSON.stringify([paymentId,customerId,description,aliasKey,version,String(actor.username)]));
}

/** Called only by an explicit manual customer selection, never by rendering/import. */
function bankLearnCounterparty(token,payload) {
  bankWriteActor_(token);
  var confirmationFields = ['expectedAliasKey','expectedVersion','confirmationToken','replaceConfirmed'];
  var p = bankPayload_(payload,['paymentId','customerId'].concat(confirmationFields),['paymentId','customerId']);
  var paymentId = bankId_(p.paymentId), customerId = bankId_(p.customerId);
  var confirming = confirmationFields.some(function(k) {return Object.prototype.hasOwnProperty.call(p,k);});
  if (confirming && (confirmationFields.some(function(k) {return !Object.prototype.hasOwnProperty.call(p,k);}) ||
      typeof p.expectedAliasKey !== 'string' || !p.expectedAliasKey || p.expectedAliasKey.length > 200 ||
      typeof p.expectedVersion !== 'string' || !p.expectedVersion || p.expectedVersion.length > 100 ||
      typeof p.confirmationToken !== 'string' || !p.confirmationToken || p.confirmationToken.length > 100 || p.replaceConfirmed !== true)) {
    throw new Error('بيانات تأكيد التصحيح غير صالحة / Invalid sender confirmation');
  }
  var lock = suiteWriteLock_();lock.waitLock(10000);
  try {
    var actor = bankWriteActor_(token), payment = bankPayment_(paymentId);
    bankCheckPeriod_(payment.data);
    var customer = bankCustomer_(customerId);
    if (!customer) throw new Error('العميل غير موجود أو معرّفه ملتبس بالقائمة المعتمدة / Choose an exact approved customer');
    var description = String(payment.data.Description || '');
    var type = payment.data.Payment_Type || classifyBankTransaction_(description);
    if (type !== 'Customer Collection') {
      if (confirming) throw new Error('تغيرت الحركة؛ أعد اختيار العميل / Transaction changed; select the customer again');
      return {ok:true,Payment_ID:paymentId,status:'skipped',reason:'unsupported_type'};
    }
    var index = bankCounterpartyIndex_(), extracted = bankAutoSender_(description,index);
    if (extracted.status !== 'candidate') {
      if (confirming) throw new Error('تغير بيان الحركة أو الاسم؛ أعد الاختيار / Sender description changed; select again');
      return {ok:true,Payment_ID:paymentId,status:'skipped',reason:extracted.status};
    }
    var alias = extracted.alias, old = index[alias.key], version = old ? old.version : '';
    var fingerprint = bankAutoConfirmation_(paymentId,customerId,description,alias.key,version,actor);
    if (confirming && (p.expectedAliasKey !== alias.key || p.expectedVersion !== version || p.confirmationToken !== fingerprint)) {
      throw new Error('تغير ربط الاسم أو بيان الحركة؛ أعد اختيار العميل / Sender link or description changed; select again');
    }
    var unchanged = old && !old.conflict && old.candidates.length === 1 && old.candidates[0].Customer_ID === customerId;
    if (old && !unchanged && !confirming) {
      return {ok:true,Payment_ID:paymentId,status:'confirmation_required',aliasState:bankPublicAlias_(old,alias),
        previousCustomers:old.candidates.map(function(c) {return {Customer_ID:c.Customer_ID,Customer_Name:c.Customer_Name};}),confirmationToken:fingerprint};
    }
    if (!unchanged) {
      bankLinksSheet_(true).appendRow([alias.key,alias.alias,customer.Customer_ID,customer.Customer_Name,Utilities.getUuid(),version,old?'replace':'bind',new Date().toISOString(),actor.username].map(bankLiteral_));
      index = bankCounterpartyIndex_();
    }
    return {ok:true,Payment_ID:paymentId,status:unchanged?'unchanged':'learned',aliasState:bankPublicAlias_(index[alias.key],alias),match:bankMatchCounterparty_(description,index)};
  } finally {lock.releaseLock();}
}
