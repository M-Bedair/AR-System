var SUITE_STOCK = (function(){
const CONFIG = {
  sheet: 'StockBatches', timezone: 'Africa/Cairo', alertDays: 10
};
const HEADERS = ['ID', 'Code', 'Item', 'Received', 'Quantity', 'Price', 'Expiry', 'Store', 'Unit', 'Notes', 'Revision', 'FollowUp',
'Archived', 'ArchivedAt', 'ReceivingNumber', 'ReceivingDescription', 'SourceStatus', 'SubmittedQty', 'GrossValue', 'ImportKey'];
const FOLLOW_UP = ['لم تتم المراجعة', 'تم إبلاغ القسم', 'تم التعامل'];


// Run once from the spreadsheet-bound Apps Script editor.
function setup() {
  const lock = suiteWriteLock_();
  lock.waitLock(30000);
  try {
    const ss = suiteSpreadsheet_('stock');
    if (!ss) throw new Error('افتح Apps Script من داخل Google Sheet أولاً. / Open Apps Script from the target Google Sheet.');
    const props = PropertiesService.getScriptProperties();
    const previous = props.getProperty('SUITE_STOCK_SPREADSHEET_ID');
    if (previous && previous !== ss.getId()) throw new Error('المشروع مربوط بجدول آخر. / This project is linked to a different spreadsheet.');
    let sheet = ss.getSheetByName(CONFIG.sheet);
    if (!sheet) sheet = ss.insertSheet(CONFIG.sheet);
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, HEADERS.length).setBackground('#132b43').setFontColor('#ffffff').setFontWeight('bold');
      sheet.getRange('A:D').setNumberFormat('@');
      sheet.getRange('G:N').setNumberFormat('@');
      sheet.getRange('E:F').setNumberFormat('0.00');
      sheet.autoResizeColumns(1, HEADERS.length);
    }
    // Append new fields only after recognizing the complete existing schema.
    const existing = sheet.getRange(1, 1, 1, HEADERS.length).getValues()[0];
    const oldLength = [11, 14].find(n=>existing.slice(0, n).join('|')===HEADERS.slice(0, n).join('|') && existing.slice(n).every(v=>v===''));
    if(oldLength) {
      if(sheet.getLastRow()>1 && sheet.getRange(2, oldLength+1, sheet.getLastRow()-1, HEADERS.length-oldLength).getValues().some(r=>r.some(v=>v!==''))) throw new Error('أعمدة الترقية تحتوي بيانات / Upgrade columns contain data.');
      sheet.getRange(1, oldLength+1, 1, HEADERS.length-oldLength).setValues([HEADERS.slice(oldLength)]);
      sheet.getRange(1, oldLength+1, 1, HEADERS.length-oldLength).setBackground('#132b43').setFontColor('#ffffff').setFontWeight('bold');
    }
    if (sheet.getRange(1, 1, 1, HEADERS.length).getValues()[0].join('|') !== HEADERS.join('|')) throw new Error('أسماء أعمدة StockBatches غير مطابقة؛ لم يتم تعديل البيانات. / Unexpected StockBatches headers; no data changed.');
    sheet.getRange('O:Q').setNumberFormat('@');
    sheet.getRange('R:S').setNumberFormat('0.00');
    sheet.getRange('T:T').setNumberFormat('@');
    props.setProperty('SUITE_STOCK_SPREADSHEET_ID', ss.getId());
    ss.setSpreadsheetTimeZone(CONFIG.timezone);
    return 'تم التجهيز بنجاح';
  } finally {
    lock.releaseLock();
  }
}
function sheet_(){const s=suiteSpreadsheet_('stock').getSheetByName(CONFIG.sheet);if(!s||s.getRange(1,1,1,HEADERS.length).getValues()[0].join('|')!==HEADERS.join('|'))throw new Error('مصدر StockBatches غير متاح أو أعمدته غير مطابقة. راجع SUITE_SOURCE_STOCK_ID والجدول الأصلي؛ لم يتم تغيير أو تهيئة البيانات. / Stock source or headers unavailable; check the original spreadsheet.');return s;}
function day_(value) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) throw new Error('تاريخ غير صحيح. / Invalid date.');
  const d = new Date(value+'T00:00:00Z');
  if (!Number.isFinite(d.getTime()) || d.toISOString().slice(0, 10) !== value) throw new Error('تاريخ غير صحيح. / Invalid date.');
  return Math.floor(d.getTime()/86400000);
}
function today_() {
  return Utilities.formatDate(new Date(), CONFIG.timezone, 'yyyy-MM-dd');
}
function dateText_(v) {
  return v instanceof Date ? Utilities.formatDate(v, CONFIG.timezone, 'yyyy-MM-dd'): String(v);
}
function rows_(s) {
  if(s.getLastRow()<2) return [];
  return s.getRange(2, 1, s.getLastRow()-1, HEADERS.length).getValues().filter(r=>r[0]).map(r=>({
    id: String(r[0]), code: String(r[1]), item: String(r[2]), received: dateText_(r[3]), quantity: Number(r[4]), price: Number(r[5]),
    expiry: dateText_(r[6]), store: String(r[7]), unit: String(r[8]), notes: String(r[9]), revision: String(r[10]), followUp: String(r[11]||FOLLOW_UP[0]),
    archived: r[12]===true||String(r[12]).toLowerCase()==='true', archivedAt: String(r[13]||''), receivingNumber: String(r[14]||''),
    receivingDescription: String(r[15]||''), sourceStatus: String(r[16]||''), submittedQty: r[17]===''?'': Number(r[17]),
    grossValue: r[18]===''?'': Number(r[18]), importKey: String(r[19]||'')
  }));
}
function decorate_(rows, today) {
  return rows.map(r=> {
    const days=r.expiry?day_(r.expiry)-day_(today): null; return Object.assign({
    }, r, {
      days, total: r.grossValue!==''&&r.grossValue!=null?Number(r.grossValue): Math.round(r.quantity*r.price*100)/100, status: days===null?'missing': days<0?'expired': days===0?'today': days<=3?'urgent': days<=CONFIG.alertDays?'soon': 'safe'
    });
  }).sort((a, b)=>(a.days===null?Infinity: a.days)-(b.days===null?Infinity: b.days) || a.item.localeCompare(b.item, 'ar'));
}
function getData() {
  const today=today_();
  return {
    today, alertDays: CONFIG.alertDays, rows: decorate_(rows_(sheet_()), today)
  };
}
function text_(v, label, max, required) {
  const s=String(v==null?'': v).trim();
  if((required&&!s)||s.length>max) throw new Error(label+' غير صالح / Invalid field.');
  return s;
}
function safeCell_(s) {
  return /^[=+\-@]/.test(s)?"'"+s: s;
}
function saveBatch(p) {
  if(!p || typeof p!=='object') throw new Error('بيانات غير صالحة. / Invalid input.');
  const code=text_(p.code, 'الكود', 80, true), item=text_(p.item, 'الصنف', 200, true);
  const received=text_(p.received, 'الاستلام', 10, true), expiry=text_(p.expiry, 'الانتهاء', 10, false);
  if(expiry && day_(expiry)<day_(received)) throw new Error('تاريخ الانتهاء لا يمكن أن يسبق الاستلام. / Expiry cannot precede receipt date.');
  if(day_(received)>day_(today_())) throw new Error('تاريخ الاستلام لا يمكن أن يكون في المستقبل. / Receipt date cannot be in the future.');
  if(p.quantity===''||p.quantity==null||p.price===''||p.price==null) throw new Error('أدخل الكمية والسعر. / Enter quantity and price.');
  const quantity=Number(p.quantity), price=Number(p.price);
  if(!Number.isFinite(quantity)||!Number.isFinite(price)||quantity<0||price<0||quantity>1e9||price>1e9||quantity*price>1e12) throw new Error('الكمية أو السعر خارج الحدود المسموحة. / Quantity or price exceeds allowed limits.');
  const store=text_(p.store, 'المخزن', 100, false), unit=text_(p.unit, 'الوحدة', 50, false), notes=text_(p.notes, 'الملاحظات',
  1000, false);
  const followUp=text_(p.followUp||FOLLOW_UP[0], 'حالة المتابعة', 50, true);
  if(!FOLLOW_UP.includes(followUp)) throw new Error('حالة المتابعة غير صحيحة. / Invalid follow-up state.');
  const id=text_(p.id, 'معرف الدفعة', 100, true);
  const lock=suiteWriteLock_();
  lock.waitLock(30000);
  try {
    const s=sheet_(), all=rows_(s), old=all.find(r=>r.id===id);
    suiteAssert_(SUITE_OPERATION_ACTOR,'stock','stock',old?'edit':'add');
    if(old && old.revision!==String(p.revision||'')) throw new Error('الدفعة محفوظة بالفعل أو عُدّلت من نافذة أخرى. اضغط تحديث وراجعها. / Record saved or changed elsewhere. Refresh and review.');
    if(!old && p.revision) throw new Error('الدفعة غير موجودة. حدّث البيانات. / Record not found. Refresh.');
    const revision=Utilities.getUuid();
    const values=[id, code, item, received, quantity, price, expiry, store, unit, notes, revision, followUp, old&&old.archived?'true': 'false',
    old?old.archivedAt: '', old?old.receivingNumber: '', old?old.receivingDescription: '', old?old.sourceStatus: '', old?old.submittedQty: '',
    old?old.grossValue: '', old?old.importKey: ''].map(v=>typeof v==='string'?safeCell_(v): v);
    let row=s.getLastRow()+1;
    if(old) {
      const ids=s.getRange(2, 1, s.getLastRow()-1, 1).getValues();
      row=ids.findIndex(r=>String(r[0])===id)+2;
    }
    s.getRange(row, 1, 1, HEADERS.length).setValues([values]);
    SpreadsheetApp.flush();
    return {
      id, revision
    };
  } finally {
    lock.releaseLock();
  }
}
// Archiving only changes visibility; quantities and expiry dates stay intact.
function setArchived(p) {
  if(!p || typeof p.archived!=='boolean') throw new Error('طلب أرشفة غير صالح. / Invalid archive request.');
  const lock=suiteWriteLock_();
  lock.waitLock(30000);
  try {
    const s=sheet_(), rows=rows_(s), old=rows.find(r=>r.id===p.id);
    if(!old) throw new Error('الدفعة غير موجودة. / Record not found.');
    if(old.revision!==String(p.revision||'')) throw new Error('تم تعديل الدفعة. اضغط تحديث أولاً. / Record changed. Refresh first.');
    const ids=s.getRange(2, 1, s.getLastRow()-1, 1).getValues();
    const row=ids.findIndex(r=>String(r[0])===p.id)+2;
    const revision=Utilities.getUuid();
    const archivedAt=p.archived?Utilities.formatDate(new Date(), CONFIG.timezone, 'yyyy-MM-dd HH:mm:ss'): '';
    s.getRange(row, 11, 1, 4).setValues([[revision, safeCell_(old.followUp), p.archived?'true': 'false', archivedAt]]);
    SpreadsheetApp.flush();
    return {
      id: p.id, revision
    };
  } finally {
    lock.releaseLock();
  }
}
function importKey_(r) {
  return JSON.stringify([r.receivingNumber, r.code, r.store, r.unit].map(v=>String(v).trim().toLowerCase()));
}
function importRows(payload) {
  if(!payload || !Array.isArray(payload.rows) || !payload.rows.length || payload.rows.length>2000) throw new Error('عدد الصفوف غير صالح (1–2000) / Invalid row count.');
  const seen= {
  };
  const items=payload.rows.map(p=> {
    const r= {
    }; [['receivingNumber', 100], ['code', 80], ['item', 200], ['received', 10], ['store', 100], ['unit', 50], ['receivingDescription',
    1000], ['sourceStatus', 80]].forEach(([k, n])=>r[k]=text_(p[k], k, n, ['receivingNumber', 'code', 'item', 'received',
    'store', 'unit'].includes(k))); day_(r.received); ['quantity', 'price', 'submittedQty', 'grossValue'].forEach(k=> {
      if(p[k]===''||p[k]==null) throw new Error('قيمة رقمية مفقودة / Missing numeric value: '+k); r[k]=Number(p[k]); if(!Number.isFinite(r[k])||r[k]<0||r[k]>1e12) throw new Error('قيمة رقمية غير صالحة / Invalid number: '+k);
    }); r.importKey=importKey_(r); if(seen[r.importKey]) throw new Error('صفوف متكررة لنفس الاستلام والصنف والمخزن والوحدة؛ راجعها قبل الاستيراد / Ambiguous duplicate receiving lines: '+r.receivingNumber+' / '+r.code); seen[r.importKey]=true; return r;
  });
  const lock=suiteWriteLock_();
  lock.waitLock(30000);
  try {
    const s=sheet_(), count=s.getLastRow()-1;
    const values=count>0?s.getRange(2, 1, count, HEADERS.length).getValues(): [];
    const index= {
    };
    values.forEach((r, i)=> {
      if(r[19]) {
        if(index[r[19]]!==undefined)throw new Error('مفتاح استيراد مكرر في الجدول / Duplicate import key in sheet.'); index[r[19]]=i;
      }
    });
    let added=0, updated=0, unchanged=0;
    items.forEach(r=> {
      const pos=index[r.importKey], old=pos===undefined?null: values[pos]; const next=old?old.slice(): [Utilities.getUuid(),
      r.code, r.item, r.received, r.quantity, r.price, '', r.store, r.unit, '', Utilities.getUuid(), FOLLOW_UP[0], 'false',
      '', '', '', '', '', '', '']; const fields= {
        1: r.code, 2: r.item, 3: r.received, 4: r.quantity, 5: r.price, 7: r.store, 8: r.unit, 14: r.receivingNumber, 15: r.receivingDescription,
        16: r.sourceStatus, 17: r.submittedQty, 18: r.grossValue, 19: r.importKey
      }; let changed=!old; Object.keys(fields).forEach(k=> {
        if(String(next[k])!==String(fields[k]))changed=true; next[k]=fields[k];
      }); if(!changed) {
        unchanged++; return;
      }
      next[10]=Utilities.getUuid(); if(old) {
        values[pos]=next; updated++;
      } else {
        index[r.importKey]=values.length; values.push(next); added++;
      }
    });
    if(added||updated) {
      const required=values.length+1;
      if(required>s.getMaxRows())s.insertRowsAfter(s.getMaxRows(), required-s.getMaxRows());
      s.getRange(2, 1, values.length, HEADERS.length).setValues(values.map(r=>r.map(v=>typeof v==='string'?safeCell_(v): v)));
      SpreadsheetApp.flush();
    }
    return {
      added, updated, unchanged
    };
  } finally {
    lock.releaseLock();
  }
}
// Save expiry only, without overwriting any source or follow-up fields.
function saveExpiry(p) {
  if(!p || !p.id) throw new Error('دفعة غير صالحة / Invalid batch.');
  const expiry=text_(p.expiry, 'تاريخ الانتهاء / Expiry', 10, false);
  if(expiry)day_(expiry);
  const lock=suiteWriteLock_();
  lock.waitLock(30000);
  try {
    const s=sheet_(), old=rows_(s).find(r=>r.id===String(p.id));
    if(!old)throw new Error('الدفعة غير موجودة / Batch not found.');
    if(old.revision!==String(p.revision||''))throw new Error('تم تعديل الدفعة. اضغط تحديث وراجعها / Batch changed. Refresh and review.');
    if(expiry&&day_(expiry)<day_(old.received))throw new Error('تاريخ الانتهاء يسبق الاستلام / Expiry precedes receipt date.');
    const ids=s.getRange(2, 1, s.getLastRow()-1, 1).getValues();
    const row=ids.findIndex(r=>String(r[0])===old.id)+2;
    const values=s.getRange(row, 1, 1, HEADERS.length).getValues()[0];
    const revision=Utilities.getUuid();
    values[6]=expiry;
    values[10]=revision;
    s.getRange(row, 1, 1, HEADERS.length).setValues([values.map(v=>typeof v==='string'?safeCell_(v): v)]);
    SpreadsheetApp.flush();
    return decorate_([Object.assign({
    }, old, {
      expiry, revision
    })], today_())[0];
  } finally {
    lock.releaseLock();
  }
}

return {setup:setup, methods:{"getData":getData,"saveBatch":saveBatch,"setArchived":setArchived,"importRows":importRows,"saveExpiry":saveExpiry}};

})();
