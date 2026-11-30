/** Shared record links, period controls and private attachments. */
function finRows_(module,name,headers,create){name=name+'_'+module;var ss=suiteSpreadsheet_(module),s=ss.getSheetByName(name);if(!s&&create){s=ss.insertSheet(name);s.appendRow(headers);s.setFrozenRows(1);}if(s&&JSON.stringify(s.getRange(1,1,1,headers.length).getValues()[0])!==JSON.stringify(headers))throw new Error('Unexpected columns: '+name);return s;}
function finLog_(m,kind,data){var s=finRows_(m,'Suite_Finance_Log',['ID','Time','Type','JSON'],true);s.appendRow([Utilities.getUuid(),new Date().toISOString(),kind,JSON.stringify(data)]);}
function finPeriodStates_(m){var s=finRows_(m,'Suite_Periods',['Month','Closed','Revision','User','Time','Reason'],false);return !s||s.getLastRow()<2?[]:s.getRange(2,1,s.getLastRow()-1,6).getValues().map(function(r,i){return {month:String(r[0]),closed:r[1]===true||r[1]==='true',revision:String(r[2]),by:String(r[3]),at:String(r[4]),reason:String(r[5]),row:i+2};});}
function finModule_(m){if(['ar','custody','contracts','stock'].indexOf(m)<0)throw new Error('Unknown system');return m;}
function finDate_(v){return deskDate_(v);}
function finRecords_(m){
 var out=[];function add(type,id,label,date,data){if(id)out.push({type:type,id:String(id),label:String(label||id),date:finDate_(date),data:data});}
 if(m==='ar'){
  getInvoicesEndpoint_().forEach(function(x){add('invoice',x.Invoice_ID,(x.Invoice_Number||'')+' — '+x.Customer_Name,x.Invoice_Date,x);});
  getPaymentsEndpoint_().forEach(function(x){add('payment',x.Payment_ID,(x.Reference_No||'')+' — '+(x.Customer_Name||x.Description||'')+' — '+x.Amount,x.Payment_Date,x);});
  tableToObjects_(APP_CONFIG.SHEETS.DEPOSITS).forEach(function(x){add('deposit',x.Deposit_ID,x.Customer_Name+' — '+x.Remaining_Amount,x.Deposit_Date,x);});
  getFollowUpsEndpoint_().forEach(function(x){add('followup',x.FollowUp_ID,x.Customer_Name,x.FollowUp_Date,x);});
  deskRecords_().forEach(function(x){add('workflow',x.id,x.name+' — '+x.type,x.date,x);});
 }else if(m==='stock')SUITE_STOCK.methods.getData().rows.forEach(function(x){add('batch',x.id,x.item+' — '+x.code+' — '+(x.receivingNumber||''),x.received,x);});
 else if(m==='contracts')SUITE_CONTRACTS.methods.getBootstrap().contracts.forEach(function(x){add('contract',x.id,x.companyName+' — '+x.contractNo,x.startDate,x);});
 else if(m==='custody'){
  var d=SUITE_CUSTODY.dispatch('getSearchData',[]);d.custody.concat(SUITE_CUSTODY.dispatch('getCustodyArchive',[])).forEach(function(x){add('custody',x.recordId,x.name+' — '+x.item,x.receivedDate,x);});d.loans.concat(SUITE_CUSTODY.dispatch('getLoanArchive',[])).forEach(function(x){add('loan',x.recordId,x.borrowerName+' — '+x.amount,x.startDate,x);});
 }
 return out;
}
function finFind_(records,type,id){var r=records.find(function(x){return x.type===type&&x.id===String(id);});if(!r)throw new Error('السجل غير موجود؛ حدّث الصفحة / Record not found');return r;}
function finAssertDates_(m,dates){var closed=finPeriodStates_(m).filter(function(x){return x.closed;}).map(function(x){return x.month;});if(!closed.length)return;dates.forEach(function(d){d=finDate_(d);if(!d)throw new Error('تاريخ السجل غير صالح؛ راجعه قبل التعديل / Invalid record date');if(closed.indexOf(d.slice(0,7))>=0)throw new Error('الفترة مقفولة: '+d.slice(0,7)+' — أعد فتحها بصلاحية وسبب قبل التعديل / Period closed');});}
// Execution-local ownership only. Different executions still use Google's script lock.
var FIN_NATIVE_LOCK=null,FIN_LOCK_DEPTH=0,FIN_ACTIVE_LEASES={};
var FIN_LOCK_WAIT_MS=10000;
function suiteWriteLock_(){
 var held=false;
 return {
  waitLock:function(ms){
   if(held)return;
   if(!FIN_LOCK_DEPTH){
    var nativeLock=LockService.getScriptLock();
    var timeout=Number(ms);
    if(!isFinite(timeout)||timeout<0)timeout=FIN_LOCK_WAIT_MS;
    timeout=Math.min(timeout,FIN_LOCK_WAIT_MS);
    // Do not change ownership until acquisition succeeds.
    try{nativeLock.waitLock(timeout);}catch(error){
     throw new Error('تعذر بدء العملية لأن حفظًا آخر لم ينتهِ بعد؛ حاول بعد قليل / Save busy: lock timeout; this operation has not started.');
    }
    FIN_NATIVE_LOCK=nativeLock;
   }
   FIN_LOCK_DEPTH++;held=true;
  },
  releaseLock:function(){
   if(!held)return;
   held=false;FIN_LOCK_DEPTH--;
   if(!FIN_LOCK_DEPTH){
    var nativeLock=FIN_NATIVE_LOCK;
    // Keep ownership through flush; always release even if flush fails.
    try{SpreadsheetApp.flush();}finally{
     try{if(nativeLock)nativeLock.releaseLock();}finally{FIN_NATIVE_LOCK=null;}
    }
   }
  }
 };
}
function finLease_(m){
 // A nested helper in the SAME execution may acquire another lease.
 // This never bypasses the native lock between users or requests.
 var id=Utilities.getUuid(),lock=suiteWriteLock_();
 lock.waitLock(FIN_LOCK_WAIT_MS);
 var lease={module:m,id:id,lock:lock,released:false};
 try{
  if(!Object.prototype.hasOwnProperty.call(FIN_ACTIVE_LEASES,m))FIN_ACTIVE_LEASES[m]={};
  FIN_ACTIVE_LEASES[m][id]=lease;
  return lease;
 }catch(error){lock.releaseLock();throw error;}
}
function finRelease_(lease){
 if(!lease||lease.released)return;
 var active=FIN_ACTIVE_LEASES[lease.module];
 if(!active||active[lease.id]!==lease)return;
 lease.released=true;
 delete active[lease.id];
 if(!Object.keys(active).length)delete FIN_ACTIVE_LEASES[lease.module];
 lease.lock.releaseLock();
}
function finMutationDates_(m,n,args){
 var p=args[0]||{},dates=[deskToday_()],records;
 function all(){return records||(records=finRecords_(m));}function old(type,id){if(id)dates.push(finFind_(all(),type,id).date);}
 if(m==='ar'){
  if(n==='saveInvoice'){dates.push(p.Invoice_Date);old('invoice',p.Invoice_ID);}
  else if(n==='updateInvoiceStatus')old('invoice',args[0]);
  else if(['savePaymentAllocation','savePaymentCustomerV44'].indexOf(n)>=0)old('payment',args[0]);
  else if(n==='savePaymentBatchV61')args[0].forEach(function(x){old('payment',x.paymentId);});
  else if(n==='applyDepositToPaid'){finFind_(all(),'deposit',args[0]);}
  else if(n==='saveFollowUp')dates.push(p.FollowUp_Date||deskToday_());
  else if(n==='deleteFollowUp')old('followup',args[0]);
  else if(n==='deskSaveRecord'){dates.push(p.date);var r=all().find(function(x){return x.type==='workflow'&&x.id===p.id;});if(r)dates.push(r.date);}
  else if(n==='importARAgingRows')dates.push(p.asOfDate||deskToday_());
  else if(n==='importBankStatementRows')(p.rows||[]).forEach(function(x){dates.push(normalizeIncomingDate_(x.Payment_Date));});
  else if(n==='removeCustomer')all().filter(function(x){return String(x.data.Customer_ID)===String(args[0]);}).forEach(function(x){dates.push(x.date);});
 }else if(m==='stock'){
  if(n==='saveBatch'){dates.push(p.received);var r=all().find(function(x){return x.id===p.id;});if(r)dates.push(r.date);}
  else if(n==='importRows')(p.rows||[]).forEach(function(x){dates.push(x.received);all().filter(function(r){return ['receivingNumber','code','store','unit'].every(function(k){return String(r.data[k]||'').trim().toLowerCase()===String(x[k]||'').trim().toLowerCase();});}).forEach(function(r){dates.push(r.date);});});
  else old('batch',p.id);
 }else if(m==='contracts'){
  if(n==='addContract')dates.push((args[1]||{}).startDate);
  else{old('contract',args[1]);if(n==='updateContract')dates.push((args[2]||{}).startDate);}
 }else if(m==='custody'){
  if(n==='addCustody'||n==='addCustodyBatch')dates.push(p.receivedDate);
  else if(n==='addLoan')dates.push(p.startDate);
  else if(n==='updateLoan'){dates.push(p.startDate);old('loan',(p.recordRef||{}).recordId);}
  else{old(n==='returnCustody'||n==='restoreCustodyFromArchive'?'custody':'loan',p.recordId);if(n==='returnCustody'&&args[1])dates.push(args[1]);}
 }
 return dates;
}
function finBegin_(m,n,args){if(!suiteOperation_(m,n,args))return null;var lease=finLease_(m);try{if(finPeriodStates_(m).some(function(x){return x.closed;}))finAssertDates_(m,finMutationDates_(m,n,args));return lease;}catch(e){finRelease_(lease);throw e;}}
function financePeriods(token,m){suiteRequire_(token,finModule_(m));return finPeriodStates_(m).map(function(x){delete x.row;return x;});}
function financeSetPeriod(token,m,p){var actor=suiteRequire_(token,finModule_(m));p=p||{};suiteAssert_(actor,m,'periods',p.closed===true?'close':'reopen');if(typeof p.closed!=='boolean'||!/^\d{4}-(0[1-9]|1[0-2])$/.test(String(p.month||'')))throw new Error('Choose a valid month');var reason=String(p.reason||'').trim();if(reason.length<5||reason.length>500)throw new Error('اكتب سببًا واضحًا / Enter a reason');var lease=finLease_(m);try{actor=suiteRequire_(token,m);suiteAssert_(actor,m,'periods',p.closed?'close':'reopen');var rows=finPeriodStates_(m),old=rows.find(function(x){return x.month===p.month;});if((old?old.revision:'')!==String(p.revision||''))throw new Error('تغيرت حالة الفترة؛ حدّث الصفحة / Refresh period status');if(old&&old.closed===p.closed)throw new Error('الفترة بنفس الحالة بالفعل / No change');
 // Keep the period-end Aging snapshot before a later current snapshot replaces it.
 if(m==='ar'&&p.closed){var snap=getARAgingRowsEndpoint_();snap.forEach(function(x){finLog_(m,'AGING_SNAPSHOT',{month:p.month,row:x,by:actor.username});});}
 var rev=Utilities.getUuid(),at=new Date().toISOString();finLog_(m,'PERIOD',{month:p.month,closed:p.closed,reason:reason,by:actor.username,revision:rev});var s=finRows_(m,'Suite_Periods',['Month','Closed','Revision','User','Time','Reason'],true);var targetRow=old?old.row:s.getLastRow()+1;s.getRange(targetRow,1).setNumberFormat('@');s.getRange(targetRow,1,1,6).setValues([[p.month,p.closed,rev,actor.username,at,"'"+reason]]);return financePeriods(token,m);
 }finally{finRelease_(lease);}}
function financeRecords(token,m){var actor=suiteRequire_(token,finModule_(m));SUITE_OPERATION_ACTOR=actor;try{return finRecords_(m).map(function(x){delete x.data;return x;});}finally{SUITE_OPERATION_ACTOR=null;}}
var FIN_ATTACHMENT_HEADERS=['ID','Type','Record_ID','Name','MIME','Size','Drive_ID','Created_At','Created_By','Removed_At','Removed_By'];
function finAttachments_(m){var s=finRows_(m,'Suite_Attachments',FIN_ATTACHMENT_HEADERS,false);return !s||s.getLastRow()<2?[]:s.getRange(2,1,s.getLastRow()-1,11).getValues().map(function(r,i){return {id:String(r[0]),type:String(r[1]),recordId:String(r[2]),name:String(r[3]),mime:String(r[4]),size:Number(r[5]),fileId:String(r[6]),at:String(r[7]),by:String(r[8]),removed:!!r[9],row:i+2};});}
function financeAttachments(token,m,type,id){suiteRequire_(token,finModule_(m));return finAttachments_(m).filter(function(x){return x.type===type&&x.recordId===String(id)&&!x.removed;}).map(function(x){delete x.fileId;delete x.row;return x;});}
function financeUpload(token,m,p){var actor=suiteRequire_(token,finModule_(m));suiteAssert_(actor,m,'attachments','add');p=p||{};if(!/^[a-zA-Z0-9-]{16,80}$/.test(String(p.requestId||'')))throw new Error('Invalid request identifier');var mime=String(p.mime||''),name=String(p.name||'').replace(/[\x00-\x1f\\/]/g,'_').slice(0,150);if(!name||['application/pdf','image/png','image/jpeg'].indexOf(mime)<0)throw new Error('PDF / PNG / JPEG only');if(typeof p.base64!=='string'||p.base64.length>7*1024*1024)throw new Error('الحد الأقصى 5 MB');var bytes=Utilities.base64Decode(p.base64);if(!bytes.length||bytes.length>5*1024*1024)throw new Error('الحد الأقصى 5 MB');var sig=bytes.slice(0,8).map(function(x){return x&255;});if(mime==='application/pdf'&&sig.slice(0,5).join(',')!=='37,80,68,70,45'||mime==='image/png'&&sig.join(',')!=='137,80,78,71,13,10,26,10'||mime==='image/jpeg'&&(sig[0]!==255||sig[1]!==216||sig[2]!==255))throw new Error('الملف لا يطابق نوعه / Invalid file signature');
 var lease=finLease_(m),file=null;SUITE_OPERATION_ACTOR=actor;try{var rec=finFind_(finRecords_(m),p.type,p.recordId);finAssertDates_(m,[rec.date,deskToday_()]);var existing=finAttachments_(m).find(function(x){return x.id===p.requestId;});if(existing){if(existing.recordId!==p.recordId||existing.type!==p.type||existing.removed)throw new Error('Request conflict');return financeAttachments(token,m,p.type,p.recordId);}
 var props=PropertiesService.getScriptProperties(),key='FIN_ATTACHMENT_FOLDER_'+m,folderId=props.getProperty(key),folder=folderId?DriveApp.getFolderById(folderId):DriveApp.createFolder('RETAC — '+m+' — Attachments');if(!folderId)props.setProperty(key,folder.getId());file=folder.createFile(Utilities.newBlob(bytes,mime,name));
 var s=finRows_(m,'Suite_Attachments',FIN_ATTACHMENT_HEADERS,true);s.appendRow([p.requestId,p.type,p.recordId,"'"+name,mime,bytes.length,file.getId(),new Date().toISOString(),actor.username,'','']);file=null;return financeAttachments(token,m,p.type,p.recordId);
 }catch(e){if(file)try{file.setTrashed(true);}catch(ignore){}throw e;}finally{SUITE_OPERATION_ACTOR=null;finRelease_(lease);}}
function financeDownload(token,m,id){suiteRequire_(token,finModule_(m));var a=finAttachments_(m).find(function(x){return x.id===id&&!x.removed;});if(!a)throw new Error('Attachment not found');var blob=DriveApp.getFileById(a.fileId).getBlob();return {name:a.name,mime:a.mime,base64:Utilities.base64Encode(blob.getBytes())};}
function financeRemoveAttachment(token,m,id){var actor=suiteRequire_(token,finModule_(m));suiteAssert_(actor,m,'attachments','delete');var lease=finLease_(m);SUITE_OPERATION_ACTOR=actor;try{var a=finAttachments_(m).find(function(x){return x.id===id&&!x.removed;});if(!a)throw new Error('Attachment not found');var rec=finFind_(finRecords_(m),a.type,a.recordId);finAssertDates_(m,[rec.date,deskToday_()]);finRows_(m,'Suite_Attachments',FIN_ATTACHMENT_HEADERS,false).getRange(a.row,10,1,2).setValues([[new Date().toISOString(),actor.username]]);return financeAttachments(token,m,a.type,a.recordId);}finally{SUITE_OPERATION_ACTOR=null;finRelease_(lease);}}
