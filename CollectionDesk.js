/** Collection planning records are separate from imported accounting balances. */
var DESK_SHEET = 'Collection_Workflow';
var DESK_HEADERS = ['Record_ID','Version','JSON','Updated_At','Updated_By'];
function deskNorm_(v) { return String(v == null ? '' : v).trim().toLowerCase().replace(/\s+/g,' '); }
function deskCode_(v) { var s=deskNorm_(v); return /^\d+$/.test(s)?s.replace(/^0+(?=\d)/,''):s; }
function deskDate_(v) {
  if(v instanceof Date) return Utilities.formatDate(v,APP_CONFIG.TZ,'yyyy-MM-dd');
  var s=String(v||'').trim(), m=s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if(!m){m=s.match(/^(\d{2})\/(\d{2})\/(\d{4})/);if(m)s=m[3]+'-'+m[2]+'-'+m[1];else return '';}
  else s=m[0];
  var d=new Date(s+'T12:00:00Z'); return isNaN(d)||d.toISOString().slice(0,10)!==s?'':s;
}
function deskToday_(){return Utilities.formatDate(new Date(),APP_CONFIG.TZ,'yyyy-MM-dd');}
function deskDays_(a,b){return Math.floor((new Date(a+'T12:00:00Z')-new Date(b+'T12:00:00Z'))/86400000);}
function deskCents_(v){var n=Number(v);if(!Number.isFinite(n)||Math.abs(n)>1e12)throw new Error('Invalid amount.');return Math.round(n*100);}
function deskSheet_(create){
  var ss=suiteSpreadsheet_('ar'),sh=ss.getSheetByName(DESK_SHEET);
  if(!sh&&create){sh=ss.insertSheet(DESK_SHEET);sh.getRange(1,1,1,DESK_HEADERS.length).setValues([DESK_HEADERS]);sh.setFrozenRows(1);}
  if(sh&&JSON.stringify(sh.getRange(1,1,1,5).getValues()[0])!==JSON.stringify(DESK_HEADERS))throw new Error('Collection_Workflow columns do not match.');
  return sh;
}
function deskRecords_(){var sh=deskSheet_(false);return !sh||sh.getLastRow()<2?[]:sh.getRange(2,1,sh.getLastRow()-1,5).getValues().map(function(r){return JSON.parse(r[2]);});}
function deskCatalog_(){
  var entries=[],aging=getARAgingRowsEndpoint_(),customers=getCustomersEndpoint_();
  function add(r,isAging){
    var name=String(r.Customer_Name||'').trim(),code=deskCode_(r.Customer_Code);
    if(!name)return;
    var key=code+'|'+deskNorm_(name),row=entries.find(function(x){return x.key===key;});
    if(!row){row={key:key,name:name,code:code,ids:[],balance:null,aging:null};entries.push(row);}
    if(r.Customer_ID)row.ids.push(String(r.Customer_ID));
    if(isAging){if(row.aging)throw new Error('Duplicate Aging customer: '+name);row.aging=r;row.balance=deskCents_(r.Total_Balance||0);}
  }
  aging.forEach(function(r){add(r,true);});customers.forEach(function(r){add(r,false);});
  return entries;
}
function deskMatch_(row,catalog){
  var id=String(row.Customer_ID||''),name=deskNorm_(row.Customer_Name),code=deskCode_(row.Customer_Code||(/^\d+$/.test(id)?id:''));
  var exact=catalog.filter(function(c){return id&&c.ids.indexOf(id)!==-1;});
  if(exact.length===1)return exact[0];
  // A conflicting UUID is never resolved by row position or contact name.
  var both=catalog.filter(function(c){return code&&c.code===code&&name&&deskNorm_(c.name)===name;});
  if(both.length===1)return both[0];
  var names=catalog.filter(function(c){return name&&deskNorm_(c.name)===name;});
  if(names.length===1)return names[0];
  var codes=catalog.filter(function(c){return code&&c.code===code;});
  return codes.length===1?codes[0]:null;
}
function deskPayments_(catalog){
  var seen={},out=[];
  getPaymentsEndpoint_().forEach(function(p){
    var id=String(p.Payment_ID||'');if(!id)throw new Error('A payment is missing its identifier.');
    if(seen[id])throw new Error('Duplicate payment identifier. Please review the source.');seen[id]=true;
    var customer=deskMatch_(p,catalog),amount=deskCents_(p.Amount||0),status=deskNorm_(p.Allocation_Status);
    var paid=null;
    if(status==='paid')paid=amount;
    if(status==='deposit')paid=0;
    if(status==='split'){
      var part=deskCents_(p.Paid_Amount||0),deposit=deskCents_(p.Deposit_Amount||0);
      if(part>=0&&deposit>=0&&part+deposit===amount)paid=part;
    }
    out.push({id:id,key:customer?customer.key:null,name:p.Customer_Name||'',date:deskDate_(p.Payment_Date),amount:amount,paid:paid,status:status,reference:String(p.Reference_No||''),description:String(p.Description||'')});
  });return out;
}
function deskSaveRecordEndpoint_(payload){
  requireWritePermission_();
  var p=payload||{},lock=suiteWriteLock_();lock.waitLock(20000);
  try{
    var records=deskRecords_(),existing=records.find(function(r){return r.id===p.id;});
    suiteAssert_(AR_AUTH_CONTEXT&&AR_AUTH_CONTEXT.actor,'ar','collection',existing?'edit':'add');
    if(!/^[a-zA-Z0-9-]{16,80}$/.test(String(p.id||'')))throw new Error('Invalid record identifier.');
    if(existing&&existing.requestId===p.requestId)return existing;
    if(existing&&existing.version!==Number(p.version))throw new Error('This record was changed in another window. Refresh before editing.');
    if(!existing&&Number(p.version)!==0)throw new Error('Record no longer exists.');
    var catalog=deskCatalog_(),customer=catalog.find(function(c){return c.key===p.customer;});
    if(!customer)throw new Error('Choose a valid customer.');
    var types={promise:['Open','Fulfilled','Cancelled'],deduction:['Pending','Approved','Disputed','Recovered'],certificate:['Missing','Requested','Received'],escalation:['Follow-up','Second follow-up','Phone call','Manager review','Credit review','Closed'],opening:['Confirmed']};
    if(!types[p.type]||types[p.type].indexOf(p.status)===-1)throw new Error('Invalid workflow status.');
    if(existing&&(existing.type!==p.type||existing.customer!==p.customer))throw new Error('Record type and customer cannot be changed.');
    var date=deskDate_(p.date);if(!date)throw new Error('A valid date is required.');
    var amount=deskCents_(p.amount||0);
    if(p.type!=='opening'&&p.type!=='escalation'&&amount<=0)throw new Error('Amount must be positive.');
    if(p.type==='escalation')amount=0;
    var r={id:p.id,version:existing?existing.version+1:1,requestId:String(p.requestId||''),type:p.type,customer:customer.key,name:customer.name,date:date,amount:amount,status:p.status,notes:String(p.notes||'').slice(0,3000),reference:String(p.reference||'').slice(0,150),rate:Number(p.rate||0),attachment:String(p.attachment||'').slice(0,1500),updatedAt:new Date().toISOString(),updatedBy:currentUser_()};
    if(r.attachment&&!/^https:\/\/drive\.google\.com\//.test(r.attachment))throw new Error('Use a Google Drive document link.');
    if(!Number.isFinite(r.rate)||r.rate<0||r.rate>100)throw new Error('Tax rate must be between 0 and 100.');
    if(r.type==='certificate'&&r.status==='Received'&&(!r.reference||!r.attachment))throw new Error('Received certificates need a number and document.');
    if(r.type==='deduction'&&!r.notes.trim())throw new Error('Enter the deduction reason.');
    r.postCredit = r.type==='deduction' && p.postCredit===true;
    if(r.postCredit && r.status!=='Approved')throw new Error('Only Approved deductions can be posted as statement credits.');
    if(r.type==='opening'&&records.some(function(x){return x.id!==r.id&&x.type==='opening'&&x.customer===r.customer&&x.date===r.date;}))throw new Error('An opening balance already exists for this customer and date.');
    r.history=existing&&Array.isArray(existing.history)?existing.history.slice():[];
    if(!existing||existing.status!==r.status)r.history.push({status:r.status,date:r.updatedAt,by:r.updatedBy});
    // Promises must be reconciled explicitly; an unrelated receipt never fulfils a promise.
    r.allocations=[];
    if(r.type==='promise'){
      var payments=deskPayments_(catalog),used={};
      records.filter(function(x){return x.id!==r.id&&x.type==='promise'&&x.status!=='Cancelled';}).forEach(function(x){(x.allocations||[]).forEach(function(a){used[a.payment]=(used[a.payment]||0)+a.amount;});});
      var seen={};
      (Array.isArray(p.allocations)?p.allocations:[]).forEach(function(a){
        var pay=payments.find(function(x){return x.id===a.payment;}),n=deskCents_(a.amount);
        if(!pay||pay.key!==r.customer||n<=0||seen[a.payment]||(used[a.payment]||0)+n>pay.amount)throw new Error('Invalid or over-allocated receipt.');
        seen[a.payment]=true;r.allocations.push({payment:a.payment,amount:n,date:pay.date});
      });
      var total=r.allocations.reduce(function(n,a){return n+a.amount;},0);
      if(total>r.amount)throw new Error('Linked receipts exceed the promise.');
      if(r.status==='Fulfilled'&&total!==r.amount)throw new Error('Link receipts equal to the promised amount before marking Fulfilled.');
      if(r.status==='Cancelled'&&r.allocations.length)throw new Error('Remove receipt links before cancelling.');
    }
    var sh=deskSheet_(true),row=existing?records.indexOf(existing)+2:sh.getLastRow()+1;
    sh.getRange(row,1,1,5).setValues([[r.id,r.version,JSON.stringify(r),r.updatedAt,r.updatedBy]]);
    return r;
  }finally{lock.releaseLock();}
}
function deskGetDataEndpoint_(){
  var catalog=deskCatalog_(),payments=deskPayments_(catalog),records=deskRecords_(),today=deskToday_(),followups=getFollowUpsEndpoint_();
  var clients=catalog.map(function(c){
    var f=followups.filter(function(r){var m=deskMatch_(r,catalog);return m&&m.key===c.key;}).sort(function(a,b){return deskDate_(b.FollowUp_Date).localeCompare(deskDate_(a.FollowUp_Date));});
    var last=f[0],lastDate=last?deskDate_(last.FollowUp_Date):'',next=last?deskDate_(last.Next_FollowUp_Date):'';
    var age=0;[5,4,3,2,1].some(function(n){if(c.aging&&Number(c.aging[n===5?'Month_5_Plus':'Month_'+n])>0){age=n;return true;}return false;});
    var promises=records.filter(function(r){return r.customer===c.key&&r.type==='promise'&&r.status==='Open';});
    var overdue=promises.filter(function(r){return r.date<today;}).length,quiet=c.balance>0&&(!lastDate||deskDays_(today,lastDate)>=14);
    var score=Math.min(100,age*10+(overdue?25:0)+(quiet?15:0)+(next&&next<=today?10:0));
    var receipts=payments.filter(function(p){return p.key===c.key&&p.date&&p.date<=today&&p.amount>0;}).sort(function(a,b){return a.date.localeCompare(b.date);});
    var gaps=[];for(var i=1;i<receipts.length;i++)gaps.push(deskDays_(receipts[i].date,receipts[i-1].date));
    var due=records.filter(function(r){return r.customer===c.key&&r.type==='promise'&&r.status!=='Cancelled'&&r.date<=today;});
    var kept=due.filter(function(r){return (r.allocations||[]).filter(function(a){return a.date&&a.date<=r.date;}).reduce(function(n,a){return n+a.amount;},0)>=r.amount;}).length;
    return {key:c.key,id:c.aging?String(c.aging.Customer_ID):c.ids[0],name:c.name,code:c.code,balance:c.balance,age:age,score:score,quiet:quiet,last:lastDate,next:next,overduePromises:overdue,notes:last?(last.Customer_Response||last.Notes||''):'',receiptCount:receipts.length,lastReceipt:receipts.length?receipts[receipts.length-1].date:'',averageGap:gaps.length?Math.round(gaps.reduce(function(a,b){return a+b;},0)/gaps.length):null,promisesDue:due.length,promisesKept:kept,asOf:c.aging?deskDate_(c.aging.As_Of_Date):''};
  }).sort(function(a,b){return b.score-a.score||(b.balance||0)-(a.balance||0)||a.name.localeCompare(b.name);});
  return {today:today,generatedAt:new Date().toISOString(),clients:clients,records:records,payments:payments,unmatchedCount:payments.filter(function(p){return !p.key;}).length};
}
function deskStatementEndpoint_(payload){
 var p=payload||{},from=deskDate_(p.from),to=deskDate_(p.to);if(!from||!to||from>to)throw new Error('اختر فترة صحيحة / Choose a valid period');
 var catalog=deskCatalog_(),c=catalog.find(function(x){return x.key===p.customer;});if(!c)throw new Error('اختر العميل / Choose a customer');
 var records=deskRecords_(),opening=records.filter(function(r){return r.type==='opening'&&r.customer===c.key&&r.date<=from;}).sort(function(a,b){return b.date.localeCompare(a.date);})[0];
 if(!opening)throw new Error('سجّل رصيدًا افتتاحيًا مؤكدًا بتاريخ بداية الفترة أو قبلها / Set a confirmed opening balance on or before '+from);
 if(p.coverageConfirmed!==true)throw new Error('أكد اكتمال الفواتير والتحصيلات منذ تاريخ الرصيد الافتتاحي / Confirm complete records since opening date: '+opening.date);
 var invoices=getInvoicesEndpoint_().filter(function(i){var m=deskMatch_(i,catalog);return m&&m.key===c.key;});
 var payments=deskPayments_(catalog).filter(function(x){return x.key===c.key;});
 var periodAging=pvAgingData_({from:from,to:to});c.aging=periodAging.rows.find(function(r){var match=deskMatch_(r,catalog);return match&&match.key===c.key;})||null;
 var timeline=pvPaymentTimeline_(payments);return finStatementBuild_(c,opening,from,to,invoices,timeline.payments,records.filter(function(r){return r.customer===c.key;}),timeline.changes);
}
function finStatementBuild_(c,opening,from,to,invoices,payments,records,applications){
 var movements=[],seen={},receipts=[],deposit=0,collected=0,paidTotal=0;
 invoices.forEach(function(i){var date=deskDate_(i.Invoice_Date);if(!date)throw new Error('Invoice date missing: '+i.Invoice_ID);if(date<opening.date||date>to)return;if(!i.Invoice_ID||seen['i'+i.Invoice_ID])throw new Error('Duplicate or missing invoice ID');seen['i'+i.Invoice_ID]=true;movements.push({id:i.Invoice_ID,date:date,type:'Invoice',reference:i.Invoice_Number||'',debit:deskCents_(i.Amount),credit:0});});
 payments.forEach(function(p){if(!p.date)throw new Error('Payment date missing: '+p.id);if(p.date<opening.date||p.date>to)return;if(!p.id||seen['p'+p.id])throw new Error('Duplicate or missing payment ID');seen['p'+p.id]=true;if(p.paid===null)throw new Error('صنّف التحصيل Paid / Deposit / Split قبل إصدار الكشف: '+p.id);if(p.paid)movements.push({id:p.id,date:p.date,type:'Payment',reference:p.reference,debit:0,credit:p.paid});if(p.date>=from){receipts.push(p);collected+=p.amount;paidTotal+=p.paid;deposit+=p.amount-p.paid;}});
 (applications||[]).forEach(function(a){if(a.date>=opening.date&&a.date<=to)movements.push({id:a.id,date:a.date,type:'Deposit allocation',reference:a.payment,debit:a.credit<0?-a.credit:0,credit:a.credit>0?a.credit:0});});
 var deductions=records.filter(function(r){return r.type==='deduction'&&r.date>=opening.date&&r.date<=to;});deductions.forEach(function(r){if(r.status==='Approved'&&r.postCredit)movements.push({id:r.id,date:r.date,type:'Deduction credit',reference:r.reference||r.notes,debit:0,credit:r.amount});});
 movements.sort(function(a,b){return a.date.localeCompare(b.date)||a.type.localeCompare(b.type)||String(a.id).localeCompare(String(b.id));});
 var balance=opening.amount,periodOpening=opening.amount,rows=[];movements.forEach(function(r){balance+=r.debit-r.credit;if(r.date<from)periodOpening=balance;else{r.balance=balance;rows.push(r);}});
 return {name:c.name,from:from,to:to,opening:periodOpening,openingSourceDate:opening.date,openingSourceAmount:opening.amount,closing:balance,rows:rows,receipts:receipts,collected:collected,paid:paidTotal,deposit:deposit,deductions:deductions.filter(function(r){return r.date>=from;}),aging:c.aging,generatedAt:deskToday_()};
}
