/** RITO data tools: authenticated, bounded, read-only. Never call module bootstrap/setup/RPC. */
function ritoWorkspaceRead(token, request) {
  var actor, module, tool;
  try { actor = suiteRequire_(token); } catch (ignore) { return {ok:false,code:'AUTH_REQUIRED'}; }
  try {
    if (!ritoDataObject_(request,['tool','args','language']) || ['ar','en'].indexOf(request.language)<0) ritoDataError_('INVALID_REQUEST');
    var modules={search_customers:'ar',customer_debt:'ar',top_debtors:'ar',customer_statement:'ar',payments_summary:'ar',contracts_summary:'contracts',stock_expiry:'stock',customer_overview:'ar',customer_payments:'ar',customer_followups:'ar',customer_aging:'ar',aging_summary:'ar',custody_summary:'custody',contracts_search:'contracts',stock_search:'stock',my_permissions:null};
    tool=request.tool;
    if (typeof tool!=='string'||!Object.prototype.hasOwnProperty.call(modules,tool)) ritoDataError_('INVALID_REQUEST');
    module=modules[tool];
    try { actor=suiteRequire_(token,module); } catch (ignore) { return {ok:false,code:'ACCESS_DENIED',tool:tool}; }
    var extended=['customer_overview','customer_payments','customer_followups','customer_aging','aging_summary','custody_summary','contracts_search','stock_search','my_permissions'].indexOf(tool)>=0;
    if(extended&&(typeof ritoSmartHandles_!=='function'||!ritoSmartHandles_(tool)||typeof ritoSmartArgs_!=='function'||typeof ritoSmartRead_!=='function'))ritoDataError_('UNAVAILABLE');
    var args=extended?ritoSmartArgs_(tool,request.args):ritoDataArgs_(tool,request.args), data;
    if(extended) data=ritoSmartRead_(tool,args,actor);
    else if(tool==='search_customers') data=ritoDataSearch_(args);
    else if(tool==='customer_debt') data=ritoDataDebt_(args);
    else if(tool==='top_debtors') data=ritoDataTop_(args);
    else if(tool==='customer_statement') data=ritoDataStatement_(args);
    else if(tool==='payments_summary') data=ritoDataPayments_(args);
    else if(tool==='contracts_summary') data=ritoDataContracts_(args);
    else data=ritoDataStock_(args);
    var fresh;
    try { fresh=suiteRequire_(token,module); } catch (ignore) { return {ok:false,code:'AUTH_REQUIRED',tool:tool}; }
    if(fresh.username!==actor.username||fresh.revision!==actor.revision) return {ok:false,code:'AUTH_REQUIRED',tool:tool};
    return {ok:true,tool:tool,data:data,source:{readAt:new Date().toISOString(),currency:'unspecified'},readOnly:true};
  } catch(e) {
    // Even clarification candidates are private data: revalidate before returning them.
    if(actor){try{var current=suiteRequire_(token,module);if(current.username!==actor.username||current.revision!==actor.revision)return {ok:false,code:'AUTH_REQUIRED',tool:tool};}catch(ignore){return {ok:false,code:'AUTH_REQUIRED',tool:tool};}}
    // Fixed codes only: raw errors, questions, identifiers and worksheet contents are never logged.
    var codes=['INVALID_REQUEST','SOURCE_MISSING','SCHEMA_INVALID','DATA_INVALID','RANGE_TOO_LARGE','NOT_FOUND','AMBIGUOUS_CUSTOMER','NEED_COVERAGE','OPENING_REQUIRED','STATEMENT_REVIEW_REQUIRED'];
    var out={ok:false,code:codes.indexOf(e&&e.ritoCode)>=0?e.ritoCode:'UNAVAILABLE'};
    if(tool) out.tool=tool;
    if(e&&e.candidates) out.candidates=e.candidates;
    if(e&&e.pending) out.pending=e.pending;
    return out;
  }
}
function ritoDataError_(code,extra){var e=new Error(code);e.ritoCode=code;if(extra){e.candidates=extra.candidates;e.pending=extra.pending;}throw e;}
function ritoDataObject_(value,required,optional){
  if(!value||typeof value!=='object'||Array.isArray(value))return false;
  var proto=Object.getPrototypeOf(value);if(proto!==Object.prototype&&proto!==null)return false;
  var keys=Object.getOwnPropertyNames(value),allowed=required.concat(optional||[]);
  return !Object.getOwnPropertySymbols(value).length&&required.every(function(k){return keys.indexOf(k)>=0;})&&keys.every(function(k){return allowed.indexOf(k)>=0&&Object.prototype.hasOwnProperty.call(Object.getOwnPropertyDescriptor(value,k),'value');});
}
function ritoDataText_(v,max){if(typeof v!=='string'||!v.trim()||v.length>max||/[\u0000-\u001f\u007f]/.test(v))ritoDataError_('INVALID_REQUEST');return v.trim();}
function ritoDataLimit_(v,fallback,max){if(v===undefined)return fallback;if(!Number.isInteger(v)||v<1||v>max)ritoDataError_('INVALID_REQUEST');return v;}
function ritoDataArgs_(tool,a){
  var out={};
  if(tool==='search_customers'){if(!ritoDataObject_(a,['query'],['limit']))ritoDataError_('INVALID_REQUEST');out.query=ritoDataText_(a.query,80);out.limit=ritoDataLimit_(a.limit,10,10);}
  else if(tool==='customer_debt'||tool==='customer_statement'){
    var required=tool==='customer_statement'?['from','to']:[],optional=['query','customerId'].concat(tool==='customer_statement'?['coverageConfirmed','expectedOpeningDate']:[]);
    if(!ritoDataObject_(a,required,optional)||Object.prototype.hasOwnProperty.call(a,'query')===Object.prototype.hasOwnProperty.call(a,'customerId'))ritoDataError_('INVALID_REQUEST');
    if(a.query!==undefined)out.query=ritoDataText_(a.query,80);else out.customerId=ritoDataText_(a.customerId,100);
    if(tool==='customer_statement'){ritoDataRange_(a,out);if(a.coverageConfirmed!==undefined&&typeof a.coverageConfirmed!=='boolean')ritoDataError_('INVALID_REQUEST');out.coverageConfirmed=a.coverageConfirmed===true;if(a.expectedOpeningDate!==undefined){if(typeof a.expectedOpeningDate!=='string'||!/^\d{4}-\d{2}-\d{2}$/.test(a.expectedOpeningDate))ritoDataError_('INVALID_REQUEST');try{out.expectedOpeningDate=ritoDataDate_(a.expectedOpeningDate,true);}catch(ignore){ritoDataError_('INVALID_REQUEST');}}}
  }else if(tool==='top_debtors'){if(!ritoDataObject_(a,[],['limit']))ritoDataError_('INVALID_REQUEST');out.limit=ritoDataLimit_(a.limit,5,10);}
  else if(tool==='payments_summary'){if(!ritoDataObject_(a,['from','to']))ritoDataError_('INVALID_REQUEST');ritoDataRange_(a,out);}
  else if(tool==='contracts_summary'){if(!ritoDataObject_(a,[],['status','limit']))ritoDataError_('INVALID_REQUEST');out.status=a.status===undefined?'any':a.status;if(['any','active','upcoming','expired'].indexOf(out.status)<0)ritoDataError_('INVALID_REQUEST');out.limit=ritoDataLimit_(a.limit,5,10);}
  else{if(!ritoDataObject_(a,[],['withinDays','limit']))ritoDataError_('INVALID_REQUEST');out.withinDays=a.withinDays===undefined?10:a.withinDays;if(!Number.isInteger(out.withinDays)||out.withinDays<0||out.withinDays>90)ritoDataError_('INVALID_REQUEST');out.limit=ritoDataLimit_(a.limit,5,10);}
  return out;
}
function ritoDataDate_(v,required){
  var s=v instanceof Date?Utilities.formatDate(v,'Africa/Cairo','yyyy-MM-dd'):String(v==null?'':v).trim();
  if(!s&&!required)return '';
  var m=s.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);if(m)s=m[3]+'-'+m[2]+'-'+m[1];
  if(/^\d{4}-\d{2}-\d{2}T/.test(s))s=s.slice(0,10);
  if(!/^\d{4}-\d{2}-\d{2}$/.test(s))ritoDataError_('DATA_INVALID');
  var d=new Date(s+'T12:00:00Z');if(!Number.isFinite(d.getTime())||d.toISOString().slice(0,10)!==s)ritoDataError_('DATA_INVALID');return s;
}
function ritoDataRange_(a,out){
  if(typeof a.from!=='string'||typeof a.to!=='string'||!/^\d{4}-\d{2}-\d{2}$/.test(a.from)||!/^\d{4}-\d{2}-\d{2}$/.test(a.to))ritoDataError_('INVALID_REQUEST');
  try{out.from=ritoDataDate_(a.from,true);out.to=ritoDataDate_(a.to,true);}catch(ignore){ritoDataError_('INVALID_REQUEST');}
  if(out.from>out.to||(new Date(out.to+'T12:00:00Z')-new Date(out.from+'T12:00:00Z'))/86400000>366)ritoDataError_('INVALID_REQUEST');
}
function ritoDataNumber_(v){
  if(typeof v==='string'){v=v.trim();if(!/^-?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?$/.test(v))ritoDataError_('DATA_INVALID');v=Number(v.replace(/,/g,''));}
  if(typeof v!=='number'||!Number.isFinite(v)||Math.abs(v)>1e12)ritoDataError_('DATA_INVALID');return v;
}
function ritoDataCents_(v){var n=ritoDataNumber_(v),c=Math.round(n*100);if(Math.abs(n*100-c)>0.0001||!Number.isSafeInteger(c))ritoDataError_('DATA_INVALID');return c;}
function ritoDataAdd_(a,b){var n=a+b;if(!Number.isSafeInteger(n))ritoDataError_('DATA_INVALID');return n;}
function ritoDataCellText_(v,max,required){if(typeof v!=='string'&&typeof v!=='number'||typeof v==='number'&&!Number.isFinite(v))ritoDataError_('DATA_INVALID');var s=String(v).trim();if((required&&!s)||s.length>max||/[\u0000-\u001f\u007f]/.test(s))ritoDataError_('DATA_INVALID');return s;}
function ritoDataTable_(module,name,required,optional){
  var ss=suiteSpreadsheet_(module),sh=ss.getSheetByName(name);if(!sh){if(optional)return [];ritoDataError_('SOURCE_MISSING');}
  var nr=sh.getLastRow(),nc=sh.getLastColumn();if(nr>5001||nc>60)ritoDataError_('RANGE_TOO_LARGE');if(nr<1||nc<1)ritoDataError_('SCHEMA_INVALID');
  var headers=sh.getRange(1,1,1,nc).getValues()[0].map(String),seen=Object.create(null),paymentRaw=null;
  if(module==='ar'&&name==='Payments'){
    try{paymentRaw=paymentsValidateRaw_({sheet:sh,headers:headers,values:[headers].concat(nr>1?sh.getRange(2,1,nr-1,nc).getValues():[])});headers=paymentRaw.headers;}
    catch(paymentSchemaError){ritoDataError_('SCHEMA_INVALID');}
  }
  headers.forEach(function(h){if(h&&seen[h]&&!(h==='Payment_ID'&&paymentRaw&&paymentRaw.paymentIdMirrorColumns))ritoDataError_('SCHEMA_INVALID');if(h)seen[h]=true;});
  if(required.some(function(h){return headers.indexOf(h)<0;})||headers.some(function(h){return /^(?:currency|currency_code|عملة)$/i.test(h.trim());}))ritoDataError_('SCHEMA_INVALID');
  if(nr===1)return [];
  return (paymentRaw?paymentRaw.values.slice(1):sh.getRange(2,1,nr-1,nc).getValues()).filter(function(r){return r.some(function(v){return v!==''&&v!==null;});}).map(function(r){var o={};required.forEach(function(h){o[h]=r[headers.indexOf(h)];});return o;});
}
function ritoDataUnique_(rows,key){var seen=Object.create(null);rows.forEach(function(r){var id=ritoDataCellText_(r[key],100,true);if(seen[id])ritoDataError_('DATA_INVALID');seen[id]=true;});return rows;}
function ritoDataNorm_(v){return String(v||'').trim().toLowerCase().replace(/[\u064b-\u065f\u0670\u0640]/g,'').replace(/[أإآ]/g,'ا').replace(/ى/g,'ي').replace(/\s+/g,' ');}
function ritoDataCode_(v){var s=ritoDataNorm_(v);return /^\d+$/.test(s)?s.replace(/^0+(?=\d)/,''):s;}
function ritoDataCatalog_(){
  var aging=ritoDataUnique_(ritoDataTable_('ar','AR_Aging',['Customer_ID','Customer_Code','Customer_Name','Total_Balance','As_Of_Date']),'Customer_ID');
  var customers=ritoDataUnique_(ritoDataTable_('ar','Customers',['Customer_ID','Customer_Code','Customer_Name']),'Customer_ID'),entries=[];
  function add(r,isAging){
    var name=ritoDataCellText_(r.Customer_Name,160,true),code=ritoDataCode_(ritoDataCellText_(r.Customer_Code,100,false)),id=ritoDataCellText_(r.Customer_ID,100,true);
    var key=code+'|'+String(name).trim().toLowerCase().replace(/\s+/g,' '),c=entries.find(function(x){return x.key===key;});
    if(!c){c={key:key,id:id,name:name,code:code,ids:[],aging:null};entries.push(c);}if(c.ids.indexOf(id)<0)c.ids.push(id);
    if(isAging){if(c.aging)ritoDataError_('DATA_INVALID');c.aging={balance:ritoDataCents_(r.Total_Balance),asOf:ritoDataDate_(r.As_Of_Date,true)};}
  }
  aging.forEach(function(r){add(r,true);});customers.forEach(function(r){add(r,false);});
  // Static, user-approved permanent A/R codes are aliases, not an extra source of balances.
  if(typeof AR_CLIENT_CATALOG!=='undefined')AR_CLIENT_CATALOG.forEach(function(r){var key=ritoDataCode_(r.code)+'|'+String(r.name).trim().toLowerCase().replace(/\s+/g,' '),c=entries.find(function(x){return x.key===key;});if(c&&c.ids.indexOf(String(r.id))<0)c.ids.push(String(r.id));});
  var owners=Object.create(null);entries.forEach(function(c){c.ids.forEach(function(id){if(owners[id]&&owners[id]!==c.key)ritoDataError_('DATA_INVALID');owners[id]=c.key;});});
  return entries;
}
function ritoDataCandidate_(c){return {id:c.id,name:c.name,code:c.code};}
function ritoDataFind_(catalog,args){
  var matches=args.customerId?catalog.filter(function(c){return c.ids.indexOf(args.customerId)>=0;}):catalog.filter(function(c){var q=ritoDataNorm_(args.query);return ritoDataNorm_(c.name).indexOf(q)>=0||ritoDataNorm_(c.code)===ritoDataCode_(q)||c.ids.some(function(id){return ritoDataNorm_(id)===q;});});
  if(!matches.length)ritoDataError_('NOT_FOUND');if(matches.length!==1)ritoDataError_('AMBIGUOUS_CUSTOMER',{candidates:matches.slice(0,10).map(ritoDataCandidate_)});return matches[0];
}
function ritoDataMatch_(r,catalog){
  var id=String(r.Customer_ID||''),name=String(r.Customer_Name||'').trim().toLowerCase().replace(/\s+/g,' '),code=ritoDataCode_(r.Customer_Code||(/^\d+$/.test(id)?id:''));
  var exact=catalog.filter(function(c){return id&&c.ids.indexOf(id)>=0;}),names=catalog.filter(function(c){return name&&c.name.toLowerCase().replace(/\s+/g,' ')===name;}),codes=catalog.filter(function(c){return code&&c.code===code;});
  if(!exact.length&&!names.length&&!codes.length)return null;
  if(exact.length>1||names.length>1||codes.length>1)ritoDataError_('STATEMENT_REVIEW_REQUIRED');
  var c=exact[0]||codes[0]||names[0];
  if(exact.length&&exact[0]!==c||names.length&&names[0]!==c||codes.length&&codes[0]!==c)ritoDataError_('STATEMENT_REVIEW_REQUIRED');
  // A nonempty contradictory/unresolved identity is not silently replaced by a name.
  if(name&&(!names.length||names[0]!==c)||code&&(!codes.length||codes[0]!==c))ritoDataError_('STATEMENT_REVIEW_REQUIRED');
  if(id&&!exact.length&&!(names.length===1&&codes.length===1&&names[0]===codes[0]))ritoDataError_('STATEMENT_REVIEW_REQUIRED');
  if(!id&&!(names.length===1&&codes.length===1&&names[0]===codes[0]))ritoDataError_('STATEMENT_REVIEW_REQUIRED');
  return c;
}
function ritoDataSearch_(a){var catalog=ritoDataCatalog_(),q=ritoDataNorm_(a.query),matches=catalog.filter(function(c){return ritoDataNorm_(c.name).indexOf(q)>=0||ritoDataNorm_(c.code).indexOf(ritoDataCode_(q))>=0||c.ids.some(function(id){return ritoDataNorm_(id)===q;});});return {customers:matches.slice(0,a.limit).map(ritoDataCandidate_),matched:matches.length,sheets:['Customers','AR_Aging']};}
function ritoDataDebt_(a){var c=ritoDataFind_(ritoDataCatalog_(),a);if(!c.aging)ritoDataError_('NOT_FOUND');return {customer:ritoDataCandidate_(c),balance:c.aging.balance/100,asOf:c.aging.asOf,sheets:['AR_Aging']};}
function ritoDataTop_(a){var catalog=ritoDataCatalog_(),snapshots={};catalog.forEach(function(c){if(c.aging)snapshots[c.aging.asOf]=true;});if(Object.keys(snapshots).length>1)ritoDataError_('DATA_INVALID');var rows=catalog.filter(function(c){return c.aging&&c.aging.balance>0;}).sort(function(x,y){return y.aging.balance-x.aging.balance;});return {customers:rows.slice(0,a.limit).map(function(c){return {id:c.id,name:c.name,code:c.code,balance:c.aging.balance/100,asOf:c.aging.asOf};}),matched:rows.length,sheets:['AR_Aging']};}
function ritoDataRawPayments_(){return ritoDataUnique_(ritoDataTable_('ar','Payments',['Payment_ID','Customer_ID','Customer_Name','Amount','Allocation_Status','Paid_Amount','Deposit_Amount','Payment_Date','Payment_Type']),'Payment_ID');}
function ritoDataPayment_(r,catalog){
  var amount=ritoDataCents_(r.Amount),status=String(r.Allocation_Status).trim().toLowerCase(),paid=null;
  if(amount<0)ritoDataError_('DATA_INVALID');
  if(['paid','deposit','split'].indexOf(status)>=0){paid=ritoDataCents_(r.Paid_Amount);var deposit=ritoDataCents_(r.Deposit_Amount);if(paid<0||deposit<0||ritoDataAdd_(paid,deposit)!==amount||status==='paid'&&(paid!==amount||deposit!==0)||status==='split'&&(paid===0||deposit===0))ritoDataError_('DATA_INVALID');}
  var c=catalog?ritoDataMatch_(r,catalog):null;
  return {id:String(r.Payment_ID),key:c?c.key:null,name:'',date:ritoDataDate_(r.Payment_Date,true),amount:amount,paid:paid,status:status,reference:'',description:''};
}
function ritoDataPayments_(a){
  var count=0,total=0,paid=0,deposit=0,unallocated=0;
  ritoDataRawPayments_().forEach(function(r){var day=ritoDataDate_(r.Payment_Date,true);if(day<a.from||day>a.to)return;
    // Blank/unknown classification is not assumed to be a customer collection.
    var type=String(r.Payment_Type||'');if(!type)ritoDataError_('DATA_INVALID');if(type!=='Customer Collection')return;
    var p=ritoDataPayment_(r,null);count++;total=ritoDataAdd_(total,p.amount);if(p.paid===null)unallocated++;else{paid=ritoDataAdd_(paid,p.paid);deposit=ritoDataAdd_(deposit,p.amount-p.paid);}});
  return {from:a.from,to:a.to,count:count,total:total/100,paid:paid/100,deposit:deposit/100,unallocated:unallocated,sheets:['Payments']};
}
function ritoDataRecords_(){
  return ritoDataUnique_(ritoDataTable_('ar','Collection_Workflow',['Record_ID','Version','JSON','Updated_At','Updated_By'],true),'Record_ID').map(function(row){
    if(typeof row.JSON!=='string'||row.JSON.length>50000)ritoDataError_('DATA_INVALID');var r;try{r=JSON.parse(row.JSON);}catch(ignore){ritoDataError_('DATA_INVALID');}
    if(!r||typeof r!=='object'||Array.isArray(r)||String(r.id)!==String(row.Record_ID)||typeof r.customer!=='string'||typeof r.type!=='string'||typeof r.status!=='string')ritoDataError_('DATA_INVALID');
    if(typeof r.amount!=='number'||!Number.isSafeInteger(r.amount)||Math.abs(r.amount)>1e14)ritoDataError_('DATA_INVALID');
    if(r.type==='deduction'&&r.amount<=0)ritoDataError_('DATA_INVALID');
    return {id:String(r.id),customer:r.customer,type:r.type,status:r.status,date:ritoDataDate_(r.date,true),amount:r.amount,postCredit:r.postCredit===true,reference:'',notes:''};
  });
}
function ritoDataStatement_(a){
  var catalog=ritoDataCatalog_(),c=ritoDataFind_(catalog,a),records=ritoDataRecords_().filter(function(r){return r.customer===c.key;}),pending={kind:'statement',customerId:c.id,from:a.from,to:a.to};
  var openings=records.filter(function(r){return r.type==='opening'&&r.status==='Confirmed'&&r.date<=a.from;}).sort(function(x,y){return y.date.localeCompare(x.date);});
  if(!openings.length)ritoDataError_('OPENING_REQUIRED',{pending:pending});
  if(openings.length>1&&openings[0].date===openings[1].date)ritoDataError_('DATA_INVALID');
  pending.openingSourceDate=openings[0].date;
  if(a.coverageConfirmed!==true||a.expectedOpeningDate!==openings[0].date)ritoDataError_('NEED_COVERAGE',{pending:pending});
  var invoices=ritoDataUnique_(ritoDataTable_('ar','Invoices',['Invoice_ID','Customer_ID','Customer_Name','Invoice_Number','Invoice_Date','Amount']),'Invoice_ID').filter(function(r){var match=ritoDataMatch_(r,catalog);return match&&match.key===c.key;});
  invoices.forEach(function(r){r.Invoice_Date=ritoDataDate_(r.Invoice_Date,true);var cents=ritoDataCents_(r.Amount);if(cents<=0)ritoDataError_('DATA_INVALID');r.Amount=cents/100;r.Invoice_Number='';});
  var payments=ritoDataRawPayments_().filter(function(r){var match=ritoDataMatch_(r,catalog);return match&&match.key===c.key;}).map(function(r){if(String(r.Payment_Type)!=='Customer Collection')ritoDataError_('STATEMENT_REVIEW_REQUIRED');return ritoDataPayment_(r,catalog);});
  if(payments.some(function(p){return p.paid===null;}))ritoDataError_('STATEMENT_REVIEW_REQUIRED');
  var changes=[],byPayment=Object.create(null);
  ritoDataUnique_(ritoDataTable_('ar','Period_Deposit_Ledger_ar',['ID','Date','Deposit_ID','Kind','Delta','JSON'],true),'ID').forEach(function(r){
    if(r.Kind!=='Change')return;var state;if(typeof r.JSON!=='string'||r.JSON.length>50000)ritoDataError_('DATA_INVALID');try{state=JSON.parse(r.JSON);}catch(ignore){ritoDataError_('DATA_INVALID');}if(!state||typeof state!=='object')ritoDataError_('DATA_INVALID');
    if(!state.payment||!payments.some(function(p){return p.id===String(state.payment);}))return;
    var delta=ritoDataNumber_(r.Delta);if(!Number.isSafeInteger(delta))ritoDataError_('DATA_INVALID');var credit=-delta;
    byPayment[state.payment]=ritoDataAdd_(byPayment[state.payment]||0,credit);changes.push({id:String(r.ID),payment:String(state.payment),date:ritoDataDate_(r.Date,true),credit:credit});
  });
  payments.forEach(function(p){p.paid=ritoDataAdd_(p.paid,-(byPayment[p.id]||0));if(p.paid<0||p.paid>p.amount)ritoDataError_('STATEMENT_REVIEW_REQUIRED');});
  // Bound intermediate arithmetic before invoking the native pure statement builder.
  var magnitude=Math.abs(openings[0].amount);invoices.forEach(function(r){magnitude=ritoDataAdd_(magnitude,Math.abs(ritoDataCents_(r.Amount)));});payments.forEach(function(p){magnitude=ritoDataAdd_(magnitude,Math.abs(p.amount));});records.forEach(function(r){magnitude=ritoDataAdd_(magnitude,Math.abs(r.amount));});changes.forEach(function(r){magnitude=ritoDataAdd_(magnitude,Math.abs(r.credit));});
  if(typeof finStatementBuild_!=='function')ritoDataError_('UNAVAILABLE');
  var built;try{built=finStatementBuild_({name:c.name,aging:null},openings[0],a.from,a.to,invoices,payments,records,changes);}catch(ignore){ritoDataError_('STATEMENT_REVIEW_REQUIRED');}
  ['opening','closing','collected','paid','deposit'].forEach(function(k){if(!Number.isSafeInteger(built[k]))ritoDataError_('DATA_INVALID');});
  var rows=built.rows.map(function(r){if(!Number.isSafeInteger(r.debit)||!Number.isSafeInteger(r.credit)||!Number.isSafeInteger(r.balance))ritoDataError_('DATA_INVALID');return {date:r.date,type:r.type,debit:r.debit/100,credit:r.credit/100,balance:r.balance/100};});
  return {customer:ritoDataCandidate_(c),from:a.from,to:a.to,opening:built.opening/100,closing:built.closing/100,collected:built.collected/100,paid:built.paid/100,deposit:built.deposit/100,movements:rows.slice(0,10),movementCount:rows.length,openingSourceDate:openings[0].date,coverage:'user-confirmed',sheets:['Collection_Workflow','Invoices','Payments','Period_Deposit_Ledger_ar']};
}
function ritoDataContracts_(a){
  var today=Utilities.formatDate(new Date(),'Africa/Cairo','yyyy-MM-dd'),counts={total:0,active:0,upcoming:0,expired:0},matches=[];
  ritoDataUnique_(ritoDataTable_('contracts','Contracts',['ID','CompanyName','ContractNo','StartDate','EndDate']),'ID').forEach(function(r){var start=ritoDataDate_(r.StartDate,true),end=ritoDataDate_(r.EndDate,true);if(start>end)ritoDataError_('DATA_INVALID');var status=today<start?'upcoming':today>end?'expired':'active';counts.total++;counts[status]++;if(a.status==='any'||status===a.status)matches.push({id:ritoDataCellText_(r.ID,100,true),company:ritoDataCellText_(r.CompanyName,160,true),number:ritoDataCellText_(r.ContractNo,100,false),from:start,to:end,status:status});});
  return {today:today,counts:counts,contracts:matches.slice(0,a.limit),matched:matches.length,sheets:['Contracts']};
}
function ritoDataStock_(a){
  var today=Utilities.formatDate(new Date(),'Africa/Cairo','yyyy-MM-dd'),base=new Date(today+'T12:00:00Z').getTime(),matches=[],counts={active:0,expired:0,today:0,soon:0,missing:0};
  ritoDataUnique_(ritoDataTable_('stock','StockBatches',['ID','Code','Item','Quantity','Expiry','Store','Unit','Archived']),'ID').forEach(function(r){
    var archived=r.Archived;if([true,false,'true','false',''].indexOf(archived)<0)ritoDataError_('DATA_INVALID');if(archived===true||archived==='true')return;
    var quantity=ritoDataNumber_(r.Quantity);if(quantity<0)ritoDataError_('DATA_INVALID');var expiry=ritoDataDate_(r.Expiry,false),days=expiry?Math.round((new Date(expiry+'T12:00:00Z').getTime()-base)/86400000):null;counts.active++;
    if(days===null){counts.missing++;return;}var status=days<0?'expired':days===0?'today':'soon';if(days<0)counts.expired++;else if(days===0)counts.today++;else if(days<=a.withinDays)counts.soon++;
    if(days<=a.withinDays)matches.push({id:ritoDataCellText_(r.ID,100,true),code:ritoDataCellText_(r.Code,100,false),item:ritoDataCellText_(r.Item,160,true),quantity:quantity,unit:ritoDataCellText_(r.Unit,80,false),store:ritoDataCellText_(r.Store,100,false),expiry:expiry,days:days,status:status});
  });matches.sort(function(x,y){return x.days-y.days;});return {today:today,withinDays:a.withinDays,counts:counts,batches:matches.slice(0,a.limit),matched:matches.length,sheets:['StockBatches']};
}
