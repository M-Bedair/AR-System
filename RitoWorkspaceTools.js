/** Rito's additional read tools. No endpoint bootstrap, writes, external requests or inferred balances. */
function ritoSmartHandles_(tool){return ['customer_overview','customer_payments','customer_followups','customer_aging','aging_summary','custody_summary','contracts_search','stock_search','my_permissions'].indexOf(tool)>=0;}
function ritoSmartArgs_(tool,a){
  var out={},customer=['customer_overview','customer_payments','customer_followups','customer_aging'].indexOf(tool)>=0;
  var optional=customer?['query','customerId','limit']:tool==='aging_summary'?['limit']:tool==='my_permissions'?[]:['query','limit'];
  if(tool==='customer_payments')optional=optional.concat(['from','to']);if(tool==='contracts_search')optional.push('status');
  if(!ritoDataObject_(a,[],optional))ritoDataError_('INVALID_REQUEST');
  if(customer&&Object.prototype.hasOwnProperty.call(a,'query')===Object.prototype.hasOwnProperty.call(a,'customerId'))ritoDataError_('INVALID_REQUEST');
  if(a.query!==undefined)out.query=ritoDataText_(a.query,80);if(a.customerId!==undefined)out.customerId=ritoDataText_(a.customerId,100);
  if(tool!=='my_permissions')out.limit=ritoDataLimit_(a.limit,5,10);
  if(tool==='customer_payments'&&(a.from!==undefined||a.to!==undefined))ritoDataRange_(a,out);
  if(tool==='contracts_search'){out.status=a.status===undefined?'any':a.status;if(['any','active','upcoming','expired'].indexOf(out.status)<0)ritoDataError_('INVALID_REQUEST');}
  return out;
}
function ritoSmartRead_(tool,a,actor){
  if(tool==='my_permissions')return ritoSmartPermissions_(actor);
  if(tool==='custody_summary')return ritoSmartCustody_(a);
  if(tool==='contracts_search')return ritoSmartContracts_(a);
  if(tool==='stock_search')return ritoSmartStock_(a);
  if(tool==='aging_summary')return ritoSmartAgingSummary_(a);
  var catalog=ritoSmartCatalog_(),c=ritoSmartFind_(catalog,a),data;
  if(tool==='customer_overview'){
    var debt=ritoSmartSection_(function(){return ritoSmartDebt_(c);}),payments=ritoSmartSection_(function(){return ritoSmartPayments_(a,c,catalog);}),followups=ritoSmartSection_(function(){return ritoSmartFollowups_(a,c,catalog);}),aging=ritoSmartSection_(function(){return ritoSmartAging_(c);});
    var profileSafe=!!(c.agingId&&debt.available&&aging.available&&payments.available&&payments.profileSafe&&followups.available);
    return {customer:ritoDataCandidate_(c),profileSafe:profileSafe,profileAliases:profileSafe?c.ids.slice():[],sections:{debt:debt,payments:payments,followups:followups,aging:aging},sheets:['Customers','AR_Aging','Payments','FollowUps']};
  }
  if(tool==='customer_payments')data=ritoSmartPayments_(a,c,catalog);
  else if(tool==='customer_followups')data=ritoSmartFollowups_(a,c,catalog);
  else data=ritoSmartAging_(c);
  data.customer=ritoDataCandidate_(c);return data;
}
function ritoSmartSection_(read){try{var result=read();result.available=true;return result;}catch(e){return {available:false,code:['SOURCE_MISSING','SCHEMA_INVALID','DATA_INVALID','RANGE_TOO_LARGE','NOT_FOUND','STATEMENT_REVIEW_REQUIRED'].indexOf(e&&e.ritoCode)>=0?e.ritoCode:'UNAVAILABLE'};}}
function ritoSmartName_(v){return String(v||'').trim().toLowerCase().replace(/\s+/g,' ');}
function ritoSmartCatalog_(){
  var entries=[],sources=0;
  function read(name){try{var rows=ritoDataUnique_(ritoDataTable_('ar',name,['Customer_ID','Customer_Code','Customer_Name']),'Customer_ID');sources++;return rows;}catch(e){if(e.ritoCode==='SOURCE_MISSING')return [];throw e;}}
  var aging=read('AR_Aging'),customers=read('Customers');if(!sources)ritoDataError_('SOURCE_MISSING');
  function add(r,isAging){var id=ritoDataCellText_(r.Customer_ID,100,true),name=ritoDataCellText_(r.Customer_Name,160,true),code=ritoDataCode_(ritoDataCellText_(r.Customer_Code,100,false)),key=code+'|'+ritoSmartName_(name),c=entries.find(function(x){return x.key===key;});
    if(!c){c={id:id,name:name,code:code,key:key,ids:[],agingId:null};entries.push(c);}if(c.ids.indexOf(id)<0)c.ids.push(id);if(isAging){if(c.agingId)ritoDataError_('DATA_INVALID');c.agingId=id;c.id=id;}}
  aging.forEach(function(r){add(r,true);});customers.forEach(function(r){add(r,false);});
  function alias(id,code,name){var key=ritoDataCode_(code)+'|'+ritoSmartName_(name),c=entries.find(function(x){return x.key===key;});if(c&&c.ids.indexOf(String(id))<0)c.ids.push(String(id));}
  if(typeof AR_CLIENT_CATALOG!=='undefined')AR_CLIENT_CATALOG.forEach(function(r){alias(r.id,r.code,r.name);});
  if(typeof RETAC_MASTER_CUSTOMERS_V44!=='undefined')RETAC_MASTER_CUSTOMERS_V44.forEach(function(r){alias(r[0],r[0],r[1]);});
  var owners=Object.create(null);entries.forEach(function(c){c.ids.forEach(function(id){if(owners[id]&&owners[id]!==c.key)ritoDataError_('DATA_INVALID');owners[id]=c.key;});});return entries;
}
function ritoSmartFind_(catalog,a){
  var matches,q=ritoDataNorm_(a.query);
  if(a.customerId)matches=catalog.filter(function(c){return c.ids.indexOf(a.customerId)>=0;});
  else{matches=catalog.filter(function(c){return ritoDataNorm_(c.name)===q||c.ids.some(function(id){return ritoDataNorm_(id)===q;});});if(!matches.length)matches=catalog.filter(function(c){return ritoDataNorm_(c.name).indexOf(q)>=0||c.code===ritoDataCode_(q);});}
  if(!matches.length)ritoDataError_('NOT_FOUND');if(matches.length!==1)ritoDataError_('AMBIGUOUS_CUSTOMER',{candidates:matches.slice(0,10).map(ritoDataCandidate_)});return matches[0];
}
/** Exact permanent bank ID wins before normalized codes (0002 and 00002 are distinct masters). */
function ritoSmartPaymentMatch_(r,catalog){
  var id=ritoDataCellText_(r.Customer_ID,100,false),name=ritoDataCellText_(r.Customer_Name,160,false),exact=catalog.filter(function(c){return id&&c.ids.indexOf(id)>=0;}),names=catalog.filter(function(c){return name&&ritoSmartName_(c.name)===ritoSmartName_(name);});
  if(exact.length>1||names.length>1)ritoDataError_('STATEMENT_REVIEW_REQUIRED');
  if(exact.length){if(name&&(!names.length||names[0]!==exact[0]))ritoDataError_('STATEMENT_REVIEW_REQUIRED');return exact[0];}
  if(!id&&!name)return null;
  var codes=catalog.filter(function(c){return id&&/^\d+$/.test(id)&&c.code===ritoDataCode_(id);});
  if(codes.length!==1||names.length!==1||codes[0]!==names[0])ritoDataError_('STATEMENT_REVIEW_REQUIRED');return codes[0];
}
function ritoSmartPayments_(a,c,catalog){
  var rows=[],total=0,paid=0,deposit=0,unallocated=0,profileSafe=catalog.filter(function(x){return ritoSmartName_(x.name)===ritoSmartName_(c.name);}).length===1;
  ritoDataRawPayments_().forEach(function(r){
    // Same explicit Customer Collection classification as the native customer profile.
    if(!String(r.Payment_Type).trim())ritoDataError_('DATA_INVALID');if(String(r.Payment_Type).trim()!=='Customer Collection')return;
    var match=ritoSmartPaymentMatch_(r,catalog),nativeName=String(r.Customer_Name||'').trim().toLowerCase()===String(c.name).trim().toLowerCase();
    if(nativeName!==(!!match&&match.key===c.key))profileSafe=false;
    if(!match||match.key!==c.key)return;var p=ritoDataPayment_(r,null);if(a.from&&(p.date<a.from||p.date>a.to))return;
    total=ritoDataAdd_(total,p.amount);if(p.paid===null)unallocated++;else{paid=ritoDataAdd_(paid,p.paid);deposit=ritoDataAdd_(deposit,p.amount-p.paid);}
    rows.push({id:p.id,date:p.date,amount:p.amount/100,paid:p.paid===null?null:p.paid/100,deposit:p.paid===null?null:(p.amount-p.paid)/100,status:p.status});
  });rows.sort(function(x,y){return y.date.localeCompare(x.date)||x.id.localeCompare(y.id);});
  return {count:rows.length,total:total/100,paid:paid/100,deposit:deposit/100,unallocated:unallocated,rows:rows.slice(0,a.limit),profileSafe:profileSafe,from:a.from||null,to:a.to||null,sheets:['Payments']};
}
function ritoSmartFollowupMatch_(r,catalog){
  var original=ritoDataCellText_(r.Customer_ID,100,true),verified=typeof VERIFIED_FOLLOWUP_IDENTITIES!=='undefined'&&VERIFIED_FOLLOWUP_IDENTITIES[original],matches;
  if(verified)matches=catalog.filter(function(c){return c.code===ritoDataCode_(verified.Customer_Code)&&ritoSmartName_(c.name)===ritoSmartName_(verified.Customer_Name);});
  else{matches=catalog.filter(function(c){return c.ids.indexOf(original)>=0;});if(!matches.length&&/^\d+$/.test(original))matches=catalog.filter(function(c){return c.code===ritoDataCode_(original);});}
  if(matches.length!==1)ritoDataError_('STATEMENT_REVIEW_REQUIRED');return matches[0];
}
function ritoSmartFollowups_(a,c,catalog){
  var rows=ritoDataUnique_(ritoDataTable_('ar','FollowUps',['FollowUp_ID','Customer_ID','FollowUp_Date','Contact_Method','Customer_Response','Notes','Expected_Payment','Next_Action','Next_FollowUp_Date','AR_Status','Entry_Source']),'FollowUp_ID').filter(function(r){return String(r.Entry_Source).trim()==='WebApp';}).filter(function(r){return ritoSmartFollowupMatch_(r,catalog).key===c.key;}).map(function(r){
    var amount=r.Expected_Payment===''?null:ritoDataCents_(r.Expected_Payment);if(amount!==null&&amount<0)ritoDataError_('DATA_INVALID');
    return {id:ritoDataCellText_(r.FollowUp_ID,100,true),date:ritoDataDate_(r.FollowUp_Date,true),method:ritoDataCellText_(r.Contact_Method,80,false),response:ritoSmartDisplayText_(r.Customer_Response||r.Notes,600),nextAction:ritoSmartDisplayText_(r.Next_Action,300),nextDate:ritoDataDate_(r.Next_FollowUp_Date,false),expectedPayment:amount===null?null:amount/100,status:ritoDataCellText_(r.AR_Status,80,false)};
  });rows.sort(function(x,y){return y.date.localeCompare(x.date)||x.id.localeCompare(y.id);});return {count:rows.length,rows:rows.slice(0,a.limit),sheets:['FollowUps']};
}
function ritoSmartDisplayText_(v,max){if(typeof v!=='string'&&typeof v!=='number')ritoDataError_('DATA_INVALID');var s=String(v).trim();if(s.length>5000||/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f]/.test(s))ritoDataError_('DATA_INVALID');return s.length>max?s.slice(0,max-1)+'…':s;}
function ritoSmartDebt_(c){
  if(!c.agingId)ritoDataError_('NOT_FOUND');var rows=ritoDataUnique_(ritoDataTable_('ar','AR_Aging',['Customer_ID','Total_Balance','As_Of_Date']),'Customer_ID'),r=rows.find(function(x){return String(x.Customer_ID)===c.agingId;});if(!r)ritoDataError_('NOT_FOUND');return {balance:ritoDataCents_(r.Total_Balance)/100,asOf:ritoDataDate_(r.As_Of_Date,true),sheets:['AR_Aging']};
}
function ritoSmartAgingRows_(){
  var names={onHold:'On_Hold_Balance',month1:'Month_1',month2:'Month_2',month3:'Month_3',month4:'Month_4',month5Plus:'Month_5_Plus'};
  return ritoDataUnique_(ritoDataTable_('ar','AR_Aging',['Customer_ID','Customer_Code','Customer_Name','Total_Balance','As_Of_Date','Status'].concat(Object.keys(names).map(function(k){return names[k];}))),'Customer_ID').map(function(r){var buckets={};Object.keys(names).forEach(function(k){buckets[k]=ritoDataCents_(r[names[k]])/100;});return {id:ritoDataCellText_(r.Customer_ID,100,true),code:ritoDataCellText_(r.Customer_Code,100,false),name:ritoDataCellText_(r.Customer_Name,160,true),balance:ritoDataCents_(r.Total_Balance)/100,asOf:ritoDataDate_(r.As_Of_Date,true),status:ritoDataCellText_(r.Status,80,false),buckets:buckets};});
}
function ritoSmartAging_(c){var r=ritoSmartAgingRows_().find(function(x){return x.id===c.agingId;});if(!r)ritoDataError_('NOT_FOUND');return {balance:r.balance,asOf:r.asOf,status:r.status,buckets:r.buckets,sheets:['AR_Aging']};}
function ritoSmartAgingSummary_(a){
  var rows=ritoSmartAgingRows_(),total=0,buckets={onHold:0,month1:0,month2:0,month3:0,month4:0,month5Plus:0},dates={};rows.forEach(function(r){dates[r.asOf]=true;total=ritoDataAdd_(total,ritoDataCents_(r.balance));Object.keys(buckets).forEach(function(k){buckets[k]=ritoDataAdd_(buckets[k],ritoDataCents_(r.buckets[k]));});});if(Object.keys(dates).length>1)ritoDataError_('DATA_INVALID');Object.keys(buckets).forEach(function(k){buckets[k]/=100;});rows.sort(function(x,y){return y.balance-x.balance;});return {asOf:Object.keys(dates)[0]||null,count:rows.length,total:total/100,buckets:buckets,customers:rows.slice(0,a.limit),sheets:['AR_Aging']};
}
function ritoSmartContracts_(a){
  var today=Utilities.formatDate(new Date(),'Africa/Cairo','yyyy-MM-dd'),counts={total:0,active:0,upcoming:0,expired:0},matches=[],q=ritoDataNorm_(a.query);
  ritoDataUnique_(ritoDataTable_('contracts','Contracts',['ID','CompanyName','ContractNo','StartDate','EndDate']),'ID').forEach(function(r){var company=ritoDataCellText_(r.CompanyName,160,true),number=ritoDataCellText_(r.ContractNo,100,false);if(q&&ritoDataNorm_(company+' '+number).indexOf(q)<0)return;var from=ritoDataDate_(r.StartDate,true),to=ritoDataDate_(r.EndDate,true);if(from>to)ritoDataError_('DATA_INVALID');var status=today<from?'upcoming':today>to?'expired':'active';counts.total++;counts[status]++;if(a.status==='any'||a.status===status)matches.push({id:ritoDataCellText_(r.ID,100,true),company:company,number:number,from:from,to:to,status:status});});return {today:today,counts:counts,contracts:matches.slice(0,a.limit),matched:matches.length,sheets:['Contracts']};
}
function ritoSmartStock_(a){
  var today=Utilities.formatDate(new Date(),'Africa/Cairo','yyyy-MM-dd'),base=new Date(today+'T12:00:00Z').getTime(),q=ritoDataNorm_(a.query),matches=[];
  ritoDataUnique_(ritoDataTable_('stock','StockBatches',['ID','Code','Item','Quantity','Expiry','Store','Unit','Archived']),'ID').forEach(function(r){if([true,false,'true','false',''].indexOf(r.Archived)<0)ritoDataError_('DATA_INVALID');if(r.Archived===true||r.Archived==='true')return;var item=ritoDataCellText_(r.Item,160,true),code=ritoDataCellText_(r.Code,100,false),store=ritoDataCellText_(r.Store,100,false);if(q&&ritoDataNorm_(item+' '+code+' '+store).indexOf(q)<0)return;var quantity=ritoDataNumber_(r.Quantity);if(quantity<0)ritoDataError_('DATA_INVALID');var expiry=ritoDataDate_(r.Expiry,false),days=expiry?Math.round((new Date(expiry+'T12:00:00Z').getTime()-base)/86400000):null;matches.push({id:ritoDataCellText_(r.ID,100,true),code:code,item:item,quantity:quantity,unit:ritoDataCellText_(r.Unit,80,false),store:store,expiry:expiry,days:days,status:days===null?'missing':days<0?'expired':days===0?'today':days<=3?'urgent':days<=10?'soon':'safe'});});matches.sort(function(x,y){return (x.days===null?Infinity:x.days)-(y.days===null?Infinity:y.days)||x.item.localeCompare(y.item);});return {today:today,batches:matches.slice(0,a.limit),matched:matches.length,sheets:['StockBatches']};
}
function ritoSmartCustody_(a){
  var q=ritoDataNorm_(a.query),today=Utilities.formatDate(new Date(),'Africa/Cairo','yyyy-MM-dd'),total=0,statuses=Object.create(null);
  var loans=ritoDataTable_('custody','السلف',['كود المقترض','اسم المقترض','المبلغ','تاريخ ابتداء السلفة','تاريخ الانتهاء','حالة السداد']).filter(function(r){return !q||ritoDataNorm_(String(r['كود المقترض'])+' '+String(r['اسم المقترض'])).indexOf(q)>=0;}).map(function(r){var amount=ritoDataCents_(r['المبلغ']);if(amount<0)ritoDataError_('DATA_INVALID');var start=ritoDataDate_(r['تاريخ ابتداء السلفة'],true),end=ritoDataDate_(r['تاريخ الانتهاء'],true);if(start>end)ritoDataError_('DATA_INVALID');var status=ritoDataCellText_(r['حالة السداد'],80,true);if(status==='سارية'&&end<today)status='متأخرة';total=ritoDataAdd_(total,amount);if(!statuses[status])statuses[status]={status:status,count:0,total:0};statuses[status].count++;statuses[status].total=ritoDataAdd_(statuses[status].total,amount);return {code:ritoDataCellText_(r['كود المقترض'],100,true),name:ritoDataCellText_(r['اسم المقترض'],160,true),amount:amount/100,startDate:start,endDate:end,status:status};});
  var custody=ritoDataTable_('custody','العدة',['الكود','اسم الموظف','اسم العدة','تاريخ الاستلام','تاريخ التسليم','الحالة']).filter(function(r){return !q||ritoDataNorm_(String(r['الكود'])+' '+String(r['اسم الموظف'])+' '+String(r['اسم العدة'])).indexOf(q)>=0;}).map(function(r){return {code:ritoDataCellText_(r['الكود'],100,true),name:ritoDataCellText_(r['اسم الموظف'],160,true),item:ritoDataCellText_(r['اسم العدة'],160,true),receivedDate:ritoDataDate_(r['تاريخ الاستلام'],true),deliveredDate:ritoDataDate_(r['تاريخ التسليم'],false),status:ritoDataCellText_(r['الحالة'],80,true)};});
  return {loans:{count:loans.length,total:total/100,byStatus:Object.keys(statuses).map(function(k){var s=statuses[k];s.total/=100;return s;}),rows:loans.slice(0,a.limit)},custody:{count:custody.length,rows:custody.slice(0,a.limit)},amountBasis:'active-sheet-records-not-outstanding',sheets:['السلف','العدة']};
}
function ritoSmartPermissions_(actor){
  var known=['ar','custody','contracts','stock'],modules=known.filter(function(m){return actor.admin||Array.isArray(actor.modules)&&actor.modules.indexOf(m)>=0;}),permissions={};
  if(typeof SUITE_PERMISSION_SCHEMA==='undefined'||typeof suiteCan_!=='function')ritoDataError_('UNAVAILABLE');modules.forEach(function(m){permissions[m]={};Object.keys(SUITE_PERMISSION_SCHEMA[m]).forEach(function(section){permissions[m][section]=SUITE_PERMISSION_SCHEMA[m][section].filter(function(action){return suiteCan_(actor,m,section,action);});});});return {admin:actor.admin===true,modules:modules,permissions:permissions};
}
