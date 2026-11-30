// Optional explicit source. Contracts/stock IDs must agree with saved IDs.
// Durable IDs belong in Script Properties:
// SUITE_SOURCE_AR_ID / SUITE_SOURCE_CUSTODY_ID / SUITE_SOURCE_CONTRACTS_ID / SUITE_SOURCE_STOCK_ID.
// Reads never initialise sheets or persist a guessed source. Stock also honours its existing saved ID.
var SUITE_SOURCES = {ar:'',custody:'',contracts:'',stock:''};
function suiteSpreadsheet_(module){
 if(!Object.prototype.hasOwnProperty.call(SUITE_SOURCES,module))throw new Error('Unknown module');
 var property='SUITE_SOURCE_'+module.toUpperCase()+'_ID',props=PropertiesService.getScriptProperties();
 var configured=String(SUITE_SOURCES[module]||'').trim(),saved=String(props.getProperty(property)||'').trim();
 var legacy=module==='stock'?String(props.getProperty('SUITE_STOCK_SPREADSHEET_ID')||'').trim():'';
 if(module==='stock'&&((configured&&saved&&configured!==saved)||(configured&&legacy&&configured!==legacy)||(saved&&legacy&&saved!==legacy)))
  throw new Error('مصادر المخزون متعارضة؛ راجع '+property+' وSUITE_STOCK_SPREADSHEET_ID وSuite.gs. لم يتم تغيير البيانات. / Conflicting stock spreadsheet sources.');
 if(module==='contracts'&&configured&&saved&&configured!==saved)
  throw new Error('مصادر العقود متعارضة؛ راجع '+property+' وSuite.gs. لم يتم تغيير البيانات. / Conflicting contract spreadsheet sources.');
 var id=configured||saved||legacy,ss;
 try{ss=id?SpreadsheetApp.openById(id):SpreadsheetApp.getActiveSpreadsheet();}
 catch(sourceError){throw new Error('تعذر فتح مصدر '+module+'؛ راجع '+property+' وصلاحية الوصول. لم يتم تغيير البيانات. / Spreadsheet source unavailable.');}
 if(!ss)throw new Error('مصدر '+module+' غير محدد؛ اضبط '+property+' أو استخدم المشروع المرتبط بالجدول الأصلي. لم يتم تغيير البيانات. / Spreadsheet source missing.');
 return ss;
}
function suiteContractsReadSource_(){
 var ss=suiteSpreadsheet_('contracts');
 var required={Contracts:['ID','CompanyName','StartDate','EndDate'],History:['ID','ContractID','Type','Timestamp']};
 Object.keys(required).forEach(function(name){
  var sheet=ss.getSheetByName(name);
  if(!sheet||sheet.getLastRow()<1)throw new Error('مصدر العقود غير مكتمل: '+name+'؛ راجع SUITE_SOURCE_CONTRACTS_ID. لم يتم إنشاء أو تغيير أي جدول. / Contract source sheet missing.');
  var headers=sheet.getRange(1,1,1,Math.max(sheet.getLastColumn(),1)).getValues()[0];
  if(required[name].some(function(header){return headers.indexOf(header)<0;}))throw new Error('أعمدة مصدر العقود غير مطابقة: '+name+'؛ راجع SUITE_SOURCE_CONTRACTS_ID. لم يتم تغيير البيانات. / Contract source headers do not match.');
 });
}
function suiteNoopLock_(){return {waitLock:function(){},releaseLock:function(){}};}
function setupSuite(){
 suiteOwner_();
 // AR setup is append-only; never call clear() on existing data.
 var lock=suiteWriteLock_();lock.waitLock(30000);
 try{
  var ss=suiteSpreadsheet_('ar');
  Object.keys(DB_SCHEMA).forEach(function(name){
   if(name===APP_CONFIG.SHEETS.PAYMENTS){paymentsEnsureHeaders_(DB_SCHEMA[name]);return;}
   var sh=ss.getSheetByName(name);if(!sh)sh=ss.insertSheet(name);
   var existing=sh.getLastRow()?sh.getRange(1,1,1,Math.max(sh.getLastColumn(),1)).getValues()[0].map(String):[];
   var missing=DB_SCHEMA[name].filter(function(h){return existing.indexOf(h)<0;});
   if(missing.length){var start=existing.length?existing.length+1:1;if(sh.getMaxColumns()<start+missing.length-1)sh.insertColumnsAfter(sh.getMaxColumns(),start+missing.length-1-sh.getMaxColumns());sh.getRange(1,start,1,missing.length).setValues([missing]).setBackground('#0B1730').setFontColor('#D8B45A').setFontWeight('bold');}
   sh.setFrozenRows(1);
  });
  SUITE_CUSTODY.setup();SUITE_CONTRACTS.setup();
 }finally{lock.releaseLock();}
 SUITE_STOCK.setup();
 return 'تم تجهيز الأنظمة الأربعة بدون مسح البيانات. افتح التطبيق لاختبار الوحدات.';
}
function suiteGetModuleHtml(module,token){
 var viewer=suiteRequire_(token,module);
 var files={custody:'CustodyIndex',contracts:'ContractsIndex',stock:'StockIndex'};
 if(!Object.prototype.hasOwnProperty.call(files,module))throw new Error('Unknown module');
 // Bind the authenticated viewer while evaluating the template, not by replacing a
 // JavaScript comment in HTML already processed by HtmlService.
 var template=HtmlService.createTemplateFromFile(files[module]);
 template.suiteViewerJson=JSON.stringify(suitePublicUser_(viewer)).replace(/</g,'\\u003c').replace(/\u2028/g,'\\u2028').replace(/\u2029/g,'\\u2029');
 var html=template.evaluate().getContent();
 var current=suiteRequire_(token,module);
 if(current.username!==viewer.username||current.revision!==viewer.revision)throw new Error('تغيّر الحساب. سجّل الدخول مجددًا');
 return html.replace(/__SUITE_MODULE__/g,module);
}
function suiteRpc(module,method,args,token){
 var actor=suiteRequire_(token,module);
 suiteCheckOperation_(actor,module,method,args);
 if(!Array.isArray(args)||args.length>8||typeof method!=='string')throw new Error('Invalid request');
 var result,financeLease=null;SUITE_OPERATION_ACTOR=actor;
 if(module==='custody'||module==='contracts')args=suiteSanitizeArgs_(args,0,'');
 try{
 financeLease=finBegin_(module,method,args);
 if(module==='custody')result=SUITE_CUSTODY.dispatch(method,args);
 else{
  var target=module==='contracts'?SUITE_CONTRACTS:module==='stock'?SUITE_STOCK:null;
  if(!target||!Object.prototype.hasOwnProperty.call(target.methods,method))throw new Error('Operation not available');
  // Stock methods already lock and enforce revisions internally.
  if(module==='contracts'&&method==='getBootstrap'){
   // Opening a page must not create empty contract sheets in an incorrectly linked spreadsheet.
   suiteContractsReadSource_();result=target.methods[method].apply(null,args);
  }else if(module==='contracts'){
   var lock=suiteWriteLock_();lock.waitLock(30000);
   try{target.setup();result=target.methods[method].apply(null,args);}finally{lock.releaseLock();}
  }else result=target.methods[method].apply(null,args);
 }
 if((module==='contracts'&&method==='getBootstrap')||(module==='stock'&&method==='getData')){
  var current=suiteRequire_(token,module);
  if(current.username!==actor.username||current.revision!==actor.revision)throw new Error('تغيّر الحساب. سجّل الدخول مجددًا');
 }
 return JSON.parse(JSON.stringify(result)||'null');
 }finally{finRelease_(financeLease);SUITE_OPERATION_ACTOR=null;}
}

var SUITE_OPERATION_ACTOR=null;
// Neutralise spreadsheet-formula injection for modules that write straight to sheets (Custody, Contracts).
// Identifier/version/token fields are skipped: web-safe base64 versions may legitimately start with '-' or '_'.
var SUITE_SANITIZE_SKIP_={version:1,recordId:1,revision:1,operationId:1,id:1,token:1,base64:1,mime:1,requestId:1};
function suiteSanitizeArgs_(v,depth,key){
 if(depth>8||SUITE_SANITIZE_SKIP_[key])return v;
 if(typeof v==='string')return v.length>2000?v:sheetSafeValue_(v);
 if(Array.isArray(v))return v.map(function(x){return suiteSanitizeArgs_(x,depth+1,key);});
 if(v&&typeof v==='object'){var o={};Object.keys(v).forEach(function(k){o[k]=suiteSanitizeArgs_(v[k],depth+1,k);});return o;}
 return v;
}
