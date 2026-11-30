/** Optional Gemini presentation assistance. Only finite enums can leave Apps Script.
 * Raw questions, names, tool arguments, records and session data are never prompts.
 * The model cannot select/execute a tool or supply a financial fact.
 */
function ritoWorkspaceLanguage(token, request) {
  var actor, props, reservation, result, diagnostic={started:Date.now(),httpStatus:0};
  function fail(code){return {ok:false,code:code};}
  try {
    try{actor=suiteRequire_(token);}catch(ignore){return result=fail('AUTH_REQUIRED');}
    var modules=ritoWorkspaceLanguageTools_();
    if(!ritoDataObject_(request,['language','tools'])||['ar','en'].indexOf(request.language)<0||
      !Array.isArray(request.tools)||request.tools.length<2||request.tools.length>4||
      request.tools.some(function(t,i){return typeof t!=='string'||!Object.prototype.hasOwnProperty.call(modules,t)||request.tools.indexOf(t)!==i;}))return result=fail('INVALID_REQUEST');
    try{request.tools.forEach(function(t){suiteRequire_(token,modules[t]||undefined);});}catch(ignore){return result=fail('ACCESS_DENIED');}
    props=PropertiesService.getScriptProperties();
    if(props.getProperty('RITO_GEMINI_WORKSPACE_ENABLED')!=='true'||props.getProperty('RITO_GEMINI_ENABLED')==='false')return result=fail('DISABLED');
    var key=props.getProperty('GEMINI_API_KEY');
    if(!key||!key.trim())return result=fail('MISSING_KEY');
    if(key.length>256)return result=fail('KEY_CONFIGURATION');
    key=key.trim();reservation=ritoGeminiReserve_(props,actor.username,Date.now());
    if(!reservation.ok)return result=reservation;
    // Build a fresh, closed object. Never serialize request, actor or an RPC result.
    var abstract={language:request.language,sections:request.tools.slice()};
    var payload={store:false,systemInstruction:{parts:[{text:'Choose a presentation introduction for a read-only workspace answer. Input contains only abstract section names, no data. Return exactly one JSON object with one key intro and value summary, details, or found. Use summary for several distinct sections, details for one subject with several facets, found for searches. Never return facts, numbers, prose, actions or tools.'}]},
      contents:[{role:'user',parts:[{text:JSON.stringify(abstract)}]}],generationConfig:{candidateCount:1,maxOutputTokens:64,responseMimeType:'application/json'}};
    var response;
    try{response=UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/'+ritoGeminiModel_()+':generateContent',{
      method:'post',contentType:'application/json',headers:{'x-goog-api-key':key},payload:JSON.stringify(payload),muteHttpExceptions:true,followRedirects:false,validateHttpsCertificates:true
    });diagnostic.httpStatus=response.getResponseCode();}catch(ignore){return result=fail('NETWORK_ERROR');}
    if(diagnostic.httpStatus===429)ritoGeminiCooldown_(props,Date.now());
    try{var fresh=suiteRequire_(token);if(fresh.username!==actor.username||fresh.revision!==actor.revision)throw Error('session');request.tools.forEach(function(t){suiteRequire_(token,modules[t]||undefined);});}catch(ignore){return result=fail('AUTH_REQUIRED');}
    if(props.getProperty('RITO_GEMINI_WORKSPACE_ENABLED')!=='true'||props.getProperty('RITO_GEMINI_ENABLED')==='false')return result=fail('DISABLED');
    // GAS fetch cannot be cancelled; callers also discard replies after 1.5 seconds.
    if(Date.now()-diagnostic.started>12000)return result=fail('TIMEOUT');
    if(diagnostic.httpStatus!==200)return result=fail(ritoGeminiHttpCode_(diagnostic.httpStatus));
    var parsed=ritoGeminiParse_(response.getContentText(),key);
    if(!parsed.ok)return result=parsed;
    var selection;try{selection=JSON.parse(parsed.text);}catch(ignore){return result=fail('INVALID_RESPONSE');}
    if(!ritoDataObject_(selection,['intro'])||['summary','details','found'].indexOf(selection.intro)<0)return result=fail('INVALID_RESPONSE');
    return result={ok:true,provider:'gemini',intro:selection.intro};
  }catch(ignore){return result=fail('UNAVAILABLE');}
  finally{if(reservation&&reservation.ok)ritoGeminiRelease_(props,reservation);if(result&&result.code!=='DISABLED')ritoGeminiLog_(result.ok?'OK':result.code,diagnostic);}
}
function ritoWorkspaceLanguageTools_(){return {customer_overview:'ar',customer_debt:'ar',customer_payments:'ar',customer_followups:'ar',customer_aging:'ar',customer_statement:'ar',aging_summary:'ar',payments_summary:'ar',contracts_search:'contracts',contracts_summary:'contracts',stock_search:'stock',stock_expiry:'stock',custody_summary:'custody',my_permissions:''};}

/** Explicit print authorization only; no printing, sheet setup or data mutation. */
function ritoWorkspacePrintAuthorize(token, request){
  if(!ritoDataObject_(request,['report'])||request.report!=='arAging')return {ok:false,code:'INVALID_REQUEST'};
  try{var actor=suiteRequire_(token,'ar');suiteAssert_(actor,'ar','aging','print');
    var fresh=suiteRequire_(token,'ar');if(fresh.username!==actor.username||fresh.revision!==actor.revision)throw Error('session');suiteAssert_(fresh,'ar','aging','print');
    return {ok:true,report:'arAging'};
  }catch(ignore){return {ok:false,code:'AUTH_OR_PERMISSION_REQUIRED'};}
}
