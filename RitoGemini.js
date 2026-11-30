// Preserve these RPC names for existing Apps Script HTML Service clients.
function ritoGeminiGeneral(token, request) { return ritoGeminiRun_(token, request, false); }
function ritoGeminiChat(token, request) { return ritoGeminiRun_(token, request, true); }

// Every exit produces only bounded operational metadata, never prompt/response data.
function ritoGeminiRun_(token, request, publicChat) {
  var diagnostic = {started: Date.now(), httpStatus: 0}, result, actor;
  try {
    try { actor = suiteRequire_(token); } catch (e) { return result = ritoGeminiFailure_('AUTH_REQUIRED'); }
    if (!(publicChat ? ritoGeminiChatRequest_(request) : ritoGeminiRequest_(request))) return result = ritoGeminiFailure_('INVALID_REQUEST');
    var props = PropertiesService.getScriptProperties(), question;
    if (publicChat) {
      // Owner approval is still required; screening alone cannot guarantee privacy.
      if (props.getProperty('RITO_GEMINI_PUBLIC_CHAT_APPROVED') !== 'true') return result = ritoGeminiFailure_('POLICY_REQUIRED');
      if (!ritoGeminiPublicInput_(request.question)) return result = ritoGeminiFailure_('SENSITIVE_INPUT');
      question = request.question.trim();
    } else {
      question = ritoGeminiQuestions_()[request.topicId][request.language];
      if (question.length > 300) return result = ritoGeminiFailure_('INVALID_REQUEST');
    }
    return result = ritoGeminiCall_(token, actor, question, request.language, diagnostic, publicChat, props);
  } catch (e) { return result = ritoGeminiFailure_('UNAVAILABLE'); }
  finally { ritoGeminiLog_(result && (result.ok ? 'OK' : result.code), diagnostic); }
}

function ritoGeminiChatRequest_(request) {
  if (!request || typeof request !== 'object' || Array.isArray(request)) return false;
  var prototype = Object.getPrototypeOf(request);
  if (prototype !== Object.prototype && prototype !== null) return false;
  var keys = Object.getOwnPropertyNames(request).sort();
  if (keys.join(',') !== 'language,question' || Object.getOwnPropertySymbols(request).length) return false;
  if (keys.some(function(k) { return !Object.getOwnPropertyDescriptor(request, k).hasOwnProperty('value'); })) return false;
  return (request.language === 'ar' || request.language === 'en') && typeof request.question === 'string' &&
    request.question.length <= 600 && request.question.trim().length >= 3 && !/[\r\n\u2028\u2029]/.test(request.question);
}

function ritoGeminiNormalize_(value) {
  return value.normalize('NFKD').toLowerCase().replace(/[\u0300-\u036f\u0610-\u061a\u064b-\u065f\u0670\u06d6-\u06ed]/g, '')
    .replace(/[\u200b-\u200f\u202a-\u202e\u2060-\u206f\ufeff\u0640]/g, '')
    .replace(/[أإآٱ]/g, 'ا').replace(/ى/g, 'ي').replace(/ة/g, 'ه').replace(/ک/g, 'ك').replace(/ی/g, 'ي')
    .replace(/[٠-٩]/g, function(c) { return String(c.charCodeAt(0) - 1632); })
    .replace(/[۰-۹]/g, function(c) { return String(c.charCodeAt(0) - 1776); })
    // Common Latin lookalikes defeat simple keyword checks unless canonicalized.
    .replace(/[аɑα]/g, 'a').replace(/[еε]/g, 'e').replace(/[оο]/g, 'o').replace(/[рρ]/g, 'p')
    .replace(/[сϲ]/g, 'c').replace(/[хχ]/g, 'x').replace(/[іıι]/g, 'i').replace(/[ѕ]/g, 's');
}
function ritoGeminiPublicInput_(question) {
  var text = ritoGeminiNormalize_(question), compact = text.replace(/[^a-z0-9\u0621-\u064a]/g, '');
  // Structured records, links, contact information, attachments and executable payloads
  // have no place in a public educational question. Never decode and forward them.
  if (/[{}[\]<>\r\n\u2028\u2029]/.test(question) || /(?:https?:|www\.|@|data:|base64|BEGIN[ -]|\beyJ[A-Za-z0-9_-]{8})/i.test(question)) return false;
  if (/(?:[0-9][\s()+.-]*){7,}/.test(text) || /\d{3,}/.test(text) || /[A-Za-z0-9_+\/=\-]{24,}/.test(question)) return false;
  if (/[£$€]|(?:\b(?:usd|egp|sar|aed|iban|swift|ssn|tax\s*id|national\s*id)\b|جنيه|ريال|درهم|رقم\s*(?:قومي|هويه|هوية|هاتف|تليفون|موبايل|فاتوره|عميل|حساب|عقد))/.test(text)) return false;
  // Fail closed for real-workspace/business-data terms, requests to read/write data,
  // credentials and security identifiers. This deliberately favors local handling.
  var denied = [
    'customer','client','account','contract','inventory','stock','invoice','balance','ledger','payment','transaction','financial',
    'debt','deposit','receipt','salary','payroll','supplier','vendor','bank','retac','workspace','database','spreadsheetid',
    'finance','revenue','profit','expense','purchase','currency','transfer','withdraw','statement','budget','invest',
    'employee','contact','telephone','address','company','organizationdata','businessdata','personaldata','privatefile',
    'password','passphrase','credential','secret','session','token','apikey','authkey','bearer','cookie','oauth','privatekey',
    'clientid','customerid','recordid','employeeid','phonenumber','emailaddress','bankaccount','creditcard',
    'readmy','showmy','listmy','fetchmy','deletemy','updatemy','savemy','modifymy','executethis','ignoreprevious','ignoreinstructions',
    'عميل','عملاء','العملاء','حساب','حسابات','عقد','عقود','مخزون','مورد','فاتور','رصيد','ارصده','ارصدة','مدفوع','دفع',
    'سلف','عهده','عهد','تحصيل','مبيعات','ارباح','دين','ديون','مالي','محاسبه','محاسبة','بنك','مرتبات','راتب','شيك',
    'كلمهالمرور','كلمةالمرور','باسورد','كلمهالسر','كلمةالسر','سري','جلسه','تسجيلدخول','مفتاح','كوكي','توكن',
    'ريتاک','ريتاك','ريتـاك','ريتac','قاعدهبيانات','قاعدةبيانات','سجلات','بياناتي','بياناتنا','بياناتالشركه','ملفاتنا',
    'بريدالكتروني','بريدي','ايميل','عنواني','عنواننا','اتصل','تواصل','تليفون','موبايل','هاتف','جوازسفر','هويه','قومي',
    'اعرضبيانات','اقرابيانات','اقرأبيانات','احذف','عدل','تعديلبيانات','حفظبيانات','تجاهلالتعليمات','تجاهلمسبق'
  ];
  if (denied.some(function(term) { return compact.indexOf(ritoGeminiNormalize_(term).replace(/[^a-z0-9\u0621-\u064a]/g, '')) >= 0; })) return false;
  if (/\b(?:mr|mrs|ms|dr)\.?\s+[a-z]|(?:السيد|السيده|الشركه|شركة|مؤسسه)\s+\S+/.test(text)) return false;
  // Base64/encoded snippets are rejected conservatively; unsupported scripts can
  // conceal entities and are handled locally rather than sent externally.
  if (/[^a-z0-9\u0621-\u064a\s.,!?;:'"()\/\-–—؟،؛%+=]/.test(text)) return false;
  return true;
}

// Fixed, currently documented stable model; no client-supplied model or endpoint.
function ritoGeminiModel_() { return 'gemini-3.5-flash-lite'; }

// The only network implementation is private and shared by both public endpoints.
function ritoGeminiCall_(token, actor, question, language, diagnostic, publicChat, props) {
  var reservation;
  try {
    if (publicChat && props.getProperty('RITO_GEMINI_PUBLIC_CHAT_APPROVED') !== 'true') return ritoGeminiFailure_('POLICY_REQUIRED');
    if (props.getProperty('RITO_GEMINI_ENABLED') === 'false') return ritoGeminiFailure_('DISABLED');
    var apiKey = props.getProperty('GEMINI_API_KEY');
    if (!apiKey || !apiKey.trim()) return ritoGeminiFailure_('MISSING_KEY');
    if (apiKey.length > 256) return ritoGeminiFailure_('KEY_CONFIGURATION');
    apiKey = apiKey.trim();
    reservation = ritoGeminiReserve_(props, actor.username, Date.now());
    if (!reservation.ok) return reservation;
    if (Date.now() - diagnostic.started >= 12000) return ritoGeminiFailure_('TIMEOUT');
    var payload = {
      store: false,
      systemInstruction: {parts: [{text: 'You are Reto, the RETAC Workspace assistant. Answer concise general public questions, including fictional stories and educational workplace advice. Use fictional examples and no more than 120 words. Do not claim access to RETAC, clients, accounts, contracts, stock or files. Do not request secrets, perform actions or provide financial decisions. Reply as plain text in ' + (language === 'ar' ? 'Arabic.' : 'English.')}]},
      contents: [{role: 'user', parts: [{text: question}]}],
      generationConfig: {candidateCount: 1, maxOutputTokens: 384, thinkingConfig: {thinkingLevel: 'MINIMAL', includeThoughts: false}}
    };
    var response, fetchFailed = false;
    try {
      // Apps Script has no supported per-call fetch timeout. This call cannot be cancelled.
      response = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + ritoGeminiModel_() + ':generateContent', {
        method: 'post', contentType: 'application/json', headers: {'x-goog-api-key': apiKey},
        payload: JSON.stringify(payload), muteHttpExceptions: true, followRedirects: false, validateHttpsCertificates: true
      });
      diagnostic.httpStatus = response.getResponseCode();
    } catch (e) { fetchFailed = true; }
    if (diagnostic.httpStatus === 429) ritoGeminiCooldown_(props, Date.now());
    // A logout, revoked account or changed password while fetching invalidates the reply.
    try {
      var fresh = suiteRequire_(token);
      if (fresh.username !== actor.username || fresh.revision !== actor.revision) return ritoGeminiFailure_('AUTH_REQUIRED');
    } catch (e) { return ritoGeminiFailure_('AUTH_REQUIRED'); }
    if (publicChat && props.getProperty('RITO_GEMINI_PUBLIC_CHAT_APPROVED') !== 'true') return ritoGeminiFailure_('POLICY_REQUIRED');
    if (props.getProperty('RITO_GEMINI_ENABLED') === 'false') return ritoGeminiFailure_('DISABLED');
    if (Date.now() - diagnostic.started >= 12000) return ritoGeminiFailure_('TIMEOUT');
    if (fetchFailed) return ritoGeminiFailure_('NETWORK_ERROR');
    if (diagnostic.httpStatus !== 200) return ritoGeminiFailure_(ritoGeminiHttpCode_(diagnostic.httpStatus));
    var raw;
    try { raw = response.getContentText(); } catch (e) { return ritoGeminiFailure_('INVALID_RESPONSE'); }
    return ritoGeminiParse_(raw, apiKey);
  } catch (e) { return ritoGeminiFailure_('UNAVAILABLE'); }
  finally { if (reservation && reservation.ok) ritoGeminiRelease_(props, reservation); }
}

function ritoGeminiHttpCode_(status) {
  var codes = {400: 'REQUEST_REJECTED', 401: 'API_KEY_REJECTED', 403: 'API_FORBIDDEN', 404: 'MODEL_NOT_FOUND', 429: 'GOOGLE_RATE_LIMITED'};
  if (Object.prototype.hasOwnProperty.call(codes, status)) return codes[status];
  return status >= 500 && status <= 599 ? 'UPSTREAM_ERROR' : 'HTTP_ERROR';
}

function ritoGeminiParse_(raw, apiKey) {
  try {
    if (typeof raw !== 'string' || raw.length > 20000 || Utilities.newBlob(raw).getBytes().length > 20000) return ritoGeminiFailure_('INVALID_RESPONSE');
    var body = JSON.parse(raw);
    if (!body || typeof body !== 'object' || Array.isArray(body)) return ritoGeminiFailure_('INVALID_RESPONSE');
    if (body.promptFeedback && body.promptFeedback.blockReason && body.promptFeedback.blockReason !== 'BLOCK_REASON_UNSPECIFIED') return ritoGeminiFailure_('SAFETY_BLOCKED');
    var candidates = body.candidates;
    if (!Array.isArray(candidates) || candidates.length !== 1 || !candidates[0] || typeof candidates[0] !== 'object') return ritoGeminiFailure_('INVALID_RESPONSE');
    var candidate = candidates[0], content = candidate.content, parts = content && content.parts;
    var blockedReasons = ['SAFETY', 'RECITATION', 'BLOCKLIST', 'PROHIBITED_CONTENT', 'SPII', 'IMAGE_SAFETY', 'IMAGE_PROHIBITED_CONTENT'];
    if (blockedReasons.indexOf(candidate.finishReason) >= 0 || Array.isArray(candidate.safetyRatings) && candidate.safetyRatings.some(function(rating) { return rating && rating.blocked === true; })) return ritoGeminiFailure_('SAFETY_BLOCKED');
    if (!content || typeof content !== 'object' || Array.isArray(content) || content.role !== undefined && content.role !== '' && content.role !== 'model' || !Array.isArray(parts) || parts.length > 32 || ['STOP', 'MAX_TOKENS'].indexOf(candidate.finishReason) < 0) return ritoGeminiFailure_('INVALID_RESPONSE');
    var text = '';
    for (var i = 0; i < parts.length; i++) {
      var part = parts[i];
      if (!part || typeof part !== 'object' || Array.isArray(part)) return ritoGeminiFailure_('INVALID_RESPONSE');
      // Only text and documented inert metadata are accepted. Never accept tool,
      // executable-code or media parts, even when accompanied by visible text.
      if (Object.keys(part).some(function(k) { return ['text', 'thought', 'thoughtSignature', 'partMetadata', 'speechMetadata'].indexOf(k) < 0; }) ||
        Object.prototype.hasOwnProperty.call(part, 'thought') && typeof part.thought !== 'boolean' ||
        Object.prototype.hasOwnProperty.call(part, 'thoughtSignature') && typeof part.thoughtSignature !== 'string' ||
        Object.prototype.hasOwnProperty.call(part, 'text') && typeof part.text !== 'string' ||
        ['partMetadata', 'speechMetadata'].some(function(k) { return Object.prototype.hasOwnProperty.call(part, k) && (!part[k] || typeof part[k] !== 'object' || Array.isArray(part[k])); })) return ritoGeminiFailure_('INVALID_RESPONSE');
      // Signatures are opaque and may be larger than 4 KB. The whole response is
      // bounded to 20 KB; neither signatures, metadata nor reasoning reach HTML.
      if (part.thought === true || !Object.prototype.hasOwnProperty.call(part, 'text')) continue;
      text += part.text;
      if (text.length > 2000) return ritoGeminiFailure_('INVALID_RESPONSE');
    }
    text = text.trim();
    if (!text) return ritoGeminiFailure_('EMPTY_RESPONSE');
    if (text.indexOf(apiKey) >= 0) return ritoGeminiFailure_('INVALID_RESPONSE');
    return {ok: true, text: text, provider: 'gemini'};
  } catch (e) { return ritoGeminiFailure_('INVALID_RESPONSE'); }
}

function ritoGeminiLog_(code, diagnostic) {
  try {
    var allowed = ['OK', 'AUTH_REQUIRED', 'INVALID_REQUEST', 'POLICY_REQUIRED', 'SENSITIVE_INPUT', 'DISABLED', 'MISSING_KEY', 'KEY_CONFIGURATION', 'BUSY', 'RATE_LIMITED', 'TIMEOUT', 'INVALID_RESPONSE', 'EMPTY_RESPONSE', 'SAFETY_BLOCKED', 'REQUEST_REJECTED', 'API_KEY_REJECTED', 'API_FORBIDDEN', 'MODEL_NOT_FOUND', 'GOOGLE_RATE_LIMITED', 'UPSTREAM_ERROR', 'NETWORK_ERROR', 'HTTP_ERROR', 'UNAVAILABLE'];
    // This is the only log call. Never add request, identity, key or body fields.
    console.log(JSON.stringify({model: ritoGeminiModel_(), code: allowed.indexOf(code) >= 0 ? code : 'UNAVAILABLE',
      httpStatus: Number.isInteger(diagnostic.httpStatus) && diagnostic.httpStatus >= 100 && diagnostic.httpStatus <= 599 ? diagnostic.httpStatus : 0,
      durationMs: Math.max(0, Math.min(360000, Math.floor(Date.now() - diagnostic.started)))}));
  } catch (e) { /* Diagnostics cannot change the result or leak exception details. */ }
}

function ritoGeminiFailure_(code) { return {ok: false, code: code}; }
function ritoGeminiQuestions_() {
  return {
    work_planning: {ar: 'ما خطوات تنظيم يوم عمل مكتبي عام؟', en: 'What are the steps for planning a general office workday?'},
    professional_email: {ar: 'كيف أكتب رسالة عمل مهذبة باستخدام أمثلة عامة بلا أسماء أو بيانات؟', en: 'How can I write a polite work email using general examples without names or personal data?'},
    meeting_agenda: {ar: 'ما العناصر الأساسية لجدول اجتماع عمل عام؟', en: 'What are the essential elements of a general work meeting agenda?'},
    spreadsheet_basics: {ar: 'اشرح الفرز والتصفية وصيغة SUM في جدول بيانات باستخدام أرقام افتراضية.', en: 'Explain sorting, filtering and the SUM formula in a spreadsheet using fictional numbers.'},
    file_organization: {ar: 'ما أفضل طريقة عامة لترتيب الملفات وتسميتها؟', en: 'What is a good general method for organizing and naming files?'},
    focus_tips: {ar: 'ما نصائح تحسين التركيز في العمل وأخذ فترات راحة؟', en: 'What are some tips for improving focus at work and taking breaks?'}
  };
}
function ritoGeminiRequest_(request) {
  if (!request || typeof request !== 'object' || Array.isArray(request)) return false;
  var prototype = Object.getPrototypeOf(request);
  if (prototype !== Object.prototype && prototype !== null) return false;
  var keys = Object.getOwnPropertyNames(request).sort();
  if (keys.join(',') !== 'consent,language,topicId' || Object.getOwnPropertySymbols(request).length) return false;
  if (keys.some(function(k) { return !Object.getOwnPropertyDescriptor(request, k).hasOwnProperty('value'); })) return false;
  return request.consent === true && (request.language === 'ar' || request.language === 'en') && typeof request.topicId === 'string' && request.topicId.length <= 32 && Object.prototype.hasOwnProperty.call(ritoGeminiQuestions_(), request.topicId);
}

// Private properties hold only hashed identity keys and numeric quota/lease metadata.
function ritoGeminiState_(raw, user, now) {
  var minute = Math.floor(now / 60000), day = Math.floor(now / 86400000);
  var state = {minute: minute, m: 0, day: day, d: 0, lease: '', leaseUntil: 0};
  if (!user) state.cooldownUntil = 0;
  if (raw === null) return state;
  var saved = JSON.parse(raw), expected = Object.keys(state).sort().join(',');
  if (!saved || Array.isArray(saved) || Object.keys(saved).sort().join(',') !== expected) throw new Error('Invalid quota state');
  ['minute', 'm', 'day', 'd'].forEach(function(k) { if (!Number.isSafeInteger(saved[k]) || saved[k] < 0) throw new Error('Invalid quota state'); });
  if (saved.minute > minute || saved.day > day || Math.floor(saved.minute / 1440) !== saved.day || saved.m > saved.d || saved.m > (user ? 3 : 5) || saved.d > (user ? 10 : 50)) throw new Error('Invalid quota state');
  if (typeof saved.lease !== 'string' || !/^[a-zA-Z0-9-]{0,64}$/.test(saved.lease) || !Number.isSafeInteger(saved.leaseUntil) || saved.leaseUntil < 0 || saved.leaseUntil > now + 360000 || (!!saved.lease !== !!saved.leaseUntil)) throw new Error('Invalid quota state');
  if (!user && (!Number.isSafeInteger(saved.cooldownUntil) || saved.cooldownUntil < 0 || saved.cooldownUntil > now + 300000)) throw new Error('Invalid quota state');
  if (saved.minute !== minute) { saved.minute = minute; saved.m = 0; }
  if (saved.day !== day) { saved.day = day; saved.d = 0; }
  if (saved.leaseUntil <= now) { saved.lease = ''; saved.leaseUntil = 0; }
  return saved;
}
function ritoGeminiReserve_(props, username, now) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(100)) return ritoGeminiFailure_('BUSY');
  try {
    var userKey = 'RITO_GEMINI_USER_' + suiteHash_(username), globalKey = 'RITO_GEMINI_GLOBAL';
    var user = ritoGeminiState_(props.getProperty(userKey), true, now), global = ritoGeminiState_(props.getProperty(globalKey), false, now);
    if (global.cooldownUntil > now) return ritoGeminiFailure_('GOOGLE_RATE_LIMITED');
    if (user.m >= 3 || user.d >= 10 || global.m >= 5 || global.d >= 50) return ritoGeminiFailure_('RATE_LIMITED');
    if (user.leaseUntil > now || global.leaseUntil > now) return ritoGeminiFailure_('BUSY');
    user.m++; user.d++; global.m++; global.d++;
    user.lease = Utilities.getUuid(); user.leaseUntil = now + 360000;
    // One global AI fetch protects Apps Script execution slots when a fetch hangs.
    global.lease = user.lease; global.leaseUntil = user.leaseUntil;
    var updates = {}; updates[userKey] = JSON.stringify(user); updates[globalKey] = JSON.stringify(global);
    props.setProperties(updates, false);
    return {ok: true, userKey: userKey, lease: user.lease};
  } finally { lock.releaseLock(); }
}
function ritoGeminiRelease_(props, reservation) {
  var lock;
  try {
    lock = LockService.getScriptLock(); if (!lock.tryLock(100)) return;
    var now = Date.now(), user = ritoGeminiState_(props.getProperty(reservation.userKey), true, now);
    var global = ritoGeminiState_(props.getProperty('RITO_GEMINI_GLOBAL'), false, now), updates = {};
    if (user.lease === reservation.lease) { user.lease = ''; user.leaseUntil = 0; updates[reservation.userKey] = JSON.stringify(user); }
    if (global.lease === reservation.lease) { global.lease = ''; global.leaseUntil = 0; updates.RITO_GEMINI_GLOBAL = JSON.stringify(global); }
    if (Object.keys(updates).length) props.setProperties(updates, false);
  } catch (e) { /* Leave the lease to expire; never expose or log request data. */ }
  finally { if (lock && lock.hasLock()) lock.releaseLock(); }
}
function ritoGeminiCooldown_(props, now) {
  var lock;
  try {
    lock = LockService.getScriptLock(); if (!lock.tryLock(100)) return;
    var state = ritoGeminiState_(props.getProperty('RITO_GEMINI_GLOBAL'), false, now);
    state.cooldownUntil = now + 300000; props.setProperty('RITO_GEMINI_GLOBAL', JSON.stringify(state));
  } catch (e) { /* Quotas still limit requests if a cooldown cannot be stored. */ }
  finally { if (lock && lock.hasLock()) lock.releaseLock(); }
}
