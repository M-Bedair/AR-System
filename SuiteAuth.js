function suiteOwner_(){var active=Session.getActiveUser().getEmail(),effective=Session.getEffectiveUser().getEmail();if(!active||active!==effective)throw new Error('تشغيل الإعداد متاح لصاحب المشروع من المحرر فقط');}
// Private helpers end in _ and cannot be called through google.script.run.
function suiteUsers_(){return JSON.parse(PropertiesService.getScriptProperties().getProperty('SUITE_USERS_V2')||'[]');}
function suiteHash_(text){return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,text));}
function suitePassword_(password,salt){var h=salt+':'+password;for(var i=0;i<1200;i++)h=suiteHash_(h+salt);return h;}
function suitePublicUser_(u){return {username:u.username,name:u.name,admin:u.admin,enabled:u.enabled,modules:u.modules,permissions:suitePermissions_(u)};}
function setupSuiteAdmin(){
 suiteOwner_();
 var lock=suiteWriteLock_();lock.waitLock(30000);
 try{if(suiteUsers_().length)throw new Error('تم إنشاء الأدمن بالفعل. استخدم إدارة المستخدمين.');
 var password=Utilities.getUuid().replace(/-/g,'').slice(0,16),salt=Utilities.getUuid();
 PropertiesService.getScriptProperties().setProperty('SUITE_USERS_V2',JSON.stringify([{username:'bedair',name:'Mohamed Bedair',admin:true,enabled:true,modules:['ar','custody','contracts','stock'],salt:salt,hash:suitePassword_(password,salt),revision:1}]));
 console.log('Username: bedair\nTemporary password: '+password+'\nغيّر كلمة المرور من إدارة المستخدمين.');
 }finally{lock.releaseLock();}
}
function suiteLogin(username,password){
 username=String(username||'').trim().toLowerCase();password=String(password||'');
 if(!/^[a-z0-9_.-]{3,40}$/.test(username)||password.length>128)throw new Error('اسم المستخدم أو كلمة المرور غير صحيحة');
 var props=PropertiesService.getScriptProperties(),cache=CacheService.getScriptCache(),key='SUITE_FAIL_'+suiteHash_(username),count=Number(cache.get(key)||0);
 if(count>=8)throw new Error('محاولات كثيرة. حاول بعد 15 دقيقة.');
 var u=suiteUsers_().find(function(x){return x.username===username;});
 // The slow password hash runs OUTSIDE the global write lock so repeated logins can never stall saves.
 // A dummy hash is computed for unknown users so response time does not reveal which usernames exist.
 var okPassword=u?suitePassword_(password,u.salt)===u.hash:(suitePassword_(password,'0000000000000000'),false);
 if(!u||!u.enabled||!okPassword){cache.put(key,String(count+1),900);throw new Error('اسم المستخدم أو كلمة المرور غير صحيحة');}
 var lock=suiteWriteLock_();lock.waitLock(30000);
 try{
  // Re-check under the lock: the account may have been changed while the hash was computed.
  var fresh=suiteUsers_().find(function(x){return x.username===username;});
  if(!fresh||!fresh.enabled||fresh.revision!==u.revision)throw new Error('اسم المستخدم أو كلمة المرور غير صحيحة');
  cache.remove(key);var token=Utilities.getUuid()+Utilities.getUuid(),session={username:fresh.username,revision:fresh.revision,expires:Date.now()+8*60*60*1000};
  // Remove expired sessions to avoid property-store growth.
  var all=props.getProperties();Object.keys(all).forEach(function(k){if(k.indexOf('SUITE_SESSION_')===0){try{if(JSON.parse(all[k]).expires<Date.now())props.deleteProperty(k);}catch(e){props.deleteProperty(k);}}});
  props.setProperty('SUITE_SESSION_'+suiteHash_(token),JSON.stringify(session));return {token:token,user:suitePublicUser_(fresh)};
 }finally{lock.releaseLock();}
}
function suiteRequire_(token,module){
 if(typeof token!=='string'||token.length>100)throw new Error('سجّل الدخول أولًا');
 var raw=PropertiesService.getScriptProperties().getProperty('SUITE_SESSION_'+suiteHash_(token));if(!raw)throw new Error('انتهت الجلسة. سجّل الدخول مجددًا');
 var session=JSON.parse(raw),u=suiteUsers_().find(function(x){return x.username===session.username;});
 if(!u||!u.enabled||u.revision!==session.revision||session.expires<Date.now())throw new Error('انتهت الجلسة. سجّل الدخول مجددًا');
 if(module&&!u.admin&&u.modules.indexOf(module)<0)throw new Error('ليس لديك صلاحية دخول هذا السيستم');return u;
}
function suiteLogout(token){if(typeof token==='string')PropertiesService.getScriptProperties().deleteProperty('SUITE_SESSION_'+suiteHash_(token));return true;}
function suiteListUsers(token){var u=suiteRequire_(token);if(!u.admin)throw new Error('للأدمن فقط');return suiteUsers_().map(suitePublicUser_);}
function suiteSaveUser(token,payload){
 var actor=suiteRequire_(token);if(!actor.admin)throw new Error('للأدمن فقط');
 var lock=suiteWriteLock_();lock.waitLock(30000);
 try{actor=suiteRequire_(token);if(!actor.admin)throw new Error('للأدمن فقط');
 var users=suiteUsers_(),name=String(payload.username||'').trim().toLowerCase();if(!/^[a-z0-9_.-]{3,40}$/.test(name))throw new Error('اسم المستخدم: 3–40 حرفًا إنجليزيًا أو رقمًا');
 var u=users.find(function(x){return x.username===name;});if(!u){u={username:name,revision:0};users.push(u);}
 var password=String(payload.password||'');if((!u.hash||password)&&password.length<6)throw new Error('كلمة المرور لا تقل عن 6 أحرف');if(password.length>128)throw new Error('كلمة المرور طويلة جدًا');
 if(password){u.salt=Utilities.getUuid();u.hash=suitePassword_(password,u.salt);}
 u.name=String(payload.name||name).slice(0,80);u.admin=payload.admin===true;u.enabled=payload.enabled===true;u.modules=['ar','custody','contracts','stock'].filter(function(m){return Array.isArray(payload.modules)&&payload.modules.indexOf(m)>=0;});u.permissions=suitePermissions_({permissions:payload.permissions||{}});u.revision++;
 if(!users.some(function(x){return x.admin&&x.enabled;}))throw new Error('يجب الاحتفاظ بأدمن واحد فعّال على الأقل');
 PropertiesService.getScriptProperties().setProperty('SUITE_USERS_V2',JSON.stringify(users));return users.map(suitePublicUser_);
 }finally{lock.releaseLock();}
}

function suiteResumeSession(token){return suitePublicUser_(suiteRequire_(token));}
// Static public artwork only: no arbitrary Drive IDs or account data accepted.
function suiteLoginArtwork(){return 'https://drive.google.com/thumbnail?id=1IrNo7bO8U5ktpnXS-8JHNwlTRMeRppcT&sz=w2000';}

// Change only the authenticated user's password. Revision invalidates all old sessions.
function suiteChangePassword(token,currentPassword,newPassword){
 var actor=suiteRequire_(token);
 if(typeof currentPassword!=='string'||typeof newPassword!=='string'||currentPassword.length>128)throw new Error('بيانات كلمة المرور غير صحيحة');
 if(newPassword.length<6||newPassword.length>128)throw new Error('كلمة المرور الجديدة من 6 إلى 128 حرفًا');
 var cache=CacheService.getScriptCache(),key='SUITE_PASSWORD_FAIL_'+suiteHash_(actor.username);
 if(Number(cache.get(key)||0)>=8)throw new Error('محاولات كثيرة. حاول بعد 15 دقيقة.');
 if(suitePassword_(currentPassword,actor.salt)!==actor.hash){cache.put(key,String(Number(cache.get(key)||0)+1),900);throw new Error('كلمة المرور الحالية غير صحيحة');}
 if(currentPassword===newPassword)throw new Error('اختر كلمة مرور مختلفة عن الحالية');
 var salt=Utilities.getUuid(),hash=suitePassword_(newPassword,salt);
 var lock=suiteWriteLock_();lock.waitLock(30000);
 try{
  var fresh=suiteRequire_(token);
  if(fresh.revision!==actor.revision)throw new Error('تغيّر الحساب. سجّل الدخول مجددًا');
  var users=suiteUsers_(),u=users.find(function(x){return x.username===fresh.username;});
  u.salt=salt;u.hash=hash;u.revision++;
  PropertiesService.getScriptProperties().setProperty('SUITE_USERS_V2',JSON.stringify(users));
  cache.remove(key);return {ok:true};
 }finally{lock.releaseLock();}
}
