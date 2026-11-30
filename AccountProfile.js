// Optional own-account photo. No public links, arbitrary Drive IDs or account schema changes.
// The web app must execute as its owner, with Drive authorization, as the existing attachments do.
function suiteProfileGet(token) {
  var actor = suiteRequire_(token), lock = suiteWriteLock_();
  lock.waitLock(10000);
  try {
    suiteProfileActor_(token, actor);
    var meta = suiteProfileMetadata_(actor), photo = null;
    if (meta.photo) {
      var folder = suiteProfileFolder_(false), file = suiteProfileFile_(meta, folder), blob = file.getBlob();
      var base64 = Utilities.base64Encode(blob.getBytes()), parsed = suiteProfileJpeg_(base64);
      if (parsed.bytes.length !== meta.photo.bytes || parsed.width !== meta.photo.width || parsed.height !== meta.photo.height || suiteHash_(base64) !== meta.photo.digest) throw new Error('تعذر التحقق من صورة الحساب المحفوظة / Profile image unavailable');
      photo = {mime:'image/jpeg', base64:base64, width:parsed.width, height:parsed.height};
    }
    suiteProfileActor_(token, actor);
    return {ok:true, version:meta.version, photo:photo};
  } finally { lock.releaseLock(); }
}

function suiteProfileSave(token, payload) {
  var actor = suiteRequire_(token);
  suiteProfilePayload_(payload, ['base64','expectedVersion','mime']);
  if (payload.mime !== 'image/jpeg') throw new Error('الصورة المطلوبة JPEG / Invalid image type');
  var parsed = suiteProfileJpeg_(payload.base64);
  return suiteProfileWrite_(token, actor, payload.expectedVersion, parsed, payload.base64);
}

function suiteProfileRemove(token, payload) {
  var actor = suiteRequire_(token);
  suiteProfilePayload_(payload, ['expectedVersion']);
  return suiteProfileWrite_(token, actor, payload.expectedVersion, null, null);
}

function suiteProfileActor_(token, actor) {
  var fresh = suiteRequire_(token);
  if (fresh.username !== actor.username || fresh.revision !== actor.revision) throw new Error('تغيّر الحساب. سجّل الدخول مجددًا / Account changed');
  return fresh;
}

function suiteProfilePlain_(value, keys) {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return false;
  var prototype = Object.getPrototypeOf(value);
  if (prototype !== Object.prototype && prototype !== null) return false;
  var names = Object.getOwnPropertyNames(value).sort();
  return names.join(',') === keys.slice().sort().join(',') && !Object.getOwnPropertySymbols(value).length && names.every(function(k) { return Object.prototype.hasOwnProperty.call(Object.getOwnPropertyDescriptor(value,k),'value'); });
}

function suiteProfilePayload_(payload, keys) {
  if (!suiteProfilePlain_(payload, keys) || typeof payload.expectedVersion !== 'string' || !suiteProfileVersion_(payload.expectedVersion, true)) throw new Error('طلب صورة الحساب غير صالح / Invalid profile request');
}
function suiteProfileVersion_(value, empty) { return typeof value === 'string' && (empty && value === '' || /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(value)); }
function suiteProfileKey_(actor) { return 'SUITE_PROFILE_V1_' + suiteHash_(actor.username); }

function suiteProfileMetadata_(actor) {
  var subject = suiteHash_(actor.username), raw = PropertiesService.getScriptProperties().getProperty(suiteProfileKey_(actor));
  if (!raw) return {schema:1, subject:subject, version:'', photo:null, windowStart:0, count:0};
  var meta;
  try { if (raw.length > 1600) throw new Error(); meta = JSON.parse(raw); } catch (e) { throw new Error('تعذر قراءة إعدادات صورة الحساب / Profile metadata unavailable'); }
  if (!suiteProfilePlain_(meta,['schema','subject','version','photo','windowStart','count']) || meta.schema !== 1 || meta.subject !== subject || !suiteProfileVersion_(meta.version,false) || !Number.isSafeInteger(meta.windowStart) || meta.windowStart < 0 || !Number.isSafeInteger(meta.count) || meta.count < 0 || meta.count > 20) throw new Error('إعدادات صورة الحساب غير صالحة / Invalid profile metadata');
  var p = meta.photo;
  if (p !== null && (!suiteProfilePlain_(p,['fileId','mime','width','height','bytes','digest']) || typeof p.fileId !== 'string' || !/^[A-Za-z0-9_-]{1,200}$/.test(p.fileId) || p.mime !== 'image/jpeg' || !Number.isInteger(p.width) || p.width < 1 || p.width > 512 || !Number.isInteger(p.height) || p.height < 1 || p.height > 512 || !Number.isInteger(p.bytes) || p.bytes < 4 || p.bytes > 131072 || typeof p.digest !== 'string' || !/^[A-Za-z0-9_=-]{43,44}$/.test(p.digest))) throw new Error('بيانات صورة الحساب غير صالحة / Invalid profile photo');
  return meta;
}

function suiteProfilePrivate_(item) {
  var email = Session.getEffectiveUser().getEmail(), owner = item.getOwner();
  if (!email || !owner || owner.getEmail() !== email || item.isTrashed() || item.getSharingAccess() !== DriveApp.Access.PRIVATE || item.getEditors().length || item.getViewers().length) throw new Error('تخزين صور الحساب يجب أن يكون خاصًا بمالك التطبيق / Private profile storage required');
}
function suiteProfileParent_(item, parentId) {
  var parents = item.getParents();
  if (!parents.hasNext() || parents.next().getId() !== parentId || parents.hasNext()) throw new Error('مسار تخزين صورة الحساب غير صالح / Invalid profile storage parent');
}

function suiteProfileFolder_(create) {
  var props = PropertiesService.getScriptProperties(), id = props.getProperty('SUITE_PROFILE_FOLDER_V1'), folder;
  if (id) {
    if (!/^[A-Za-z0-9_-]{1,200}$/.test(id)) throw new Error('إعداد تخزين صور الحساب غير صالح / Invalid profile storage');
    folder = DriveApp.getFolderById(id);
  } else {
    if (!create) throw new Error('مجلد صور الحساب غير متاح / Profile storage unavailable');
    folder = DriveApp.createFolder('RETAC — Private account photos');
  }
  suiteProfilePrivate_(folder);
  suiteProfileParent_(folder, DriveApp.getRootFolder().getId());
  if (!id) props.setProperty('SUITE_PROFILE_FOLDER_V1',folder.getId());
  return folder;
}

function suiteProfileFile_(meta, folder) {
  var p = meta.photo, file = DriveApp.getFileById(p.fileId);
  suiteProfilePrivate_(file);
  suiteProfileParent_(file, folder.getId());
  if (file.getName() !== 'retac-profile-' + meta.subject + '-' + meta.version + '.jpg' || file.getMimeType() !== 'image/jpeg' || file.getSize() !== p.bytes) throw new Error('تعذر التحقق من ملف صورة الحساب / Invalid profile image file');
  return file;
}

function suiteProfileCleanup_(file, folder) {
  // Best effort only after a successful pointer swap; never trash an unverified object.
  try { suiteProfilePrivate_(file); suiteProfileParent_(file,folder.getId()); file.setTrashed(true); } catch (ignored) {}
}

function suiteProfileWrite_(token, actor, expected, parsed, base64) {
  var lock = suiteWriteLock_(), newFile = null, folder = null, committed = false;
  lock.waitLock(10000);
  try {
    suiteProfileActor_(token,actor);
    var meta = suiteProfileMetadata_(actor), now = Date.now(), oldFile = null;
    if (meta.version !== expected) throw new Error('صورة الحساب تغيّرت على جهاز آخر. حدّثها وحاول مجددًا / Profile changed; reload');
    if (now < meta.windowStart || now - meta.windowStart < 3600000 && meta.count >= 20) throw new Error('تغييرات كثيرة للصورة. حاول بعد ساعة / Profile rate limit');
    var count = now - meta.windowStart >= 3600000 ? 1 : meta.count + 1, start = now - meta.windowStart >= 3600000 ? now : meta.windowStart;
    if (parsed || meta.photo) folder = suiteProfileFolder_(!!parsed);
    if (meta.photo) oldFile = suiteProfileFile_(meta,folder);
    var next = {schema:1,subject:meta.subject,version:Utilities.getUuid(),photo:null,windowStart:start,count:count};
    if (parsed) {
      var name = 'retac-profile-' + next.subject + '-' + next.version + '.jpg';
      newFile = folder.createFile(Utilities.newBlob(parsed.bytes,'image/jpeg',name));
      next.photo = {fileId:newFile.getId(),mime:'image/jpeg',width:parsed.width,height:parsed.height,bytes:parsed.bytes.length,digest:suiteHash_(base64)};
      suiteProfileFile_(next,folder);
    }
    suiteProfileActor_(token,actor);
    var props = PropertiesService.getScriptProperties(), key = suiteProfileKey_(actor);
    try { props.setProperty(key,JSON.stringify(next)); committed = true; }
    catch (error) {
      // A transport failure after persistence must never cause deletion of the current file.
      try { committed = props.getProperty(key) === JSON.stringify(next); } catch (ignored) { committed = true; }
      throw error;
    }
    if (oldFile) suiteProfileCleanup_(oldFile,folder);
    suiteProfileActor_(token,actor);
    return {ok:true,version:next.version,photo:parsed ? {mime:'image/jpeg',base64:base64,width:parsed.width,height:parsed.height} : null};
  } finally {
    if (newFile && !committed) suiteProfileCleanup_(newFile,folder);
    lock.releaseLock();
  }
}

// Accept only a bounded baseline JPEG produced by the client canvas. Metadata, comments,
// progressive/multiple scans, oversized dimensions and bytes after EOI are rejected.
function suiteProfileJpeg_(base64) {
  function bad() { throw new Error('صورة JPEG غير صالحة أو أكبر من 128KB / Invalid profile JPEG'); }
  if (typeof base64 !== 'string' || base64.length < 8 || base64.length > 174764 || base64.length % 4 || !/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/.test(base64)) bad();
  var bytes;
  try { bytes = Utilities.base64Decode(base64); } catch (e) { bad(); }
  if (bytes.length > 131072 || Utilities.base64Encode(bytes) !== base64) bad();
  function at(i) { return bytes[i] & 255; }
  function word(i) { return at(i) * 256 + at(i+1); }
  if (at(0) !== 255 || at(1) !== 216) bad();
  var pos = 2, frame = null, quant = {}, huff = {}, jfif = false, restart = 0;
  while (pos < bytes.length) {
    if (at(pos++) !== 255) bad();
    var marker = at(pos++);
    if (pos + 2 > bytes.length) bad();
    var length = word(pos), begin = pos + 2, end = pos + length;
    if (length < 2 || end > bytes.length) bad();
    if (marker === 224) {
      if (jfif || frame || length !== 16 || at(begin) !== 74 || at(begin+1) !== 70 || at(begin+2) !== 73 || at(begin+3) !== 70 || at(begin+4) !== 0 || at(begin+5) !== 1 || at(begin+6) > 2 || at(begin+7) > 2 || !word(begin+8) || !word(begin+10) || at(begin+12) || at(begin+13)) bad();
      jfif = true;
    } else if (marker === 219) {
      var q = begin;
      while (q < end) { var table = at(q++); if (table > 3 || q + 64 > end) bad(); for (var qi=0;qi<64;qi++) if (!at(q+qi)) bad(); quant[table] = true; q += 64; }
      if (q !== end) bad();
    } else if (marker === 196) {
      var h = begin;
      while (h < end) {
        var ht = at(h++), symbols = 0, room = 1;
        if ((ht & 15) > 3 || ht >> 4 > 1 || h + 16 > end) bad();
        for (var hi=0;hi<16;hi++) { var n = at(h++); symbols += n; room = room*2-n; if (room < 0) bad(); }
        if (!symbols || symbols > 256 || h + symbols > end) bad();
        for (var si=0;si<symbols;si++) { var symbol = at(h++); if (ht < 16 ? symbol > 11 : (symbol & 15) > 10 || !(symbol & 15) && symbol !== 0 && symbol !== 240) bad(); }
        huff[ht] = true;
      }
      if (h !== end) bad();
    } else if (marker === 192) {
      if (frame || length < 11 || at(begin) !== 8) bad();
      var height = word(begin+1), width = word(begin+3), components = at(begin+5), ids = {};
      if (!height || height > 512 || !width || width > 512 || components !== 1 && components !== 3 || length !== 8+3*components) bad();
      for (var c=0;c<components;c++) { var cp=begin+6+3*c, id=at(cp), sampling=at(cp+1), qt=at(cp+2); if (ids[id] || !(sampling>>4) || sampling>>4>4 || !(sampling&15) || (sampling&15)>4 || qt>3) bad(); ids[id]={quant:qt}; }
      frame={width:width,height:height,components:components,ids:ids};
    } else if (marker === 221) {
      if (length !== 4) bad(); restart=word(begin);
    } else if (marker === 218) {
      if (!frame || length !== 6+2*frame.components || at(begin) !== frame.components) bad();
      var seen={};
      for (var s=0;s<frame.components;s++) { var sid=at(begin+1+s*2), selector=at(begin+2+s*2); if (!frame.ids[sid] || seen[sid] || !quant[frame.ids[sid].quant] || !huff[selector>>4] || !huff[16+(selector&15)]) bad(); seen[sid]=true; }
      if (at(end-3)!==0 || at(end-2)!==63 || at(end-1)!==0) bad();
      var entropy=0;
      for (var scan=end;scan<bytes.length;scan++) {
        if (at(scan)!==255) { entropy++; continue; }
        var following=at(++scan);
        if (following===0) { entropy++; continue; }
        if (following>=208 && following<=215 && restart) continue;
        if (following===217 && scan===bytes.length-1 && entropy) return {bytes:bytes,width:frame.width,height:frame.height};
        bad();
      }
      bad();
    } else bad();
    pos=end;
  }
  bad();
}
