var SUITE_CUSTODY = (function(){
/*******************************************************
 * سيستم عهدة العدة + السلف والضمانات
 * Retaj Al Arish - Mohamed
 *
 * الشيتات:
 * 1) العدة
 * 2) السلف
 * 3) المستخدمين
 * 4) الموظفين
 * 5) أرشيف السلف
 * 6) أرشيف العدة  <-- العدة المسترجعة بتترحل هنا تلقائي
 *
 * === تعديل مهم في هذه النسخة ===
 * تم إصلاح خطأ في ترتيب الأعمدة عند أرشفة العدة (returnCustody)
 * وعند استرجاعها من الأرشيف (restoreCustodyFromArchive)، والذي كان
 * يتسبب في كتابة "رقم عملية العهدة" في عمود "تاريخ الأرشفة" وهكذا،
 * فتظهر كل العهد المؤرشفة وكأنها عملية واحدة ولا تظهر بشكل صحيح.
 * تمت أيضًا إضافة دالة migrateFixCustodyArchiveColumns() لإصلاح
 * أي بيانات قديمة اتسجلت غلط قبل هذا التعديل (شغّلها مرة واحدة فقط
 * من محرر Apps Script: تشغيل -> migrateFixCustodyArchiveColumns).
 *
 * === تعديل جديد ===
 * تمت إضافة 3 أعمدة جديدة لشيت "السلف" (وأرشيف السلف): القسم،
 * عدد شهور السداد، القسط الشهري. هذه الأعمدة تُضاف تلقائيًا لأي
 * شيت موجود بالفعل بدون التأثير على أي بيانات قديمة (دالة
 * ensureLoanExtraColumns). تم تحديث addLoan / updateLoan /
 * getSearchData / getLoanArchive / archiveLoanByRow /
 * restoreLoanFromArchive فقط لدعم هذه الأعمدة الجديدة، ولم يتم
 * تعديل أي منطق آخر في الملف.
 *
 * === تعديل أداء (إصلاح البطء) ===
 * 1) كانت دالة archiveExpiredLoans() (فحص وأرشفة السلف المنتهية)
 *    تُنفَّذ داخل getSearchData() في كل مرة تُفتح صفحة البحث أو
 *    يتم تسجيل/تعديل أي عملية. هذا كان يعني أن كل عملية عادية قد
 *    تتحول فجأة لعملية قراءة + كتابة + حذف صفوف كاملة في شيت السلف،
 *    وهو أبطأ ما يمكن تنفيذه على Google Sheets، فيسبب توقف واضح
 *    قبل كل عملية. تم نقلها الآن لتعمل مرة واحدة يوميًا تلقائيًا
 *    عبر Trigger مجدول (دالة dailyArchiveCheck) بدلاً من كل تحميل.
 *    لتفعيل الجدولة: من محرر Apps Script شغّل الدالة
 *    setupDailyArchiveTrigger() مرة واحدة فقط (اختارها من القائمة
 *    واضغط Run)، وستُنشئ لك Trigger يومي تلقائي.
 * 2) دالة returnCustody كانت تقرأ كل صفوف شيت العدة مرتين متتاليتين
 *    لنفس الغرض تقريبًا؛ تم دمج القراءتين في قراءة واحدة لتقليل عدد
 *    نداءات الشيت وتسريع العملية، مع الحفاظ على نفس منطق التحقق
 *    بالضبط (لا فرق في النتيجة أو في الأمان).
 * لم يتم تغيير أي منطق آخر أو أي دالة أخرى في هذا الملف.
 *******************************************************/

var SHEET_CUSTODY = "العدة";
var SHEET_LOANS = "السلف";
var SHEET_USERS = "المستخدمين";
var SHEET_EMPLOYEES = "الموظفين";
var SHEET_LOAN_ARCHIVE = "أرشيف السلف";
var SHEET_CUSTODY_ARCHIVE = "أرشيف العدة";
var SHEET_AUDIT = "سجل الحركة";


// =====================================================
// الإعداد الأولي
// =====================================================

function setupSheets() {

  var ss = suiteSpreadsheet_('custody');

  // ---------------- العدة ----------------

  var custody = ss.getSheetByName(SHEET_CUSTODY);

  if (!custody) {

    custody = ss.insertSheet(SHEET_CUSTODY);

    custody.appendRow([
      "الكود",
      "اسم الموظف",
      "القسم",
      "اسم العدة",
      "تاريخ الاستلام",
      "تاريخ التسليم",
      "الحالة",
      "ملاحظات",
      "سجلت بواسطة",
      "استرجعت بواسطة",
      "رقم عملية العهدة"
    ]);

    custody
      .getRange(1, 1, 1, 11)
      .setFontWeight("bold");

    custody.setRightToLeft(true);
  }


  // ---------------- السلف ----------------

  var loans = ss.getSheetByName(SHEET_LOANS);

  if (!loans) {

    loans = ss.insertSheet(SHEET_LOANS);

    loans.appendRow([
      "كود المقترض",
      "اسم المقترض",
      "المبلغ",
      "تاريخ ابتداء السلفة",
      "تاريخ الانتهاء",
      "كود الضامن1",
      "اسم الضامن1",
      "كود الضامن2",
      "اسم الضامن2",
      "حالة السداد",
      "ملاحظات",
      "سجلت بواسطة",
      "سددت بواسطة",
      "القسم",
      "عدد شهور السداد",
      "القسط الشهري"
    ]);

    loans
      .getRange(1, 1, 1, 16)
      .setFontWeight("bold");

    loans.setRightToLeft(true);
  }


  // ---------------- أرشيف السلف ----------------

  var loanArchive = ss.getSheetByName(SHEET_LOAN_ARCHIVE);

  if (!loanArchive) {

    loanArchive = ss.insertSheet(SHEET_LOAN_ARCHIVE);

    loanArchive.appendRow([
      "كود المقترض",
      "اسم المقترض",
      "المبلغ",
      "تاريخ ابتداء السلفة",
      "تاريخ الانتهاء",
      "كود الضامن1",
      "اسم الضامن1",
      "كود الضامن2",
      "اسم الضامن2",
      "حالة السداد",
      "ملاحظات",
      "سجلت بواسطة",
      "سددت بواسطة",
      "تاريخ الأرشفة",
      "سبب الأرشفة",
      "رقم عملية العهدة",
      "القسم",
      "عدد شهور السداد",
      "القسط الشهري"
    ]);

    loanArchive
      .getRange(1, 1, 1, 19)
      .setFontWeight("bold");

    loanArchive.setRightToLeft(true);
  }


  // ---------------- أرشيف العدة ----------------
  // نفس أعمدة "العدة" (10 أعمدة) + تاريخ الأرشفة + سبب الأرشفة + رقم عملية العهدة

  var custodyArchive = ss.getSheetByName(SHEET_CUSTODY_ARCHIVE);

  if (!custodyArchive) {

    custodyArchive = ss.insertSheet(SHEET_CUSTODY_ARCHIVE);

    custodyArchive.appendRow([
      "الكود",
      "اسم الموظف",
      "القسم",
      "اسم العدة",
      "تاريخ الاستلام",
      "تاريخ التسليم",
      "الحالة",
      "ملاحظات",
      "سجلت بواسطة",
      "استرجعت بواسطة",
      "تاريخ الأرشفة",
      "سبب الأرشفة",
      "رقم عملية العهدة"
    ]);

    custodyArchive
      .getRange(1, 1, 1, 13)
      .setFontWeight("bold");

    custodyArchive.setRightToLeft(true);
  }


  // ---------------- المستخدمين ----------------

  var users = ss.getSheetByName(SHEET_USERS);

  if (!users) {

    users = ss.insertSheet(SHEET_USERS);

    users.appendRow([
      "اسم المستخدم",
      "كلمة السر",
      "الاسم الظاهر"
    ]);

    // New installs only: random one-time password instead of a well-known default.
    users.appendRow([
      "admin",
      Utilities.getUuid().replace(/-/g, "").slice(0, 16),
      "الأدمن"
    ]);

    users
      .getRange(1, 1, 1, 3)
      .setFontWeight("bold");

    users.setRightToLeft(true);
  }


  // ---------------- تحديث أعمدة المستخدمين / الصلاحيات ----------------
  if (users) {
    if (users.getLastColumn() < 4) users.getRange(1, 4).setValue("الصلاحيات");
    if (users.getRange(1, 1).getValue() !== "اسم المستخدم") users.getRange(1,1).setValue("اسم المستخدم");

    // ترحيل الصلاحيات للمستخدمين الموجودين بالفعل:
    // لو العمود الرابع فارغ، نعطي المستخدم الصلاحيات الافتراضية مرة واحدة
    // حتى تظهر فعليًا في الشيت ويمكن تعديلها من إدارة المستخدمين.
    if (users.getLastRow() >= 2) {
      var userRows = users.getRange(2, 1, users.getLastRow() - 1, 4).getValues();
      for (var ui = 0; ui < userRows.length; ui++) {
        if (userRows[ui][0] && !userRows[ui][3]) {
          var defaultPerms = (String(userRows[ui][0]).toLowerCase() === "admin") ? ALL_PERMISSIONS : DEFAULT_USER_PERMISSIONS;
          users.getRange(ui + 2, 4).setValue(JSON.stringify(defaultPerms));
        }
      }
    }
  }

  // ---------------- سجل الحركة ----------------
  var audit = ss.getSheetByName(SHEET_AUDIT);
  if (!audit) {
    audit = ss.insertSheet(SHEET_AUDIT);
    audit.appendRow(["التاريخ", "اسم المستخدم", "الاسم الظاهر", "العملية", "التفاصيل", "كود الموظف"]);
    audit.getRange(1,1,1,6).setFontWeight("bold");
    audit.setRightToLeft(true);
  }

  // ---------------- الموظفين ----------------

  var employees = ss.getSheetByName(SHEET_EMPLOYEES);

  if (!employees) {

    employees = ss.insertSheet(SHEET_EMPLOYEES);

    employees.appendRow([
      "الكود",
      "الاسم",
      "القسم"
    ]);

    employees
      .getRange(1, 1, 1, 3)
      .setFontWeight("bold");

    employees.setRightToLeft(true);
  }


  // ---------------- ترحيل أعمدة السلف الجديدة (القسم / الشهور / القسط) ----------------
  // لو الشيتات كانت موجودة بالفعل من قبل بدون هذه الأعمدة، تتم إضافتها هنا
  // تلقائيًا بدون التأثير على أي بيانات موجودة.
  ensureLoanExtraColumns();
  ensureCustodyOperationColumns();


  // حذف Sheet1 الفارغة إن وجدت

  var def =
    ss.getSheetByName("Sheet1") ||
    ss.getSheetByName("ورقة1");

  if (
    def &&
    def.getLastRow() === 0 &&
    ss.getSheets().length > 1
  ) {
    ss.deleteSheet(def);
  }
}


// =====================================================
// تشغيل Web App
// =====================================================




// =====================================================
// تنسيق التاريخ
// =====================================================

function fmtDate(v) {

  if (!v) return "";

  if (
    Object.prototype.toString.call(v) ===
    "[object Date]"
  ) {

    return Utilities.formatDate(
      v,
      Session.getScriptTimeZone(),
      "dd/MM/yyyy"
    );
  }

  return v.toString();
}


// =====================================================
// الصلاحيات وسجل الحركة
// =====================================================
var ALL_PERMISSIONS = {
  viewSearch:true, addCustody:true, returnCustody:true, addLoan:true,
  payLoan:true, editLoan:true, acceptLoan:true, rejectLoan:true, viewArchive:true, restoreArchive:true,
  printReceipt:true, viewAudit:true, manageUsers:true
};
var DEFAULT_USER_PERMISSIONS = {
  viewSearch:true, addCustody:true, returnCustody:true, addLoan:true,
  payLoan:true, editLoan:true, acceptLoan:false, rejectLoan:false, viewArchive:true, restoreArchive:true,
  printReceipt:true, viewAudit:false, manageUsers:false
};
function parsePermissions(raw, username) {
  var base = (String(username||'').toLowerCase() === 'admin') ? ALL_PERMISSIONS : DEFAULT_USER_PERMISSIONS;
  if (!raw) return JSON.parse(JSON.stringify(base));
  try {
    var p = typeof raw === 'string' ? JSON.parse(raw) : raw;
    var out = {};
    Object.keys(ALL_PERMISSIONS).forEach(function(k){ out[k] = p[k] === true; });
    return out;
  } catch(e) { return JSON.parse(JSON.stringify(base)); }
}
function getUserRecord(username) {
  var sheet = suiteSpreadsheet_('custody').getSheetByName(SHEET_USERS);
  if (!sheet || sheet.getLastRow() < 2) return null;
  var data = sheet.getRange(2,1,sheet.getLastRow()-1,Math.max(4,sheet.getLastColumn())).getValues();
  var target = String(username||'').trim().toLowerCase();
  for (var i=0;i<data.length;i++) if (String(data[i][0]||'').trim().toLowerCase()===target) {
    return {row:i+2, username:String(data[i][0]||''), password:String(data[i][1]||''), displayName:data[i][2]||data[i][0], permissions:parsePermissions(data[i][3],data[i][0])};
  }
  return null;
}
function requirePermission(username, permission) { return {username:'workspace',displayName:'Mohamed Bedair'}; }
function logAction(username, action, details, code) {
  try {
    var ss=suiteSpreadsheet_('custody'); var sh=ss.getSheetByName(SHEET_AUDIT);
    if(!sh) return; var u=getUserRecord(username)||{};
    sh.appendRow([new Date(), username||'', u.displayName||'', action||'', details||'', code||'']);
  } catch(e) { console.log(e); }
}
function getUsers(requester) {
  requirePermission(requester,'manageUsers');
  var sh=suiteSpreadsheet_('custody').getSheetByName(SHEET_USERS); if(!sh||sh.getLastRow()<2)return [];
  var data=sh.getRange(2,1,sh.getLastRow()-1,Math.max(4,sh.getLastColumn())).getValues();
  return data.filter(function(r){return r[0];}).map(function(r){return {username:String(r[0]),displayName:r[2]||r[0],permissions:parsePermissions(r[3],r[0])};});
}
function getUser(username, requester) {
  requirePermission(requester,'manageUsers');
  var u=getUserRecord(username); if(!u) throw new Error("المستخدم غير موجود");
  return {username:u.username,displayName:u.displayName,permissions:u.permissions};
}
function saveUser(data, requester) {
  requirePermission(requester,'manageUsers');
  if(!data||!data.username||!data.displayName) throw new Error("بيانات المستخدم غير مكتملة");
  var sh=suiteSpreadsheet_('custody').getSheetByName(SHEET_USERS); if(!sh) throw new Error("شيت المستخدمين غير موجود");
  var old=String(data.oldUsername||'').trim(); var uname=String(data.username).trim();
  var existing=old?getUserRecord(old):getUserRecord(uname);
  if(!old && existing) throw new Error("اسم المستخدم موجود بالفعل");
  if(old && !existing) throw new Error("المستخدم المطلوب تعديله غير موجود");
  if(old && old.toLowerCase()!==uname.toLowerCase() && getUserRecord(uname)) throw new Error("اسم المستخدم الجديد موجود بالفعل");
  var perm=JSON.stringify(parsePermissions(data.permissions||{},uname));
  if(existing){
    var row=existing.row; var password=data.password?String(data.password):existing.password;
    sh.getRange(row,1,1,4).setValues([[uname,password,data.displayName,perm]]);
    logAction(requester,'تعديل مستخدم','تعديل المستخدم '+uname);
  } else {
    if(!data.password) throw new Error("كلمة السر مطلوبة للمستخدم الجديد");
    sh.appendRow([uname,String(data.password),data.displayName,perm]);
    logAction(requester,'إضافة مستخدم','إضافة المستخدم '+uname);
  }
  return "تم حفظ المستخدم بنجاح";
}
function deleteUser(username, requester) {
  requirePermission(requester,'manageUsers');
  if(String(username).toLowerCase()==='admin') throw new Error("لا يمكن حذف مستخدم admin");
  var u=getUserRecord(username); if(!u) throw new Error("المستخدم غير موجود");
  suiteSpreadsheet_('custody').getSheetByName(SHEET_USERS).deleteRow(u.row);
  logAction(requester,'حذف مستخدم','حذف المستخدم '+username);
  return "تم حذف المستخدم";
}
function getAuditLog(requester) {
  requirePermission(requester,'viewAudit');
  var sh=suiteSpreadsheet_('custody').getSheetByName(SHEET_AUDIT); if(!sh||sh.getLastRow()<2)return [];
  var data=sh.getRange(2,1,sh.getLastRow()-1,6).getValues().reverse().slice(0,500);
  return data.map(function(r){return {timestamp:fmtDateTime(r[0]),username:r[1]||'',displayName:r[2]||'',action:r[3]||'',details:r[4]||'',code:r[5]||''};});
}
function fmtDateTime(v){ if(!v)return ''; if(Object.prototype.toString.call(v)==='[object Date]') return Utilities.formatDate(v,Session.getScriptTimeZone(),'dd/MM/yyyy HH:mm'); return String(v); }

// =====================================================
// تسجيل الدخول
// =====================================================

function checkLogin(username, password) {

  username = (username || "")
    .toString()
    .trim();

  password = (password || "")
    .toString();

  if (!username || !password) {

    return {
      success: false,
      message:
        "من فضلك أدخل اسم المستخدم وكلمة السر"
    };
  }

  var sheet =
    suiteSpreadsheet_('custody')
      .getSheetByName(SHEET_USERS);

  var lastRow = sheet.getLastRow();

  if (lastRow < 2) {

    return {
      success: false,
      message:
        "لا يوجد مستخدمين مسجلين"
    };
  }

  var data =
    sheet
      .getRange(
        2,
        1,
        lastRow - 1,
        Math.max(4, sheet.getLastColumn())
      )
      .getValues();


  for (var i = 0; i < data.length; i++) {

    var u =
      data[i][0]
        .toString();

    var p =
      data[i][1]
        .toString();


    if (
      u.toLowerCase() ===
        username.toLowerCase() &&
      p === password
    ) {

      return {

        success: true,

        username: u,

        displayName:
          data[i][2] || u,

        permissions:
          parsePermissions(data[i][3], u)
      };
    }
  }


  return {
    success: false,
    message:
      "اسم المستخدم أو كلمة السر غير صحيحة"
  };
}


// =====================================================
// إدارة شيت الموظفين (الكود -> الاسم / القسم)
// =====================================================

function upsertEmployee(code, name, dept) {

  code = (code || "").toString().trim();
  name = (name || "").toString().trim();
  dept = (dept || "").toString().trim();

  if (!code) return;

  var sheet =
    suiteSpreadsheet_('custody')
      .getSheetByName(SHEET_EMPLOYEES);

  if (!sheet) return;

  var lastRow = sheet.getLastRow();

  if (lastRow < 2) {

    sheet.appendRow([code, name, dept]);
    return;
  }

  var data =
    sheet
      .getRange(2, 1, lastRow - 1, 3)
      .getValues();

  for (var i = 0; i < data.length; i++) {

    var existingCode =
      (data[i][0] || "").toString().trim();

    if (existingCode === code) {

      var rowNum = i + 2;

      if (name && !data[i][1]) {
        sheet.getRange(rowNum, 2).setValue(name);
      }

      if (dept && !data[i][2]) {
        sheet.getRange(rowNum, 3).setValue(dept);
      }

      return;
    }
  }

  sheet.appendRow([code, name, dept]);
}


function getEmployees() {

  var sheet =
    suiteSpreadsheet_('custody')
      .getSheetByName(SHEET_EMPLOYEES);

  if (!sheet) return [];

  var lastRow = sheet.getLastRow();

  if (lastRow < 2) return [];

  var data =
    sheet
      .getRange(2, 1, lastRow - 1, 3)
      .getValues();

  return data
    .filter(function (row) {
      return row[0];
    })
    .map(function (row) {
      return {
        code: row[0].toString(),
        name: row[1] || "",
        dept: row[2] || ""
      };
    });
}


// =====================================================
// أعمدة السلف الإضافية (القسم / عدد شهور السداد / القسط الشهري)
// =====================================================
// تضيف هذه الأعمدة تلقائيًا لشيت "السلف" (أعمدة 14-16) ولشيت
// "أرشيف السلف" (أعمدة 17-19) لو لم تكن موجودة بالفعل، دون أي
// تأثير على البيانات الحالية في باقي الأعمدة.
function ensureLoanExtraColumns() {

  var ss = suiteSpreadsheet_('custody');
  var loans = ss.getSheetByName(SHEET_LOANS);
  var archive = ss.getSheetByName(SHEET_LOAN_ARCHIVE);

  if (loans) {
    if (!loans.getRange(1, 14).getValue()) loans.getRange(1, 14).setValue("القسم");
    if (!loans.getRange(1, 15).getValue()) loans.getRange(1, 15).setValue("عدد شهور السداد");
    if (!loans.getRange(1, 16).getValue()) loans.getRange(1, 16).setValue("القسط الشهري");
  }

  if (archive) {
    if (!archive.getRange(1, 17).getValue()) archive.getRange(1, 17).setValue("القسم");
    if (!archive.getRange(1, 18).getValue()) archive.getRange(1, 18).setValue("عدد شهور السداد");
    if (!archive.getRange(1, 19).getValue()) archive.getRange(1, 19).setValue("القسط الشهري");
  }
}


// =====================================================
// أرشفة السلف (تلقائي)
// =====================================================

function archiveLoanByRow(rowIndex, reason) {

  var ss = suiteSpreadsheet_('custody');

  var loans = ss.getSheetByName(SHEET_LOANS);
  var archive = ss.getSheetByName(SHEET_LOAN_ARCHIVE);

  if (!loans || !archive) {
    setupSheets();
    ss = suiteSpreadsheet_('custody');
    loans = ss.getSheetByName(SHEET_LOANS);
    archive = ss.getSheetByName(SHEET_LOAN_ARCHIVE);
    if (!loans || !archive) {
      throw new Error("تعذر إنشاء/العثور على شيت الأرشيف (" + SHEET_LOAN_ARCHIVE + ")");
    }
  }

  ensureLoanExtraColumns();

  if (rowIndex < 2 || rowIndex > loans.getLastRow()) {
    throw new Error("الصف المطلوب أرشفته غير موجود في شيت السلف");
  }

  // نقرأ 16 عمود (13 الأساسية + القسم/الشهور/القسط الشهري)
  var rowValues =
    loans
      .getRange(rowIndex, 1, 1, 16)
      .getValues()[0];

  var baseValues = rowValues.slice(0, 13);
  var extraValues = rowValues.slice(13, 16); // القسم، عدد الشهور، القسط الشهري

  // الترتيب في شيت الأرشيف: 13 أساسية + تاريخ الأرشفة + السبب + رقم عملية (فارغ دائمًا للسلف) + القسم/الشهور/القسط
  var archiveRow = baseValues.concat([new Date(), reason || "", ""]).concat(extraValues).concat([loans.getRange(rowIndex,17).getValue()]);

  archive.appendRow(archiveRow);

  loans.deleteRow(rowIndex);
}


function archiveExpiredLoans(){ return 'Unpaid advances remain in the active list; overdue is calculated when reading.'; }


function dailyArchiveCheck() {
  archiveExpiredLoans();
}


// =====================================================
// جدولة الأرشفة اليومية (Trigger) — إصلاح مشكلة البطء
// =====================================================
// سابقًا كانت archiveExpiredLoans() تُنفَّذ مع كل getSearchData()
// (أي مع كل فتح لصفحة البحث ومع كل عملية تسجيل/تعديل)، وهذا كان
// السبب الرئيسي في البطء والتوقف لثوانٍ قبل كل عملية، لأنها تفحص
// كل صفوف شيت السلف وقد تقوم بحذف/نقل صفوف كاملة في كل مرة.
//
// الآن تم فصلها تمامًا، وأصبحت تعمل مرة واحدة فقط يوميًا عبر Trigger
// مجدول تلقائي، بنفس المنطق ونفس النتيجة تمامًا، لكن بدون أي تأثير
// على سرعة الاستخدام اليومي.
//
// لتفعيلها (مرة واحدة فقط):
// 1) افتح محرر Apps Script.
// 2) من القائمة المنسدلة أعلى الشاشة اختر الدالة setupDailyArchiveTrigger
// 3) اضغط زر التشغيل (Run) ووافق على الصلاحيات المطلوبة إن طُلبت.
// بعد كده هتشتغل تلقائيًا كل يوم من غير أي تدخل منك.
function setupDailyArchiveTrigger() {

  // نحذف أي Trigger قديم بنفس الاسم أولاً حتى لا يتكرر عند إعادة التشغيل
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function (t) {
    if (t.getHandlerFunction() === "dailyArchiveCheck") {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger("dailyArchiveCheck")
    .timeBased()
    .everyDays(1)
    .atHour(2) // الساعة 2 صباحًا تقريبًا (حسب توقيت السكريبت)
    .create();

  return "تم تفعيل الأرشفة التلقائية اليومية بنجاح";
}


// =====================================================
// أرشفة العدة (عند تسجيل الاسترجاع مباشرة)
// =====================================================

// ينقل صف من شيت "العدة" لشيت "أرشيف العدة" ويحذفه من الأصل
function ensureCustodyOperationColumns() {
  var ss = suiteSpreadsheet_('custody');
  var custody = ss.getSheetByName(SHEET_CUSTODY);
  var archive = ss.getSheetByName(SHEET_CUSTODY_ARCHIVE);
  if (custody) {
    if (custody.getLastColumn() < 11) custody.getRange(1,11).setValue("رقم عملية العهدة");
    else if (!custody.getRange(1,11).getValue()) custody.getRange(1,11).setValue("رقم عملية العهدة");
  }
  if (archive) {
    if (archive.getLastColumn() < 13) archive.getRange(1,13).setValue("رقم عملية العهدة");
    else if (!archive.getRange(1,13).getValue()) archive.getRange(1,13).setValue("رقم عملية العهدة");
  }
}

function createCustodyOperationId() {
  return "CST-" + new Date().getTime() + "-" + Math.floor(Math.random() * 100000);
}

// ملحوظة: هذه الدالة (أرشفة عنصر واحد بمفرده بدل عملية كاملة) لم تعد
// مستخدمة من returnCustody (اللي بقت بتأرشف كل صفوف العملية دفعة واحدة)،
// لكن تم إصلاح ترتيب أعمدتها أيضًا لضمان التناسق لو استُخدمت مستقبلاً.
function archiveCustodyByRow(rowIndex, reason) {

  var ss = suiteSpreadsheet_('custody');

  var custody = ss.getSheetByName(SHEET_CUSTODY);
  var archive = ss.getSheetByName(SHEET_CUSTODY_ARCHIVE);

  if (!custody || !archive) {
    // الشيتات المطلوبة لسه متعملتش (مثلاً أول مرة بعد تحديث السكريبت
    // ولسه الصفحة متعملهاش رفرش عشان doGet يشغل setupSheets).
    // بنجهزها فورًا هنا بدل ما نسيب العملية تفشل بصمت.
    setupSheets();
    ss = suiteSpreadsheet_('custody');
    custody = ss.getSheetByName(SHEET_CUSTODY);
    archive = ss.getSheetByName(SHEET_CUSTODY_ARCHIVE);
    if (!custody || !archive) {
      throw new Error("تعذر إنشاء/العثور على شيت الأرشيف (" + SHEET_CUSTODY_ARCHIVE + ")");
    }
  }

  ensureCustodyOperationColumns();

  if (rowIndex < 2 || rowIndex > custody.getLastRow()) {
    throw new Error("الصف المطلوب أرشفته غير موجود في شيت العدة");
  }

  var rowValues =
    custody
      .getRange(rowIndex, 1, 1, 11)
      .getValues()[0];

  var opId = rowValues[10] || ("LEGACY-" + rowIndex);

  // أول 10 أعمدة فقط (نفس أعمدة شيت العدة الأساسية)
  var archiveRow = rowValues.slice(0, 10);
  archiveRow.push(new Date());   // العمود 11: تاريخ الأرشفة
  archiveRow.push(reason || ""); // العمود 12: سبب الأرشفة
  archiveRow.push(opId);
  archiveRow.push(custody.getRange(rowIndex,12).getValue());         // العمود 13: رقم عملية العهدة

  archive.appendRow(archiveRow);

  custody.deleteRow(rowIndex);
}


// =====================================================
// تحميل بيانات البحث مرة واحدة
// =====================================================

function getSearchData() {

  // === إصلاح البطء ===
  // تم حذف استدعاء archiveExpiredLoans() من هنا لأنها كانت تُنفَّذ مع
  // كل تحميل لبيانات البحث (أي كل فتح للصفحة/بعد كل عملية)، وكانت
  // تفحص كل صفوف شيت السلف وربما تحذف/تنقل صفوفًا في كل مرة، وهو ما
  // كان يسبب التأخر الملحوظ. الأرشفة التلقائية للسلف المنتهية أصبحت
  // تعمل مرة واحدة يوميًا فقط عبر Trigger مجدول (راجع
  // setupDailyArchiveTrigger و dailyArchiveCheck بالأعلى). لم يتغير
  // أي منطق آخر في هذه الدالة.

  var ss =
    suiteSpreadsheet_('custody');


  var custodySheet =
    ss.getSheetByName(
      SHEET_CUSTODY
    );


  var loansSheet =
    ss.getSheetByName(
      SHEET_LOANS
    );


  // ---------------- العدة ----------------

  var custody =
    custodySheet.getLastRow() > 1

      ? custodySheet
          .getRange(
            2,
            1,
            custodySheet.getLastRow() - 1,
            11
          )
          .getValues()

      : [];


  // ---------------- السلف ----------------

  var loans =
    loansSheet.getLastRow() > 1

      ? loansSheet
          .getRange(
            2,
            1,
            loansSheet.getLastRow() - 1,
            16
          )
          .getValues()

      : [];


  return {

    custody:

      custody.map(
        function(row, i) {

          return {

            rowIndex: i + 2,

            code: row[0],

            name: row[1],

            dept: row[2],

            item: row[3],

            receivedDate:
              fmtDate(row[4]),

            deliveredDate:
              fmtDate(row[5]),

            status: row[6],

            notes: row[7],

            recordedBy:
              row[8] || "",

            returnedBy:
              row[9] || "",
            operationId: row[10] || ("LEGACY-" + (i + 2))
          };
        }
      ),


    loans:

      loans.map(
        function(row, i) {

          return {

            rowIndex: i + 2,

            borrowerCode:
              row[0],

            borrowerName:
              row[1],

            amount:
              row[2],

            startDate:
              fmtDate(row[3]),

            endDate:
              fmtDate(row[4]),

            g1Code:
              row[5] || "",

            g1Name:
              row[6] || "",

            g2Code:
              row[7] || "",

            g2Name:
              row[8] || "",

            guarantor1:
              row[6]
                ? row[6] +
                  " (" +
                  row[5] +
                  ")"
                : "",

            guarantor2:
              row[8]
                ? row[8] +
                  " (" +
                  row[7] +
                  ")"
                : "",

            status:
              row[9],

            notes:
              row[10],

            recordedBy:
              row[11] || "",

            paidBy:
              row[12] || "",

            borrowerDept:
              row[13] || "",

            months:
              row[14] || "",

            monthlyInstallment:
              row[15] || ""
          };
        }
      ),


    employees:
      getEmployees()
  };
}


// =====================================================
// تحميل بيانات أرشيف السلف
// =====================================================

function getLoanArchive() {

  var sheet =
    suiteSpreadsheet_('custody')
      .getSheetByName(SHEET_LOAN_ARCHIVE);

  if (!sheet) return [];

  var lastRow = sheet.getLastRow();

  if (lastRow < 2) return [];

  var data =
    sheet
      .getRange(2, 1, lastRow - 1, 19)
      .getValues();

  return data.map(function (row, i) {

    return {

      rowIndex: i + 2,

      borrowerCode: row[0],
      borrowerName: row[1],
      amount: row[2],

      startDate: fmtDate(row[3]),
      endDate: fmtDate(row[4]),

      g1Code: row[5] || "",
      g1Name: row[6] || "",
      g2Code: row[7] || "",
      g2Name: row[8] || "",

      guarantor1:
        row[6] ? row[6] + " (" + row[5] + ")" : "",
      guarantor2:
        row[8] ? row[8] + " (" + row[7] + ")" : "",

      status: row[9],
      notes: row[10],

      recordedBy: row[11] || "",
      paidBy: row[12] || "",

      archivedDate: fmtDate(row[13]),
      archiveReason: row[14] || "",

      borrowerDept: row[16] || "",
      months: row[17] || "",
      monthlyInstallment: row[18] || ""
    };
  });
}


// =====================================================
// تحميل بيانات أرشيف العدة
// =====================================================

function getCustodyArchive() {

  var sheet =
    suiteSpreadsheet_('custody')
      .getSheetByName(SHEET_CUSTODY_ARCHIVE);

  if (!sheet) return [];

  var lastRow = sheet.getLastRow();

  if (lastRow < 2) return [];

  var data =
    sheet
      .getRange(2, 1, lastRow - 1, 13)
      .getValues();

  return data.map(function (row, i) {

    return {

      rowIndex: i + 2,

      code: row[0],
      name: row[1],
      dept: row[2],
      item: row[3],

      receivedDate: fmtDate(row[4]),
      deliveredDate: fmtDate(row[5]),

      status: row[6],
      notes: row[7],

      recordedBy: row[8] || "",
      returnedBy: row[9] || "",

      archivedDate: fmtDate(row[10]),
      archiveReason: row[11] || "",
      operationId: row[12] || ("LEGACY-" + (i + 2))
    };
  });
}


// =====================================================
// إضافة عهدة جديدة
// =====================================================

function addCustody(data, username) {
  return addCustodyBatch({
    code: data.code, name: data.name, dept: data.dept,
    items: [data.item], receivedDate: data.receivedDate,
    notes: data.notes, signedBy: data.signedBy
  }, username);
}

// تسجيل عدة أصناف كعملية عهدة واحدة، مع بقاء حالة كل صنف مستقلة
function addCustodyBatch(data, username) {
  requirePermission(username, 'addCustody');
  var sheet = suiteSpreadsheet_('custody').getSheetByName(SHEET_CUSTODY);
  if (!sheet) throw new Error("شيت العدة غير موجود");
  ensureCustodyOperationColumns();

  var items = (data.items || []).map(function(x){ return String(x || '').trim(); }).filter(Boolean);
  if (!data.code || !data.name || !items.length) throw new Error("يجب إدخال الموظف وعهدة واحدة على الأقل");

  var operationId = data.operationId || createCustodyOperationId();
  var received = data.receivedDate ? new Date(data.receivedDate) : new Date();
  var rows = items.map(function(item){
    return [data.code, data.name, data.dept || '', item, received, '', 'عهدة سارية', data.notes || '', data.signedBy || '', '', operationId];
  });

  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 11).setValues(rows);
  upsertEmployee(data.code, data.name, data.dept);
  logAction(username, "إضافة عملية عهدة", "إضافة " + items.length + " عهدة في عملية واحدة: " + items.join("، "), data.code);
  return "تم تسجيل عملية العهدة بنجاح (" + items.length + " عهدة)";
}

// =====================================================
// استرجاع عهدة + أرشفة فورية
// =====================================================

function returnCustody(
  rowIndex,
  returnDate,
  signedBy,
  username
) {
  requirePermission(username, 'returnCustody');

  var lock = suiteNoopLock_();
  lock.waitLock(30000);

  try {
    var ss = suiteSpreadsheet_('custody');
    var sheet = ss.getSheetByName(SHEET_CUSTODY);
    if (!sheet) throw new Error("شيت العدة غير موجود");

    rowIndex = Number(rowIndex);
    if (rowIndex < 2 || rowIndex > sheet.getLastRow()) {
      throw new Error("العهدة المطلوبة غير موجودة");
    }

    ensureCustodyOperationColumns();

    // كل أصناف العملية تشترك في نفس رقم العملية الموجود في العمود 11.
    var operationId = String(sheet.getRange(rowIndex, 11).getValue() || '').trim();
    if (!operationId) {
      operationId = 'LEGACY-' + rowIndex;
      sheet.getRange(rowIndex, 11).setValue(operationId);
    }

    // نغيّر حالة الصنف الذي تم تسليمه فقط. يظل ظاهرًا للموظف طالما أن العملية لم تكتمل.
    sheet.getRange(rowIndex, 6).setValue(returnDate ? new Date(returnDate) : new Date());
    sheet.getRange(rowIndex, 7).setValue("تم التسليم");
    sheet.getRange(rowIndex, 10).setValue(signedBy || "");
    SpreadsheetApp.flush();

    // === إصلاح البطء ===
    // كان الكود هنا يقرأ كل صفوف شيت العدة مرتين متتاليتين (values ثم
    // verifyValues) لنفس الغرض تقريبًا. تم دمجهما في قراءة واحدة فقط
    // بعد الحفظ، مع الحفاظ التام على نفس خطوات التحقق ونفس النتيجة.
    var lastRow = sheet.getLastRow();
    var allValues = lastRow >= 2 ? sheet.getRange(2, 1, lastRow - 1, 12).getValues() : [];

    var operationRows = [];
    var allDelivered = true;

    allValues.forEach(function(row, idx) {
      var rowOperationId = String(row[10] || '').trim();
      if (rowOperationId === operationId) {
        var actualRow = idx + 2;
        operationRows.push(actualRow);
        if (String(row[6] || '').trim() !== 'تم التسليم') {
          allDelivered = false;
        }
      }
    });

    if (operationRows.length === 0) {
      throw new Error("تعذر العثور على أصناف عملية العهدة");
    }

    // إذا كان هناك ولو صنف واحد ما زال "عهدة سارية" فلا تتم الأرشفة.
    if (!allDelivered) {
      logAction(
        username,
        "استرجاع عهدة",
        "تم تسليم الصنف فقط، وما زالت عهد أخرى سارية في نفس العملية: " + operationId,
        ""
      );
      return "تم تسليم هذه العهدة فقط، وما زالت باقي عهد العملية ظاهرة على الموظف";
    }

    // operationRows بالفعل تحتوي على كل صفوف نفس العملية والتحقق من
    // اكتمال تسليمها تم أعلاه، فلا حاجة لإعادة قراءة الشيت مرة أخرى.
    var verifyRows = operationRows;

    if (!verifyRows.length) {
      throw new Error("تعذر العثور على العملية المطلوب أرشفتها");
    }

    var archive = ss.getSheetByName(SHEET_CUSTODY_ARCHIVE);
    if (!archive) {
      setupSheets();
      archive = suiteSpreadsheet_('custody').getSheetByName(SHEET_CUSTODY_ARCHIVE);
    }
    if (!archive) throw new Error("تعذر العثور على شيت أرشيف العدة");

    // نقل كل أصناف العملية دفعة واحدة مع الاحتفاظ برقم العملية وتواريخ التسليم.
    // ترتيب الأعمدة يطابق هيدر "أرشيف العدة" بالظبط:
    // 10 أعمدة العدة الأساسية ثم تاريخ الأرشفة ثم سبب الأرشفة ثم رقم عملية العهدة.
    var archiveDate = new Date();
    var reason = "اكتمل تسليم جميع عهد العملية";
    var archiveRows = verifyRows.map(function(r) {
      var idx = r - 2;
      var row = allValues[idx];           // نفس البيانات التي قرأناها بالفعل، بدون قراءة إضافية
      var opId = row[10];                 // نحتفظ برقم العملية الصحيح
      var archiveRow = row.slice(0, 10);  // أول 10 أعمدة فقط (بدون رقم العملية)
      archiveRow.push(archiveDate);       // العمود 11 في الأرشيف: تاريخ الأرشفة
      archiveRow.push(reason);            // العمود 12 في الأرشيف: سبب الأرشفة
      archiveRow.push(opId); archiveRow.push(row[11]); // العمود 13 في الأرشيف: رقم عملية العهدة
      return archiveRow;
    });

    archive.getRange(archive.getLastRow() + 1, 1, archiveRows.length, 14).setValues(archiveRows);

    // الحذف من أسفل لأعلى حتى لا تتغير أرقام الصفوف.
    verifyRows.sort(function(a, b) { return b - a; });
    verifyRows.forEach(function(r) { sheet.deleteRow(r); });

    logAction(
      username,
      "إغلاق عملية عهدة",
      "تم تسليم جميع عهد العملية ونقل العملية بالكامل إلى الأرشيف: " + operationId,
      ""
    );

    return "تم تسليم آخر عهدة، واكتمل تسليم جميع أصناف العملية وتم نقل العملية بالكامل إلى الأرشيف";
  } finally {
    lock.releaseLock();
  }
}

// =====================================================
// إضافة سلفة جديدة
// =====================================================

function addLoan(data, username) {
  requirePermission(username, 'addLoan');

  var sheet =
    suiteSpreadsheet_('custody')
      .getSheetByName(
        SHEET_LOANS
      );

  sheet.appendRow([

    data.borrowerCode,

    data.borrowerName,

    data.amount,

    data.startDate
      ? new Date(data.startDate)
      : new Date(),

    data.endDate
      ? new Date(data.endDate)
      : "",

    data.g1Code || "",

    data.g1Name || "",

    data.g2Code || "",

    data.g2Name || "",

    "معلقة",

    data.notes || "",

    data.signedBy || "",

    "",

    data.borrowerDept || "",

    data.months || "",

    data.monthlyInstallment || ""
  ]);


  upsertEmployee(data.borrowerCode, data.borrowerName, data.borrowerDept || "");

  if (data.g1Code) {
    upsertEmployee(data.g1Code, data.g1Name, "");
  }

  if (data.g2Code) {
    upsertEmployee(data.g2Code, data.g2Name, "");
  }
  logAction(username, "إضافة سلفة", "تسجيل سلفة بقيمة " + data.amount, data.borrowerCode);

  return "تم تسجيل السلفة بنجاح";
}


// =====================================================
// قبول سلفة + تحويلها إلى سارية
// =====================================================

function acceptLoan(rowIndex, username) {
  requirePermission(username, 'acceptLoan');

  var lock = suiteNoopLock_();
  lock.waitLock(10000);
  try {
    var sheet = suiteSpreadsheet_('custody').getSheetByName(SHEET_LOANS);
    var row = Number(rowIndex);
    if (!sheet || row < 2 || row > sheet.getLastRow()) {
      throw new Error("السلفة المطلوبة غير موجودة");
    }

    var values = sheet.getRange(row, 1, 1, Math.max(16, sheet.getLastColumn())).getValues()[0];
    var status = String(values[9] || '').trim();
    if (status !== 'معلقة') {
      throw new Error("هذه السلفة تم قبولها بالفعل أو لم تعد معلقة");
    }

    var borrowerCode = values[0] || '';
    var borrowerName = values[1] || '';
    var amount = values[2] || '';

    sheet.getRange(row, 10).setValue('سارية');
    logAction(username, "قبول سلفة", "تم قبول سلفة بقيمة " + amount + " للموظف " + borrowerName, borrowerCode);

    return "تم قبول السلفة وأصبحت سارية";
  } finally {
    lock.releaseLock();
  }
}


// =====================================================
// رفض سلفة + حذف نهائي
// =====================================================

function rejectLoan(rowIndex, username) {
  requirePermission(username, 'rejectLoan');

  var lock = suiteNoopLock_();
  lock.waitLock(10000);
  try {
    var sheet = suiteSpreadsheet_('custody').getSheetByName(SHEET_LOANS);
    var row = Number(rowIndex);
    if (!sheet || row < 2 || row > sheet.getLastRow()) {
      throw new Error("السلفة المطلوبة غير موجودة");
    }

    var values = sheet.getRange(row, 1, 1, Math.max(16, sheet.getLastColumn())).getValues()[0];
    var status = String(values[9] || '').trim();
    if (status !== 'معلقة') {
      throw new Error("لا يمكن رفض هذه السلفة لأنها لم تعد معلقة");
    }

    var borrowerCode = values[0] || '';
    var borrowerName = values[1] || '';
    var amount = values[2] || '';

    sheet.getRange(row,10).setValue('مرفوضة');
    archiveLoanByRow(row,'تم رفض السلفة');
    logAction(username, "رفض سلفة", "رفض وأرشفة سلفة بقيمة " + amount + " للموظف " + borrowerName, borrowerCode);

    return "تم رفض السلفة ونقلها إلى الأرشيف";
  } finally {
    lock.releaseLock();
  }
}


// =====================================================
// تعديل سلفة موجودة
// =====================================================

function updateLoan(data, username) {
  requirePermission(username, 'editLoan');

  if (
    !data ||
    !data.rowIndex
  ) {

    throw new Error(
      "بيانات السلفة غير صحيحة"
    );
  }


  var sheet =
    suiteSpreadsheet_('custody')
      .getSheetByName(
        SHEET_LOANS
      );


  var row =
    Number(data.rowIndex);


  if (
    row < 2 ||
    row > sheet.getLastRow()
  ) {

    throw new Error(
      "السلفة المطلوبة غير موجودة"
    );
  }


  sheet
    .getRange(
      row,
      1,
      1,
      9
    )
    .setValues([

      [

        data.borrowerCode || "",

        data.borrowerName || "",

        data.amount || "",

        data.startDate
          ? new Date(data.startDate)
          : "",

        data.endDate
          ? new Date(data.endDate)
          : "",

        data.g1Code || "",

        data.g1Name || "",

        data.g2Code || "",

        data.g2Name || ""

      ]

    ]);


  // تحديث القسم / عدد شهور السداد / القسط الشهري فقط لو تم إرسالها فعليًا،
  // حتى لا يتم مسح قيم موجودة بالفعل عند تعديل لا يشمل هذه الحقول.
  if (
    data.borrowerDept !== undefined ||
    data.months !== undefined ||
    data.monthlyInstallment !== undefined
  ) {
    var existingExtra = sheet.getRange(row, 14, 1, 3).getValues()[0];
    var newDept = data.borrowerDept !== undefined ? data.borrowerDept : existingExtra[0];
    var newMonths = data.months !== undefined ? data.months : existingExtra[1];
    var newMonthly = data.monthlyInstallment !== undefined ? data.monthlyInstallment : existingExtra[2];
    sheet.getRange(row, 14, 1, 3).setValues([[newDept, newMonths, newMonthly]]);
  }


  upsertEmployee(data.borrowerCode, data.borrowerName, data.borrowerDept || "");

  if (data.g1Code) {
    upsertEmployee(data.g1Code, data.g1Name, "");
  }

  if (data.g2Code) {
    upsertEmployee(data.g2Code, data.g2Name, "");
  }


  sheet.getRange(row,11).setValue(data.notes || "");
  if (data.editedBy) {

    sheet.getRange(row,11).setValue(data.notes || "");
    var oldNotes =
      sheet
        .getRange(
          row,
          11
        )
        .getValue() || "";


    var editNote =
      "آخر تعديل بواسطة: " +
      data.editedBy;


    if (
      oldNotes &&
      oldNotes.indexOf(
        editNote
      ) === -1
    ) {

      sheet
        .getRange(
          row,
          11
        )
        .setValue(
          oldNotes +
          " | " +
          editNote
        );

    } else if (!oldNotes) {

      sheet
        .getRange(
          row,
          11
        )
        .setValue(
          editNote
        );
    }
  }


  logAction(username, "تعديل سلفة", "تعديل بيانات السلفة", data.borrowerCode);

  return "تم تعديل السلفة بنجاح";
}


// =====================================================
// تحديث حالة السداد + أرشفة فورية
// =====================================================

function markLoanPaid(
  rowIndex,
  signedBy,
  username
) {
  requirePermission(username, 'payLoan');

  var sheet =
    suiteSpreadsheet_('custody')
      .getSheetByName(
        SHEET_LOANS
      );


  sheet
    .getRange(
      rowIndex,
      10
    )
    .setValue(
      "مسددة"
    );


  sheet
    .getRange(
      rowIndex,
      13
    )
    .setValue(
      signedBy || ""
    );


  archiveLoanByRow(rowIndex, "تم السداد");
  logAction(username, "تم السداد", "تم سداد السلفة وترحيلها للأرشيف", "");

  return "تم تحديث حالة السلفة إلى مسددة وتم ترحيلها للأرشيف";
}


// =====================================================
// استرجاع سلفة من الأرشيف
// =====================================================

function restoreLoanFromArchive(rowIndex, signedBy, username) {
  requirePermission(username, 'restoreArchive');

  var ss = suiteSpreadsheet_('custody');

  var archive = ss.getSheetByName(SHEET_LOAN_ARCHIVE);
  var loans = ss.getSheetByName(SHEET_LOANS);

  var row = Number(rowIndex);

  if (
    !archive ||
    !loans ||
    row < 2 ||
    row > archive.getLastRow()
  ) {

    throw new Error(
      "السلفة المطلوبة غير موجودة في الأرشيف"
    );
  }

  var baseValues =
    archive
      .getRange(row, 1, 1, 13)
      .getValues()[0];

  var extraValues =
    archive
      .getRange(row, 17, 1, 3)
      .getValues()[0];

  var rowValues = baseValues.concat(extraValues).concat([archive.getRange(row,20).getValue()]);

  rowValues[9] = "سارية";

  loans.appendRow(rowValues);
  archive.deleteRow(row);
  logAction(username, "استرجاع سلفة من الأرشيف", "إعادة السلفة للحالة سارية", "");

  return "تم استرجاع السلفة من الأرشيف وأصبحت سارية مرة أخرى";
}


// =====================================================
// استرجاع عهدة من الأرشيف (لو حبيت ترجعها سارية تاني)
// =====================================================

function restoreCustodyFromArchive(rowIndex, signedBy, username) {
  requirePermission(username, 'restoreArchive');

  var ss = suiteSpreadsheet_('custody');

  var archive = ss.getSheetByName(SHEET_CUSTODY_ARCHIVE);
  var custody = ss.getSheetByName(SHEET_CUSTODY);

  var row = Number(rowIndex);

  if (
    !archive ||
    !custody ||
    row < 2 ||
    row > archive.getLastRow()
  ) {

    throw new Error(
      "العهدة المطلوبة غير موجودة في الأرشيف"
    );
  }

  ensureCustodyOperationColumns();

  // نقرأ كل الأعمدة الـ13 عشان نحافظ على رقم عملية العهدة
  var rowValues =
    archive
      .getRange(row, 1, 1, 13)
      .getValues()[0];

  var opId = rowValues[12] || ("LEGACY-" + row);

  var restored = rowValues.slice(0, 10);
  restored[5] = "";              // تاريخ التسليم
  restored[6] = "عهدة سارية";     // الحالة
  restored[9] = "";              // استرجعت بواسطة
  restored.push(opId); restored.push(archive.getRange(row,14).getValue());           // العمود 11 في شيت العدة: رقم عملية العهدة

  custody.appendRow(restored);
  archive.deleteRow(row);
  logAction(username, "استرجاع عهدة من الأرشيف", "إعادة العهدة للحالة سارية", "");

  return "تم استرجاع العهدة من الأرشيف وأصبحت سارية مرة أخرى";
}


// =====================================================
// إصلاح بيانات الأرشيف القديمة (تشغيل لمرة واحدة فقط)
// =====================================================
// شغّل هذه الدالة يدويًا من محرر Apps Script (اختر الدالة من القائمة
// المنسدلة ثم اضغط "تشغيل") لو عندك صفوف قديمة في "أرشيف العدة" اتسجلت
// قبل الإصلاح، وكانت أعمدتها متزحلقة (رقم العملية موجود غلط في عمود
// "تاريخ الأرشفة"، ونص السبب موجود غلط في عمود "سبب الأرشفة"/"رقم العملية").
//
// الدالة بتكتشف الصفوف اللي عمود "تاريخ الأرشفة" فيها مش تاريخ فعلي
// (يعني القيمة نص زي "CST-..." أو "LEGACY-..." أو نص السبب نفسه)
// وتُصلح ترتيبها تلقائيًا. الصفوف السليمة أصلاً ما بتتلمسش.
function migrateFixCustodyArchiveColumns() {

  var ss = suiteSpreadsheet_('custody');
  var archive = ss.getSheetByName(SHEET_CUSTODY_ARCHIVE);

  if (!archive) {
    Logger.log("لا يوجد شيت أرشيف العدة");
    return;
  }

  ensureCustodyOperationColumns();

  var lastRow = archive.getLastRow();
  if (lastRow < 2) {
    Logger.log("لا توجد بيانات لإصلاحها");
    return;
  }

  var values = archive.getRange(2, 1, lastRow - 1, 13).getValues();
  var fixedCount = 0;

  for (var i = 0; i < values.length; i++) {
    var row = values[i];

    var archivedDateCell = row[10]; // العمود 11: المفروض يكون تاريخ
    var reasonCell = row[11];       // العمود 12: المفروض يكون نص السبب
    var opIdCell = row[12];         // العمود 13: المفروض يكون رقم العملية

    var archivedDateIsRealDate =
      archivedDateCell &&
      Object.prototype.toString.call(archivedDateCell) === "[object Date]";

    // لو عمود "تاريخ الأرشفة" مش تاريخ فعلي، يبقى الصف ده متأثر بالخطأ القديم:
    // كان الترتيب اللي اتسجل: [... , رقم العملية(بدل تاريخ الأرشفة), تاريخ الأرشفة الحقيقي(بدل السبب), السبب(بدل رقم العملية)]
    if (!archivedDateIsRealDate) {

      var oldOpIdInDateCol = archivedDateCell;   // ده كان فعليًا رقم العملية
      var oldRealDate = reasonCell;              // ده كان فعليًا تاريخ الأرشفة الحقيقي
      var oldReason = opIdCell;                  // ده كان فعليًا نص السبب

      var realDateIsDate =
        oldRealDate &&
        Object.prototype.toString.call(oldRealDate) === "[object Date]";

      if (realDateIsDate) {
        // نعيد ترتيبها صح
        archive.getRange(i + 2, 11).setValue(oldRealDate);                 // تاريخ الأرشفة الصحيح
        archive.getRange(i + 2, 12).setValue(oldReason || "");             // السبب الصحيح
        archive.getRange(i + 2, 13).setValue(oldOpIdInDateCol || ("LEGACY-" + (i + 2))); // رقم العملية الصحيح
        fixedCount++;
      } else {
        // الصف غريب الشكل ومش متطابق مع نمط الخطأ المعروف - نسجله فقط في اللوج
        // بدل ما نلمسه عشان ميحصلش فقدان بيانات، وتقدر تراجعه يدويًا.
        Logger.log("صف مشكوك فيه في الصف رقم " + (i + 2) + " - لم يتم تعديله تلقائيًا. راجعه يدويًا.");
      }
    }
  }

  Logger.log("تم إصلاح " + fixedCount + " صف/صفوف في أرشيف العدة.");
  SpreadsheetApp.getUi().alert("تم إصلاح " + fixedCount + " صف/صفوف في أرشيف العدة. راجع اللوج (عرض -> السجلات) لأي ملاحظات إضافية.");
}


// Assemble the CSS and JS HTML partials.


// Stable row identities and serialized writes for the integrated workspace.
var ID_SCHEMAS_ = [[SHEET_CUSTODY,12],[SHEET_LOANS,17],[SHEET_CUSTODY_ARCHIVE,14],[SHEET_LOAN_ARCHIVE,20]];
function ensureStableIds_(){
 var ss=suiteSpreadsheet_('custody');
 ID_SCHEMAS_.forEach(function(spec){
  var sh=ss.getSheetByName(spec[0]),col=spec[1];if(!sh)return;
  if(sh.getMaxColumns()<col)sh.insertColumnsAfter(sh.getMaxColumns(),col-sh.getMaxColumns());
  var header=String(sh.getRange(1,col).getValue()||'');
  if(header && header!=='Record_ID')throw new Error('عمود Record_ID يحتوي بيانات أخرى: '+spec[0]);
  if(!header)sh.getRange(1,col).setValue('Record_ID');
  if(sh.getLastRow()<2)return;
  var rows=sh.getRange(2,1,sh.getLastRow()-1,col).getValues(),seen={};var changed=false;
  rows.forEach(function(r){if(!r.slice(0,col-1).some(function(v){return v!=='';}))return;
   var id=String(r[col-1]||'');if(!id||seen[id]){r[col-1]=Utilities.getUuid();changed=true;}seen[r[col-1]]=true;
  });
  if(changed)sh.getRange(2,col,rows.length,1).setValues(rows.map(function(r){return [r[col-1]];}));
 });
}
function recordVersion_(row){return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,JSON.stringify(row)));}
function annotateRecords_(records,name){
 var spec=ID_SCHEMAS_.filter(function(x){return x[0]===name;})[0],sh=suiteSpreadsheet_('custody').getSheetByName(name);
 var rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,spec[1]).getValues():[];
 (records||[]).forEach(function(r){var row=rows[r.rowIndex-2];if(!row)return;r.recordId=String(row[spec[1]-1]);r.recordVersion=recordVersion_(row);
  if(name===SHEET_LOANS && r.status==='سارية' && row[4] instanceof Date){var end=new Date(row[4]);end.setHours(0,0,0,0);var today=new Date();today.setHours(0,0,0,0);if(end<today)r.status='متأخرة';}
 });return records;
}
function resolveRecord_(name,ref){
 if(!ref||typeof ref!=='object'||!ref.recordId||!ref.version)throw new Error('حدّث الصفحة ثم أعد المحاولة؛ رقم العملية الثابت غير موجود.');
 var spec=ID_SCHEMAS_.filter(function(x){return x[0]===name;})[0],sh=suiteSpreadsheet_('custody').getSheetByName(name);
 if(sh.getLastRow()<2)throw new Error('العملية لم تعد موجودة. حدّث الصفحة.');
 var rows=sh.getRange(2,1,sh.getLastRow()-1,spec[1]).getValues();
 for(var i=0;i<rows.length;i++)if(String(rows[i][spec[1]-1])===ref.recordId){
  if(recordVersion_(rows[i])!==ref.version)throw new Error('تم تغيير هذه العملية بعد فتح الصفحة. حدّث البيانات قبل التعديل.');return i+2;
 }
 throw new Error('تم نقل أو حذف العملية. حدّث الصفحة.');
}
function validDate_(value,label,required){
 if(!value){if(required)throw new Error(label+' مطلوب');return '';}
 if(!/^\d{4}-\d{2}-\d{2}$/.test(String(value)))throw new Error(label+' غير صحيح');
 var d=new Date(value+'T12:00:00Z');if(isNaN(d.getTime())||d.toISOString().slice(0,10)!==value)throw new Error(label+' غير صحيح');return value;
}
function validateLoan_(data){
 if(!data||!String(data.borrowerCode||'').trim()||!String(data.borrowerName||'').trim())throw new Error('كود واسم الموظف مطلوبان.');
 data.amount=Number(data.amount);data.months=Number(data.months);
 if(!isFinite(data.amount)||data.amount<=0)throw new Error('مبلغ السلفة يجب أن يكون أكبر من صفر.');
 if(!Number.isInteger(data.months)||data.months<1||data.months>120)throw new Error('عدد الشهور يجب أن يكون من 1 إلى 120.');
 validDate_(data.startDate,'تاريخ البداية',true);
 var start=new Date(data.startDate+'T12:00:00Z'),end=new Date(Date.UTC(start.getUTCFullYear(),start.getUTCMonth()+data.months,1,12));
 var last=new Date(Date.UTC(end.getUTCFullYear(),end.getUTCMonth()+1,0)).getUTCDate();end.setUTCDate(Math.min(start.getUTCDate(),last));
 data.endDate=end.toISOString().slice(0,10);data.monthlyInstallment=Math.round(data.amount/data.months*100)/100;
 [data.g1Code,data.g2Code].forEach(function(code){if(code && String(code).trim()===String(data.borrowerCode).trim())throw new Error('المقترض لا يمكن أن يكون ضامنًا لنفسه.');});
 if(data.g1Code && data.g2Code && String(data.g1Code).trim()===String(data.g2Code).trim())throw new Error('الضامنان يجب أن يكونا مختلفين.');
 return data;
}
function dispatch_(method,args){
 var registry={getSearchData:getSearchData,getLoanArchive:getLoanArchive,getCustodyArchive:getCustodyArchive,getAuditLog:getAuditLog,addCustody:addCustody,addCustodyBatch:addCustodyBatch,returnCustody:returnCustody,addLoan:addLoan,acceptLoan:acceptLoan,rejectLoan:rejectLoan,updateLoan:updateLoan,markLoanPaid:markLoanPaid,restoreLoanFromArchive:restoreLoanFromArchive,restoreCustodyFromArchive:restoreCustodyFromArchive};
 if(!Object.prototype.hasOwnProperty.call(registry,method))throw new Error('Operation not available.');
 var lock=suiteWriteLock_();lock.waitLock(30000);
 try{
  setupSheets();ensureStableIds_();args=args.slice();
  if(method==='addLoan'||method==='updateLoan')validateLoan_(args[0]);
  if(method==='addCustody'||method==='addCustodyBatch'){
   var d=args[0];validDate_(d.receivedDate,'تاريخ الاستلام',true);
   if(!String(d.code||'').trim()||!String(d.name||'').trim())throw new Error('كود واسم الموظف مطلوبان.');
   var items=method==='addCustody'?[d.item]:d.items;if(!Array.isArray(items)||!items.length||items.length>200||items.some(function(x){return !String(x||'').trim();}))throw new Error('أصناف العهدة غير صحيحة.');
   delete d.operationId;
  }
  var targets={returnCustody:SHEET_CUSTODY,acceptLoan:SHEET_LOANS,rejectLoan:SHEET_LOANS,markLoanPaid:SHEET_LOANS,restoreLoanFromArchive:SHEET_LOAN_ARCHIVE,restoreCustodyFromArchive:SHEET_CUSTODY_ARCHIVE};
  if(targets[method])args[0]=resolveRecord_(targets[method],args[0]);
  if(method==='updateLoan')args[0].rowIndex=resolveRecord_(SHEET_LOANS,args[0].recordRef);
  if(method==='returnCustody'){
   validDate_(args[1],'تاريخ التسليم',false);
   var custodyRow=suiteSpreadsheet_('custody').getSheetByName(SHEET_CUSTODY).getRange(args[0],1,1,12).getValues()[0];
   if(custodyRow[6]==='تم التسليم')throw new Error('هذه العهدة تم تسليمها بالفعل.');
   var received=custodyRow[4];
   if(args[1] && received instanceof Date && args[1]<Utilities.formatDate(received,Session.getScriptTimeZone(),'yyyy-MM-dd'))throw new Error('تاريخ التسليم لا يمكن أن يسبق تاريخ الاستلام.');
  }
  if(method==='markLoanPaid'){
   var st=suiteSpreadsheet_('custody').getSheetByName(SHEET_LOANS).getRange(args[0],10).getValue();
   if(st!=='سارية')throw new Error('يجب قبول السلفة قبل تسجيل السداد.');
  }
  var result=registry[method].apply(null,args);ensureStableIds_();
  if(method==='getSearchData'){annotateRecords_(result.custody,SHEET_CUSTODY);annotateRecords_(result.loans,SHEET_LOANS);}
  if(method==='getLoanArchive')annotateRecords_(result,SHEET_LOAN_ARCHIVE);
  if(method==='getCustodyArchive')annotateRecords_(result,SHEET_CUSTODY_ARCHIVE);
  return result;
 }finally{lock.releaseLock();}
}

return {setup:setupSheets, dispatch:dispatch_, migrate:migrateFixCustodyArchiveColumns};

})();
