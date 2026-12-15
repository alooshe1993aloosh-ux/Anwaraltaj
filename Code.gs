// أنوار التاج - استلام الطلبات وحفظها + لوحة التحكم (ملف واحد)
const FOLDER_NAME = "طلبات أنوار التاج";
const SHEET_NAME = "الطلبات";
const SHEET_ID = "1aF1WHVQ8ca4_lA90rr4s3K3i-HagsmNUTZCRJlhU8Xk";

function doGet(e) {
  if (e && e.parameter && e.parameter.t === "backup_orders") return backupOrdersJsonp_(e.parameter);
  if (e && e.parameter && e.parameter.t === "backup_order_status") return backupOrderStatusJsonp_(e.parameter);
  return adminOrStatus(e);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    if (!e) return out("bad");
    if (!e.postData) return out("bad");
    if (e.postData.contents.length > 400000) return out("bad");
    const d = JSON.parse(e.postData.contents);
    if (d.t === "backup_order_save") return backupOrderSave_(d);
    if (d.t === "backup_order_edit") return backupOrderEdit_(d);
    if (d.t === "visit") return visit(d);
    if (d.t === "ev") return events_(d);
    const shop = clean(d.shop, 60);
    const phone = clean(d.phone, 30);
    const text = String(d.text == null ? "" : d.text).slice(0, 8000);
    const count = Math.min(parseInt(d.count, 10), 500);
    const tv = parseFloat(d.total);
    const total = isFinite(tv) && tv > 0 && tv < 1e13 ? Math.round(tv) : "";
    if (!shop) return out("bad");
    if (!text) return out("bad");

    const now = new Date();
    const stamp = Utilities.formatDate(now, "Asia/Damascus", "yyyy-MM-dd HH:mm");
    const fstamp = Utilities.formatDate(now, "Asia/Damascus", "yyyy-MM-dd_HH-mm");

    let link = "";
    if (d.file) {
      const folder = orderFolder_(text); // مجلد أنوار التاج أو مجلد الموزع
      const safe = shop.replace(/[^0-9A-Za-z؀-ۿ ]/g, " ");
      const name = fstamp + " - " + safe + ".txt";
      const blob = Utilities.newBlob(Utilities.base64Decode(String(d.file)), "text/plain", name);
      link = folder.createFile(blob).getUrl();
    }

    const ss = SpreadsheetApp.openById(SHEET_ID);
    let sh = ss.getSheetByName(SHEET_NAME);
    if (!sh) {
      sh = ss.insertSheet(SHEET_NAME);
      sh.appendRow(["التاريخ", "اسم المحل", "الموبايل", "عدد الأصناف", "نص الطلبية", "ملف الأمين", "تم", "القيمة"]);
      sh.setFrozenRows(1);
      sh.getRange("A:C").setNumberFormat("@");
      sh.setColumnWidth(5, 420);
    }
    if (!s_(sh.getRange(1, 7).getValue()).trim()) sh.getRange(1, 7).setValue("تم");
    if (!s_(sh.getRange(1, 8).getValue()).trim()) sh.getRange(1, 8).setValue("القيمة");
    sh.insertRowBefore(2);
    sh.getRange(2, 1, 1, 8).setValues([[stamp, shop, phone, isNaN(count) ? 0 : count, text, link, "", total]]);
    sh.getRange(2, 5).setWrap(true);
    return out("ok");
  } catch (err) {
    return out("err");
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/* ===== API النسخة الاحتياطية: طلبات مرتبطة بالحساب ===== */
function backupOrdersSheet_() {
  const sh = book_().getSheetByName(SHEET_NAME);
  if (!sh) throw new Error("ورقة الطلبات غير موجودة");
  const heads = ["معرّف الطلب", "اسم المستخدم", "بيانات السلة", "مفتاح منع التكرار"];
  if (sh.getMaxColumns() < 12) sh.insertColumnsAfter(sh.getMaxColumns(), 12 - sh.getMaxColumns());
  sh.getRange(1, 9, 1, 4).setValues([heads]);
  return sh;
}
function backupSessionUser_(token) {
  token = clean(token, 100);
  if (!token) throw new Error("انتهت الجلسة، سجّل الدخول من جديد");
  const u = CacheService.getScriptCache().get("backup_sess_" + token);
  if (!u) throw new Error("انتهت الجلسة، سجّل الدخول من جديد");
  return u;
}
function backupJsonp_(obj, cb) {
  const safe = /^[A-Za-z_$][\w$\.]{0,80}$/.test(cb || "") ? cb : "";
  const body = JSON.stringify(obj);
  return ContentService.createTextOutput(safe ? safe + "(" + body + ");" : body)
    .setMimeType(safe ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON);
}
function backupOrdersJsonp_(p) {
  try {
    const u = backupSessionUser_(p.token), sh = backupOrdersSheet_(), last = sh.getLastRow(), rows = [];
    if (last > 1) {
      const v = sh.getRange(2, 1, last - 1, 12).getValues();
      v.forEach(function (r) {
        if (s_(r[9]) !== u) return;
        rows.push({ id: s_(r[8]), stamp: s_(r[0]), shop: s_(r[1]), phone: s_(r[2]), count: r[3], text: s_(r[4]), status: s_(r[6]), total: r[7], cart: safeJson_(r[10]), row: rows.length });
      });
    }
    return backupJsonp_({ ok: true, orders: rows.slice(0, 50) }, p.callback);
  } catch (e) { return backupJsonp_({ ok: false, err: e.message }, p.callback); }
}
function backupOrderStatusJsonp_(p) {
  try {
    const u = backupSessionUser_(p.token), sh = backupOrdersSheet_(), last = sh.getLastRow();
    if (last > 1) {
      const v = sh.getRange(2, 9, last - 1, 4).getValues();
      for (let i = 0; i < v.length; i++) if (s_(v[i][3]) === s_(p.key) && s_(v[i][1]) === u) return backupJsonp_({ ok: true, saved: true, id: s_(v[i][0]) }, p.callback);
    }
    return backupJsonp_({ ok: true, saved: false }, p.callback);
  } catch (e) { return backupJsonp_({ ok: false, err: e.message }, p.callback); }
}
function safeJson_(v) { try { return JSON.parse(s_(v) || "null"); } catch (e) { return null; } }
function backupOrderSave_(d) {
  try {
    const u = backupSessionUser_(d.token), key = clean(d.key, 100), shop = clean(d.shop, 100), phone = clean(d.phone, 30), txt = s_(d.text).slice(0, 8000), cart = JSON.stringify(d.cart || []);
    if (!key || !shop || !txt) throw new Error("بيانات الطلب ناقصة");
    if (!Array.isArray(d.cart) || !d.cart.length || d.cart.length > 500) throw new Error("السلة غير صالحة");
    const sh = backupOrdersSheet_(), last = sh.getLastRow();
    if (last > 1) {
      const keys = sh.getRange(2, 12, last - 1, 1).getValues();
      if (keys.some(function (r) { return s_(r[0]) === key; })) return jsonOut_({ ok: true, duplicate: true });
    }
    const id = "AT-" + Utilities.getUuid().slice(0, 8).toUpperCase();
    const stamp = Utilities.formatDate(new Date(), "Asia/Damascus", "yyyy-MM-dd HH:mm:ss");
    sh.insertRowBefore(2);
    sh.getRange(2, 1, 1, 12).setValues([[stamp, shop, phone, d.count || d.cart.length, txt, "", "", Number(d.total) || "", id, u, cart, key]]);
    sh.getRange(2, 5).setWrap(true);
    return jsonOut_({ ok: true, id: id });
  } catch (e) { return jsonOut_({ ok: false, err: e.message }); }
}
function backupOrderEdit_(d) {
  try {
    const u = backupSessionUser_(d.token), id = clean(d.id, 100), key = clean(d.key, 100), shop = clean(d.shop, 100), phone = clean(d.phone, 30), txt = s_(d.text).slice(0, 8000);
    if (!id || !key || !txt || !Array.isArray(d.cart) || !d.cart.length) throw new Error("بيانات التعديل ناقصة");
    const sh = backupOrdersSheet_(), last = sh.getLastRow();
    if (last < 2) throw new Error("الطلب غير موجود");
    const v = sh.getRange(2, 1, last - 1, 12).getValues();
    for (let i = 0; i < v.length; i++) {
      const r = i + 2;
      if (s_(v[i][8]) !== id) continue;
      if (s_(v[i][9]) !== u) throw new Error("لا تملك صلاحية تعديل هذا الطلب");
      if (s_(v[i][6]).trim() === "تم" || sh.getRange(r, 9).getNote() === "LOCKED") throw new Error("تم اعتماد الطلب، لا يمكن تعديله");
      sh.getRange(r, 2, 1, 7).setValues([[shop || s_(v[i][1]), phone || s_(v[i][2]), d.count || d.cart.length, txt, s_(v[i][5]), "", Number(d.total) || ""]]);
      sh.getRange(r, 11).setValue(JSON.stringify(d.cart));
      sh.getRange(r, 12).setValue(key);
      return jsonOut_({ ok: true, id: id });
    }
    throw new Error("الطلب غير موجود");
  } catch (e) { return jsonOut_({ ok: false, err: e.message }); }
}

function clean(s, n) {
  return String(s == null ? "" : s).replace(/[\r\n\t]+/g, " ").trim().slice(0, n);
}

function out(s) {
  return ContentService.createTextOutput(s);
}

// مجلد الدرايف حسب موزع الزبون: «أنوار التاج» أو اسم الموزع، داخل المجلد الرئيسي
function orderFolder_(text) {
  const roots = DriveApp.getFoldersByName(FOLDER_NAME);
  const root = roots.hasNext() ? roots.next() : DriveApp.createFolder(FOLDER_NAME);
  let dist = "";
  try { dist = distForText_(text); } catch (e) {}
  const name = clean(dist || HOME_GROUP, 60).replace(/[\/\\]/g, " ");
  const subs = root.getFoldersByName(name);
  return subs.hasNext() ? subs.next() : root.createFolder(name);
}

function visit(d) {
  const id = clean(d.id, 20);
  const dev = clean(d.dev, 12);
  const user = clean(d.u, 30);
  if (!id) return out("bad");
  const now = new Date();
  const day = Utilities.formatDate(now, "Asia/Damascus", "yyyy-MM-dd");
  const time = Utilities.formatDate(now, "Asia/Damascus", "HH:mm");
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName("الزيارات");
  if (!sh) {
    sh = ss.insertSheet("الزيارات");
    sh.appendRow(["التاريخ", "الوقت", "رمز الزائر", "الجهاز", "أول زيارة اليوم", "الزبون"]);
    sh.setFrozenRows(1);
    sh.getRange("A:C").setNumberFormat("@");
  } else if (!s_(sh.getRange(1, 6).getValue()).trim()) {
    sh.getRange(1, 6).setValue("الزبون");
  }
  let first = 1;
  const last = sh.getLastRow();
  if (last > 1) {
    const from = Math.max(2, last - 1500);
    const rows = sh.getRange(from, 1, last - from + 1, 3).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][0]) === day && String(rows[i][2]) === id) { first = 0; break; }
    }
  }
  sh.appendRow([day, time, id, dev, first, user]);
  let sm = ss.getSheetByName("ملخص الزيارات");
  if (!sm) {
    sm = ss.insertSheet("ملخص الزيارات");
    sm.getRange("A1").setFormula("=QUERY('الزيارات'!A2:E,\"select A, count(A), sum(E) where A is not null group by A order by A desc label A 'التاريخ', count(A) 'عدد الزيارات', sum(E) 'عدد الزوار'\",0)");
    sm.setColumnWidth(1, 110);
  }
  return out("ok");
}


// لوحة تحكم أنوار التاج
var ADMIN_OK_ = false;

function isOwner_() {
  const u = Session.getActiveUser().getEmail();
  const me = Session.getEffectiveUser().getEmail();
  return !!u && u === me;
}

function adminOrStatus(e) {
  if (e && e.parameter && e.parameter.t === "login") return login_({ u: e.parameter.u, p: e.parameter.p, fresh: e.parameter.fresh === "1" });
  if (e && e.parameter && e.parameter.t === "reg") return reg_(e.parameter);
  if (e && e.parameter && e.parameter.d === "1") {
    return HtmlService.createHtmlOutput(distHtml_())
      .setTitle("بوابة الموزع - أنوار التاج")
      .addMetaTag("viewport", "width=device-width, initial-scale=1");
  }
  if (isOwner_() || (e && e.parameter && e.parameter.admin === "1")) {
    return HtmlService.createHtmlOutput(ADMIN_HTML)
      .setTitle("لوحة تحكم أنوار التاج")
      .addMetaTag("viewport", "width=device-width, initial-scale=1");
  }
  return ContentService.createTextOutput("يعمل - استلام طلبات أنوار التاج");
}

function need_() {
  if (!ADMIN_OK_ && !isOwner_()) throw new Error("غير مصرح");
}

function book_() {
  return SpreadsheetApp.openById(SHEET_ID);
}

function itemsSheet_() {
  const ss = book_();
  return ss.getSheetByName("items_sheet") || ss.getSheets()[0];
}

function s_(v) {
  return String(v == null ? "" : v);
}

/* ===== الطلبات ===== */
// موزع الطلبية: من حساب الزبون الحالي، وإلا من السطر المكتوب بالطلبية، وإلا أنوار التاج (فاضي)
function distOfOrder_(text, byUser) {
  const m = s_(text).match(/حساب:\s*([^\s|]+)(?:\s*\|\s*الموزع:\s*([^\n]+))?/);
  if (!m) return "";
  const k = dn_(m[1]).toLowerCase();
  if (Object.prototype.hasOwnProperty.call(byUser, k)) return byUser[k];
  return s_(m[2]).trim();
}

function checkRow_(sh, row, stamp) {
  if (row < 2 || row > sh.getLastRow()) throw new Error("الطلب لم يعد موجوداً، حدّث القائمة");
  if (s_(sh.getRange(row, 1).getValue()) !== stamp) throw new Error("تغيّرت القائمة، حدّثها ثم أعد المحاولة");
}

function adm_orderDone(row, stamp, done) {
  need_();
  return withLock_(function () {
    const sh = book_().getSheetByName(SHEET_NAME);
    checkRow_(sh, row, stamp);
    sh.getRange(row, 7).setValue(done ? "تم" : "");
    if (sh.getLastColumn() >= 9) {
      const id = s_(sh.getRange(row, 9).getValue()).trim();
      if (id) sh.getRange(row, 9).setNote(done ? "LOCKED" : "OPEN");
    }
    return "ok";
  });
}

function adm_orderDelete(row, stamp) {
  need_();
  const sh = book_().getSheetByName(SHEET_NAME);
  checkRow_(sh, row, stamp);
  const link = s_(sh.getRange(row, 6).getValue());
  const m = link.match(/[-\w]{25,}/);
  if (m) {
    try { DriveApp.getFileById(m[0]).setTrashed(true); } catch (x) {}
  }
  sh.deleteRow(row);
  return "ok";
}

/* ===== الأصناف ===== */
function nrm_(t) {
  return s_(t).replace(/[ً-ْـ]/g, "").replace(/[أإآ]/g, "ا").replace(/ى/g, "ي").replace(/ة/g, "ه").toLowerCase();
}

const ITEMS_PAGE = 200;

function itemsData_() {
  const sh = itemsSheet_(), last = sh.getLastRow();
  const v = last < 2 ? [] : sh.getRange(2, 1, last - 1, Math.min(13, sh.getMaxColumns())).getValues();
  return { sh: sh, v: v };
}

function itemMatch_(r, toks, flt, cat) {
  const np = !(parseFloat(r[9]) > 0), hd = s_(r[10]).trim() === "لا", nw = s_(r[12]).trim() === "نعم";
  if (flt === "np" && !np) return false;
  if (flt === "vis" && hd) return false;
  if (flt === "hid" && !hd) return false;
  if (flt === "new" && !nw) return false;
  if (flt === "uh" && !saleSplit_(r[8]).hide) return false;
  if (cat) {
    const c = s_(r[7]).trim();
    if (cat === "~none" ? c !== "" : c !== cat) return false;
  }
  if (toks.length) {
    const hay = nrm_(r[0] + " " + r[1]);
    for (let k = 0; k < toks.length; k++) if (hay.indexOf(toks[k]) < 0) return false;
  }
  return true;
}

function tokens_(q) {
  return nrm_(q).split(/\s+/).filter(function (x) { return x; });
}

// صفحة من الأصناف: off = من أي نتيجة نبدأ، والصفحة 200 صنف
function adm_items(q, flt, off, cat) {
  need_();
  const v = itemsData_().v, toks = tokens_(q);
  off = Math.max(0, parseInt(off, 10) || 0);
  let total = 0, noPrice = 0, hid = 0, newCnt = 0, found = 0;
  const list = [];
  for (let i = 0; i < v.length; i++) {
    const r = v[i];
    if (!s_(r[0]).trim()) continue;
    total++;
    if (!(parseFloat(r[9]) > 0)) noPrice++;
    if (s_(r[10]).trim() === "لا") hid++;
    if (s_(r[12]).trim() === "نعم") newCnt++;
    if (!itemMatch_(r, toks, flt, cat)) continue;
    if (found >= off && list.length < ITEMS_PAGE) {
      list.push({ row: i + 2, code: s_(r[0]), name: s_(r[1]), u1: s_(r[2]), u2: s_(r[3]), c2: s_(r[4]), u3: s_(r[5]), c3: s_(r[6]), cat: s_(r[7]), sale: saleSplit_(r[8]).base, hide: saleSplit_(r[8]).hide, price: r[9] === "" ? "" : s_(r[9]), hidden: s_(r[10]).trim() === "لا", isNew: s_(r[12]).trim() === "نعم" });
    }
    found++;
  }
  return { list: list, total: total, noPrice: noPrice, hidden: hid, newCnt: newCnt, found: found, more: off + list.length < found };
}

// كل نتائج البحث (الصف + الرمز) لزر «تحديد كل النتائج»
function adm_itemKeys(q, flt, cat) {
  need_();
  return matchKeys_(q, flt, cat);
}

function matchKeys_(q, flt, cat) {
  const v = itemsData_().v, toks = tokens_(q), out = [];
  for (let i = 0; i < v.length; i++) {
    if (s_(v[i][0]).trim() && itemMatch_(v[i], toks, flt, cat)) out.push([i + 2, s_(v[i][0])]);
  }
  return out;
}

function checkItem_(sh, row, code) {
  if (row < 2 || row > sh.getLastRow()) throw new Error("الصنف لم يعد موجوداً، حدّث القائمة");
  if (s_(sh.getRange(row, 1).getValue()).trim() !== s_(code).trim()) throw new Error("تغيّر ترتيب الأصناف، حدّث القائمة");
}

function adm_itemPrice(row, code, price) {
  need_();
  const sh = itemsSheet_();
  checkItem_(sh, row, code);
  const p = parseFloat(String(price).replace(/,/g, ""));
  sh.getRange(row, 10).setValue(isNaN(p) ? "" : p);
  return "ok";
}

function adm_itemSave(row, o) {
  need_();
  const sh = itemsSheet_();
  const num = function (x) { const n = parseInt(x, 10); return isNaN(n) ? "" : n; };
  const p = parseFloat(String(o.price).replace(/,/g, ""));
  const vals = [clean(o.name, 200), clean(o.u1, 30), clean(o.u2, 30), num(o.c2), clean(o.u3, 30), num(o.c3), clean(o.cat, 60), saleJoin_(clean(s_(o.sale).trim(), 30), o.hide), isNaN(p) ? "" : p];
  if (row) {
    checkItem_(sh, row, o.code);
    sh.getRange(row, 2, 1, 9).setValues([vals]);
  } else {
    const code = clean(o.code, 30);
    if (!code) throw new Error("الرمز مطلوب");
    const last = sh.getLastRow();
    if (last > 1) {
      const codes = sh.getRange(2, 1, last - 1, 1).getValues();
      for (let i = 0; i < codes.length; i++) {
        if (s_(codes[i][0]).trim() === code) throw new Error("الرمز موجود مسبقاً");
      }
    }
    const nr = last + 1;
    sh.getRange(nr, 1).setNumberFormat("@").setValue(code);
    sh.getRange(nr, 2, 1, 9).setValues([vals]);
  }
  return "ok";
}

function adm_itemDelete(row, code) {
  need_();
  const sh = itemsSheet_();
  checkItem_(sh, row, code);
  sh.deleteRow(row);
  return "ok";
}

/* ===== الزيارات ===== */
function adm_visits() {
  need_();
  const sh = book_().getSheetByName("الزيارات");
  const res = { today: [0, 0], week: [0, 0], month: [0, 0], all: [0, 0], days: [] };
  if (!sh || sh.getLastRow() < 2) return res;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues();
  const now = new Date();
  const dstr = function (back) {
    return Utilities.formatDate(new Date(now.getTime() - back * 86400000), "Asia/Damascus", "yyyy-MM-dd");
  };
  const today = dstr(0), w = dstr(6), mo = dstr(29);
  const sets = { today: {}, week: {}, month: {}, all: {} };
  const byDay = {};
  for (let i = 0; i < v.length; i++) {
    const d = s_(v[i][0]), id = s_(v[i][2]);
    if (!d) continue;
    res.all[0]++; sets.all[id] = 1;
    if (d >= mo) { res.month[0]++; sets.month[id] = 1; }
    if (d >= w) { res.week[0]++; sets.week[id] = 1; }
    if (d === today) { res.today[0]++; sets.today[id] = 1; }
    if (!byDay[d]) byDay[d] = [0, 0];
    byDay[d][0]++;
    if (Number(v[i][4]) === 1) byDay[d][1]++;
  }
  ["today", "week", "month", "all"].forEach(function (k) { res[k][1] = Object.keys(sets[k]).length; });
  res.days = Object.keys(byDay).sort().reverse().slice(0, 14).map(function (d) { return [d, byDay[d][0], byDay[d][1]]; });
  return res;
}

/* ===== الإعدادات ===== */
const SET_KEYS = ["رقم الواتساب", "نص الشريط", "إظهار الشريط", "إظهار الأسعار", "إظهار الأصفار", "الحد الأدنى", "العنوان", "الدوام", "وقت البيع", "أيام الأكثر مبيعا", "عدد الأكثر مبيعا"];

function adm_settings() {
  need_();
  const sh = book_().getSheetByName("إعدادات");
  const out = [];
  const have = {};
  if (sh && sh.getLastRow() >= 1) {
    const v = sh.getRange(1, 1, sh.getLastRow(), 2).getValues();
    for (let i = 0; i < v.length; i++) {
      const k = s_(v[i][0]).trim();
      if (!k || k === "رابط استلام الطلبات") continue;
      have[k] = 1;
      out.push([k, s_(v[i][1])]);
    }
  }
  SET_KEYS.forEach(function (k) {
    if (have[k]) return;
    if (k === "نص الشريط" && have["نص البانر"]) return;
    if (k === "إظهار الشريط" && have["إظهار البانر"]) return;
    out.push([k, ""]);
  });
  return out;
}

function adm_saveSettings(list) {
  need_();
  const ss = book_();
  let sh = ss.getSheetByName("إعدادات");
  if (!sh) sh = ss.insertSheet("إعدادات");
  const last = sh.getLastRow();
  const rows = last >= 1 ? sh.getRange(1, 1, last, 2).getValues() : [];
  const pos = {};
  for (let i = 0; i < rows.length; i++) pos[s_(rows[i][0]).trim()] = i + 1;
  let next = last + 1;
  for (let j = 0; j < list.length; j++) {
    const k = s_(list[j][0]).trim();
    const val = String(list[j][1]).slice(0, 500);
    if (!k || k === "رابط استلام الطلبات") continue;
    if (pos[k]) {
      sh.getRange(pos[k], 2).setNumberFormat("@").setValue(val);
    } else if (val !== "") {
      sh.getRange(next, 1, 1, 2).setNumberFormat("@").setValues([[k, val]]);
      next++;
    }
  }
  return "ok";
}


// يحدّث عموداً دفعة واحدة بعد التأكد من تطابق رمز كل صف (أسرع بكثير من خلية خلية)
function colUpdate_(col, rows, codes, fn) {
  const sh = itemsSheet_(), last = sh.getLastRow();
  if (last < 2 || !rows.length) return 0;
  if (sh.getMaxColumns() < col) sh.insertColumnsAfter(sh.getMaxColumns(), col - sh.getMaxColumns());
  const ck = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let k = 0; k < rows.length; k++) {
    const idx = rows[k] - 2;
    if (idx < 0 || idx >= ck.length || s_(ck[idx][0]).trim() !== s_(codes[k]).trim()) throw new Error("تغيّر ترتيب الأصناف، حدّث القائمة");
  }
  const rng = sh.getRange(2, col, last - 1, 1), vals = rng.getValues();
  for (let k = 0; k < rows.length; k++) vals[rows[k] - 2][0] = fn(vals[rows[k] - 2][0]);
  rng.setValues(vals);
  return rows.length;
}

function adm_setVisible(rows, codes, show) {
  need_();
  return colUpdate_(11, rows, codes, function () { return show ? "نعم" : "لا"; });
}

// إخفاء/إظهار كل نتائج البحث الحالي (بما فيها الصفحات غير المحمّلة)
function adm_setVisibleQ(q, flt, cat, show) {
  need_();
  const keys = matchKeys_(q, flt, cat);
  return colUpdate_(11, keys.map(function (k) { return k[0]; }), keys.map(function (k) { return k[1]; }), function () { return show ? "نعم" : "لا"; });
}

function adm_setCat(rows, codes, cat) {
  need_();
  const c = clean(cat, 60);
  return colUpdate_(8, rows, codes, function () { return c; });
}

/* ===== التصنيفات ===== */
function adm_cats() {
  need_();
  const v = itemsData_().v, m = {};
  v.forEach(function (r) {
    if (!s_(r[0]).trim()) return;
    const c = s_(r[7]).trim();
    const o = m[c] || (m[c] = { name: c, count: 0, hidden: 0 });
    o.count++;
    if (s_(r[10]).trim() === "لا") o.hidden++;
  });
  return Object.keys(m).map(function (k) { return m[k]; }).sort(function (a, b) {
    if (!a.name) return 1;
    if (!b.name) return -1;
    return a.name.localeCompare(b.name, "ar");
  });
}

// يطبّق fn على عمود لكل الأصناف اللي تصنيفها cat، ويرجّع عددها
function catUpdate_(cat, col, fn) {
  const d = itemsData_(), sh = d.sh;
  if (!d.v.length) return 0;
  if (sh.getMaxColumns() < col) sh.insertColumnsAfter(sh.getMaxColumns(), col - sh.getMaxColumns());
  const rng = sh.getRange(2, col, d.v.length, 1), vals = rng.getValues();
  let n = 0;
  d.v.forEach(function (r, i) {
    if (s_(r[0]).trim() && s_(r[7]).trim() === cat) { vals[i][0] = fn(vals[i][0]); n++; }
  });
  if (n) rng.setValues(vals);
  return n;
}

function adm_catRename(oldName, newName) {
  need_();
  const o = s_(oldName).trim(), n = clean(newName, 60);
  if (!n) throw new Error("اكتب اسم التصنيف");
  if (n === o) return 0;
  return catUpdate_(o, 8, function () { return n; });
}

function adm_catVisible(cat, show) {
  need_();
  return catUpdate_(s_(cat).trim(), 11, function () { return show ? "نعم" : "لا"; });
}

/* ===== جديد + الأكثر مبيعاً ===== */
function adm_setNew(rows, codes, on) {
  need_();
  const sh = itemsSheet_();
  if (sh.getMaxColumns() < 13) sh.insertColumnsAfter(sh.getMaxColumns(), 13 - sh.getMaxColumns());
  if (!s_(sh.getRange(1, 13).getValue()).trim()) sh.getRange(1, 13).setValue("جديد");
  return colUpdate_(13, rows, codes, function () { return on ? "نعم" : ""; });
}

/* ===== معرّفات الأمين (الرمز -> GUID) ===== */
function adm_guidsSave(pairs) {
  need_();
  const ss = book_();
  let sh = ss.getSheetByName("معرّفات");
  if (!sh) {
    sh = ss.insertSheet("معرّفات");
    sh.getRange("A:B").setNumberFormat("@");
    sh.getRange(1, 1, 1, 2).setValues([["الرمز", "المعرّف"]]);
    sh.setFrozenRows(1);
  }
  const have = {};
  const last = sh.getLastRow();
  if (last >= 2) {
    const v = sh.getRange(2, 1, last - 1, 2).getValues();
    for (let i = 0; i < v.length; i++) have[s_(v[i][0]).trim()] = { row: i + 2, g: s_(v[i][1]).trim() };
  }
  const re = /^[0-9a-fA-F-]{36}$/;
  const add = [];
  let upd = 0, same = 0, bad = 0;
  for (let i = 0; i < pairs.length; i++) {
    const c = s_(pairs[i][0]).trim(), g = s_(pairs[i][1]).trim().toLowerCase();
    if (!c || !re.test(g)) { bad++; continue; }
    if (have[c]) {
      if (have[c].g.toLowerCase() === g) same++;
      else { sh.getRange(have[c].row, 2).setValue(g); upd++; }
    } else { add.push([c, g]); have[c] = { row: 0, g: g }; }
  }
  if (add.length) {
    const r0 = sh.getLastRow() + 1;
    sh.getRange(r0, 1, add.length, 2).setNumberFormat("@").setValues(add);
  }
  return { added: add.length, updated: upd, same: same, bad: bad, total: sh.getLastRow() - 1 };
}

// استيراد مواد من ملف تصدير الأمين: مادة جديدة => سطر جديد بآخر شيت المواد + معرّفها بتبويب «معرّفات».
// dry=true: معاينة فقط بدون كتابة. recs: [{guid, code, name, grp, u1, u2, c2, u3, c3, cat}]
function adm_aminImport(recs, dry, useCat) {
  need_();
  if (!recs || !recs.length) throw new Error("لا توجد مواد بالملف");
  if (recs.length > 600) throw new Error("الملف كبير (أكثر من 600 مادة)، قسّمه إلى ملفين");
  const sh = itemsSheet_(), last = sh.getLastRow();
  const have = {};
  if (last >= 2) sh.getRange(2, 1, last - 1, 1).getValues().forEach(function (r, i) { have[s_(r[0]).trim()] = i + 2; });
  const re = /^[0-9a-fA-F-]{36}$/, seen = {}, add = [], exist = [], pairs = [];
  let bad = 0;
  const numv = function (x) { const n = parseFloat(String(x == null ? "" : x).replace(/,/g, "")); return n > 0 ? n : ""; };
  recs.forEach(function (r) {
    const code = clean(s_(r.code).trim(), 30), name = clean(s_(r.name).trim(), 200), g = s_(r.guid).trim().toLowerCase();
    if (!code || !name || !re.test(g) || seen[code]) { bad++; return; }
    seen[code] = 1;
    pairs.push([code, g]);
    if (have[code]) { exist.push({ code: code, name: name }); return; }
    const u1 = clean(s_(r.u1).trim(), 30);
    let u2 = clean(s_(r.u2).trim(), 30), c2 = numv(r.c2), u3 = clean(s_(r.u3).trim(), 30), c3 = numv(r.c3);
    if (!u2 || !c2) { u2 = ""; c2 = ""; }
    if (!u3 || !c3) { u3 = ""; c3 = ""; }
    add.push({ code: code, name: name, u1: u1, u2: u2, c2: c2, u3: u3, c3: c3, cat: useCat ? clean(s_(r.cat).trim(), 60) : "" });
  });
  if (dry) return { dry: true, add: add, exist: exist, bad: bad };
  return withLock_(function () {
    const g = adm_guidsSave(pairs);
    if (add.length) {
      if (sh.getMaxColumns() < 13) sh.insertColumnsAfter(sh.getMaxColumns(), 13 - sh.getMaxColumns());
      if (!s_(sh.getRange(1, 13).getValue()).trim()) sh.getRange(1, 13).setValue("جديد");
      const nr = sh.getLastRow() + 1;
      sh.getRange(nr, 1, add.length, 1).setNumberFormat("@");
      sh.getRange(nr, 1, add.length, 13).setValues(add.map(function (a) {
        return [a.code, a.name, a.u1, a.u2, a.c2, a.u3, a.c3, a.cat, "", "", "", "", "نعم"];
      }));
    }
    return { dry: false, added: add.length, exist: exist.length, bad: bad, guids: g };
  });
}

function setting_(k, d) {
  const sh = book_().getSheetByName("إعدادات");
  if (sh && sh.getLastRow() >= 1) {
    const v = sh.getRange(1, 1, sh.getLastRow(), 2).getValues();
    for (let i = 0; i < v.length; i++) {
      if (s_(v[i][0]).trim() === k) {
        const n = parseInt(s_(v[i][1]), 10);
        if (n > 0) return n;
      }
    }
  }
  return d;
}

function computeBest_() {
  const days = setting_("أيام الأكثر مبيعا", 60), top = setting_("عدد الأكثر مبيعا", 40);
  const ss = book_();
  const sh = ss.getSheetByName(SHEET_NAME);
  const cut = Utilities.formatDate(new Date(Date.now() - days * 86400000), "Asia/Damascus", "yyyy-MM-dd");
  const cnt = {};
  let orders = 0;
  if (sh && sh.getLastRow() >= 2) {
    const v = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues();
    for (let i = 0; i < v.length; i++) {
      const a = v[i][0];
      const st = a instanceof Date ? Utilities.formatDate(a, "Asia/Damascus", "yyyy-MM-dd") : s_(a);
      if (!st || st.slice(0, 10) < cut) continue;
      const m = s_(v[i][4]).match(/#طلب\s*([^\n]+)/);
      if (!m) continue;
      orders++;
      const seen = {};
      m[1].split(";").forEach(function (p) {
        const c = p.split("*")[0].trim();
        if (c && !seen[c]) { seen[c] = 1; cnt[c] = (cnt[c] || 0) + 1; }
      });
    }
  }
  const it = itemsSheet_();
  const ok = {};
  if (it.getLastRow() >= 2) {
    const iv = it.getRange(2, 1, it.getLastRow() - 1, 11).getValues();
    for (let i = 0; i < iv.length; i++) {
      const c = s_(iv[i][0]).trim();
      if (c && s_(iv[i][10]).trim() !== "لا") ok[c] = 1;
    }
  }
  const list = Object.keys(cnt).filter(function (c) { return ok[c]; }).sort(function (a, b) { return cnt[b] - cnt[a] || (a < b ? -1 : 1); }).slice(0, top);
  let bs = ss.getSheetByName("الأكثر مبيعا");
  if (!bs) bs = ss.insertSheet("الأكثر مبيعا");
  bs.clear();
  bs.getRange("A:A").setNumberFormat("@");
  bs.getRange(1, 1, 1, 2).setValues([["الرمز", "عدد الطلبات"]]);
  if (list.length) bs.getRange(2, 1, list.length, 2).setValues(list.map(function (c) { return [c, cnt[c]]; }));
  return { n: list.length, orders: orders, days: days };
}

function adm_bestRefresh() {
  need_();
  return computeBest_();
}

function bestAuto() {
  computeBest_();
}

function adm_bestTrigger(on) {
  need_();
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === "bestAuto") ScriptApp.deleteTrigger(t);
  });
  if (on) ScriptApp.newTrigger("bestAuto").timeBased().everyDays(1).atHour(3).create();
  return on ? "on" : "off";
}

function dfWord_(t) {
  const x = s_(t).replace(/\s*ل+\s*ا+\s*يوجد.*$/, "").trim();
  return x.split(/\s+/)[0] || "";
}

/* slot: 0 = بدون افتراضي، 1/2/3 = الوحدة الأولى/الثانية/الثالثة. force=false يتخطى الأصناف المقيّدة (طرد فقط...) */
function adm_setDefault(rows, codes, slot, force) {
  need_();
  slot = Number(slot);
  if ([0, 1, 2, 3].indexOf(slot) < 0) throw new Error("خيار غير صحيح");
  const sh = itemsSheet_();
  const last = sh.getLastRow();
  if (last < 2) return { done: 0, skipped: 0 };
  const v = sh.getRange(2, 1, last - 1, 9).getValues();
  const col = [];
  for (let i = 0; i < v.length; i++) col.push([v[i][8]]);
  let done = 0, skipped = 0;
  for (let k = 0; k < rows.length; k++) {
    const idx = rows[k] - 2;
    if (idx < 0 || idx >= v.length || s_(v[idx][0]).trim() !== s_(codes[k]).trim()) {
      throw new Error("تغيّر ترتيب الأصناف، حدّث القائمة");
    }
  }
  for (let k = 0; k < rows.length; k++) {
    const idx = rows[k] - 2;
    const sp = saleSplit_(col[idx][0]), cur = sp.base; // الوحدات المخفية (sp.hide) تبقى كما هي
    if (slot === 0) {
      if (cur.indexOf("افتراضي") >= 0) { col[idx][0] = saleJoin_("", sp.hide); done++; } else skipped++;
      continue;
    }
    if (!force && cur.trim() && cur.indexOf("افتراضي") < 0) { skipped++; continue; }
    const unit = dfWord_(slot === 1 ? v[idx][2] : slot === 2 ? v[idx][3] : v[idx][5]);
    if (!unit) { skipped++; continue; }
    col[idx][0] = saleJoin_("افتراضي " + unit, sp.hide);
    done++;
  }
  sh.getRange(2, 9, col.length, 1).setValues(col);
  return { done: done, skipped: skipped };
}


// ===== حسابات الزبائن + الموزعين + طلبات التسجيل + الدخول برمز =====

const USERS_SHEET = "الزبائن";   // أ اسم المستخدم | ب كلمة المرور | ج اسم المحل | د الهاتف | هـ فعّال | و آخر دخول | ز الموزع
const REQ_SHEET = "طلبات التسجيل";
const DIST_SHEET = "الموزعين";    // أ اسم الموزع | ب رقم واتساب (دولي)
const HOME_GROUP = "أنوار التاج"; // الموزع الفاضي = زبائن أنوار التاج
const USER_RE = /^[A-Za-z0-9_.\-\u0600-\u06FF]{3,30}$/;

/* ----- أدوات عامة ----- */
function sheet_(name, headers) {
  const ss = book_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, sh.getMaxRows(), headers.length).setNumberFormat("@");
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function usersSheet_() {
  const sh = sheet_(USERS_SHEET, ["اسم المستخدم", "كلمة المرور", "اسم المحل", "الهاتف", "فعّال", "آخر دخول", "الموزع"]);
  if (!s_(sh.getRange(1, 7).getValue()).trim()) sh.getRange(1, 7).setValue("الموزع"); // للجداول القديمة
  return sh;
}
function reqSheet_() { return sheet_(REQ_SHEET, ["التاريخ", "اسم المستخدم", "كلمة المرور", "اسم المحل", "الهاتف"]); }
function distSheet_() {
  const sh = sheet_(DIST_SHEET, ["اسم الموزع", "رقم واتساب", "رمز دخول الموزع"]);
  if (!s_(sh.getRange(1, 3).getValue()).trim()) sh.getRange(1, 3).setValue("رمز دخول الموزع"); // للجداول القديمة
  return sh;
}

function dn_(t) {
  return s_(t).replace(/[٠-٩]/g, function (c) { return "٠١٢٣٤٥٦٧٨٩".indexOf(c); }).trim();
}
function jsonOut_(x) {
  return ContentService.createTextOutput(JSON.stringify(x)).setMimeType(ContentService.MimeType.JSON);
}
function now_() { return Utilities.formatDate(new Date(), "Asia/Damascus", "yyyy-MM-dd HH:mm:ss"); }
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function users_() {
  const sh = usersSheet_(), last = sh.getLastRow(), out = [];
  if (last >= 2) {
    sh.getRange(2, 1, last - 1, 7).getValues().forEach(function (r, i) {
      if (!s_(r[0]).trim()) return;
      out.push({ row: i + 2, u: s_(r[0]), p: s_(r[1]), shop: s_(r[2]), phone: s_(r[3]), on: s_(r[4]).trim() !== "لا", last: s_(r[5]), dist: s_(r[6]).trim() });
    });
  }
  return out;
}

function dists_() {
  const sh = distSheet_(), last = sh.getLastRow(), out = [];
  if (last >= 2) {
    sh.getRange(2, 1, last - 1, 3).getValues().forEach(function (r, i) {
      if (s_(r[0]).trim()) out.push({ row: i + 2, name: s_(r[0]).trim(), wa: dn_(r[1]), pin: s_(r[2]).trim() });
    });
  }
  return out;
}

// رقم واتساب صاحب المحل من جدول الإعدادات (حيّ، بدون انتظار مزامنة GitHub)
function ownerWa_() {
  try {
    const sh = book_().getSheetByName("إعدادات");
    if (!sh || sh.getLastRow() < 1) return "";
    const v = sh.getRange(1, 1, sh.getLastRow(), 2).getValues();
    for (let i = 0; i < v.length; i++) if (s_(v[i][0]).trim() === "رقم الواتساب") return cleanWa_(v[i][1]);
  } catch (e) {}
  return "";
}

function waOf_(dist) {
  const d = dist ? dists_().filter(function (x) { return x.name === dist; })[0] : null;
  return d ? d.wa : "";
}

function checkCreds_(u, p, shop) {
  if (!USER_RE.test(u)) throw new Error("اسم المستخدم 3 أحرف على الأقل بدون فراغ");
  if (p.length < 4 || p.length > 40) throw new Error("كلمة المرور 4 أحرف على الأقل");
  if (!shop) throw new Error("اكتب اسم المحل");
}

// هل الاسم مستخدم؟ exceptRow = سطر نتجاهله (التعديل)، inReq = نفحص طلبات التسجيل كمان
function nameTaken_(u, exceptRow, inReq) {
  const k = u.toLowerCase();
  if (users_().some(function (x) { return x.row !== exceptRow && dn_(x.u).toLowerCase() === k; })) return true;
  if (!inReq) return false;
  const rs = reqSheet_(), rl = rs.getLastRow();
  return rl >= 2 && rs.getRange(2, 2, rl - 1, 1).getValues().some(function (r) { return dn_(r[0]).toLowerCase() === k; });
}

/* ----- من المتجر: دخول + طلب حساب ----- */
function login_(o) {
  const u = dn_(o.u).toLowerCase(), p = dn_(o.p);
  if (!u || !p) return jsonOut_({ ok: false });
  const cache = CacheService.getScriptCache();
  const key = "lgf_" + Utilities.base64EncodeWebSafe(u).slice(0, 80);
  const fails = parseInt(cache.get(key) || "0", 10);
  if (fails >= 5) return jsonOut_({ ok: false, locked: true });
  const hit = users_().filter(function (x) { return dn_(x.u).toLowerCase() === u && dn_(x.p) === p; })[0];
  if (hit) {
    if (!hit.on) return jsonOut_({ ok: false, off: true });
    cache.remove(key);
    if (o.fresh) usersSheet_().getRange(hit.row, 6).setValue(now_().slice(0, 16));
    const token = Utilities.getUuid() + Utilities.getUuid();
    CacheService.getScriptCache().put("backup_sess_" + token, hit.u, 21600);
    return jsonOut_({ ok: true, token: token, shop: hit.shop, phone: hit.phone, dist: hit.dist, wa: waOf_(hit.dist) || ownerWa_() });
  }
  const rs = reqSheet_(), rl = rs.getLastRow();
  if (rl >= 2 && rs.getRange(2, 2, rl - 1, 2).getValues().some(function (r) { return dn_(r[0]).toLowerCase() === u && dn_(r[1]) === p; })) {
    return jsonOut_({ ok: false, pending: true });
  }
  cache.put(key, String(fails + 1), 900); // 5 محاولات خاطئة = إيقاف 15 دقيقة
  return jsonOut_({ ok: false });
}

function reg_(o) {
  try {
    const u = dn_(o.u), p = dn_(o.p), shop = clean(s_(o.shop), 100), phone = clean(s_(o.phone), 20);
    checkCreds_(u, p, shop);
    return withLock_(function () {
      const cache = CacheService.getScriptCache();
      const n = parseInt(cache.get("regn") || "0", 10);
      if (n >= 300) throw new Error("طلبات كثيرة، جرّب بعد قليل");
      if (nameTaken_(u, 0, true)) throw new Error("اسم المستخدم مستخدم، اختر اسماً آخر");
      cache.put("regn", String(n + 1), 3600);
      const sh = reqSheet_();
      sh.getRange(sh.getLastRow() + 1, 1, 1, 5).setValues([[now_(), u, p, shop, phone]]);
      return jsonOut_({ ok: true });
    });
  } catch (e) {
    return jsonOut_({ ok: false, err: e.message });
  }
}

/* ----- من اللوحة: طلبات التسجيل ----- */
function adm_regs() {
  need_();
  const sh = reqSheet_(), last = sh.getLastRow(), out = [];
  if (last >= 2) {
    sh.getRange(2, 1, last - 1, 5).getValues().forEach(function (r, i) {
      if (s_(r[1]).trim()) out.push({ row: i + 2, stamp: s_(r[0]), u: s_(r[1]), p: s_(r[2]), shop: s_(r[3]), phone: s_(r[4]) });
    });
  }
  return out;
}

function adm_regAccept(row, stamp, dist) {
  need_();
  dist = s_(dist).trim();
  checkDist_(dist);
  return withLock_(function () {
    const sh = reqSheet_();
    checkRow_(sh, row, stamp);
    const v = sh.getRange(row, 1, 1, 5).getValues()[0];
    if (nameTaken_(s_(v[1]), 0, false)) throw new Error("اسم المستخدم موجود مسبقاً بين الزبائن");
    const us = usersSheet_();
    us.getRange(us.getLastRow() + 1, 1, 1, 7).setValues([[s_(v[1]), s_(v[2]), s_(v[3]), s_(v[4]), "", "", dist]]);
    sh.deleteRow(row);
    return "ok";
  });
}

function adm_regReject(row, stamp) {
  need_();
  const sh = reqSheet_();
  checkRow_(sh, row, stamp);
  sh.deleteRow(row);
  return "ok";
}

/* ----- من اللوحة: الزبائن ----- */
function adm_users() {
  need_();
  return { list: users_(), dists: dists_() };
}

function checkUser_(sh, row, u) {
  if (row < 2 || row > sh.getLastRow()) throw new Error("الزبون لم يعد موجوداً، حدّث القائمة");
  if (s_(sh.getRange(row, 1).getValue()).trim() !== s_(u).trim()) throw new Error("تغيّرت القائمة، حدّثها ثم أعد المحاولة");
}

function checkDist_(dist) {
  if (dist && !dists_().some(function (d) { return d.name === dist; })) throw new Error("الموزع غير موجود");
}

function adm_userSave(row, o) {
  need_();
  return withLock_(function () {
    const u = dn_(o.u), p = dn_(o.p), shop = clean(s_(o.shop), 100), phone = clean(s_(o.phone), 20), dist = s_(o.dist).trim();
    checkCreds_(u, p, shop);
    checkDist_(dist);
    if (nameTaken_(u, row, true)) throw new Error("اسم المستخدم مستخدم لزبون آخر");
    const sh = usersSheet_();
    if (row) {
      checkUser_(sh, row, o.old);
      sh.getRange(row, 1, 1, 4).setValues([[u, p, shop, phone]]);
      sh.getRange(row, 7).setValue(dist);
    } else {
      sh.getRange(sh.getLastRow() + 1, 1, 1, 7).setValues([[u, p, shop, phone, "", "", dist]]);
    }
    return "ok";
  });
}

function adm_userMove(row, u, dist) {
  need_();
  dist = s_(dist).trim();
  checkDist_(dist);
  const sh = usersSheet_();
  checkUser_(sh, row, u);
  sh.getRange(row, 7).setValue(dist);
  return "ok";
}

function adm_userToggle(row, u, on) {
  need_();
  const sh = usersSheet_();
  checkUser_(sh, row, u);
  sh.getRange(row, 5).setValue(on ? "" : "لا");
  return "ok";
}

function adm_userDelete(row, u) {
  need_();
  const sh = usersSheet_();
  checkUser_(sh, row, u);
  sh.deleteRow(row);
  return "ok";
}

/* ----- من اللوحة: الموزعين ----- */
function cleanWa_(t) {
  let w = dn_(t).replace(/\D/g, "");
  if (/^09\d{8}$/.test(w)) w = "963" + w.slice(1);
  if (w && (w.length < 8 || w.length > 15)) throw new Error("رقم الواتساب غير صحيح، اكتبه بصيغة دولية مثل 963945000000");
  return w;
}

// يغيّر اسم الموزع عند كل زبائنه (nw فاضي = يرجعوا لأنوار التاج)
function setDistForAll_(old, nw) {
  const sh = usersSheet_(), last = sh.getLastRow();
  if (last < 2) return;
  const rng = sh.getRange(2, 7, last - 1, 1);
  rng.setValues(rng.getValues().map(function (r) { return [s_(r[0]).trim() === old ? nw : s_(r[0])]; }));
}

function adm_distSave(old, name, wa, pin) {
  need_();
  return withLock_(function () {
    const n = clean(s_(name), 40).trim(), w = cleanWa_(wa);
    let p = s_(pin).trim();
    if (n.length < 2) throw new Error("اكتب اسم الموزع");
    if (n === HOME_GROUP) throw new Error("هذا الاسم محجوز");
    if (p && (p.length < 4 || p.length > 40)) throw new Error("رمز الموزع 4 خانات على الأقل");
    const list = dists_(), sh = distSheet_();
    if (list.some(function (d) { return d.name === n && d.name !== old; })) throw new Error("الموزع موجود مسبقاً");
    const cur = list.filter(function (d) { return d.name === old; })[0];
    if (cur) {
      if (!p) p = cur.pin; // فاضي = أبقِ الرمز الحالي
      sh.getRange(cur.row, 1, 1, 3).setValues([[n, w, p]]);
      if (old !== n) setDistForAll_(old, n);
    } else {
      sh.getRange(sh.getLastRow() + 1, 1, 1, 3).setValues([[n, w, p]]);
    }
    return n;
  });
}

function adm_distDelete(name) {
  need_();
  return withLock_(function () {
    const cur = dists_().filter(function (d) { return d.name === name; })[0];
    if (!cur) return "ok";
    setDistForAll_(name, "");
    distSheet_().deleteRow(cur.row);
    return "ok";
  });
}

/* ----- دخول اللوحة برمز (لأجهزة بدون حساب Google الخاص بك) ----- */
function adm(tok, fn, args) {
  if (!/^adm_[A-Za-z]+$/.test(fn) || typeof globalThis[fn] !== "function") throw new Error("غير مصرح");
  if (!isOwner_()) pinCheck_(tok);
  ADMIN_OK_ = true;
  return globalThis[fn].apply(null, args || []);
}

function pinCheck_(tok) {
  const pin = PropertiesService.getScriptProperties().getProperty("ADMIN_PIN");
  if (!pin) throw new Error("غير مصرح");
  const cache = CacheService.getScriptCache();
  const fails = parseInt(cache.get("pinf") || "0", 10);
  if (fails >= 8) throw new Error("محاولات كثيرة، جرّب بعد 15 دقيقة");
  if (s_(tok) !== pin) {
    cache.put("pinf", String(fails + 1), 900);
    throw new Error("رمز الدخول غير صحيح");
  }
  cache.remove("pinf");
}

function adm_ping() {
  need_();
  return "ok";
}

function adm_pinStatus() {
  need_();
  return { set: !!PropertiesService.getScriptProperties().getProperty("ADMIN_PIN"), owner: isOwner_() };
}

// تغيير رمز الدخول من لوحة التحكم. صاحب حساب Google بدون الرمز الحالي، وغيره لازم يكتبه.
function adm_setPin(current, nw) {
  need_();
  nw = s_(nw).trim();
  if (nw.length < 6 || nw.length > 40) throw new Error("الرمز الجديد 6 خانات على الأقل");
  if (!isOwner_()) pinCheck_(s_(current).trim());
  PropertiesService.getScriptProperties().setProperty("ADMIN_PIN", nw);
  return "ok";
}

// (اختياري) تعيين الرمز من المحرر بدل اللوحة: عدّل الرمز بالسطر التالي، شغّل الدالة مرة واحدة، ثم امسح الرمز من الكود
function setAdminPin() {
  const PIN = "ضع_الرمز_هنا";
  if (PIN.length < 6 || PIN === "ضع_الرمز_هنا") throw new Error("اكتب رمزاً من 6 خانات على الأقل");
  PropertiesService.getScriptProperties().setProperty("ADMIN_PIN", PIN);
}


// ===== نشاط الزبائن (ماذا فعل كل زبون ومتى) =====
const ACT_SHEET = "نشاط الزبائن";
const ACT_KINDS = { in: 1, q: 1, add: 1, cart: 1 }; // دخول | بحث | إضافة للسلة | فتح السلة

function actSheet_() { return sheet_(ACT_SHEET, ["التاريخ", "الوقت", "المستخدم", "النوع", "التفاصيل"]); }

function distForText_(text) {
  const byUser = {};
  users_().forEach(function (x) { byUser[dn_(x.u).toLowerCase()] = x.dist; });
  return distOfOrder_(text, byUser);
}

// يستقبلها doPost من المتجر: { t:"ev", u:"اسم المستخدم", list:[[وقت_ms, نوع, تفاصيل], ...] }
function events_(d) {
  try {
    const key = dn_(d.u).toLowerCase();
    if (!key || !Array.isArray(d.list)) return out("bad");
    const acc = users_().filter(function (x) { return dn_(x.u).toLowerCase() === key && x.on; })[0];
    if (!acc) return out("bad");
    const cache = CacheService.getScriptCache();
    const n = parseInt(cache.get("evn") || "0", 10);
    if (n >= 3000) return out("busy"); // سقف حماية: 3000 حدث بالساعة
    const now = Date.now(), tz = "Asia/Damascus", rows = [];
    d.list.slice(0, 40).forEach(function (e) {
      if (!Array.isArray(e) || !ACT_KINDS[e[1]]) return;
      let ts = Number(e[0]);
      if (!(ts > now - 6 * 3600000 && ts <= now + 60000)) ts = now;
      const dt = new Date(ts);
      rows.push([Utilities.formatDate(dt, tz, "yyyy-MM-dd"), Utilities.formatDate(dt, tz, "HH:mm:ss"), acc.u, e[1], clean(e[2], 80)]);
    });
    if (!rows.length) return out("ok");
    cache.put("evn", String(n + rows.length), 3600);
    const sh = actSheet_();
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, 5).setValues(rows);
    return out("ok");
  } catch (err) {
    return out("err");
  }
}

function lastRows_(sh, cols, max) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  const from = Math.max(2, last - max + 1);
  return sh.getRange(from, 1, last - from + 1, cols).getValues();
}

function firstRows_(sh, cols, max) {
  const n = Math.min(sh.getLastRow() - 1, max);
  return n < 1 ? [] : sh.getRange(2, 1, n, cols).getValues();
}

// range: today | yday | week ، silentDays: 7 | 14 | 30
function adm_activity(range, silentDays) {
  need_();
  const tz = "Asia/Damascus", now = new Date();
  const dayOf = function (back) { return Utilities.formatDate(new Date(now.getTime() - back * 86400000), tz, "yyyy-MM-dd"); };
  const nDays = range === "week" ? 7 : 1, offset = range === "yday" ? 1 : 0;
  const days = {};
  for (let i = 0; i < nDays; i++) days[dayOf(offset + i)] = 1;
  silentDays = [7, 14, 30].indexOf(Number(silentDays)) >= 0 ? Number(silentDays) : 7;

  const byU = {};
  users_().forEach(function (u) { byU[dn_(u.u).toLowerCase()] = u; });
  const recs = {};
  const rec = function (name) {
    const k = dn_(name).toLowerCase(), u = byU[k];
    if (!u) return null;
    return recs[k] || (recs[k] = { u: u.u, shop: u.shop, phone: u.phone, dist: u.dist, visits: 0, last: "", orders: 0, items: 0, ev: [] });
  };
  const seen = {}; // آخر ظهور لكل زبون (للغايبين) بغضّ النظر عن الفترة
  const touch = function (name, stamp) {
    const k = dn_(name).toLowerCase();
    if (byU[k] && (!seen[k] || stamp > seen[k])) seen[k] = stamp;
  };
  const terms = {}, adds = {};
  let hasEvents = false;

  const actSh = book_().getSheetByName(ACT_SHEET);
  if (actSh) {
    lastRows_(actSh, 5, 8000).forEach(function (r) {
      const date = s_(r[0]), time = s_(r[1]), kind = s_(r[3]), det = s_(r[4]);
      if (!date) return;
      hasEvents = true;
      touch(r[2], date + " " + time);
      if (!days[date]) return;
      const o = rec(r[2]);
      if (!o) return;
      if (kind === "in") o.visits++;
      o.ev.push([date, time.slice(0, 5), kind, det]);
      if (date + " " + time > o.last) o.last = date + " " + time;
      if (kind === "q") {
        const p = det.split("|"), term = p[0].trim(), cnt = parseInt(p[1], 10);
        if (term) { const t = terms[term] || (terms[term] = { t: term, n: 0, zero: 0 }); t.n++; if (cnt === 0) t.zero++; }
      } else if (kind === "add") {
        const nm = det.replace(/\s*×.*$/, "").trim();
        if (nm) adds[nm] = (adds[nm] || 0) + 1;
      }
    });
  }

  const ordSh = book_().getSheetByName(SHEET_NAME);
  if (ordSh) {
    firstRows_(ordSh, 5, 400).forEach(function (r) { // الطلبات الأحدث بأعلى الجدول
      const stamp = s_(r[0]), date = stamp.slice(0, 10);
      const m = s_(r[4]).match(/حساب:\s*([^\s|]+)/);
      if (!m) return;
      touch(m[1], stamp);
      if (!days[date]) return;
      const o = rec(m[1]);
      if (!o) return;
      const c = parseInt(r[3], 10) || 0;
      o.orders++; o.items += c;
      o.ev.push([date, stamp.slice(11, 16), "order", c + " صنف"]);
      if (stamp > o.last) o.last = stamp;
    });
  }

  const rows = Object.keys(recs).map(function (k) {
    const o = recs[k];
    o.ev.sort(function (a, b) { return (a[0] + a[1]) < (b[0] + b[1]) ? -1 : 1; });
    if (o.ev.length > 80) o.ev = o.ev.slice(-80);
    return o;
  }).sort(function (a, b) { return a.last < b.last ? 1 : -1; });

  const silentFrom = dayOf(silentDays);
  const silent = users_().filter(function (u) { return u.on; }).map(function (u) {
    const k = dn_(u.u).toLowerCase();
    const last = (seen[k] || s_(u.last)).slice(0, 10);
    return { u: u.u, shop: u.shop, phone: u.phone, dist: u.dist, last: last };
  }).filter(function (x) { return !x.last || x.last < silentFrom; })
    .sort(function (a, b) { return a.last < b.last ? -1 : 1; });

  const top = function (map, n) {
    return Object.keys(map).map(function (k) { return map[k]; }).sort(function (a, b) { return b.n - a.n; }).slice(0, n);
  };
  const ordered = rows.filter(function (r) { return r.orders > 0; }).length;
  const tl = Object.keys(terms).map(function (k) { return terms[k]; });
  return {
    range: range, silentDays: silentDays, hasEvents: hasEvents, rows: rows,
    totals: { customers: rows.length, ordered: ordered, noOrder: rows.length - ordered, visits: rows.reduce(function (a, r) { return a + r.visits; }, 0) },
    terms: tl.sort(function (a, b) { return b.n - a.n; }).slice(0, 12),
    noResult: tl.filter(function (x) { return x.zero > 0; }).sort(function (a, b) { return b.zero - a.zero; }).slice(0, 12),
    topAdd: top(Object.keys(adds).reduce(function (m, k) { m[k] = { t: k, n: adds[k] }; return m; }, {}), 10),
    silent: silent
  };
}


/* =====================================================================
   الطلبات: قراءة بصفحات، إجراءات جماعية، ZIP، القيمة
   أعمدة تبويب «الطلبات»: أ التاريخ | ب المحل | ج الموبايل | د العدد | هـ النص | و ملف الأمين | ز تم | ح القيمة
   ===================================================================== */
const ORD_COLS = 8;
const ORD_HEAD = ["التاريخ", "اسم المحل", "الموبايل", "عدد الأصناف", "نص الطلبية", "ملف الأمين", "تم", "القيمة"];
const ORD_PAGE = 300;
const ARCH_PREFIX = "أرشيف أنوار التاج ";

function stampStr_(a) {
  return a instanceof Date ? Utilities.formatDate(a, "Asia/Damascus", "yyyy-MM-dd HH:mm") : s_(a);
}

function num_(x) {
  const n = parseFloat(String(x == null ? "" : x).replace(/,/g, ""));
  return isFinite(n) ? n : 0;
}

function byUser_() {
  const m = {};
  users_().forEach(function (x) { m[dn_(x.u).toLowerCase()] = x.dist; });
  return m;
}

function userOfText_(text) {
  const m = s_(text).match(/حساب:\s*([^\s|]+)/);
  return m ? dn_(m[1]) : "";
}

function orderObj_(r, row, bu) {
  return { row: row, stamp: stampStr_(r[0]), shop: s_(r[1]), phone: s_(r[2]), count: s_(r[3]), text: s_(r[4]), link: s_(r[5]), done: s_(r[6]) === "تم", total: num_(r[7]), dist: distOfOrder_(s_(r[4]), bu) };
}

// صفحة طلبات: بدون dist = كل الطلبات (الأحدث أولاً)، مع dist = طلبات ذلك الموزع فقط
function readOrders_(sh, off, lim, dist) {
  const last = sh ? sh.getLastRow() : 0;
  off = Math.max(0, parseInt(off, 10) || 0);
  lim = Math.max(1, Math.min(parseInt(lim, 10) || ORD_PAGE, 600));
  if (last < 2) return { list: [], total: 0, more: false, sum: 0, noVal: 0 };
  const bu = byUser_();
  if (!dist) {
    const from = 2 + off, n = Math.max(0, Math.min(lim, last - from + 1));
    const v = n ? sh.getRange(from, 1, n, ORD_COLS).getValues() : [];
    const list = [];
    v.forEach(function (r, i) { if (s_(r[0]) || s_(r[1])) list.push(orderObj_(r, from + i, bu)); });
    const hv = sh.getRange(2, 8, last - 1, 1).getValues();
    let sum = 0, noVal = 0;
    hv.forEach(function (x) { const t = num_(x[0]); if (t > 0) sum += t; else noVal++; });
    return { list: list, total: last - 1, more: from + n - 1 < last, next: off + n, sum: sum, noVal: noVal };
  }
  const list = [];
  let seen = 0, sum = 0, noVal = 0;
  for (let from = 2; from <= last; from += 1000) {
    const n = Math.min(1000, last - from + 1);
    const v = sh.getRange(from, 1, n, ORD_COLS).getValues();
    for (let i = 0; i < v.length; i++) {
      const r = v[i];
      if (!s_(r[0]) && !s_(r[1])) continue;
      if (distOfOrder_(s_(r[4]), bu) !== dist) continue;
      const t = num_(r[7]);
      if (t > 0) sum += t; else noVal++;
      if (seen >= off && list.length < lim) list.push(orderObj_(r, from + i, bu));
      seen++;
    }
  }
  return { list: list, total: seen, more: off + list.length < seen, next: off + list.length, sum: sum, noVal: noVal };
}

function adm_orders(off) {
  need_();
  return readOrders_(book_().getSheetByName(SHEET_NAME), off, ORD_PAGE, "");
}

// يحوّل مفاتيح الطلبات القادمة من الشاشة {row, stamp, shop} إلى أرقام صفوف صحيحة حتى لو وصلت طلبات جديدة وتحرّكت الصفوف
function resolveRows_(sh, keys, dist) {
  if (!keys || !keys.length) throw new Error("لم تحدد أي طلب");
  if (keys.length > 600) throw new Error("حدّد 600 طلب كحد أقصى بالمرة الواحدة");
  const last = sh.getLastRow();
  if (last < 2) throw new Error("الطلبات لم تعد موجودة، حدّث القائمة");
  const ab = sh.getRange(2, 1, last - 1, 2).getValues();
  const idx = {};
  ab.forEach(function (r, i) {
    const k = stampStr_(r[0]) + "\u0001" + s_(r[1]);
    (idx[k] = idx[k] || []).push(i + 2);
  });
  const rows = [], seen = {};
  keys.forEach(function (k) {
    const stamp = s_(k.stamp), shop = s_(k.shop), row = parseInt(k.row, 10);
    let hit = 0;
    if (row >= 2 && row <= last && stampStr_(ab[row - 2][0]) === stamp && s_(ab[row - 2][1]) === shop) hit = row;
    else {
      const c = idx[stamp + "\u0001" + shop] || [];
      if (c.length === 1) hit = c[0];
      else throw new Error("تغيّرت قائمة الطلبات، حدّثها ثم أعد المحاولة");
    }
    if (!seen[hit]) { seen[hit] = 1; rows.push(hit); }
  });
  if (dist) {
    const ev = sh.getRange(2, 5, last - 1, 1).getValues(), bu = byUser_();
    rows.forEach(function (r) {
      if (distOfOrder_(s_(ev[r - 2][0]), bu) !== dist) throw new Error("غير مصرح");
    });
  }
  return rows.sort(function (a, b) { return a - b; });
}

function trashLinks_(links) {
  links.forEach(function (link) {
    const m = s_(link).match(/[-\w]{25,}/);
    if (m) { try { DriveApp.getFileById(m[0]).setTrashed(true); } catch (x) {} }
  });
}

function bulkOrders_(keys, action, dist) {
  if (["done", "undone", "delete"].indexOf(action) < 0) throw new Error("إجراء غير صحيح");
  if (dist && action === "delete") throw new Error("غير مصرح");
  const res = withLock_(function () {
    const sh = book_().getSheetByName(SHEET_NAME);
    if (!sh) throw new Error("لا توجد طلبات");
    const rows = resolveRows_(sh, keys, dist);
    const last = sh.getLastRow();
    if (action === "delete") {
      const fv = sh.getRange(2, 6, last - 1, 1).getValues();
      const links = rows.map(function (r) { return s_(fv[r - 2][0]); });
      // نحذف من الأسفل للأعلى بمجموعات متجاورة
      const desc = rows.slice().sort(function (a, b) { return b - a; });
      let i = 0;
      while (i < desc.length) {
        let j = i;
        while (j + 1 < desc.length && desc[j + 1] === desc[j] - 1) j++;
        sh.deleteRows(desc[j], j - i + 1);
        i = j + 1;
      }
      return { n: rows.length, links: links };
    }
    const rng = sh.getRange(2, 7, last - 1, 1), gv = rng.getValues();
    rows.forEach(function (r) { gv[r - 2][0] = action === "done" ? "تم" : ""; });
    rng.setValues(gv);
    return { n: rows.length, links: [] };
  });
  trashLinks_(res.links);
  return res.n;
}

function adm_ordersBulk(keys, action) {
  need_();
  return bulkOrders_(keys, action, "");
}

function zipFolder_() {
  const roots = DriveApp.getFoldersByName(FOLDER_NAME);
  const root = roots.hasNext() ? roots.next() : DriveApp.createFolder(FOLDER_NAME);
  const subs = root.getFoldersByName("ملفات مجمّعة");
  const f = subs.hasNext() ? subs.next() : root.createFolder("ملفات مجمّعة");
  try { // تنظيف ملفات ZIP الأقدم من يومين
    const old = Date.now() - 2 * 86400000, it = f.getFiles();
    while (it.hasNext()) { const x = it.next(); if (x.getDateCreated().getTime() < old) x.setTrashed(true); }
  } catch (e) {}
  return f;
}

// entries: [{link, shop}] ← يبني ملف ZIP واحد، لكل فاتورة ملف
function makeZip_(entries) {
  if (entries.length > 300) throw new Error("حدّد 300 طلب كحد أقصى لتنزيل ملفات الأمين");
  const blobs = [], used = {};
  let miss = 0;
  entries.forEach(function (e) {
    const m = s_(e.link).match(/[-\w]{25,}/);
    if (!m) { miss++; return; }
    try {
      const f = DriveApp.getFileById(m[0]);
      const b = f.getBlob();
      let nm = f.getName() || (e.shop + ".txt");
      if (used[nm]) {
        const dot = nm.lastIndexOf(".");
        let k = 2, cand;
        do { cand = dot > 0 ? nm.slice(0, dot) + " (" + k + ")" + nm.slice(dot) : nm + " (" + k + ")"; k++; } while (used[cand]);
        nm = cand;
      }
      used[nm] = 1;
      b.setName(nm);
      blobs.push(b);
    } catch (x) { miss++; }
  });
  if (!blobs.length) throw new Error("لا توجد ملفات أمين للطلبات المحددة");
  const name = "فواتير الأمين " + Utilities.formatDate(new Date(), "Asia/Damascus", "yyyy-MM-dd_HH-mm") + ".zip";
  const zip = Utilities.zip(blobs, name);
  let url = "";
  try { url = zipFolder_().createFile(zip).getUrl(); } catch (e) {}
  return { name: name, b64: Utilities.base64Encode(zip.getBytes()), count: blobs.length, miss: miss, url: url };
}

function zipByKeys_(keys, dist) {
  const sh = book_().getSheetByName(SHEET_NAME);
  if (!sh) throw new Error("لا توجد طلبات");
  const rows = resolveRows_(sh, keys, dist);
  if (rows.length > 300) throw new Error("حدّد 300 طلب كحد أقصى لتنزيل ملفات الأمين");
  const last = sh.getLastRow();
  const v = sh.getRange(2, 1, last - 1, 6).getValues();
  return makeZip_(rows.map(function (r) { return { link: s_(v[r - 2][5]), shop: s_(v[r - 2][1]) }; }));
}

function adm_ordersZip(keys) {
  need_();
  return zipByKeys_(keys, "");
}

/* =====================================================================
   الأرشفة الشهرية (ملف أرشيف لكل سنة، تبويب لكل شهر)
   ===================================================================== */
function archDays_() {
  return Math.max(60, parseInt(setting_("أيام الأكثر مبيعا", 60), 10) || 60);
}

function archFile_(year, create) {
  const props = PropertiesService.getScriptProperties(), k = "ARCH_" + year, id = props.getProperty(k);
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  if (!create) return null;
  const ss = SpreadsheetApp.create(ARCH_PREFIX + year);
  props.setProperty(k, ss.getId());
  return ss;
}

function archTab_(ss, key, create) {
  const name = "طلبات " + key;
  let sh = ss.getSheetByName(name);
  if (!sh && create) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, ORD_COLS).setValues([ORD_HEAD]);
    sh.setFrozenRows(1);
    sh.getRange("A:C").setNumberFormat("@");
    sh.setColumnWidth(5, 420);
    ["Sheet1", "ورقة1", "Sheet 1"].forEach(function (n) {
      const d = ss.getSheetByName(n);
      if (d && ss.getSheets().length > 1) { try { ss.deleteSheet(d); } catch (e) {} }
    });
  }
  return sh;
}

// دفعة واحدة: أقدم شهر مؤهل فقط، ننسخ ثم نتحقق ثم نحذف من الرئيسي
function archBatch_(cut, max) {
  return withLock_(function () {
    const sh = book_().getSheetByName(SHEET_NAME);
    if (!sh) return 0;
    const last = sh.getLastRow();
    if (last < 2) return 0;
    const a = sh.getRange(2, 1, last - 1, 1).getValues();
    let month = "";
    const pick = [];
    for (let i = a.length - 1; i >= 0 && pick.length < max; i--) {
      const st = stampStr_(a[i][0]).slice(0, 10);
      if (!/^\d{4}-\d{2}-\d{2}$/.test(st) || st >= cut) continue;
      const mo = st.slice(0, 7);
      if (!month) month = mo;
      if (mo === month) pick.push(i + 2);
    }
    if (!pick.length) return 0;
    pick.sort(function (x, y) { return x - y; });
    const lo = pick[0], hi = pick[pick.length - 1];
    const block = sh.getRange(lo, 1, hi - lo + 1, ORD_COLS).getValues();
    const rows = pick.map(function (r) {
      const x = block[r - lo];
      return [stampStr_(x[0]), s_(x[1]), s_(x[2]), x[3], s_(x[4]), s_(x[5]), s_(x[6]), x[7]];
    });
    const ss = archFile_(month.slice(0, 4), true);
    const tab = archTab_(ss, month, true);
    const before = tab.getLastRow();
    tab.getRange(before + 1, 1, rows.length, ORD_COLS).setValues(rows);
    SpreadsheetApp.flush();
    if (tab.getLastRow() !== before + rows.length) throw new Error("فشل التحقق من الأرشفة، لم يُحذف شيء");
    const chk = tab.getRange(before + rows.length, 1, 1, 2).getValues()[0];
    if (s_(chk[0]) !== rows[rows.length - 1][0] || s_(chk[1]) !== rows[rows.length - 1][1]) throw new Error("فشل التحقق من الأرشفة، لم يُحذف شيء");
    const desc = pick.slice().sort(function (x, y) { return y - x; });
    let i = 0;
    while (i < desc.length) {
      let j = i;
      while (j + 1 < desc.length && desc[j + 1] === desc[j] - 1) j++;
      sh.deleteRows(desc[j], j - i + 1);
      i = j + 1;
    }
    return rows.length;
  });
}

function archiveOld_() {
  const cut = Utilities.formatDate(new Date(Date.now() - archDays_() * 86400000), "Asia/Damascus", "yyyy-MM-dd");
  const t0 = Date.now();
  let moved = 0, guard = 0;
  while (guard++ < 60 && Date.now() - t0 < 4 * 60000) {
    const n = archBatch_(cut, 300);
    if (!n) break;
    moved += n;
  }
  return { moved: moved, days: archDays_() };
}

function archAuto() {
  archiveOld_();
}

function adm_archNow() {
  need_();
  return archiveOld_();
}

function adm_archTrigger(on) {
  need_();
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === "archAuto") ScriptApp.deleteTrigger(t);
  });
  if (on) ScriptApp.newTrigger("archAuto").timeBased().onMonthDay(1).atHour(4).create();
  return on ? "on" : "off";
}

function archMonths_() {
  const props = PropertiesService.getScriptProperties().getProperties(), out = [];
  Object.keys(props).forEach(function (k) {
    if (!/^ARCH_\d{4}$/.test(k)) return;
    try {
      const ss = SpreadsheetApp.openById(props[k]);
      ss.getSheets().forEach(function (sh) {
        const t = sh.getName().match(/^طلبات (\d{4}-\d{2})$/);
        if (t) out.push({ key: t[1], n: Math.max(0, sh.getLastRow() - 1), url: ss.getUrl() });
      });
    } catch (e) {}
  });
  out.sort(function (a, b) { return a.key < b.key ? 1 : -1; });
  return out;
}

function adm_archStatus() {
  need_();
  const on = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === "archAuto"; });
  const sh = book_().getSheetByName(SHEET_NAME);
  return { on: on, days: archDays_(), months: archMonths_(), main: sh ? Math.max(0, sh.getLastRow() - 1) : 0 };
}

function archTabByKey_(key) {
  key = s_(key);
  if (!/^\d{4}-\d{2}$/.test(key)) throw new Error("شهر غير صحيح");
  const ss = archFile_(key.slice(0, 4), false);
  const tab = ss ? archTab_(ss, key, false) : null;
  if (!tab) throw new Error("لا يوجد أرشيف لهذا الشهر");
  return tab;
}

function adm_archOrders(key, off) {
  need_();
  return readOrders_(archTabByKey_(key), off, ORD_PAGE, "");
}

function adm_archZip(key, rows) {
  need_();
  const tab = archTabByKey_(key), last = tab.getLastRow();
  if (!rows || !rows.length) throw new Error("لم تحدد أي طلب");
  if (rows.length > 300) throw new Error("حدّد 300 طلب كحد أقصى لتنزيل ملفات الأمين");
  const v = tab.getRange(1, 1, last, 6).getValues();
  const entries = [];
  rows.forEach(function (r) {
    r = parseInt(r, 10);
    if (r >= 2 && r <= last) entries.push({ link: s_(v[r - 1][5]), shop: s_(v[r - 1][1]) });
  });
  return makeZip_(entries);
}

/* =====================================================================
   أكثر الزبائن طلباً (الرئيسي + الأرشيف)
   ===================================================================== */
function topCustomers_(days, dist) {
  days = days === "all" ? 0 : (parseInt(days, 10) || 30);
  const cache = CacheService.getScriptCache();
  const ck = "top_" + days + "_" + Utilities.base64EncodeWebSafe(dist || "-").slice(0, 40);
  try { const c = cache.get(ck); if (c) return JSON.parse(c); } catch (e) {}
  const cut = days ? Utilities.formatDate(new Date(Date.now() - days * 86400000), "Asia/Damascus", "yyyy-MM-dd") : "";
  const bu = byUser_(), agg = {};
  let orders = 0, sum = 0;
  function eat(sh) {
    const last = sh ? sh.getLastRow() : 0;
    for (let from = 2; from <= last; from += 2000) {
      const n = Math.min(2000, last - from + 1);
      const v = sh.getRange(from, 1, n, ORD_COLS).getValues();
      for (let i = 0; i < v.length; i++) {
        const r = v[i], st = stampStr_(r[0]);
        if (!st || (cut && st.slice(0, 10) < cut)) continue;
        const text = s_(r[4]);
        if (dist && distOfOrder_(text, bu) !== dist) continue;
        const u = userOfText_(text), key = u ? u.toLowerCase() : "~" + nrm_(r[1]);
        const a = agg[key] || (agg[key] = { u: u, shop: s_(r[1]), phone: s_(r[2]), orders: 0, items: 0, total: 0, noVal: 0, last: "", first: "" });
        const t = num_(r[7]);
        a.orders++; a.items += num_(r[3]);
        if (t > 0) { a.total += t; sum += t; } else a.noVal++;
        if (!a.last || st > a.last) { a.last = st; a.shop = s_(r[1]) || a.shop; a.phone = s_(r[2]) || a.phone; }
        if (!a.first || st < a.first) a.first = st;
        orders++;
      }
    }
  }
  eat(book_().getSheetByName(SHEET_NAME));
  const cutMonth = cut ? cut.slice(0, 7) : "";
  archMonths_().forEach(function (mo) {
    if (cutMonth && mo.key < cutMonth) return;
    try { eat(archTabByKey_(mo.key)); } catch (e) {}
  });
  const list = Object.keys(agg).map(function (k) { return agg[k]; });
  list.sort(function (a, b) { return b.orders - a.orders || b.total - a.total; });
  const ordered = {};
  list.forEach(function (a) { if (a.u) ordered[a.u.toLowerCase()] = 1; });
  const none = users_().filter(function (x) {
    return x.on && (!dist || x.dist === dist) && !ordered[dn_(x.u).toLowerCase()];
  }).slice(0, 80).map(function (x) { return { shop: x.shop, phone: x.phone, last: x.last, dist: x.dist }; });
  const res = { days: days, orders: orders, sum: sum, customers: list.length, list: list.slice(0, 150), none: none };
  try { cache.put(ck, JSON.stringify(res), 600); } catch (e) {}
  return res;
}

function adm_topCustomers(days) {
  need_();
  return topCustomers_(days, "");
}

/* =====================================================================
   وحدات مخفية بالمتجر: نخزّنها داخل عمود «البيع» بعد خط عمودي:  «طرد فقط | إخفاء 1,3»
   (المتجر يقرأ عمود البيع أصلاً من items.json)
   ===================================================================== */
const HIDE_RE = /(?:^|\s*\|\s*)إخفاء\s*([0-9,،\s]+)\s*$/;

function hideNorm_(h) {
  const seen = {}, out = [];
  s_(h).replace(/،/g, ",").split(/[,\s]+/).forEach(function (x) {
    if (/^[123]$/.test(x) && !seen[x]) { seen[x] = 1; out.push(x); }
  });
  return out.sort().join(",");
}

function saleSplit_(v) {
  const t = s_(v), m = t.match(HIDE_RE);
  if (!m) return { base: t.trim(), hide: "" };
  return { base: t.slice(0, m.index).trim(), hide: hideNorm_(m[1]) };
}

function saleJoin_(base, hide) {
  base = s_(base).trim();
  hide = hideNorm_(hide);
  return hide ? (base ? base + " | " : "") + "إخفاء " + hide : base;
}

// إخفاء/إظهار وحدة (1/2/3) لأصناف محددة. لا نخفي الوحدة إن كانت الوحيدة المتبقية.
function adm_setUnitHide(rows, codes, unit, hide) {
  need_();
  unit = String(parseInt(unit, 10));
  if (["1", "2", "3"].indexOf(unit) < 0) throw new Error("وحدة غير صحيحة");
  const sh = itemsSheet_(), last = sh.getLastRow();
  if (last < 2 || !rows.length) return { done: 0, skipped: 0 };
  const v = sh.getRange(2, 1, last - 1, 9).getValues();
  for (let k = 0; k < rows.length; k++) {
    const idx = rows[k] - 2;
    if (idx < 0 || idx >= v.length || s_(v[idx][0]).trim() !== s_(codes[k]).trim()) throw new Error("تغيّر ترتيب الأصناف، حدّث القائمة");
  }
  const col = v.map(function (r) { return [r[8]]; });
  let done = 0, skipped = 0;
  rows.forEach(function (row) {
    const r = v[row - 2], sp = saleSplit_(r[8]);
    const have = [s_(r[2]).trim() ? "1" : "", s_(r[3]).trim() ? "2" : "", s_(r[5]).trim() ? "3" : ""].filter(function (x) { return x; });
    if (have.indexOf(unit) < 0) { skipped++; return; }
    let h = sp.hide ? sp.hide.split(",") : [];
    if (hide) {
      if (h.indexOf(unit) >= 0) { skipped++; return; }
      const left = have.filter(function (x) { return x !== unit && h.indexOf(x) < 0; });
      if (!left.length) { skipped++; return; }
      h.push(unit);
    } else {
      if (h.indexOf(unit) < 0) { skipped++; return; }
      h = h.filter(function (x) { return x !== unit; });
    }
    col[row - 2][0] = saleJoin_(sp.base, h.join(","));
    done++;
  });
  if (done) sh.getRange(2, 9, col.length, 1).setValues(col);
  return { done: done, skipped: skipped };
}

/* =====================================================================
   حسابات الزبائن: إجراءات جماعية
   ===================================================================== */
function adm_usersBulk(keys, action, arg) {
  need_();
  if (["on", "off", "move", "delete"].indexOf(action) < 0) throw new Error("إجراء غير صحيح");
  if (!keys || !keys.length) throw new Error("لم تحدد أي زبون");
  if (keys.length > 500) throw new Error("حدّد 500 زبون كحد أقصى بالمرة");
  return withLock_(function () {
    const sh = usersSheet_(), last = sh.getLastRow();
    if (last < 2) throw new Error("لا يوجد زبائن");
    const dist = s_(arg).trim();
    if (action === "move") checkDist_(dist);
    const names = sh.getRange(2, 1, last - 1, 1).getValues(), rows = [], seen = {};
    keys.forEach(function (k) {
      const row = parseInt(k.row, 10);
      if (row < 2 || row > last || s_(names[row - 2][0]).trim() !== s_(k.u).trim()) throw new Error("تغيّرت قائمة الزبائن، حدّثها ثم أعد المحاولة");
      if (!seen[row]) { seen[row] = 1; rows.push(row); }
    });
    if (action === "delete") {
      const desc = rows.slice().sort(function (a, b) { return b - a; });
      let i = 0;
      while (i < desc.length) {
        let j = i;
        while (j + 1 < desc.length && desc[j + 1] === desc[j] - 1) j++;
        sh.deleteRows(desc[j], j - i + 1);
        i = j + 1;
      }
    } else {
      const col = action === "move" ? 7 : 5;
      const rng = sh.getRange(2, col, last - 1, 1), vv = rng.getValues();
      rows.forEach(function (r) { vv[r - 2][0] = action === "move" ? dist : (action === "on" ? "" : "لا"); });
      rng.setValues(vv);
    }
    return rows.length;
  });
}

/* =====================================================================
   بوابة الموزع: رابط خاص ?d=1  +  اسم الموزع + رمزه (عمود ج بتبويب «الموزعين»)
   يرى طلبات وزبائن موزّعه فقط، يعدّل الاسم والهاتف، ولا يحذف شيئاً
   ===================================================================== */
var DIST_ = "";

function dstCheck_(name, pin) {
  name = s_(name).trim();
  pin = s_(pin).trim();
  const cache = CacheService.getScriptCache();
  const key = "dpf_" + Utilities.base64EncodeWebSafe(name).slice(0, 60);
  const fails = parseInt(cache.get(key) || "0", 10);
  if (fails >= 8) throw new Error("محاولات كثيرة، جرّب بعد 15 دقيقة");
  const d = dists_().filter(function (x) { return x.name === name; })[0];
  if (!d || !d.pin || d.pin !== pin) {
    cache.put(key, String(fails + 1), 900);
    throw new Error("الاسم أو الرمز غير صحيح");
  }
  cache.remove(key);
  return d;
}

function dst(name, pin, fn, args) {
  if (!/^dst_[A-Za-z]+$/.test(fn) || typeof globalThis[fn] !== "function") throw new Error("غير مصرح");
  DIST_ = dstCheck_(name, pin).name;
  return globalThis[fn].apply(null, args || []);
}

function needDist_() {
  if (!DIST_) throw new Error("غير مصرح");
}

function dst_ping() {
  needDist_();
  return { name: DIST_ };
}

function dst_orders(off) {
  needDist_();
  return readOrders_(book_().getSheetByName(SHEET_NAME), off, ORD_PAGE, DIST_);
}

function dst_orderDone(keys, done) {
  needDist_();
  return bulkOrders_(keys, done ? "done" : "undone", DIST_);
}

function dst_zip(keys) {
  needDist_();
  return zipByKeys_(keys, DIST_);
}

function dst_users() {
  needDist_();
  return users_().filter(function (u) { return u.dist === DIST_; }).map(function (u) {
    return { row: u.row, u: u.u, shop: u.shop, phone: u.phone, on: u.on, last: u.last };
  });
}

function dst_userSave(row, u, shop, phone) {
  needDist_();
  return withLock_(function () {
    const sh = usersSheet_();
    row = parseInt(row, 10);
    if (row < 2 || row > sh.getLastRow()) throw new Error("الزبون لم يعد موجوداً، حدّث القائمة");
    const r = sh.getRange(row, 1, 1, 7).getValues()[0];
    if (s_(r[0]).trim() !== s_(u).trim()) throw new Error("تغيّرت القائمة، حدّثها ثم أعد المحاولة");
    if (s_(r[6]).trim() !== DIST_) throw new Error("غير مصرح");
    const sn = clean(s_(shop), 100), ph = clean(s_(phone), 20);
    if (sn.length < 2) throw new Error("اكتب اسم المحل");
    sh.getRange(row, 3, 1, 2).setValues([[sn, ph]]);
    return "ok";
  });
}

function dst_stats(days) {
  needDist_();
  return topCustomers_(days, DIST_);
}

function adm_distInfo() {
  need_();
  let url = "";
  try { url = ScriptApp.getService().getUrl(); } catch (e) {}
  return { url: url };
}


// ===== واجهة لوحة التحكم (HTML + CSS + JS) =====
const ADMIN_HTML = String.raw`<!doctype html>
<html lang="ar" dir="rtl"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">
<meta name="theme-color" content="#2e7d32">
<title>لوحة تحكم أنوار التاج</title>
<link rel="preconnect" href="https://fonts.googleapis.com"><link href="https://fonts.googleapis.com/css2?family=Tajawal:wght@400;500;700;800&display=swap" rel="stylesheet">
<style>
:root{--g:#2e9d4f;--g2:#1f7a3a;--bg1:#eaf4ec;--bg2:#f7faf7;--card:rgba(255,255,255,.72);--card2:rgba(255,255,255,.9);--t:#14231a;--m:#66786c;--r:#d33b3b;--b:rgba(30,90,50,.14);--glass:rgba(255,255,255,.66);--sh:0 6px 22px rgba(20,60,30,.10);--inp:rgba(255,255,255,.95);--chip:rgba(255,255,255,.8)}
:root[data-theme=dark]{--g:#3ec46a;--g2:#2a9a4f;--bg1:#0b1410;--bg2:#101c16;--card:rgba(28,44,36,.62);--card2:rgba(34,54,44,.9);--t:#e8f3ec;--m:#95aa9d;--r:#ff6b6b;--b:rgba(120,200,150,.16);--glass:rgba(16,28,22,.66);--sh:0 8px 26px rgba(0,0,0,.45);--inp:rgba(20,34,27,.95);--chip:rgba(30,48,39,.8)}
*{box-sizing:border-box;-webkit-tap-highlight-color:transparent}
html{scroll-behavior:smooth;-webkit-text-size-adjust:100%}
body{margin:0;font-family:"Tajawal",system-ui,"Segoe UI",Tahoma,sans-serif;color:var(--t);min-height:100vh;padding-bottom:100px;background:radial-gradient(1200px 600px at 100% -10%,var(--bg1),transparent 60%),radial-gradient(900px 500px at -10% 30%,rgba(46,157,79,.12),transparent 60%),var(--bg2);background-attachment:fixed;-webkit-overflow-scrolling:touch;overscroll-behavior-y:contain;transition:background .3s,color .3s}
header{position:sticky;top:0;z-index:8;display:flex;align-items:center;gap:10px;padding:14px 16px;background:var(--glass);backdrop-filter:blur(18px) saturate(1.4);-webkit-backdrop-filter:blur(18px) saturate(1.4);border-bottom:1px solid var(--b)}
header .tt{flex:1}header .tt b{display:block;font-size:18px;font-weight:800}header .tt span{font-size:12px;color:var(--m)}
.ic{width:40px;height:40px;border-radius:12px;border:1px solid var(--b);background:var(--chip);color:var(--t);display:grid;place-items:center;font-size:18px;cursor:pointer}
main{padding:14px;max-width:780px;margin:0 auto;animation:fade .28s ease}
@keyframes fade{from{opacity:0;transform:translateY(8px)}to{opacity:1;transform:none}}
nav{position:fixed;bottom:12px;left:12px;right:12px;max-width:560px;margin:0 auto;display:flex;gap:4px;padding:6px;border-radius:22px;background:var(--glass);backdrop-filter:blur(20px) saturate(1.5);-webkit-backdrop-filter:blur(20px) saturate(1.5);border:1px solid var(--b);box-shadow:var(--sh);z-index:9;margin-bottom:env(safe-area-inset-bottom)}
nav button{flex:1;border:0;background:none;padding:8px 2px;font-size:12px;color:var(--m);font-family:inherit;border-radius:16px;transition:.2s;display:flex;flex-direction:column;align-items:center;gap:3px;font-weight:500}
nav button svg{width:22px;height:22px;stroke:currentColor;fill:none;stroke-width:1.9;stroke-linecap:round;stroke-linejoin:round}
nav button.on{color:#fff;background:linear-gradient(135deg,var(--g),var(--g2));box-shadow:0 4px 14px rgba(46,157,79,.38);font-weight:700}
.card{background:var(--card);backdrop-filter:blur(10px);-webkit-backdrop-filter:blur(10px);border:1px solid var(--b);border-radius:16px;padding:14px;margin-bottom:12px;box-shadow:var(--sh);transition:transform .18s,box-shadow .18s}
.card.new{border-right:4px solid var(--g)}
.row{display:flex;gap:8px;align-items:center;flex-wrap:wrap}.sp{flex:1}
.mut{color:var(--m);font-size:13px}
.badge{font-size:12px;padding:3px 10px;border-radius:99px;background:rgba(240,170,20,.18);color:#b67a00;font-weight:700}
:root[data-theme=dark] .badge{color:#f2c14e}
.badge.ok{background:rgba(46,157,79,.18);color:var(--g2)}
:root[data-theme=dark] .badge.ok{color:var(--g)}
button.b,a.b{border:0;border-radius:12px;padding:10px 16px;background:linear-gradient(135deg,var(--g),var(--g2));color:#fff;font-size:14px;font-family:inherit;font-weight:700;text-decoration:none;display:inline-block;cursor:pointer;box-shadow:0 4px 12px rgba(46,157,79,.28);transition:transform .12s,opacity .2s}
button.b:active,a.b:active{transform:scale(.96)}
button.b.o,a.b.o{background:var(--chip);color:var(--g2);border:1px solid var(--b);box-shadow:none}
:root[data-theme=dark] button.b.o,:root[data-theme=dark] a.b.o{color:var(--g)}
button.b.d{background:linear-gradient(135deg,#e25555,#c53030);box-shadow:0 4px 12px rgba(200,50,50,.3)}
button.b.s,a.b.s{padding:7px 12px;font-size:13px;border-radius:10px}
input,select,textarea{width:100%;padding:11px 12px;border:1px solid var(--b);border-radius:12px;font-size:15px;font-family:inherit;background:var(--inp);color:var(--t);outline:none;transition:border .2s,box-shadow .2s}
input:focus,select:focus{border-color:var(--g);box-shadow:0 0 0 3px rgba(46,157,79,.18)}
label{display:block;font-size:13px;color:var(--m);margin:12px 0 5px;font-weight:500}
pre{white-space:pre-wrap;word-break:break-word;background:var(--inp);border:1px solid var(--b);border-radius:12px;padding:12px;font-family:inherit;font-size:14px;margin:10px 0;line-height:1.7}
.chips{display:flex;gap:7px;margin:10px 0;flex-wrap:wrap;align-items:center}
.chip{padding:7px 14px;border-radius:99px;border:1px solid var(--b);background:var(--chip);font-size:13px;font-family:inherit;color:var(--t);transition:.2s;font-weight:500}
.chip.on{background:linear-gradient(135deg,var(--g),var(--g2));color:#fff;border-color:transparent;box-shadow:0 3px 10px rgba(46,157,79,.3)}
.grid{display:grid;grid-template-columns:1fr 1fr;gap:12px}
.stat{background:var(--card);backdrop-filter:blur(10px);-webkit-backdrop-filter:blur(10px);border:1px solid var(--b);border-radius:18px;padding:16px;text-align:center;box-shadow:var(--sh)}
.stat b{display:block;font-size:34px;font-weight:800;background:linear-gradient(135deg,var(--g),var(--g2));-webkit-background-clip:text;background-clip:text;color:transparent;line-height:1.2}
table{width:100%;border-collapse:separate;border-spacing:0;background:var(--card);border:1px solid var(--b);border-radius:16px;overflow:hidden;backdrop-filter:blur(10px)}
td,th{padding:10px;border-bottom:1px solid var(--b);text-align:center;font-size:14px}
tr:last-child td{border-bottom:0}
th{background:rgba(46,157,79,.14);font-weight:700}
.price{width:112px;text-align:center;font-weight:700}
#toast{position:fixed;bottom:104px;left:50%;transform:translateX(-50%) translateY(10px);background:rgba(20,30,24,.92);color:#fff;padding:11px 18px;border-radius:14px;opacity:0;transition:.28s;pointer-events:none;z-index:40;max-width:90%;backdrop-filter:blur(10px)}
#toast.show{opacity:1;transform:translateX(-50%)}
.modal{position:fixed;inset:0;background:rgba(0,0,0,.5);backdrop-filter:blur(4px);-webkit-backdrop-filter:blur(4px);display:flex;align-items:flex-end;justify-content:center;z-index:50;animation:fadeb .2s}
@keyframes fadeb{from{opacity:0}to{opacity:1}}
.modal .box{background:var(--card2);backdrop-filter:blur(24px);-webkit-backdrop-filter:blur(24px);border:1px solid var(--b);width:100%;max-width:560px;border-radius:24px 24px 0 0;padding:18px;max-height:92vh;overflow:auto;animation:up .28s ease;-webkit-overflow-scrolling:touch}
@keyframes up{from{transform:translateY(40px);opacity:0}to{transform:none;opacity:1}}
.empty{text-align:center;color:var(--m);padding:40px 0}
.sk{height:74px;border-radius:16px;margin-bottom:12px;background:linear-gradient(90deg,var(--card),var(--card2),var(--card));background-size:200% 100%;animation:sh 1.2s infinite}
@keyframes sh{from{background-position:200% 0}to{background-position:-200% 0}}
h3.t{margin:4px 2px 10px;font-size:19px;font-weight:800}
.wa{color:var(--acc,#2fd09a);font-weight:700;text-decoration:none}.wa:hover{text-decoration:underline}
</style></head><body>
<header><div class="tt"><b>لوحة تحكم أنوار التاج</b><span>مؤسسة أنوار التاج التجارية</span></div><button class="ic" id="th" title="الوضع الليلي">🌙</button></header>
<main id="m"></main>
<nav id="nav"></nav>
<div id="toast"></div>
<script>
var IC={r:'<svg viewBox="0 0 24 24"><circle cx="12" cy="8" r="4"/><path d="M4 21v-1a6 6 0 0 1 6-6h4a6 6 0 0 1 6 6v1"/></svg>',o:'<svg viewBox="0 0 24 24"><path d="M21 8l-9-5-9 5v8l9 5 9-5V8z"/><path d="M3 8l9 5 9-5M12 13v8"/></svg>',i:'<svg viewBox="0 0 24 24"><path d="M20 12l-8 8-9-9V3h8l9 9z"/><circle cx="7.5" cy="7.5" r="1.5"/></svg>',v:'<svg viewBox="0 0 24 24"><path d="M3 20h18M6 16v-5M11 16V6M16 16v-8M21 16v-3"/></svg>',s:'<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 00.3 1.8l.1.1a2 2 0 11-2.8 2.8l-.1-.1a1.7 1.7 0 00-1.8-.3 1.7 1.7 0 00-1 1.5V21a2 2 0 11-4 0v-.1a1.7 1.7 0 00-1.1-1.5 1.7 1.7 0 00-1.8.3l-.1.1a2 2 0 11-2.8-2.8l.1-.1a1.7 1.7 0 00.3-1.8 1.7 1.7 0 00-1.5-1H3a2 2 0 110-4h.1a1.7 1.7 0 001.5-1.1 1.7 1.7 0 00-.3-1.8l-.1-.1a2 2 0 112.8-2.8l.1.1a1.7 1.7 0 001.8.3H9a1.7 1.7 0 001-1.5V3a2 2 0 114 0v.1a1.7 1.7 0 001 1.5 1.7 1.7 0 001.8-.3l.1-.1a2 2 0 112.8 2.8l-.1.1a1.7 1.7 0 00-.3 1.8V9a1.7 1.7 0 001.5 1H21a2 2 0 110 4h-.1a1.7 1.7 0 00-1.5 1z"/></svg>'};
var TABS=[["o","","الطلبات"],["i","","الأصناف"],["v","","الزيارات"],["r","","الحسابات"],["s","","الإعدادات"]];
function theme(t){document.documentElement.setAttribute("data-theme",t);$("#th").textContent=t==="dark"?"☀️":"🌙";try{localStorage.setItem("th",t)}catch(e){}}
(function(){var t=null;try{t=localStorage.getItem("th")}catch(e){}if(!t)t=(window.matchMedia&&matchMedia("(prefers-color-scheme:dark)").matches)?"dark":"light";document.addEventListener("DOMContentLoaded",function(){});window.__t0=t})();
var tab="o",ST={shown:30,orders:null,of:"all",oq:"",open:null,iq:"",iflt:"all",items:null,itot:null,sets:null,vis:null};
var SK='<div class="sk"></div><div class="sk"></div><div class="sk"></div>';
function $(s){return document.querySelector(s)}
function esc(s){return String(s==null?"":s).replace(/[&<>"]/g,function(c){return {"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]})}
function toast(t){var e=$("#toast");e.textContent=t;e.className="show";setTimeout(function(){e.className=""},2200)}
var TOK="";try{TOK=localStorage.getItem("apin")||""}catch(e){}
function call(fn){
  var a=Array.prototype.slice.call(arguments,1);
  return new Promise(function(ok,no){
    google.script.run.withSuccessHandler(ok).withFailureHandler(function(e){no(e)}).adm(TOK,fn,a);
  });
}
function fail(e){toast("خطأ: "+(e&&e.message?e.message:e))}
function nav(){
  $("#nav").innerHTML=TABS.map(function(t){return '<button class="'+(t[0]===tab?"on":"")+'" data-t="'+t[0]+'">'+IC[t[0]]+'<span>'+t[2]+'</span></button>'}).join("");
  Array.prototype.forEach.call(document.querySelectorAll("#nav button"),function(b){b.onclick=function(){tab=b.getAttribute("data-t");nav();show()}});
}
function show(){
  window.scrollTo(0,0);
  if(tab==="o")vOrders();else if(tab==="i")vItems();else if(tab==="v")vVisits();else if(tab==="r")vRegs();else vSettings();
}
function sure(msg,yes){
  var d=document.createElement("div");d.className="modal";
  d.innerHTML='<div class="box"><p style="font-size:16px">'+esc(msg)+'</p><div class="row"><button class="b d sp" id="yy">نعم</button><button class="b o sp" id="nn">إلغاء</button></div></div>';
  document.body.appendChild(d);
  d.querySelector("#nn").onclick=function(){d.remove()};
  d.querySelector("#yy").onclick=function(){d.remove();yes()};
}
function norm(s){return String(s||"").replace(/[ً-ْـ]/g,"").replace(/[أإآ]/g,"ا").replace(/ى/g,"ي").replace(/ة/g,"ه").toLowerCase()}

/* ===== الطلبات ===== */
function fnum(n){return Math.round(+n||0).toLocaleString("en-US")}
function dl64(name,b64){
  var bin=atob(b64),n=bin.length,a=new Uint8Array(n);for(var i=0;i<n;i++)a[i]=bin.charCodeAt(i);
  var u=URL.createObjectURL(new Blob([a],{type:"application/zip"})),l=document.createElement("a");
  l.href=u;l.download=name;document.body.appendChild(l);l.click();
  setTimeout(function(){l.remove();URL.revokeObjectURL(u)},4000);
}
function zipDone(r){
  toast("تم تجهيز "+r.count+" ملف");
  if(!r.url)return;
  var d=modal('<b>تم تجهيز ملف ZIP</b><p class="mut">'+r.count+' فاتورة'+(r.miss?' • '+r.miss+' طلب بدون ملف':'')+'. إذا لم يبدأ التنزيل تلقائياً افتح الرابط:</p><a class="b" target="_blank" rel="noopener" href="'+esc(r.url)+'" style="width:100%;text-align:center">فتح ملف ZIP</a><button class="b o" id="zx" style="width:100%;margin-top:10px">إغلاق</button>');
  d.querySelector("#zx").onclick=function(){d.remove()};
}
function oselList(){return Object.keys(ST.osel||{}).map(function(k){return ST.osel[k]})}
function okey(o){return {row:o.row,stamp:o.stamp,shop:o.shop}}
function otabs(){return '<div class="chips"><button class="chip'+(ST.ot!=="a"?" on":"")+'" id="otc">الطلبات</button><button class="chip'+(ST.ot==="a"?" on":"")+'" id="ota">الأرشيف</button></div>'}
function bindOT(){
  $("#otc").onclick=function(){ST.ot="c";ST.osel={};ST.open=null;vOrders()};
  $("#ota").onclick=function(){ST.ot="a";ST.osel={};ST.open=null;vOrders()};
}
function ordCard(o,arc){
  var op=ST.open===o.row,on=!!ST.osel[o.row];
  var h='<div class="card'+(o.done?"":" new")+'"><div class="row"><input type="checkbox" data-sk="'+o.row+'" style="width:22px;height:22px;flex:none"'+(on?" checked":"")+'><div class="row sp" data-o="'+o.row+'" style="cursor:pointer"><b>'+esc(o.shop)+'</b><span class="badge '+(o.done?"ok":"")+'">'+(o.done?"تم":"جديد")+'</span>'+(o.dist?'<span class="badge ok">'+esc(o.dist)+'</span>':'')+'<span class="sp"></span><span class="mut">'+esc(o.stamp)+'</span></div></div>';
  h+='<div class="mut" style="margin-top:4px">'+wl(o.phone)+' • '+esc(o.count)+' صنف'+(o.total?' • <b style="color:var(--g2)">'+fnum(o.total)+' ل.س</b>':'')+'</div>';
  if(op){
    h+='<pre>'+esc(o.text)+'</pre><div class="row">';
    if(!arc)h+='<button class="b s" data-dn="'+o.row+'">'+(o.done?"إلغاء علامة تم":"✓ تم")+'</button>';
    if(o.link)h+='<a class="b s o" target="_blank" rel="noopener" href="'+esc(o.link)+'">ملف الأمين</a>';
    h+='<button class="b s o" data-cp="'+o.row+'">نسخ النص</button>';
    var wp=String(o.phone).replace(/[^0-9]/g,"");if(wp.charAt(0)==="0")wp="963"+wp.slice(1);
    if(wp)h+='<a class="b s o" target="_blank" rel="noopener" href="https://wa.me/'+wp+'">واتساب</a>';
    if(!arc)h+='<span class="sp"></span><button class="b s d" data-del="'+o.row+'">حذف</button>';
    h+='</div>';
  }
  return h+'</div>';
}
function ordToolbar(L,arc){
  var h='<div class="card" style="padding:10px"><div class="row"><b>المحدَّد</b><span class="sp"></span><span class="mut" id="osc">'+oselList().length+' محدد</span></div><div class="chips" style="margin:6px 0"><button class="b o s" id="osa">تحديد الكل ('+L.length+')</button><button class="b o s" id="osn">إلغاء التحديد</button></div><div class="chips" style="margin:0">';
  if(!arc)h+='<button class="b s" id="odn">✓ تم للمحدد</button><button class="b o s" id="oud">إلغاء «تم»</button>';
  h+='<button class="b o s" id="ozp">ملفات الأمين (ZIP)</button>';
  if(!arc)h+='<button class="b d s" id="odl">حذف المحدد</button>';
  return h+'</div></div>';
}
function ordBind(L,list,arc){
  function cnt(){if($("#osc"))$("#osc").textContent=oselList().length+" محدد"}
  function find(r){return list.filter(function(o){return o.row===r})[0]}
  each("#m [data-sk]",function(b){b.onchange=function(){var o=find(+b.getAttribute("data-sk"));if(b.checked)ST.osel[o.row]=okey(o);else delete ST.osel[o.row];cnt()}});
  $("#osa").onclick=function(){L.forEach(function(o){ST.osel[o.row]=okey(o)});each("#m [data-sk]",function(b){b.checked=true});cnt()};
  $("#osn").onclick=function(){ST.osel={};each("#m [data-sk]",function(b){b.checked=false});cnt()};
  each("#m [data-o]",function(b){b.onclick=function(){var r=+b.getAttribute("data-o");ST.open=ST.open===r?null:r;var y=window.scrollY;arc?vArch():vOrders();window.scrollTo(0,y)}});
  each("#m [data-cp]",function(b){b.onclick=function(){copy(find(+b.getAttribute("data-cp")).text)}});
  $("#ozp").onclick=function(){
    var S=oselList();if(!S.length){toast("حدّد طلباً واحداً على الأقل");return}
    toast("جارٍ تجهيز الملفات...");
    var pr=arc?call("adm_archZip",ST.ak,S.map(function(o){return o.row})):call("adm_ordersZip",S);
    pr.then(function(r){dl64(r.name,r.b64);zipDone(r)}).catch(fail)};
  if(!arc){
    var act=function(a){
      var S=oselList();if(!S.length){toast("حدّد طلباً واحداً على الأقل");return}
      function go(){call("adm_ordersBulk",S,a).then(function(n){
        if(a==="delete"){ST.orders=null;ST.open=null;ST.osel={};toast("تم حذف "+n+" طلب");vOrders();return}
        ST.orders.list.forEach(function(o){if(ST.osel[o.row])o.done=(a==="done")});
        ST.osel={};toast("تم ("+n+")");var y=window.scrollY;vOrders();window.scrollTo(0,y)}).catch(fail)}
      if(a==="delete")sure("حذف "+S.length+" طلب نهائياً مع ملفات الأمين الخاصة بها؟",go);else go();
    };
    $("#odn").onclick=function(){act("done")};
    $("#oud").onclick=function(){act("undone")};
    $("#odl").onclick=function(){act("delete")};
    each("#m [data-dn]",function(b){b.onclick=function(){var o=find(+b.getAttribute("data-dn"));
      call("adm_ordersBulk",[okey(o)],o.done?"undone":"done").then(function(){o.done=!o.done;var y=window.scrollY;vOrders();window.scrollTo(0,y)}).catch(fail)}});
    each("#m [data-del]",function(b){b.onclick=function(){var o=find(+b.getAttribute("data-del"));
      sure("حذف طلب "+o.shop+" نهائياً؟",function(){
        call("adm_ordersBulk",[okey(o)],"delete").then(function(){ST.orders=null;ST.open=null;ST.osel={};toast("تم الحذف");vOrders()}).catch(fail)})}});
  }
}
function sumLine(L){
  var s=0,nv=0;L.forEach(function(o){if(o.total>0)s+=o.total;else nv++});
  return '<div class="mut" style="margin:6px 0">'+L.length+' طلب ظاهر • إجمالي القيمة: <b>'+fnum(s)+' ل.س</b>'+(nv?' • '+nv+' بدون قيمة':'')+'</div>';
}
function vOrders(){
  var m=$("#m");
  if(ST.ot==="a"){vArch();return}
  if(!ST.orders){m.innerHTML=otabs()+SK;bindOT();ST.osel={};
    call("adm_orders",0).then(function(r){ST.orders=r;vOrders()}).catch(fail);return}
  var R=ST.orders,A=R.list,gs={};
  A.forEach(function(o){if(o.dist)gs[o.dist]=1});
  var gn=Object.keys(gs).sort();
  if(ST.od&&ST.od!=="~home"&&!gs[ST.od])ST.od="";
  var q=norm(ST.oq),L=A.filter(function(o){
    if(ST.of==="new"&&o.done)return false;if(ST.of==="done"&&!o.done)return false;
    if(ST.od==="~home"&&o.dist)return false;if(ST.od&&ST.od!=="~home"&&o.dist!==ST.od)return false;
    return !q||norm(o.shop).indexOf(q)>=0||String(o.phone).indexOf(q)>=0});
  var nn=A.filter(function(o){return !o.done}).length;
  var h=otabs()+'<div class="row"><b>'+R.total+' طلب</b><span class="mut">( '+nn+' جديد بالمعروض )</span><span class="sp"></span><button class="b o s" id="rf">تحديث</button></div>';
  h+='<input id="oq" placeholder="ابحث باسم المحل أو الرقم" value="'+esc(ST.oq)+'" style="margin:8px 0">';
  h+='<div class="chips">'+[["all","الكل"],["new","جديد"],["done","تم"]].map(function(c){return '<button class="chip '+(ST.of===c[0]?"on":"")+'" data-f="'+c[0]+'">'+c[1]+'</button>'}).join("")+'</div>';
  if(gn.length){
    var cg=function(f){return A.filter(f).length};
    h+='<div class="chips"><button class="chip '+(!ST.od?"on":"")+'" data-og="">كل المجموعات</button><button class="chip '+(ST.od==="~home"?"on":"")+'" data-og="~home">أنوار التاج ('+cg(function(o){return !o.dist})+')</button>'+gn.map(function(n){return '<button class="chip '+(ST.od===n?"on":"")+'" data-og="'+esc(n)+'">'+esc(n)+' ('+cg(function(o){return o.dist===n})+')</button>'}).join("")+'</div>';
  }
  h+=sumLine(L)+ordToolbar(L,false);
  if(!L.length)h+='<div class="empty">لا توجد طلبات</div>';
  L.forEach(function(o){h+=ordCard(o,false)});
  if(R.more)h+='<div style="text-align:center;margin:8px 0 16px"><button class="b o" id="omr">تحميل المزيد ('+(R.total-A.length)+' متبقي)</button></div>';
  m.innerHTML=h;
  bindOT();
  $("#rf").onclick=function(){ST.orders=null;ST.osel={};vOrders()};
  $("#oq").oninput=function(){ST.oq=this.value;var p=this.selectionStart;vOrders();var e=$("#oq");e.focus();try{e.setSelectionRange(p,p)}catch(x){}};
  each("#m [data-f]",function(b){b.onclick=function(){ST.of=b.getAttribute("data-f");vOrders()}});
  each("#m [data-og]",function(b){b.onclick=function(){ST.od=b.getAttribute("data-og");vOrders()}});
  if($("#omr"))$("#omr").onclick=function(){
    call("adm_orders",R.next).then(function(r){
      var seen={};A.forEach(function(o){seen[o.stamp+"|"+o.shop+"|"+o.phone+"|"+o.count]=1});
      r.list.forEach(function(o){if(!seen[o.stamp+"|"+o.shop+"|"+o.phone+"|"+o.count])A.push(o)});
      R.more=r.more;R.next=r.next;vOrders()}).catch(fail)};
  ordBind(L,A,false);
}
/* ----- الأرشيف ----- */
function vArch(){
  var m=$("#m"),top=otabs();
  if(!ST.am){m.innerHTML=top+SK;bindOT();call("adm_archStatus").then(function(r){ST.am=r;vArch()}).catch(fail);return}
  var M=ST.am.months;
  if(!M.length){m.innerHTML=top+'<div class="empty">لا يوجد أرشيف بعد.<br>الأرشفة تنقل الطلبات الأقدم من '+ST.am.days+' يوم، فعّلها من الإعدادات أو اضغط «أرشفة الآن».</div>';bindOT();return}
  if(!ST.ak)ST.ak=M[0].key;
  var chips='<div class="chips">'+M.map(function(x){return '<button class="chip'+(x.key===ST.ak?" on":"")+'" data-ak="'+x.key+'">'+x.key+' ('+x.n+')</button>'}).join("")+'</div>';
  function bindMonths(){each("#m [data-ak]",function(b){b.onclick=function(){ST.ak=b.getAttribute("data-ak");ST.ao=null;ST.osel={};ST.open=null;vArch()}})}
  if(!ST.ao||ST.ao.key!==ST.ak){
    m.innerHTML=top+chips+SK;bindOT();bindMonths();
    call("adm_archOrders",ST.ak,0).then(function(r){ST.ao={key:ST.ak,list:r.list,more:r.more,next:r.next,sum:r.sum,noVal:r.noVal,total:r.total};ST.osel={};vArch()}).catch(fail);return}
  var R=ST.ao,A=R.list,q=norm(ST.aq||"");
  var L=A.filter(function(o){return !q||norm(o.shop).indexOf(q)>=0||String(o.phone).indexOf(q)>=0||norm(o.text).indexOf(q)>=0});
  var h=top+chips+'<div class="mut" style="margin:6px 0">أرشيف '+esc(ST.ak)+': '+R.total+' طلب • إجمالي القيمة: <b>'+fnum(R.sum)+' ل.س</b>'+(R.noVal?' • '+R.noVal+' بدون قيمة':'')+'</div>';
  h+='<input id="aq" placeholder="ابحث باسم المحل أو الرقم أو بنص الطلب" value="'+esc(ST.aq||"")+'" style="margin:8px 0">';
  h+=sumLine(L)+ordToolbar(L,true);
  if(!L.length)h+='<div class="empty">لا توجد طلبات</div>';
  L.forEach(function(o){h+=ordCard(o,true)});
  if(R.more)h+='<div style="text-align:center;margin:8px 0 16px"><button class="b o" id="amr">تحميل المزيد</button></div>';
  m.innerHTML=h;bindOT();bindMonths();
  $("#aq").oninput=function(){ST.aq=this.value;var p=this.selectionStart;vArch();var e=$("#aq");e.focus();try{e.setSelectionRange(p,p)}catch(x){}};
  if($("#amr"))$("#amr").onclick=function(){
    call("adm_archOrders",ST.ak,R.next).then(function(r){r.list.forEach(function(o){A.push(o)});R.more=r.more;R.next=r.next;vArch()}).catch(fail)};
  ordBind(L,A,true);
}
/* ----- أكثر الزبائن طلباً (تبويب الزيارات) ----- */
function topBox(){
  var d=ST.tpd||30;
  return '<h3 class="t" style="margin-top:14px">أكثر الزبائن طلباً</h3><div class="chips">'+[[30,"30 يوم"],[90,"90 يوم"],[365,"سنة"],["all","الكل"]].map(function(c){return '<button class="chip'+(String(d)===String(c[0])?" on":"")+'" data-tp="'+c[0]+'">'+c[1]+'</button>'}).join("")+'<span class="sp"></span><button class="chip'+(ST.tps==="v"?"":" on")+'" data-ts="n">بعدد الطلبات</button><button class="chip'+(ST.tps==="v"?" on":"")+'" data-ts="v">بالقيمة</button></div><div id="tpl"></div>';
}
function drawTop(r){
  var el=$("#tpl");if(!el)return;
  var L=r.list.slice();
  if(ST.tps==="v")L.sort(function(a,b){return b.total-a.total||b.orders-a.orders});
  var h='<div class="grid" style="margin:8px 0"><div class="stat"><b>'+r.orders+'</b>طلب</div><div class="stat"><b style="font-size:24px">'+fnum(r.sum)+'</b>إجمالي القيمة (ل.س)</div></div>';
  if(!L.length)h+='<p class="mut">لا توجد طلبات بهذه الفترة.</p>';
  L.slice(0,40).forEach(function(c,k){
    h+='<div class="card"><div class="row"><b>'+(k+1)+'. '+esc(c.shop)+'</b><span class="sp"></span><span class="badge ok">'+c.orders+' طلب</span></div><div class="mut" style="margin-top:4px">'+(c.total?'القيمة: <b>'+fnum(c.total)+'</b> ل.س • متوسط الطلب: '+fnum(c.total/Math.max(1,c.orders-c.noVal))+' • ':'')+c.items+' صنف • آخر طلب: '+esc(String(c.last).slice(0,10))+(c.noVal?' • '+c.noVal+' طلب بدون قيمة':'')+'</div><div class="mut">'+wl(c.phone)+'</div></div>'});
  if(L.length>40)h+='<p class="mut">يظهر أعلى 40 زبون.</p>';
  if(r.none&&r.none.length){
    h+='<div class="row" style="margin-top:14px"><b>فعّالون بدون أي طلب بهذه الفترة ('+r.none.length+(r.none.length>=80?"+":"")+')</b><span class="sp"></span><button class="b o s" id="tnb">'+(ST.tnx?"إخفاء":"عرض")+'</button></div>';
    if(ST.tnx)r.none.forEach(function(x){h+='<div class="card"><div class="row"><b>'+esc(x.shop)+'</b>'+(x.dist?'<span class="badge ok">'+esc(x.dist)+'</span>':'')+'<span class="sp"></span><span class="mut">'+(x.last?'آخر دخول '+esc(x.last):'لم يدخل بعد')+'</span></div><div class="mut">'+wl(x.phone)+'</div></div>'});
  }
  el.innerHTML=h;
  if($("#tnb"))$("#tnb").onclick=function(){ST.tnx=!ST.tnx;drawTop(r)};
}
function loadTop(){
  var d=ST.tpd||30,k="t"+d;ST.topc=ST.topc||{};
  each("#m [data-tp]",function(b){b.onclick=function(){ST.tpd=b.getAttribute("data-tp")==="all"?"all":+b.getAttribute("data-tp");$("#tpb").innerHTML=topBox();loadTop()}});
  each("#m [data-ts]",function(b){b.onclick=function(){ST.tps=b.getAttribute("data-ts");$("#tpb").innerHTML=topBox();loadTop()}});
  if(ST.topc[k]){drawTop(ST.topc[k]);return}
  if($("#tpl"))$("#tpl").innerHTML=SK;
  call("adm_topCustomers",d).then(function(r){ST.topc[k]=r;drawTop(r)}).catch(fail);
}
function each(s,f){Array.prototype.forEach.call(document.querySelectorAll(s),f)}
function copy(t){var a=document.createElement("textarea");a.value=t;a.style.cssText="position:fixed;opacity:0";document.body.appendChild(a);a.select();try{document.execCommand("copy");toast("تم النسخ")}catch(e){toast("تعذر النسخ")}a.remove()}

/* ===== الأصناف ===== */
function loadItems(more){
  if(!ST.sel)ST.sel={};
  var y=window.scrollY,off=more===true?ST.items.length:0;
  call("adm_items",ST.iq,ST.iflt,off,ST.icat||"").then(function(r){
    ST.items=off?ST.items.concat(r.list):r.list;ST.itot=r;drawItems();if(off)window.scrollTo(0,y)}).catch(fail);
}
function selList(){return Object.keys(ST.sel||{}).map(function(c){return {code:c,row:ST.sel[c]}})}
function itabs(){return '<div class="chips"><button class="chip'+(ST.itab!=="c"?" on":"")+'" id="tI">الأصناف</button><button class="chip'+(ST.itab==="c"?" on":"")+'" id="tC">التصنيفات</button></div>'}
function bindTabs(){$("#tI").onclick=function(){ST.itab="i";vItems()};$("#tC").onclick=function(){ST.itab="c";vItems()}}
function vItems(){
  if(ST.itab==="c"){vCats();return}
  var m=$("#m");
  m.innerHTML=itabs()+'<div id="ih" class="mut" style="margin-top:8px"></div><input id="iq" placeholder="ابحث باسم الصنف أو رمزه" value="'+esc(ST.iq)+'" style="margin:8px 0"><div class="chips"><button class="chip" data-f="all">الكل</button><button class="chip" data-f="vis">ظاهر</button><button class="chip" data-f="hid">مخفي</button><button class="chip" data-f="np">بدون سعر</button><button class="chip" data-f="uh">وحدة مخفية</button><button class="chip" data-f="new">جديد</button></div>'+(ST.icat?'<div class="chips" style="margin-top:6px"><button class="chip on" id="cx">التصنيف: '+esc(ST.icat==="~none"?"بدون تصنيف":ST.icat)+' ✕</button></div>':'')+'<div class="chips" style="margin-top:6px"><button class="b o s" id="bh">إخفاء النتائج</button><button class="b o s" id="bs">إظهار النتائج</button><button class="b o s" id="bn1">تعليم المحدد كجديد</button><button class="b o s" id="bn0">إزالة «جديد» من المحدد</button><span class="sp"></span><button class="b s" id="ad">+ صنف جديد</button></div><div class="card" style="padding:10px"><div class="row"><b>المحدَّد</b><span class="sp"></span><span class="mut" id="sc">0 محدد</span></div><div class="chips" style="margin:6px 0"><button class="b o s" id="bsa">تحديد كل النتائج</button><button class="b o s" id="bsc">إلغاء التحديد</button><button class="b o s" id="bhs">إخفاء المحدد</button><button class="b o s" id="bss">إظهار المحدد</button><button class="b o s" id="bmc">نقل المحدد إلى تصنيف</button></div><div class="mut">الوحدة الافتراضية للمحدَّد:</div><div class="row"><select id="dsl" class="sp"><option value="2">الوحدة الثانية (شرحة/طرد...)</option><option value="1">الوحدة الأولى</option><option value="3">الوحدة الثالثة</option><option value="0">بدون افتراضي</option></select><button class="b s" id="bdf">تطبيق</button></div><div class="mut" style="margin-top:8px">إخفاء وحدة من المتجر للمحدَّد (الزبون ما بيشوفها):</div><div class="row"><select id="uhs" class="sp"><option value="1">الوحدة الأولى</option><option value="2">الوحدة الثانية</option><option value="3">الوحدة الثالثة</option></select><button class="b s" id="buh">إخفاء</button><button class="b o s" id="bus">إظهار</button></div></div><div id="il">'+SK+'</div>';
  var t;$("#iq").oninput=function(){ST.iq=this.value;clearTimeout(t);ST.sel={};t=setTimeout(loadItems,350)};
  each("[data-f]",function(b){b.onclick=function(){ST.iflt=b.getAttribute("data-f");ST.sel={};loadItems();chipset()}});
  bindTabs();if($("#cx"))$("#cx").onclick=function(){ST.icat="";ST.sel={};vItems()};
  $("#bhs").onclick=function(){bulkSel(false)};$("#bss").onclick=function(){bulkSel(true)};$("#bmc").onclick=moveCat;
  $("#bh").onclick=function(){bulk(false)};
  $("#bs").onclick=function(){bulk(true)};
  $("#ad").onclick=function(){editItem(null)};
  $("#bsa").onclick=function(){call("adm_itemKeys",ST.iq,ST.iflt,ST.icat||"").then(function(ks){ks.forEach(function(k){ST.sel[k[1]]=k[0]});drawItems();toast("تم تحديد "+ks.length)}).catch(fail)};
  $("#bsc").onclick=function(){ST.sel={};drawItems()};
  $("#bdf").onclick=applyBulkDef;
  $("#buh").onclick=function(){bulkUnit(true)};
  $("#bus").onclick=function(){bulkUnit(false)};
  $("#bn1").onclick=function(){bulkNew(true)};
  $("#bn0").onclick=function(){bulkNew(false)};
  chipset();loadItems();
}
function fw(t){return String(t||"").replace(/\s*ل+\s*ا+\s*يوجد.*$/,"").trim().split(/\s+/)[0]||""}
function nzu(t){return String(t||"").replace(/[ةه]/g,"ه").replace(/[أإآ]/g,"ا").trim()}
function curDef(it){var m=String(it.sale||"").match(/افتراضي\s*(\S+)/);if(!m)return 0;var w=nzu(m[1]),us=[it.u1,it.u2,it.u3];for(var i=0;i<3;i++){if(us[i]&&nzu(fw(us[i]))===w)return i+1}return -1}
function applyDef(it,slot){
  if(slot===0){if(String(it.sale||"").indexOf("افتراضي")>=0){it.sale="";return true}return false}
  var u=fw(slot===1?it.u1:slot===2?it.u2:it.u3);if(!u)return false;it.sale="افتراضي "+u;return true}
function chipset(){each("[data-f]",function(b){b.className="chip"+(b.getAttribute("data-f")===ST.iflt?" on":"")})}
function selCount(){return Object.keys(ST.sel||{}).length}
function applyBulkDef(){
  var S=selList();
  if(!S.length){toast("حدّد صنفاً واحداً على الأقل");return}
  var slot=+$("#dsl").value,nm=["بدون افتراضي","الوحدة الأولى","الوحدة الثانية","الوحدة الثالثة"][slot];
  sure("تعيين «"+nm+"» لـ "+S.length+" صنف؟ (تُتخطّى الأصناف التي ليس لها هذه الوحدة أو المقيّدة بـ«طرد فقط»)",function(){
    call("adm_setDefault",S.map(function(s){return s.row}),S.map(function(s){return s.code}),slot).then(function(r){
      (ST.items||[]).forEach(function(it){if(!ST.sel[it.code])return;var s=String(it.sale||"").trim();if(s&&s.indexOf("افتراضي")<0&&slot!==0)return;applyDef(it,slot)});
      toast("تم: "+r.done+(r.skipped?" • تُخطّي "+r.skipped:""));var y=window.scrollY;drawItems();window.scrollTo(0,y)}).catch(fail)});
}
function dfSel(it,k){
  var c=curDef(it),sl=String(it.sale||"").trim(),o='';
  if(c===-1)o+='<option value="keep" selected>افتراضي (غير معروف)</option>';
  else if(c===0&&sl)o+='<option value="keep" selected>'+esc(sl)+'</option>';
  o+='<option value="0"'+(c===0&&!sl?" selected":"")+'>بدون افتراضي</option>';
  [it.u1,it.u2,it.u3].forEach(function(u,i){var w=fw(u);if(w)o+='<option value="'+(i+1)+'"'+(c===i+1?" selected":"")+'>افتراضي: '+esc(w)+'</option>'});
  return '<select class="dfs" data-d="'+k+'" style="width:auto;max-width:150px;font-size:12px;padding:4px">'+o+'</select>';
}
function bulkUnit(hide){
  var S=selList();
  if(!S.length){toast("حدّد صنفاً واحداً على الأقل");return}
  var u=+$("#uhs").value,nm=["","الأولى","الثانية","الثالثة"][u];
  sure((hide?"إخفاء":"إظهار")+" الوحدة "+nm+" من المتجر لـ "+S.length+" صنف؟ (تُتخطّى الأصناف التي ليس لها هذه الوحدة، أو التي هي وحدتها الوحيدة)",function(){
    call("adm_setUnitHide",S.map(function(s){return s.row}),S.map(function(s){return s.code}),u,hide).then(function(r){
      toast("تم: "+r.done+(r.skipped?" • تُخطّي "+r.skipped:""));ST.sel={};loadItems()}).catch(fail)});
}
function hideNote(it){
  if(!it.hide)return "";
  var us=[it.u1,it.u2,it.u3],n=it.hide.split(",").map(function(i){return fw(us[i-1]||"")||("وحدة "+i)});
  return '<div style="color:#b67a00;font-size:12px;margin-top:2px">مخفي بالمتجر: '+esc(n.join("، "))+'</div>';
}
function bulkNew(on){
  var S=selList();
  if(!S.length){toast("حدّد صنفاً واحداً على الأقل");return}
  sure((on?"تعليم ":"إزالة «جديد» من ")+S.length+" صنف"+(on?" كجديد؟":"؟"),function(){
    call("adm_setNew",S.map(function(s){return s.row}),S.map(function(s){return s.code}),on).then(function(){
      (ST.items||[]).forEach(function(it){if(ST.sel[it.code])it.isNew=on});toast("تم");var y=window.scrollY;drawItems();window.scrollTo(0,y)}).catch(fail)});
}
function bulk(show){
  var r=ST.itot||{found:0};
  if(!r.found){toast("لا توجد نتائج");return}
  sure((show?"إظهار ":"إخفاء ")+r.found+" صنف (كل نتائج البحث الحالي) في المتجر؟"+(show?"":" (لا يُحذف شيء ويمكن إرجاعها)"),function(){
    call("adm_setVisibleQ",ST.iq,ST.iflt,ST.icat||"",show).then(function(n){toast("تم ("+n+")");loadItems()}).catch(fail)});
}
function bulkSel(show){
  var S=selList();
  if(!S.length){toast("حدّد صنفاً واحداً على الأقل");return}
  sure((show?"إظهار ":"إخفاء ")+S.length+" صنف محدد في المتجر؟",function(){
    call("adm_setVisible",S.map(function(s){return s.row}),S.map(function(s){return s.code}),show).then(function(){ST.sel={};toast("تم");loadItems()}).catch(fail)});
}
function moveCat(){
  var S=selList();
  if(!S.length){toast("حدّد صنفاً واحداً على الأقل");return}
  call("adm_cats").then(function(cs){
    var opts=cs.filter(function(c){return c.name}).map(function(c){return '<option value="'+esc(c.name)+'">'+esc(c.name)+' ('+c.count+')</option>'}).join("");
    var d=modal('<b>نقل '+S.length+' صنف إلى تصنيف</b><label>اختر تصنيفاً موجوداً</label><select id="mc_s"><option value="">— اختر —</option>'+opts+'</select><label>أو اكتب اسم تصنيف جديد</label><input id="mc_n" placeholder="تصنيف جديد" autocomplete="off"><div class="row" style="margin-top:12px"><button class="b sp" id="mc_go">نقل</button><button class="b o sp" id="mc_x">إلغاء</button></div>');
    d.querySelector("#mc_x").onclick=function(){d.remove()};
    d.querySelector("#mc_go").onclick=function(){
      var to=d.querySelector("#mc_n").value.trim()||d.querySelector("#mc_s").value;
      if(!to){toast("اختر تصنيفاً أو اكتب اسماً");return}
      call("adm_setCat",S.map(function(s){return s.row}),S.map(function(s){return s.code}),to).then(function(){d.remove();ST.sel={};toast("تم النقل إلى «"+to+"»");loadItems()}).catch(fail)};
  }).catch(fail);
}
/* ===== تبويب التصنيفات ===== */
function vCats(){
  var m=$("#m");m.innerHTML=itabs()+'<div id="cl">'+SK+'</div>';bindTabs();
  call("adm_cats").then(function(cs){
    ST.cats=cs;
    var h='<div class="mut" style="margin:10px 0">'+cs.length+' تصنيف. لنقل أصناف بين التصنيفات: ادخل «عرض الأصناف» وحدّدها ثم «نقل المحدد إلى تصنيف».</div>';
    cs.forEach(function(c,k){
      h+='<div class="card"><div class="row"><b>'+esc(c.name||"بدون تصنيف")+'</b><span class="sp"></span><span class="badge">'+c.count+' صنف</span>'+(c.hidden?'<span class="badge">'+c.hidden+' مخفي</span>':'')+'</div><div class="row" style="margin-top:10px"><button class="b o s sp" data-cv="'+k+'">عرض الأصناف</button>'+(c.name?'<button class="b o s sp" data-cr="'+k+'">تغيير الاسم</button>':'')+'<button class="b o s sp" data-ch="'+k+'">'+(c.hidden<c.count?"إخفاء الكل":"إظهار الكل")+'</button></div></div>'});
    $("#cl").innerHTML=h;
    each("#m [data-cv]",function(b){b.onclick=function(){var c=cs[+b.getAttribute("data-cv")];ST.icat=c.name||"~none";ST.itab="i";ST.iq="";ST.iflt="all";ST.sel={};vItems()}});
    each("#m [data-ch]",function(b){b.onclick=function(){var c=cs[+b.getAttribute("data-ch")],show=c.hidden>=c.count;
      sure((show?"إظهار":"إخفاء")+" كل أصناف «"+(c.name||"بدون تصنيف")+"» ("+c.count+")؟",function(){call("adm_catVisible",c.name,show).then(function(){toast("تم");vCats()}).catch(fail)})}});
    each("#m [data-cr]",function(b){b.onclick=function(){var c=cs[+b.getAttribute("data-cr")];
      var d=modal('<b>تغيير اسم التصنيف</b>'+fld("cn","الاسم الجديد",c.name)+'<p class="mut">إذا كتبت اسم تصنيف موجود، يندمج التصنيفان معاً.</p><div class="row" style="margin-top:12px"><button class="b sp" id="cr_go">حفظ</button><button class="b o sp" id="cr_x">إلغاء</button></div>');
      d.querySelector("#cr_x").onclick=function(){d.remove()};
      d.querySelector("#cr_go").onclick=function(){var n=d.querySelector("#f_cn").value.trim();
        call("adm_catRename",c.name,n).then(function(k){d.remove();toast("تم تغيير "+k+" صنف");vCats()}).catch(fail)}}});
  }).catch(fail);
}
function drawItems(){
  var r=ST.itot,h="";
  if($("#ih"))$("#ih").innerHTML='<div class="mut">'+r.total+' صنف • مخفي: '+r.hidden+' • بدون سعر: '+r.noPrice+' • النتائج: '+r.found+' (معروض '+ST.items.length+')</div>';
  if(!ST.items.length)h='<div class="empty">لا توجد نتائج</div>';
  ST.items.forEach(function(it,k){
    h+='<div class="card" style="'+(it.hidden?"opacity:.55":"")+'"><div class="row"><input type="checkbox" data-c="'+k+'" style="width:20px;height:20px;flex:none"'+(ST.sel[it.code]?" checked":"")+'><div class="sp"><b>'+esc(it.name)+'</b>'+(it.isNew?' <span style="background:#ef6c00;color:#fff;border-radius:6px;padding:1px 6px;font-size:11px">جديد</span>':'')+'<div class="mut">'+esc(it.code)+' • '+esc(it.u1)+(it.u2?" / "+esc(it.u2)+" "+esc(it.c2):"")+(it.u3?" / "+esc(it.u3)+" "+esc(it.c3):"")+'</div>'+hideNote(it)+'</div></div><div class="row" style="margin-top:8px">';
    h+='<input class="price" inputmode="decimal" placeholder="السعر" data-p="'+k+'" value="'+(it.price?esc(it.price):"")+'"><button class="b o s" data-v="'+k+'">'+(it.hidden?"إظهار":"إخفاء")+'</button><button class="b o s" data-n="'+k+'">'+(it.isNew?'إلغاء جديد':'جديد')+'</button><button class="b o s" data-e="'+k+'">تعديل</button></div><div class="row" style="margin-top:8px"><span class="mut">الافتراضي:</span>'+dfSel(it,k)+'</div></div>';
  });
  if(r.more)h+='<div style="text-align:center;margin:8px 0 16px"><button class="b o" id="mr">عرض المزيد ('+(r.found-ST.items.length)+')</button></div>';
  $("#il").innerHTML=h;
  if($("#sc"))$("#sc").textContent=selCount()+" محدد";
  each("[data-c]",function(b){b.onchange=function(){var it=ST.items[+b.getAttribute("data-c")];if(b.checked)ST.sel[it.code]=it.row;else delete ST.sel[it.code];$("#sc").textContent=selCount()+" محدد"}});
  each("[data-d]",function(s){s.onchange=function(){var it=ST.items[+s.getAttribute("data-d")];if(s.value==="keep")return;var slot=+s.value;
    call("adm_setDefault",[it.row],[it.code],slot,true).then(function(r){if(r.done)applyDef(it,slot);else toast("لا شيء يتغيّر");drawItems();if(r.done)toast("تم")}).catch(fail)}});
  if($("#mr"))$("#mr").onclick=function(){loadItems(true)};
  each("[data-p]",function(inp){inp.onchange=function(){
    var it=ST.items[+inp.getAttribute("data-p")],v=inp.value.replace(/,/g,"").trim();
    call("adm_itemPrice",it.row,it.code,v).then(function(){it.price=v;toast("تم حفظ السعر")}).catch(fail)}});
  each("[data-v]",function(b){b.onclick=function(){var it=ST.items[+b.getAttribute("data-v")];
    call("adm_setVisible",[it.row],[it.code],!!it.hidden).then(function(){it.hidden=!it.hidden;toast(it.hidden?"أُخفي":"صار ظاهراً");loadItems()}).catch(fail)}});
  each("[data-n]",function(b){b.onclick=function(){var it=ST.items[+b.getAttribute("data-n")];
    call("adm_setNew",[it.row],[it.code],!it.isNew).then(function(){it.isNew=!it.isNew;toast(it.isNew?"عُلّمت جديدة":"أُزيلت من الجديد");var y=window.scrollY;drawItems();window.scrollTo(0,y)}).catch(fail)}});
  each("[data-e]",function(b){b.onclick=function(){editItem(ST.items[+b.getAttribute("data-e")])}});
}
function saleOpts(it){
  var cur=String(it.sale||"").trim(),std=["","طرد فقط"],o='',seen={};
  function add(v,l){if(seen[v])return;seen[v]=1;o+='<option value="'+esc(v)+'"'+(v===cur?" selected":"")+'>'+esc(l)+'</option>'}
  add("","عادي");add("طرد فقط","طرد فقط");
  [it.u1,it.u2,it.u3].forEach(function(u){var w=fw(u);if(w)add("افتراضي "+w,"افتراضي: "+w)});
  if(cur&&!seen[cur])add(cur,"الحالي: "+cur);
  return o}
function editItem(it){
  var n=!it;it=it||{row:0,code:"",name:"",u1:"",u2:"",c2:"",u3:"",c3:"",cat:"",sale:"",price:"",hide:""};
  var d=document.createElement("div");d.className="modal";
  function f(id,lb,v,ex){return '<label>'+lb+'</label><input id="f_'+id+'" value="'+esc(v)+'" '+(ex||"")+'>'}
  d.innerHTML='<div class="box"><b style="font-size:17px">'+(n?"صنف جديد":"تعديل صنف")+'</b>'+
    f("code","الرمز",it.code,n?"":"readonly")+f("name","الاسم",it.name)+
    '<div class="grid"><div>'+f("u1","الوحدة الأولى",it.u1)+'</div><div>'+f("price","السعر",it.price,'inputmode="decimal"')+'</div>'+
    '<div>'+f("u2","الوحدة الثانية",it.u2)+'</div><div>'+f("c2","العدد",it.c2,'inputmode="numeric"')+'</div>'+
    '<div>'+f("u3","الوحدة الثالثة",it.u3)+'</div><div>'+f("c3","العدد٣",it.c3,'inputmode="numeric"')+'</div></div>'+
    f("cat","التصنيف",it.cat)+
    '<label>البيع</label><select id="f_sale">'+saleOpts(it)+'</select>'+
    '<label>إخفاء وحدات من المتجر</label><div class="row" style="gap:16px">'+[1,2,3].map(function(i){var nm=fw(it["u"+i])||("وحدة "+i),on=(","+(it.hide||"")+",").indexOf(","+i+",")>=0;return '<label style="margin:0;display:flex;gap:6px;align-items:center;color:var(--t)"><input type="checkbox" id="f_h'+i+'" style="width:20px;height:20px"'+(on?" checked":"")+'>'+esc(nm)+'</label>'}).join("")+'</div>'+
    '<div class="row" style="margin-top:14px"><button class="b sp" id="sv">حفظ</button><button class="b o sp" id="cx">إغلاق</button>'+(n?"":'<button class="b d" id="dl">حذف الصنف</button>')+'</div></div>';
  document.body.appendChild(d);
  function g(id){return d.querySelector("#f_"+id).value.trim()}
  d.querySelector("#cx").onclick=function(){d.remove()};
  d.querySelector("#sv").onclick=function(){
    var o={code:g("code"),name:g("name"),u1:g("u1"),u2:g("u2"),c2:g("c2"),u3:g("u3"),c3:g("c3"),cat:g("cat"),sale:g("sale"),price:g("price"),hide:[1,2,3].filter(function(i){return d.querySelector("#f_h"+i).checked}).join(",")};
    if(!o.code||!o.name){toast("الرمز والاسم مطلوبان");return}
    call("adm_itemSave",n?0:it.row,o).then(function(){d.remove();toast("تم الحفظ");loadItems()}).catch(fail)};
  if(!n)d.querySelector("#dl").onclick=function(){sure("حذف الصنف «"+it.name+"» نهائياً؟",function(){
    call("adm_itemDelete",it.row,it.code).then(function(){d.remove();toast("تم الحذف");loadItems()}).catch(fail)})};
}

/* ===== الزيارات ===== */
var EVN={in:"دخل التطبيق",cart:"فتح السلة",order:"أرسل طلبية"};
function evLine(e){
  var k=e[2],d=e[3],p;
  if(k==="q"){p=d.split("|");return 'بحث: «'+esc(p[0])+'» — '+(p[1]==="0"?'<b style="color:#e05555">بدون نتيجة</b>':esc(p[1])+' نتيجة')}
  if(k==="add")return 'أضاف: '+esc(d);
  if(k==="cart")return 'فتح السلة ('+esc(d)+' صنف)';
  if(k==="order")return '<b style="color:var(--acc,#2fd09a)">أرسل طلبية ('+esc(d)+')</b>';
  return EVN[k]||esc(k);
}
function vVisits(){
  var m=$("#m"),R=ST.vr||"today",SD=ST.sd||7;
  if(!ST.act||ST.act.range!==R||ST.act.silentDays!==SD){m.innerHTML=SK;
    call("adm_activity",R,SD).then(function(r){ST.act=r;vVisits()}).catch(fail);return}
  if(!ST.vis){m.innerHTML=SK;call("adm_visits").then(function(r){ST.vis=r;vVisits()}).catch(fail);return}
  var a=ST.act,T=a.totals,wk=R==="week";
  var h='<div class="row"><h3 class="t">الزيارات</h3><span class="sp"></span><button class="b o s" id="rf">تحديث</button></div>';
  h+='<div class="chips">'+[["today","اليوم"],["yday","أمس"],["week","7 أيام"]].map(function(c){return '<button class="chip'+(R===c[0]?' on':'')+'" data-vr="'+c[0]+'">'+c[1]+'</button>'}).join("")+'</div><div class="grid" style="margin:10px 0">';
  [[T.customers,"زبون دخل"],[T.ordered,"أرسل طلبية"],[T.noOrder,"دخل بدون طلب"],[T.visits,"مرة دخول"]].forEach(function(s){h+='<div class="stat"><b>'+s[0]+'</b>'+s[1]+'</div>'});
  h+='</div>';
  h+='<div id="tpb">'+topBox()+'</div>';
  if(!a.hasEvents)h+='<p class="mut">سجل نشاط الزبائن (البحث، السلة...) يبدأ بعد تحديث المتجر، وسيمتلئ تدريجياً مع دخول الزبائن.</p>';
  h+='<h3 class="t" style="margin-top:14px">الزبائن'+(wk?' (آخر 7 أيام)':'')+'</h3>';
  if(!a.rows.length)h+='<p class="mut">لا يوجد نشاط للزبائن في هذه الفترة.</p>';
  a.rows.forEach(function(r,k){
    var open=ST.vx&&ST.vx[r.u];
    h+='<div class="card" data-vc="'+k+'" style="cursor:pointer"><div class="row"><b>'+esc(r.shop)+'</b>'+(r.dist?'<span class="badge ok">'+esc(r.dist)+'</span>':'')+'<span class="sp"></span>'+(r.orders?'<span class="badge ok">طلب ('+r.orders+')</span>':'<span class="badge">بدون طلب</span>')+'</div><div class="mut" style="margin-top:4px">آخر ظهور: '+esc((r.last||"").slice(wk?5:11,16))+' • '+r.visits+' دخول • '+wl(r.phone)+'</div>';
    if(open){
      h+='<div style="margin-top:8px;border-top:1px solid var(--line,#25402f);padding-top:6px">';
      if(!r.ev.length)h+='<div class="mut">لا توجد تفاصيل.</div>';
      r.ev.forEach(function(e){h+='<div style="padding:3px 0"><span class="mut">'+(wk?esc(e[0].slice(5))+' ':'')+esc(e[1])+'</span> &nbsp; '+evLine(e)+'</div>'});
      h+='</div>';
    }
    h+='</div>'});
  h+='<div class="row" style="margin-top:18px"><h3 class="t">غايبون</h3><span class="sp"></span></div><div class="chips">'+[7,14,30].map(function(d){return '<button class="chip'+(SD===d?' on':'')+'" data-sd="'+d+'">أكثر من '+d+' يوم</button>'}).join("")+'</div>';
  if(!a.silent.length)h+='<p class="mut">كل الزبائن الفعالين دخلوا خلال هذه المدة.</p>';
  a.silent.forEach(function(s){h+='<div class="card"><div class="row"><b>'+esc(s.shop)+'</b>'+(s.dist?'<span class="badge ok">'+esc(s.dist)+'</span>':'')+'<span class="sp"></span><span class="mut">'+(s.last?'آخر ظهور '+esc(s.last):'لم يدخل بعد')+'</span></div><div class="mut" style="margin-top:4px">'+wl(s.phone)+'</div></div>'});
  function list(title,arr,fmt){
    if(!arr.length)return '';
    var x='<h3 class="t" style="margin-top:18px">'+title+'</h3><div class="card">';
    arr.forEach(function(e){x+='<div class="row" style="padding:3px 0"><span class="sp">'+esc(e.t)+'</span><span class="mut">'+fmt(e)+'</span></div>'});
    return x+'</div>';
  }
  h+=list("الأكثر بحثاً",a.terms,function(e){return e.n+' مرة'});
  h+=list("بحث بدون نتيجة (مواد ناقصة؟)",a.noResult,function(e){return e.zero+' مرة'});
  h+=list("الأكثر إضافة للسلة",a.topAdd,function(e){return e.n+' مرة'});
  var v=ST.vis;
  h+='<h3 class="t" style="margin-top:20px">إحصاءات الزوار العامة</h3><div class="grid" style="margin:10px 0">';
  [["اليوم",v.today],["آخر 7 أيام",v.week],["آخر 30 يوماً",v.month],["الإجمالي",v.all]].forEach(function(s){
    h+='<div class="stat"><b>'+s[1][0]+'</b>زيارة<div class="mut">'+s[1][1]+' زائر مختلف</div><div class="mut">'+s[0]+'</div></div>'});
  h+='</div><table><tr><th>اليوم</th><th>الزيارات</th><th>الزوار</th></tr>';
  v.days.forEach(function(d){h+='<tr><td>'+esc(d[0])+'</td><td>'+d[1]+'</td><td>'+d[2]+'</td></tr>'});
  h+='</table><p class="mut">زياراتك أنت: افتح المتجر مرة بالرابط الذي ينتهي بـ ?me=1 فلا تُحسب.</p>';
  m.innerHTML=h;
  $("#rf").onclick=function(){ST.act=null;ST.vis=null;ST.topc=null;vVisits()};
  loadTop();
  each("#m [data-vr]",function(b){b.onclick=function(){ST.vr=b.getAttribute("data-vr");vVisits()}});
  each("#m [data-sd]",function(b){b.onclick=function(){ST.sd=+b.getAttribute("data-sd");vVisits()}});
  each("#m [data-vc]",function(c){c.onclick=function(){var r=a.rows[+c.getAttribute("data-vc")];ST.vx=ST.vx||{};ST.vx[r.u]=!ST.vx[r.u];var y=window.scrollY;vVisits();window.scrollTo(0,y)}});
}

/* ===== الحسابات: طلبات التسجيل + الزبائن + الموزعين ===== */
var OFF="~off";
function vRegs(){
  var m=$("#m");
  if(!ST.regs){m.innerHTML=SK;call("adm_regs").then(function(r){ST.regs=r;vRegs()}).catch(fail);return}
  if(!ST.acc){m.innerHTML=SK;call("adm_users").then(function(r){ST.acc=r;vRegs()}).catch(fail);return}
  var A=ST.acc,G=ST.grp||"";
  if(G!==""&&G!==OFF&&!A.dists.some(function(d){return d.name===G}))G=ST.grp="";
  TABS[3][2]=ST.regs.length?"الحسابات ("+ST.regs.length+")":"الحسابات";nav();
  function inG(u,g){return g===OFF?!u.on:(u.on&&u.dist===g)}
  function cnt(g){return A.list.filter(function(u){return inG(u,g)}).length}
  function chip(g,n){return '<button class="chip'+(G===g?' on':'')+'" data-g="'+esc(g)+'">'+esc(n)+' ('+cnt(g)+')</button>'}
  var h='<div class="row"><h3 class="t">طلبات إنشاء حساب</h3><span class="sp"></span><button class="b o s" id="rf">تحديث</button></div>';
  if(!ST.regs.length)h+='<p class="mut">لا يوجد طلبات جديدة.</p>';
  ST.regs.forEach(function(r){
    h+='<div class="card new"><b>'+esc(r.shop)+'</b><div class="mut">'+esc(r.stamp)+'</div><div>المستخدم: <b>'+esc(r.u)+'</b> &nbsp; كلمة المرور: <b>'+esc(r.p)+'</b></div><div class="mut">'+wl(r.phone)+'</div><div class="row" style="margin-top:10px"><button class="b sp" data-ra="'+r.row+'">قبول</button><button class="b d sp" data-rd="'+r.row+'">رفض</button></div></div>'});
  h+='<div class="row" style="margin-top:20px"><h3 class="t">الزبائن</h3><span class="sp"></span><button class="b" id="un">+ زبون</button></div><div class="chips">'+chip("","أنوار التاج");
  A.dists.forEach(function(d){h+=chip(d.name,d.name)});
  h+=chip(OFF,"موقوفة")+'<button class="chip" id="nd">+ موزع</button></div>';
  var dd=A.dists.filter(function(d){return d.name===G})[0];
  if(dd)h+='<div class="row" style="margin-bottom:8px"><span class="mut">واتساب الموزع: '+(dd.wa?wl(dd.wa):'غير مضاف')+'</span><span class="sp"></span><button class="b o s" id="ed">تعديل الموزع</button></div>';
  h+='<div class="row" style="margin:6px 0"><input id="uq" placeholder="ابحث باسم المحل أو المستخدم أو الرقم" value="'+esc(ST.uq||"")+'" style="flex:1"></div>';
  h+='<div class="card" style="padding:10px"><div class="row"><b>المحدَّد</b><span class="sp"></span><span class="mut" id="usc">0 محدد</span></div><div class="chips" style="margin:6px 0"><button class="b o s" id="usa">تحديد الكل</button><button class="b o s" id="usn">إلغاء التحديد</button></div><div class="chips" style="margin:0"><button class="b s" id="uon">تفعيل</button><button class="b o s" id="uof">إيقاف</button><button class="b o s" id="umv">نقل لموزع</button><button class="b d s" id="udl">حذف</button></div></div>';
  h+='<div id="ul"></div>';
  m.innerHTML=h;
  if(!ST.usel)ST.usel={};
  function fr(n){return ST.regs.filter(function(x){return x.row===n})[0]}
  function fu(n){return A.list.filter(function(x){return x.row===n})[0]}
  function num(b,k){return +b.getAttribute(k)}
  function done(msg){ST.regs=null;ST.acc=null;ST.usel={};toast(msg);vRegs()}
  function curL(){var q=norm(ST.uq||"");return A.list.filter(function(u){return inG(u,G)&&(!q||norm(u.shop).indexOf(q)>=0||norm(u.u).indexOf(q)>=0||String(u.phone).indexOf(q)>=0)})}
  function uk(u){return {row:u.row,u:u.u}}
  function selU(){return Object.keys(ST.usel).map(function(k){return ST.usel[k]})}
  function selCnt(){$("#usc").textContent=selU().length+" محدد"}
  function drawUsers(){
    var L=curL(),x='';
    if(!L.length)x+='<p class="mut">لا يوجد زبائن هنا.</p>';
    L.forEach(function(u){
      x+='<div class="card"><div class="row"><input type="checkbox" data-uk="'+u.row+'" style="width:22px;height:22px;flex:none"'+(ST.usel[u.row]?" checked":"")+'><b>'+esc(u.shop)+'</b><span class="sp"></span><span class="badge'+(u.on?' ok':'')+'">'+(u.on?esc(u.dist||"أنوار التاج"):'موقوف'+(u.dist?' - '+esc(u.dist):''))+'</span></div><div>المستخدم: <b>'+esc(u.u)+'</b> &nbsp; كلمة المرور: <b>'+esc(u.p)+'</b></div><div class="mut">'+wl(u.phone)+(u.last?' | آخر دخول: '+esc(u.last):'')+'</div><div class="row" style="margin-top:10px"><button class="b o s sp" data-ue="'+u.row+'">تعديل</button><button class="b o s sp" data-um="'+u.row+'">نقل</button><button class="b o s sp" data-ut="'+u.row+'">'+(u.on?"إيقاف":"تفعيل")+'</button><button class="b d s sp" data-ux="'+u.row+'">حذف</button></div></div>'});
    $("#ul").innerHTML=x;selCnt();
    each("#ul [data-uk]",function(b){b.onchange=function(){var u=fu(num(b,"data-uk"));if(b.checked)ST.usel[u.row]=uk(u);else delete ST.usel[u.row];selCnt()}});
    each("#ul [data-ue]",function(b){b.onclick=function(){editUser(fu(num(b,"data-ue")))}});
    each("#ul [data-um]",function(b){b.onclick=function(){moveUser(fu(num(b,"data-um")))}});
    each("#ul [data-ut]",function(b){b.onclick=function(){var u=fu(num(b,"data-ut"));
      call("adm_userToggle",u.row,u.u,!u.on).then(function(){done(u.on?"تم الإيقاف":"تم التفعيل")}).catch(fail)}});
    each("#ul [data-ux]",function(b){b.onclick=function(){var u=fu(num(b,"data-ux"));
      sure("حذف حساب "+u.shop+"؟",function(){call("adm_userDelete",u.row,u.u).then(function(){done("تم الحذف")}).catch(fail)})}});
  }
  drawUsers();
  $("#uq").oninput=function(){ST.uq=this.value;drawUsers()};
  $("#usa").onclick=function(){curL().forEach(function(u){ST.usel[u.row]=uk(u)});drawUsers()};
  $("#usn").onclick=function(){ST.usel={};drawUsers()};
  function bulkU(action,arg,msg){
    var S=selU();if(!S.length){toast("حدّد زبوناً واحداً على الأقل");return}
    function go(){call("adm_usersBulk",S,action,arg).then(function(n){done("تم ("+n+")")}).catch(fail)}
    if(msg)sure(msg.replace("#",S.length),go);else go();
  }
  $("#uon").onclick=function(){bulkU("on","","تفعيل # زبون؟")};
  $("#uof").onclick=function(){bulkU("off","","إيقاف # زبون؟ (لا يستطيعون الدخول حتى تفعّلهم)")};
  $("#udl").onclick=function(){bulkU("delete","","حذف # زبون نهائياً؟")};
  $("#umv").onclick=function(){
    var S=selU();if(!S.length){toast("حدّد زبوناً واحداً على الأقل");return}
    var gs=[["","أنوار التاج"]].concat(A.dists.map(function(d){return [d.name,d.name]}));
    var hh='<b>نقل '+S.length+' زبون إلى</b>';
    gs.forEach(function(g){hh+='<button class="b o" style="width:100%;margin-top:8px" data-mv="'+esc(g[0])+'">'+esc(g[1])+'</button>'});
    var d=modal(hh+'<button class="b o" id="mc" style="width:100%;margin-top:12px">إلغاء</button>');
    d.querySelector("#mc").onclick=function(){d.remove()};
    Array.prototype.forEach.call(d.querySelectorAll("[data-mv]"),function(b){b.onclick=function(){
      var to=b.getAttribute("data-mv");d.remove();
      call("adm_usersBulk",S,"move",to).then(function(n){done("تم نقل "+n)}).catch(fail)}});
  };
  $("#rf").onclick=function(){ST.regs=null;ST.acc=null;ST.usel={};vRegs()};
  $("#un").onclick=function(){editUser(null)};
  $("#nd").onclick=function(){editDist(null)};
  if(dd)$("#ed").onclick=function(){editDist(dd)};
  each("#m [data-g]",function(b){b.onclick=function(){ST.grp=b.getAttribute("data-g");ST.usel={};vRegs()}});
  each("#m [data-ra]",function(b){b.onclick=function(){var r=fr(num(b,"data-ra"));
    pickGroup(r)}});
  each("#m [data-rd]",function(b){b.onclick=function(){var r=fr(num(b,"data-rd"));
    sure("رفض طلب "+r.shop+"؟",function(){call("adm_regReject",r.row,r.stamp).then(function(){done("تم الرفض")}).catch(fail)})}});
}
function wl(p){
  var s=String(p||"").trim();if(!s)return"";
  var w=s.replace(/[٠-٩]/g,function(c){return "٠١٢٣٤٥٦٧٨٩".indexOf(c)}).replace(/[^0-9]/g,"");
  if(w.charAt(0)==="0")w="963"+w.slice(1);
  if(w.length<8)return esc(s);
  return '<a class="wa" target="_blank" rel="noopener" href="https://wa.me/'+w+'" onclick="event.stopPropagation()">'+esc(s)+'</a>';
}
function modal(html){
  var d=document.createElement("div");d.className="modal";d.innerHTML='<div class="box">'+html+'</div>';
  document.body.appendChild(d);return d;
}
function fld(id,lb,v){return '<label>'+lb+'</label><input id="f_'+id+'" value="'+esc(v)+'" autocomplete="off">'}
function pickGroup(r){
  function go(to,d){call("adm_regAccept",r.row,r.stamp,to).then(function(){if(d)d.remove();ST.regs=null;ST.acc=null;toast("تم القبول، صار يقدر يدخل");vRegs()}).catch(fail)}
  var D=ST.acc.dists;
  if(!D.length){go("");return}
  var sug=D.filter(function(x){return r.shop.indexOf(x.name)>-1})[0];
  var gs=[["","أنوار التاج"]].concat(D.map(function(x){return [x.name,x.name]}));
  if(sug)gs=gs.filter(function(g){return g[0]===sug.name}).concat(gs.filter(function(g){return g[0]!==sug.name}));
  var h='<b>قبول '+esc(r.shop)+' وحفظه عند:</b>';
  gs.forEach(function(g){var s=sug&&g[0]===sug.name;h+='<button class="b'+(s?'':' o')+'" style="width:100%;margin-top:8px" data-ac="'+esc(g[0])+'">'+esc(g[1])+(s?' (مقترح)':'')+'</button>'});
  var d=modal(h+'<button class="b o" id="ac0" style="width:100%;margin-top:12px">إلغاء</button>');
  d.querySelector("#ac0").onclick=function(){d.remove()};
  Array.prototype.forEach.call(d.querySelectorAll("[data-ac]"),function(b){b.onclick=function(){go(b.getAttribute("data-ac"),d)}});
}
function moveUser(u){
  var gs=[["","أنوار التاج"]].concat(ST.acc.dists.map(function(d){return [d.name,d.name]}));
  var h='<b>نقل '+esc(u.shop)+' إلى</b>';
  gs.forEach(function(g){if(g[0]!==u.dist)h+='<button class="b o" style="width:100%;margin-top:8px" data-mv="'+esc(g[0])+'">'+esc(g[1])+'</button>'});
  var d=modal(h+'<button class="b o" id="mc" style="width:100%;margin-top:12px">إلغاء</button>');
  d.querySelector("#mc").onclick=function(){d.remove()};
  Array.prototype.forEach.call(d.querySelectorAll("[data-mv]"),function(b){b.onclick=function(){
    var to=b.getAttribute("data-mv");
    call("adm_userMove",u.row,u.u,to).then(function(){d.remove();ST.acc=null;toast("تم النقل");vRegs()}).catch(fail)}});
}
function editUser(u){
  var cur=u?u.dist:(ST.grp&&ST.grp!==OFF?ST.grp:"");
  var sel='<label>المجموعة</label><select id="f_d"><option value="">أنوار التاج</option>';
  ST.acc.dists.forEach(function(x){sel+='<option value="'+esc(x.name)+'"'+(x.name===cur?' selected':'')+'>'+esc(x.name)+'</option>'});
  var d=modal('<b>'+(u?"تعديل زبون":"زبون جديد")+'</b>'+fld("u","اسم المستخدم",u?u.u:"")+fld("p","كلمة المرور",u?u.p:"")+fld("s","اسم المحل",u?u.shop:"")+fld("h","الهاتف",u?u.phone:"")+sel+'</select><div class="row" style="margin-top:12px"><button class="b sp" id="us">حفظ</button><button class="b o sp" id="uc">إلغاء</button></div>');
  function g(id){return d.querySelector("#f_"+id).value.trim()}
  d.querySelector("#uc").onclick=function(){d.remove()};
  d.querySelector("#us").onclick=function(){
    call("adm_userSave",u?u.row:0,{old:u?u.u:"",u:g("u"),p:g("p"),shop:g("s"),phone:g("h"),dist:g("d")}).then(function(){d.remove();ST.acc=null;toast("تم الحفظ");vRegs()}).catch(fail)};
}
function editDist(x){
  var d=modal('<b>'+(x?"تعديل الموزع":"موزع جديد")+'</b>'+fld("n","اسم الموزع",x?x.name:"")+fld("w","رقم واتساب الموزع (دولي، مثل 963945000000)",x?x.wa:"")+fld("pn","رمز دخول الموزع لبوابته (4 خانات على الأقل)",x?x.pin:"")+'<div class="row" style="margin-top:12px"><button class="b sp" id="ds">حفظ</button><button class="b o sp" id="dc">إلغاء</button></div>'+(x?'<button class="b d" id="dx" style="width:100%;margin-top:10px">حذف الموزع</button><p class="mut">عند الحذف يرجع زبائنه إلى أنوار التاج.</p>':''));
  function g(id){return d.querySelector("#f_"+id).value.trim()}
  d.querySelector("#dc").onclick=function(){d.remove()};
  d.querySelector("#ds").onclick=function(){
    call("adm_distSave",x?x.name:"",g("n"),g("w"),g("pn")).then(function(n){d.remove();ST.grp=n;ST.acc=null;toast("تم الحفظ");vRegs()}).catch(fail)};
  if(x)d.querySelector("#dx").onclick=function(){
    sure("حذف الموزع "+x.name+"؟",function(){call("adm_distDelete",x.name).then(function(){d.remove();ST.grp="";ST.acc=null;toast("تم الحذف");vRegs()}).catch(fail)})};
}

var YN={"إظهار الشريط":1,"إظهار الأسعار":1,"إظهار البانر":1,"إظهار الأصفار":1};
var DEFYES={"إظهار الأصفار":1};
function pinCard(){
  call("adm_pinStatus").then(function(s){
    if(!$("#pinc"))return;
    var h='<b>رمز دخول اللوحة</b><p class="mut">'+(s.set?'الرمز مضبوط. أي جهاز مسجّل بالرمز القديم بيطلب منه الرمز الجديد بأول فتحة.':'ما في رمز بعد. حدّد رمزاً حتى تدخل اللوحة من أي جهاز بدون حساب Google.')+'</p>';
    if(s.set&&!s.owner)h+='<label>الرمز الحالي</label><input id="pn_c" type="password" autocomplete="off">';
    h+='<label>الرمز الجديد (6 خانات على الأقل)</label><input id="pn_n" type="password" autocomplete="off"><label>أعد كتابة الرمز الجديد</label><input id="pn_r" type="password" autocomplete="off"><div style="margin-top:12px"><button class="b" id="pn_s">'+(s.set?'تغيير الرمز':'حفظ الرمز')+'</button></div>';
    $("#pinc").innerHTML=h;
    $("#pn_s").onclick=function(){
      var n=$("#pn_n").value.trim(),r=$("#pn_r").value.trim(),c=$("#pn_c")?$("#pn_c").value.trim():"";
      if(n.length<6){toast("الرمز 6 خانات على الأقل");return}
      if(n!==r){toast("الرمزان غير متطابقين");return}
      call("adm_setPin",c,n).then(function(){
        if(!s.owner){TOK=n;try{localStorage.setItem("apin",n)}catch(e){}}
        toast("تم تغيير الرمز");pinCard()}).catch(fail)};
  }).catch(function(){if($("#pinc"))$("#pinc").innerHTML='<b>رمز دخول اللوحة</b><p class="mut">تعذّر التحميل، حدّث الصفحة.</p>'});
}
function aminPreview(R,r){
  var h='<b>معاينة استيراد الأمين</b><p class="mut">'+R.length+' مادة بالملف: <b>'+r.add.length+' جديدة</b> • '+r.exist.length+' موجودة (يُحدَّث معرّفها فقط)'+(r.bad?' • '+r.bad+' مرفوضة':'')+'</p>';
  if(r.add.length){
    h+='<div style="max-height:46vh;overflow:auto;border:1px solid var(--line,#25402f);border-radius:10px;padding:6px">';
    r.add.forEach(function(a){
      var u=esc(a.u1||"-")+(a.u2?" / "+esc(a.u2)+" ("+a.c2+")":"")+(a.u3?" / "+esc(a.u3)+" ("+a.c3+")":"");
      h+='<div style="padding:5px 0;border-bottom:1px solid var(--line,#25402f)"><b>'+esc(a.name)+'</b><div class="mut">'+esc(a.code)+' • '+u+(a.cat?' • '+esc(a.cat):'')+'</div></div>'});
    h+='</div><p class="mut">تأكد من الوحدات والتحويل قبل الإضافة. السعر يُترك فاضياً لتكتبه أنت، والمادة تُعلَّم «جديد».</p>';
  }
  var d=modal(h+'<label style="display:flex;gap:8px;align-items:center;margin:8px 0"><input type="checkbox" id="amc" checked style="width:20px;height:20px"> كتابة التصنيف من مجموعة الأمين</label><div class="row" style="margin-top:8px"><button class="b sp" id="amy">إضافة وتحديث المعرّفات</button><button class="b o sp" id="amn">إلغاء</button></div>');
  d.querySelector("#amn").onclick=function(){d.remove();$("#gm").textContent=""};
  d.querySelector("#amy").onclick=function(){
    var uc=d.querySelector("#amc").checked;d.remove();$("#gm").textContent="جارٍ الحفظ...";
    call("adm_aminImport",R,false,uc).then(function(x){
      $("#gm").textContent="تم: أُضيفت "+x.added+" مادة جديدة | موجودة "+x.exist+" | مرفوضة "+x.bad+" | المعرّفات: جديد "+x.guids.added+" تغيّر "+x.guids.updated+" بلا تغيير "+x.guids.same+" | المجموع "+x.guids.total;
      toast("تم الاستيراد");ST.items=null}).catch(fail)};
}
function archCard(){
  call("adm_archStatus").then(function(s){
    if(!$("#arm"))return;
    $("#arm").innerHTML='الأرشفة التلقائية: <b>'+(s.on?"مفعّلة (أول كل شهر الساعة 4 فجراً)":"غير مفعّلة")+'</b><br>تنقل الطلبات الأقدم من '+s.days+' يوم إلى ملف أرشيف السنة (تبويب لكل شهر)، وتبقى متاحة بالتصفح والتحليل. الطلبات بالتبويب الرئيسي: '+s.main+'<br>الأرشيف: '+(s.months.length?esc(s.months.map(function(x){return x.key+" ("+x.n+")"}).join("، ")):"فاضي");
    $("#ar2").textContent=s.on?"إيقاف الأرشفة التلقائية":"تفعيل الأرشفة التلقائية";
    $("#ar2").onclick=function(){call("adm_archTrigger",!s.on).then(function(){toast(s.on?"أُوقفت الأرشفة التلقائية":"فُعّلت الأرشفة التلقائية");archCard()}).catch(fail)};
    $("#ar1").onclick=function(){sure("نقل الطلبات الأقدم من "+s.days+" يوم إلى الأرشيف الآن؟",function(){
      $("#arm").textContent="جارٍ الأرشفة، قد تستغرق دقيقة...";
      call("adm_archNow").then(function(r){toast("تمت أرشفة "+r.moved+" طلب");ST.orders=null;ST.am=null;ST.ao=null;ST.topc=null;archCard()}).catch(fail)})};
  }).catch(function(){if($("#arm"))$("#arm").textContent="تعذّر التحميل، حدّث الصفحة."});
}
function distCard(){
  call("adm_distInfo").then(function(r){if($("#dpu"))$("#dpu").value=r.url?r.url+(r.url.indexOf("?")>=0?"&":"?")+"d=1":"تعذّر معرفة الرابط"}).catch(function(){});
}
function vSettings(){
  var m=$("#m");
  if(!ST.sets){m.innerHTML=SK;
    call("adm_settings").then(function(r){ST.sets=r;vSettings()}).catch(fail);return}
  var h='<h3 class="t">إعدادات المتجر</h3><p class="mut">التغييرات تظهر في المتجر خلال 10 إلى 15 دقيقة.</p><div class="card">';
  ST.sets.forEach(function(p,k){
    h+='<label>'+esc(p[0])+'</label>';
    if(YN[p[0]]){var yes=DEFYES[p[0]]?p[1]!=="لا":p[1]==="نعم";h+='<select data-s="'+k+'"><option'+(yes?" selected":"")+'>نعم</option><option'+(!yes?" selected":"")+'>لا</option></select>'+(DEFYES[p[0]]?'<div class="mut">لا = يظهر السعر بدون أصفار بعد الفاصلة (مثلاً 1,500)</div>':"")}
    else h+='<input data-s="'+k+'" value="'+esc(p[1])+'">';
  });
  h+='<div style="margin-top:14px"><button class="b" id="sv">حفظ الإعدادات</button></div></div>';
  h+='<div class="card"><b>الأكثر مبيعاً</b><p class="mut">يُحسب من عدد الطلبات خلال المدة المحددة أعلاه (أيام الأكثر مبيعا) ويظهر كتصنيف في المتجر بعد المزامنة.</p><button class="b" id="bb">تحديث القائمة الآن</button> <button class="b o" id="bt">تفعيل التحديث اليومي</button><div class="mut" id="bm" style="margin-top:8px"></div></div>';
  h+='<div class="card" id="arc"><b>الأرشفة الشهرية للطلبات</b><div class="mut" id="arm" style="margin-top:6px">جارٍ التحميل...</div><div style="margin-top:10px"><button class="b o" id="ar1">أرشفة الآن</button> <button class="b" id="ar2">تفعيل الأرشفة التلقائية</button></div></div>';
  h+='<div class="card"><b>بوابة الموزع</b><p class="mut">لكل موزع اسم ورمز (تبويب الحسابات ← اختر الموزع ← تعديل الموزع). يدخل من هذا الرابط:</p><input id="dpu" readonly value="جارٍ التحميل..." onclick="this.select()"><div class="mut" style="margin-top:6px">يرى طلبات وزبائن موزّعه فقط (مع القيم)، ويعدّل اسم المحل والهاتف، ولا يستطيع الحذف أو تغيير أي إعداد.</div></div>';
  h+='<div class="card"><b>مواد ومعرّفات الأمين</b><p class="mut">بعد إضافة مواد جديدة بالأمين: صدّر المواد من الأمين وارفع الملف هنا. تظهر معاينة، وبعد التأكيد تنزل كل مادة جديدة بسطر جديد بشيت المواد (الاسم والوحدات والتحويل والتصنيف) مع معرّفها. لا تُحفظ أي أسعار. بعدها شغّل sync-items.</p><input type="file" id="gf" accept=".txt"><div class="mut" id="gm" style="margin-top:8px"></div></div>';
  h+='<div class="card" id="pinc"><b>رمز دخول اللوحة</b><div class="mut">جارٍ التحميل...</div></div>';
  m.innerHTML=h;pinCard();archCard();distCard();
  $("#gf").onchange=function(){
    var f=this.files[0];if(!f)return;
    $("#gm").textContent="جارٍ القراءة...";
    var rd=new FileReader();
    rd.onload=function(){
      var b=new Uint8Array(rd.result);
      var t=new TextDecoder(b.length>1&&b[1]===0?"utf-16le":"utf-8").decode(b);
      var L=t.split(/\r?\n/),G={},R=[];
      function nv(x){var n=parseFloat(String(x||"").replace(/,/g,""));return n>0?n:""}
      L.forEach(function(x){
        var p=x.split("\t"),g=(p[0]||"").slice(2).trim();
        if(x.indexOf("G=")===0)G[g.toLowerCase()]=(p[2]||"").trim();
        else if(x.indexOf("M=")===0){
          var c=(p[1]||"").trim();
          if(c&&/^[0-9a-fA-F-]{36}$/.test(g))R.push({guid:g,code:c,name:(p[2]||"").trim(),grp:(p[3]||"").trim().toLowerCase(),u1:(p[7]||"").trim(),u2:(p[8]||"").trim(),c2:nv(p[9]),u3:(p[10]||"").trim(),c3:nv(p[11])});
        }
      });
      R.forEach(function(r){r.cat=G[r.grp]||""});
      if(!R.length){$("#gm").textContent="ما لقيت مواد بالملف. تأكد أنه ملف تصدير المواد.";return}
      $("#gm").textContent="قرأت "+R.length+" مادة، جارٍ المعاينة...";
      call("adm_aminImport",R,true,true).then(function(r){aminPreview(R,r)}).catch(fail)};
    rd.readAsArrayBuffer(f);
    this.value="";
  };
  $("#sv").onclick=function(){
    var out=[];each("[data-s]",function(e){out.push([ST.sets[+e.getAttribute("data-s")][0],e.value])});
    call("adm_saveSettings",out).then(function(){ST.sets=null;toast("تم حفظ الإعدادات");vSettings()}).catch(fail)};
  $("#bb").onclick=function(){$("#bm").textContent="جارٍ الحساب...";call("adm_bestRefresh").then(function(r){$("#bm").textContent="تم: "+r.n+" مادة من "+r.orders+" طلب خلال آخر "+r.days+" يوم";toast("تم التحديث")}).catch(fail)};
  $("#bt").onclick=function(){call("adm_bestTrigger",true).then(function(){toast("سيتحدّث يومياً الساعة 3 صباحاً")}).catch(fail)};
}
theme(window.__t0);$("#th").onclick=function(){theme(document.documentElement.getAttribute("data-theme")==="dark"?"light":"dark")};
function start(){nav();show();
  call("adm_regs").then(function(r){if(r.length){ST.regs=r;TABS[3][2]="الحسابات ("+r.length+")";nav()}}).catch(function(){})}
function pinScreen(msg){
  var d=document.getElementById("pinw");
  if(!d){d=document.createElement("div");d.id="pinw";
    d.style.cssText="position:fixed;inset:0;z-index:9999;display:flex;align-items:center;justify-content:center;padding:20px;background:var(--bg,#0b1511);color:var(--ink,#e9f4ee)";
    d.innerHTML='<div style="width:100%;max-width:340px;text-align:center"><h2 style="margin:0 0 6px">لوحة تحكم أنوار التاج</h2><p style="margin:0 0 14px;opacity:.7">اكتب رمز الدخول</p><input id="pinI" type="password" inputmode="numeric" autocomplete="off" style="width:100%;font:inherit;padding:13px;border-radius:13px;border:1.5px solid #3a5a48;background:transparent;color:inherit;text-align:center;margin-bottom:10px"><div id="pinE" style="min-height:20px;color:#e05555;font-size:14px;margin-bottom:8px"></div><button id="pinB" class="b" style="width:100%">دخول</button></div>';
    document.body.appendChild(d);
    document.getElementById("pinB").onclick=function(){
      TOK=document.getElementById("pinI").value.trim();
      call("adm_ping").then(function(){try{localStorage.setItem("apin",TOK)}catch(e){}d.remove();start()}).catch(function(e){document.getElementById("pinE").textContent=(e&&e.message)||"خطأ"})};
    document.getElementById("pinI").onkeydown=function(e){if(e.key==="Enter")document.getElementById("pinB").click()};
  }
  document.getElementById("pinE").textContent=msg||"";
}
call("adm_ping").then(start).catch(function(e){var m=(e&&e.message)||"";TOK="";pinScreen(m.indexOf("محاولات")>-1?m:"")});
</script></body></html>
`;


// ===== بوابة الموزع (صفحة منفصلة بصلاحيات محدودة) =====
function distHtml_() {
  const css = (ADMIN_HTML.match(/<style>[\s\S]*?<\/style>/) || [""])[0];
  return DIST_HTML.replace("%%CSS%%", function () { return css; });
}

const DIST_HTML = String.raw`<!doctype html>
<html lang="ar" dir="rtl"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">
<meta name="theme-color" content="#2e7d32">
<title>بوابة الموزع - أنوار التاج</title>
<link rel="preconnect" href="https://fonts.googleapis.com"><link href="https://fonts.googleapis.com/css2?family=Tajawal:wght@400;500;700;800&display=swap" rel="stylesheet">
%%CSS%%
</head><body>
<header><div class="tt"><b id="dn">بوابة الموزع</b><span>مؤسسة أنوار التاج التجارية</span></div><button class="ic" id="out" title="خروج" style="display:none">⎋</button><button class="ic" id="th" title="الوضع الليلي">🌙</button></header>
<main id="m"></main>
<nav id="nav"></nav>
<div id="toast"></div>
<script>
var ST={tab:"o",of:"all",oq:"",osel:{},open:null,orders:null,users:null,uq:"",tpd:30,tps:"n",topc:{}};
var CR={n:"",p:""};try{CR.n=localStorage.getItem("dn")||"";CR.p=localStorage.getItem("dp")||""}catch(e){}
var SK='<div class="sk"></div><div class="sk"></div><div class="sk"></div>';
function $(s){return document.querySelector(s)}
function each(s,f){Array.prototype.forEach.call(document.querySelectorAll(s),f)}
function esc(s){return String(s==null?"":s).replace(/[&<>"]/g,function(c){return {"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]})}
function toast(t){var e=$("#toast");e.textContent=t;e.className="show";setTimeout(function(){e.className=""},2400)}
function norm(s){return String(s||"").replace(/[ً-ْـ]/g,"").replace(/[أإآ]/g,"ا").replace(/ى/g,"ي").replace(/ة/g,"ه").toLowerCase()}
function fnum(n){return Math.round(+n||0).toLocaleString("en-US")}
function fail(e){toast("خطأ: "+(e&&e.message?e.message:e))}
function wl(p){var s=String(p||"").trim();if(!s)return"";var w=s.replace(/[٠-٩]/g,function(c){return "٠١٢٣٤٥٦٧٨٩".indexOf(c)}).replace(/[^0-9]/g,"");if(w.charAt(0)==="0")w="963"+w.slice(1);if(w.length<8)return esc(s);return '<a class="wa" target="_blank" rel="noopener" href="https://wa.me/'+w+'" onclick="event.stopPropagation()">'+esc(s)+'</a>'}
function call(fn){var a=Array.prototype.slice.call(arguments,1);return new Promise(function(ok,no){google.script.run.withSuccessHandler(ok).withFailureHandler(function(e){no(e)}).dst(CR.n,CR.p,fn,a)})}
function modal(html){var d=document.createElement("div");d.className="modal";d.innerHTML='<div class="box">'+html+'</div>';document.body.appendChild(d);return d}
function sure(msg,yes){var d=modal('<p style="font-size:16px">'+esc(msg)+'</p><div class="row"><button class="b sp" id="yy">نعم</button><button class="b o sp" id="nn">إلغاء</button></div>');d.querySelector("#nn").onclick=function(){d.remove()};d.querySelector("#yy").onclick=function(){d.remove();yes()}}
function theme(t){document.documentElement.setAttribute("data-theme",t);$("#th").textContent=t==="dark"?"☀️":"🌙";try{localStorage.setItem("th",t)}catch(e){}}
(function(){var t=null;try{t=localStorage.getItem("th")}catch(e){}if(!t)t=(window.matchMedia&&matchMedia("(prefers-color-scheme:dark)").matches)?"dark":"light";theme(t)})();
$("#th").onclick=function(){theme(document.documentElement.getAttribute("data-theme")==="dark"?"light":"dark")};
function copy(t){var a=document.createElement("textarea");a.value=t;a.style.cssText="position:fixed;opacity:0";document.body.appendChild(a);a.select();try{document.execCommand("copy");toast("تم النسخ")}catch(e){toast("تعذر النسخ")}a.remove()}
function dl64(name,b64){
  var bin=atob(b64),n=bin.length,a=new Uint8Array(n);for(var i=0;i<n;i++)a[i]=bin.charCodeAt(i);
  var u=URL.createObjectURL(new Blob([a],{type:"application/zip"})),l=document.createElement("a");
  l.href=u;l.download=name;document.body.appendChild(l);l.click();
  setTimeout(function(){l.remove();URL.revokeObjectURL(u)},4000);
}
function zipDone(r){
  toast("تم تجهيز "+r.count+" ملف");
  if(!r.url)return;
  var d=modal('<b>تم تجهيز ملف ZIP</b><p class="mut">'+r.count+' فاتورة'+(r.miss?' • '+r.miss+' طلب بدون ملف':'')+'. إذا لم يبدأ التنزيل تلقائياً افتح الرابط:</p><a class="b" target="_blank" rel="noopener" href="'+esc(r.url)+'" style="width:100%;text-align:center">فتح ملف ZIP</a><button class="b o" id="zx" style="width:100%;margin-top:10px">إغلاق</button>');
  d.querySelector("#zx").onclick=function(){d.remove()};
}
var TABS=[["o","📦","الطلبات"],["u","👥","الزبائن"],["s","📊","الإحصاء"]];
function nav(){
  $("#nav").innerHTML=TABS.map(function(t){return '<button class="'+(t[0]===ST.tab?"on":"")+'" data-t="'+t[0]+'"><span style="font-size:20px">'+t[1]+'</span><span>'+t[2]+'</span></button>'}).join("");
  each("#nav button",function(b){b.onclick=function(){ST.tab=b.getAttribute("data-t");nav();show()}});
}
function show(){window.scrollTo(0,0);if(ST.tab==="o")vOrders();else if(ST.tab==="u")vUsers();else vStats()}

/* ----- الطلبات ----- */
function oselList(){return Object.keys(ST.osel).map(function(k){return ST.osel[k]})}
function okey(o){return {row:o.row,stamp:o.stamp,shop:o.shop}}
function vOrders(){
  var m=$("#m");
  if(!ST.orders){m.innerHTML=SK;ST.osel={};call("dst_orders",0).then(function(r){ST.orders=r;vOrders()}).catch(fail);return}
  var R=ST.orders,A=R.list,q=norm(ST.oq);
  var L=A.filter(function(o){
    if(ST.of==="new"&&o.done)return false;if(ST.of==="done"&&!o.done)return false;
    return !q||norm(o.shop).indexOf(q)>=0||String(o.phone).indexOf(q)>=0});
  var nn=A.filter(function(o){return !o.done}).length,s=0,nv=0;
  L.forEach(function(o){if(o.total>0)s+=o.total;else nv++});
  var h='<div class="row"><b>'+R.total+' طلب</b><span class="mut">( '+nn+' جديد بالمعروض )</span><span class="sp"></span><button class="b o s" id="rf">تحديث</button></div>';
  h+='<input id="oq" placeholder="ابحث باسم المحل أو الرقم" value="'+esc(ST.oq)+'" style="margin:8px 0">';
  h+='<div class="chips">'+[["all","الكل"],["new","جديد"],["done","تم"]].map(function(c){return '<button class="chip '+(ST.of===c[0]?"on":"")+'" data-f="'+c[0]+'">'+c[1]+'</button>'}).join("")+'</div>';
  h+='<div class="mut" style="margin:6px 0">'+L.length+' طلب ظاهر • إجمالي القيمة: <b>'+fnum(s)+' ل.س</b>'+(nv?' • '+nv+' بدون قيمة':'')+'</div>';
  h+='<div class="card" style="padding:10px"><div class="row"><b>المحدَّد</b><span class="sp"></span><span class="mut" id="osc">'+oselList().length+' محدد</span></div><div class="chips" style="margin:6px 0"><button class="b o s" id="osa">تحديد الكل ('+L.length+')</button><button class="b o s" id="osn">إلغاء التحديد</button></div><div class="chips" style="margin:0"><button class="b s" id="odn">✓ تم للمحدد</button><button class="b o s" id="oud">إلغاء «تم»</button><button class="b o s" id="ozp">ملفات الأمين (ZIP)</button></div></div>';
  if(!L.length)h+='<div class="empty">لا توجد طلبات</div>';
  L.forEach(function(o){
    var op=ST.open===o.row;
    h+='<div class="card'+(o.done?"":" new")+'"><div class="row"><input type="checkbox" data-sk="'+o.row+'" style="width:22px;height:22px;flex:none"'+(ST.osel[o.row]?" checked":"")+'><div class="row sp" data-o="'+o.row+'" style="cursor:pointer"><b>'+esc(o.shop)+'</b><span class="badge '+(o.done?"ok":"")+'">'+(o.done?"تم":"جديد")+'</span><span class="sp"></span><span class="mut">'+esc(o.stamp)+'</span></div></div>';
    h+='<div class="mut" style="margin-top:4px">'+wl(o.phone)+' • '+esc(o.count)+' صنف'+(o.total?' • <b style="color:var(--g2)">'+fnum(o.total)+' ل.س</b>':'')+'</div>';
    if(op){
      h+='<pre>'+esc(o.text)+'</pre><div class="row"><button class="b s" data-dn="'+o.row+'">'+(o.done?"إلغاء علامة تم":"✓ تم")+'</button>';
      if(o.link)h+='<a class="b s o" target="_blank" rel="noopener" href="'+esc(o.link)+'">ملف الأمين</a>';
      h+='<button class="b s o" data-cp="'+o.row+'">نسخ النص</button></div>';
    }
    h+='</div>';
  });
  if(R.more)h+='<div style="text-align:center;margin:8px 0 16px"><button class="b o" id="omr">تحميل المزيد</button></div>';
  m.innerHTML=h;
  function find(r){return A.filter(function(o){return o.row===r})[0]}
  function cnt(){$("#osc").textContent=oselList().length+" محدد"}
  $("#rf").onclick=function(){ST.orders=null;vOrders()};
  $("#oq").oninput=function(){ST.oq=this.value;var p=this.selectionStart;vOrders();var e=$("#oq");e.focus();try{e.setSelectionRange(p,p)}catch(x){}};
  each("#m [data-f]",function(b){b.onclick=function(){ST.of=b.getAttribute("data-f");vOrders()}});
  each("#m [data-sk]",function(b){b.onchange=function(){var o=find(+b.getAttribute("data-sk"));if(b.checked)ST.osel[o.row]=okey(o);else delete ST.osel[o.row];cnt()}});
  $("#osa").onclick=function(){L.forEach(function(o){ST.osel[o.row]=okey(o)});each("#m [data-sk]",function(b){b.checked=true});cnt()};
  $("#osn").onclick=function(){ST.osel={};each("#m [data-sk]",function(b){b.checked=false});cnt()};
  each("#m [data-o]",function(b){b.onclick=function(){var r=+b.getAttribute("data-o");ST.open=ST.open===r?null:r;var y=window.scrollY;vOrders();window.scrollTo(0,y)}});
  each("#m [data-cp]",function(b){b.onclick=function(){copy(find(+b.getAttribute("data-cp")).text)}});
  function act(a){
    var S=oselList();if(!S.length){toast("حدّد طلباً واحداً على الأقل");return}
    call("dst_orderDone",S,a==="done").then(function(n){
      A.forEach(function(o){if(ST.osel[o.row])o.done=(a==="done")});
      ST.osel={};toast("تم ("+n+")");var y=window.scrollY;vOrders();window.scrollTo(0,y)}).catch(fail);
  }
  $("#odn").onclick=function(){act("done")};
  $("#oud").onclick=function(){act("undone")};
  each("#m [data-dn]",function(b){b.onclick=function(){var o=find(+b.getAttribute("data-dn"));
    call("dst_orderDone",[okey(o)],!o.done).then(function(){o.done=!o.done;var y=window.scrollY;vOrders();window.scrollTo(0,y)}).catch(fail)}});
  $("#ozp").onclick=function(){
    var S=oselList();if(!S.length){toast("حدّد طلباً واحداً على الأقل");return}
    toast("جارٍ تجهيز الملفات...");
    call("dst_zip",S).then(function(r){dl64(r.name,r.b64);zipDone(r)}).catch(fail)};
  if($("#omr"))$("#omr").onclick=function(){
    call("dst_orders",R.next).then(function(r){
      var seen={};A.forEach(function(o){seen[o.stamp+"|"+o.shop+"|"+o.phone+"|"+o.count]=1});
      r.list.forEach(function(o){if(!seen[o.stamp+"|"+o.shop+"|"+o.phone+"|"+o.count])A.push(o)});
      R.more=r.more;R.next=r.next;vOrders()}).catch(fail)};
}

/* ----- الزبائن ----- */
function vUsers(){
  var m=$("#m");
  if(!ST.users){m.innerHTML=SK;call("dst_users").then(function(r){ST.users=r;vUsers()}).catch(fail);return}
  var h='<div class="row"><h3 class="t">زبائني ('+ST.users.length+')</h3><span class="sp"></span><button class="b o s" id="rf">تحديث</button></div><input id="uq" placeholder="ابحث باسم المحل أو المستخدم أو الرقم" value="'+esc(ST.uq)+'" style="margin:8px 0"><div id="ul"></div>';
  m.innerHTML=h;
  function draw(){
    var q=norm(ST.uq),L=ST.users.filter(function(u){return !q||norm(u.shop).indexOf(q)>=0||norm(u.u).indexOf(q)>=0||String(u.phone).indexOf(q)>=0}),x="";
    if(!L.length)x='<p class="mut">لا يوجد زبائن.</p>';
    L.forEach(function(u){
      x+='<div class="card"><div class="row"><b>'+esc(u.shop)+'</b><span class="sp"></span><span class="badge'+(u.on?' ok':'')+'">'+(u.on?'فعّال':'موقوف')+'</span></div><div class="mut">المستخدم: <b>'+esc(u.u)+'</b></div><div class="mut">'+wl(u.phone)+(u.last?' | آخر دخول: '+esc(u.last):'')+'</div><div class="row" style="margin-top:10px"><button class="b o s sp" data-ue="'+u.row+'">تعديل الاسم والهاتف</button></div></div>'});
    $("#ul").innerHTML=x;
    each("#ul [data-ue]",function(b){b.onclick=function(){var u=ST.users.filter(function(z){return z.row===+b.getAttribute("data-ue")})[0];
      var d=modal('<b>تعديل زبون</b><label>اسم المحل</label><input id="f_s" value="'+esc(u.shop)+'" autocomplete="off"><label>الهاتف</label><input id="f_h" value="'+esc(u.phone)+'" inputmode="tel" autocomplete="off"><div class="row" style="margin-top:12px"><button class="b sp" id="us">حفظ</button><button class="b o sp" id="uc">إلغاء</button></div>');
      d.querySelector("#uc").onclick=function(){d.remove()};
      d.querySelector("#us").onclick=function(){
        call("dst_userSave",u.row,u.u,d.querySelector("#f_s").value.trim(),d.querySelector("#f_h").value.trim()).then(function(){d.remove();ST.users=null;toast("تم الحفظ");vUsers()}).catch(fail)}}});
  }
  draw();
  $("#uq").oninput=function(){ST.uq=this.value;draw()};
  $("#rf").onclick=function(){ST.users=null;vUsers()};
}

/* ----- الإحصاء: أكثر الزبائن طلباً ----- */
function vStats(){
  var m=$("#m"),d=ST.tpd,k="t"+d;
  var h='<h3 class="t">أكثر زبائني طلباً</h3><div class="chips">'+[[30,"30 يوم"],[90,"90 يوم"],[365,"سنة"],["all","الكل"]].map(function(c){return '<button class="chip'+(String(d)===String(c[0])?" on":"")+'" data-tp="'+c[0]+'">'+c[1]+'</button>'}).join("")+'<span class="sp"></span><button class="chip'+(ST.tps==="v"?"":" on")+'" data-ts="n">بعدد الطلبات</button><button class="chip'+(ST.tps==="v"?" on":"")+'" data-ts="v">بالقيمة</button></div><div id="tpl"></div>';
  m.innerHTML=h;
  each("#m [data-tp]",function(b){b.onclick=function(){ST.tpd=b.getAttribute("data-tp")==="all"?"all":+b.getAttribute("data-tp");vStats()}});
  each("#m [data-ts]",function(b){b.onclick=function(){ST.tps=b.getAttribute("data-ts");vStats()}});
  function draw(r){
    var L=r.list.slice();
    if(ST.tps==="v")L.sort(function(a,b){return b.total-a.total||b.orders-a.orders});
    var x='<div class="grid" style="margin:8px 0"><div class="stat"><b>'+r.orders+'</b>طلب</div><div class="stat"><b style="font-size:24px">'+fnum(r.sum)+'</b>إجمالي القيمة (ل.س)</div></div>';
    if(!L.length)x+='<p class="mut">لا توجد طلبات بهذه الفترة.</p>';
    L.slice(0,40).forEach(function(c,i){
      x+='<div class="card"><div class="row"><b>'+(i+1)+'. '+esc(c.shop)+'</b><span class="sp"></span><span class="badge ok">'+c.orders+' طلب</span></div><div class="mut" style="margin-top:4px">'+(c.total?'القيمة: <b>'+fnum(c.total)+'</b> ل.س • ':'')+c.items+' صنف • آخر طلب: '+esc(String(c.last).slice(0,10))+'</div><div class="mut">'+wl(c.phone)+'</div></div>'});
    if(r.none&&r.none.length){
      x+='<div class="row" style="margin-top:14px"><b>فعّالون بدون طلب بهذه الفترة ('+r.none.length+')</b><span class="sp"></span><button class="b o s" id="tnb">'+(ST.tnx?"إخفاء":"عرض")+'</button></div>';
      if(ST.tnx)r.none.forEach(function(z){x+='<div class="card"><div class="row"><b>'+esc(z.shop)+'</b><span class="sp"></span><span class="mut">'+(z.last?'آخر دخول '+esc(z.last):'لم يدخل بعد')+'</span></div><div class="mut">'+wl(z.phone)+'</div></div>'});
    }
    $("#tpl").innerHTML=x;
    if($("#tnb"))$("#tnb").onclick=function(){ST.tnx=!ST.tnx;draw(r)};
  }
  if(ST.topc[k]){draw(ST.topc[k]);return}
  $("#tpl").innerHTML=SK;
  call("dst_stats",d).then(function(r){ST.topc[k]=r;if(ST.tab==="s")draw(r)}).catch(fail);
}

/* ----- الدخول ----- */
function start(name){$("#dn").textContent="بوابة "+name;$("#out").style.display="";nav();show()}
$("#out").onclick=function(){try{localStorage.removeItem("dp")}catch(e){}CR.p="";location.reload()};
function loginScreen(msg){
  var d=document.createElement("div");d.id="lgw";
  d.style.cssText="position:fixed;inset:0;z-index:9999;display:flex;align-items:center;justify-content:center;padding:20px;background:var(--bg2)";
  d.innerHTML='<div style="width:100%;max-width:340px;text-align:center"><h2 style="margin:0 0 6px">بوابة الموزع</h2><p style="margin:0 0 14px;opacity:.7">اكتب اسمك ورمز الدخول</p><input id="ln" placeholder="اسم الموزع" autocomplete="off" value="'+esc(CR.n)+'" style="text-align:center;margin-bottom:10px"><input id="lp" type="password" placeholder="رمز الدخول" autocomplete="off" style="text-align:center;margin-bottom:10px"><div id="le" style="min-height:20px;color:#e05555;font-size:14px;margin-bottom:8px"></div><button id="lb" class="b" style="width:100%">دخول</button></div>';
  document.body.appendChild(d);
  $("#le").textContent=msg||"";
  function go(){
    CR.n=$("#ln").value.trim();CR.p=$("#lp").value.trim();
    if(!CR.n||!CR.p){$("#le").textContent="اكتب الاسم والرمز";return}
    $("#lb").disabled=true;
    call("dst_ping").then(function(r){try{localStorage.setItem("dn",CR.n);localStorage.setItem("dp",CR.p)}catch(e){}d.remove();start(r.name)}).catch(function(e){$("#lb").disabled=false;$("#le").textContent=(e&&e.message)||"خطأ"});
  }
  $("#lb").onclick=go;
  $("#lp").onkeydown=function(e){if(e.key==="Enter")go()};
}
if(CR.n&&CR.p)call("dst_ping").then(function(r){start(r.name)}).catch(function(e){CR.p="";loginScreen((e&&e.message)||"")});else loginScreen("");
</script></body></html>
`;
