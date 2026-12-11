/**
 * مزامنة تويوتا بين الأجهزة (Google Apps Script مربوط بجدول Google جديد)
 * ------------------------------------------------------------------
 * 1) غيّر KEY تحت لمفتاح سري طويل من عندك (نفس المفتاح بتكتبه في التطبيق).
 * 2) Deploy ← New deployment ← Web app ← Execute as: Me ← Who has access: Anyone ← Deploy.
 * 3) انسخ رابط الـ Web app (بينتهي بـ /exec) والصقه في التطبيق مع المفتاح.
 * الجلسات (ترتيب 1، جرد 1...) بتتخزّن في ورقة sessions، وبياناتها في ورقة data. الصور مش بتتزامن.
 */
var KEY = "D7eKHV2OOdVeuO1rIEEOqFlp";
/* ---- الدخول: ورقة users (username | password | name | active). أول مرة بتتعمل لوحدها وفيها المستخدم ده ---- */
var INIT_USER = "admin";
var INIT_PASS = "غيّرني";
var TOKEN_DAYS = 60;
var CHUNK = 40000;
var META_HEAD = ["id", "kind", "num", "title", "created", "ts", "count", "days", "deleted"];
var DATA_HEAD = ["id", "idx", "chunk"];

function doGet() { return json_({ ok: true, app: "toyota-sync", v: 1 }); }

function doPost(e) {
  try {
    var p = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    if (!KEY || String(KEY).indexOf("غيّرني") === 0) return json_({ ok: false, reason: "لازم تغيّر KEY في السكربت الأول" });
    var act = String(p.action || "");
    if (act === "login") return json_(login_(p));
    if (act === "check") { var cu = userOf_({ token: p.token }); return json_(cu ? { ok: true, tabs: cu.tabs, admin: cu.admin } : { ok: false, reason: "relogin" }); }
    var U = userOf_(p);
    if (!U) return json_({ ok: false, reason: "relogin" });
    if (act.charAt(0) === "f") { if (!canTab_(U, "f")) return json_({ ok: false, reason: "مش مسموح لك" }); return json_(files_(act, p, U)); }
    if (act.charAt(0) === "u") { if (!U.admin) return json_({ ok: false, reason: "للمدير بس" }); return json_(admin_(act, p)); }
    if (!(canTab_(U, "n") || canTab_(U, "j") || canTab_(U, "s"))) return json_({ ok: false, reason: "مش مسموح لك" });
    var lock = LockService.getScriptLock(); lock.waitLock(25000);
    try {
      switch (String(p.action || "")) {
        case "list": return json_(list_());
        case "get":  return json_(get_(p));
        case "put":  return json_(put_(p));
        case "del":  return json_(del_(p));
        default:     return json_({ ok: false, reason: "أمر غير معروف" });
      }
    } finally { try { lock.releaseLock(); } catch (x) {} }
  } catch (err) { return json_({ ok: false, reason: String(err).slice(0, 200) }); }
}

function users_() {
  var sh = sheet_("users", ["username", "password", "name", "active", "tabs", "role"]);
  if (sh.getMaxColumns() < 6) sh.insertColumnsAfter(sh.getMaxColumns(), 6 - sh.getMaxColumns());
  if (String(sh.getRange(1, 5).getValue()) !== "tabs") sh.getRange(1, 5, 1, 2).setValues([["tabs", "role"]]);
  if (sh.getLastRow() < 2) { sh.getRange(2, 1, 1, 6).setNumberFormat("@").setValues([[INIT_USER, INIT_PASS, "المدير", "TRUE", "", "admin"]]); }
  var v = sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 6).getValues(), out = [];
  v.forEach(function (r, i) { if (r[0]) out.push({ u: String(r[0]).trim().toLowerCase(), p: String(r[1]), n: String(r[2] || r[0]), a: String(r[3]).toUpperCase() !== "FALSE",
    tabs: String(r[4] || "").replace(/[^a-z]/g, ""), admin: String(r[5]).toLowerCase() === "admin" || i === 0, row: i + 2 }); });
  return out;
}
function login_(p) {
  var c = CacheService.getScriptCache(), fk = "fail";
  var fails = Number(c.get(fk) || 0);
  if (fails >= 8) return { ok: false, reason: "محاولات كتير، استنى 10 دقايق وجرّب تاني" };
  var un = String(p.user || "").trim().toLowerCase(), pw = String(p.pass || ""), hit = null;
  users_().forEach(function (x) { if (x.u === un && x.p === pw && x.a) hit = x; });
  if (!hit) { c.put(fk, String(fails + 1), 600); return { ok: false, reason: "الاسم أو كلمة السر غلط" }; }
  var tok = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, "");
  PropertiesService.getScriptProperties().setProperty("t:" + tok, hit.u + "|" + Date.now());
  return { ok: true, token: tok, name: hit.n, tabs: hit.tabs, admin: hit.admin };
}
function tokenUser_(t) {
  t = String(t || ""); if (t.length < 40) return "";
  var v = PropertiesService.getScriptProperties().getProperty("t:" + t); if (!v) return "";
  var a = v.split("|"), un = a[0], ts = Number(a[1]) || 0;
  if (Date.now() - ts > TOKEN_DAYS * 86400000) return "";
  var ok = false; users_().forEach(function (x) { if (x.u === un && x.a) ok = true; });
  return ok ? un : "";
}
function userOf_(p) {
  if (String(p.key || "") === String(KEY)) return { u: "key", n: "key", tabs: "", admin: true, a: true };
  var un = tokenUser_(p.token), hit = null; if (!un) return null;
  users_().forEach(function (x) { if (x.u === un) hit = x; });
  return hit;
}
function canTab_(u, t) { return !!u && (u.admin || !u.tabs || u.tabs.indexOf(t) >= 0); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet_(name, head) {
  var s = ss_().getSheetByName(name);
  if (!s) {
    s = ss_().insertSheet(name);
    s.getRange(1, 1, 1, head.length).setValues([head]); s.setFrozenRows(1);
    s.getRange(1, 1, s.getMaxRows(), 1).setNumberFormat("@");
  }
  return s;
}
function strip_(v) { v = String(v == null ? "" : v); return v.charAt(0) === "~" ? v.slice(1) : v; }

function list_() {
  var sh = sheet_("sessions", META_HEAD), n = sh.getLastRow(), out = [];
  if (n >= 2) {
    var v = sh.getRange(2, 1, n - 1, META_HEAD.length).getValues();
    for (var i = 0; i < v.length; i++) {
      var r = v[i]; if (!r[0]) continue;
      var days = {}; try { days = JSON.parse(String(r[7] || "{}")); } catch (e) {}
      out.push({ id: String(r[0]), kind: String(r[1]), num: Number(r[2]) || 0, title: strip_(r[3]), created: Number(r[4]) || 0, ts: Number(r[5]) || 0,
        count: Number(r[6]) || 0, days: days, deleted: String(r[8]).toUpperCase() === "TRUE" });
    }
  }
  return { ok: true, list: out };
}

function get_(p) {
  var id = String(p.id || ""), sh = sheet_("data", DATA_HEAD), n = sh.getLastRow(), parts = [];
  if (n >= 2) {
    var v = sh.getRange(2, 1, n - 1, 3).getValues();
    for (var i = 0; i < v.length; i++) if (String(v[i][0]) === id) parts.push({ idx: Number(v[i][1]) || 0, c: strip_(v[i][2]) });
  }
  if (!parts.length) return { ok: false, reason: "مش موجودة" };
  parts.sort(function (a, b) { return a.idx - b.idx; });
  var txt = parts.map(function (x) { return x.c; }).join("");
  return { ok: true, data: JSON.parse(txt) };
}

function dropData_(sh, id) {
  var n = sh.getLastRow(); if (n < 2) return;
  var ids = sh.getRange(2, 1, n - 1, 1).getValues(), rows = [];
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) rows.push(i + 2);
  var end = rows.length - 1;
  while (end >= 0) {
    var start = end;
    while (start > 0 && rows[start - 1] === rows[start] - 1) start--;
    sh.deleteRows(rows[start], end - start + 1);
    end = start - 1;
  }
}

function metaRow_(sh, id) {
  var n = sh.getLastRow(); if (n < 2) return 0;
  var ids = sh.getRange(2, 1, n - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 2;
  return 0;
}

function put_(p) {
  var rec = p.rec || {}, id = String(rec.id || "");
  if (!/^[A-Za-z0-9_-]{3,60}$/.test(id)) return { ok: false, reason: "معرّف غير صحيح" };
  var kind = rec.kind === "j" ? "j" : "n";
  var txt = JSON.stringify(rec.data || {}), chunks = [];
  for (var i = 0; i < txt.length; i += CHUNK) chunks.push(["" + id, chunks.length, "~" + txt.slice(i, i + CHUNK)]);
  if (!chunks.length) chunks.push([id, 0, "~{}"]);
  var dsh = sheet_("data", DATA_HEAD);
  dropData_(dsh, id);
  var start = dsh.getLastRow() + 1;
  dsh.getRange(start, 1, chunks.length, 3).setNumberFormat("@").setValues(chunks);
  var msh = sheet_("sessions", META_HEAD), row = metaRow_(msh, id) || (msh.getLastRow() + 1);
  var meta = [id, kind, Number(rec.num) || 0, "~" + String(rec.title || "").slice(0, 80), Number(rec.created) || 0, Number(rec.ts) || Date.now(),
    Number(rec.count) || 0, JSON.stringify(rec.days || {}), "FALSE"];
  msh.getRange(row, 1, 1, META_HEAD.length).setNumberFormat("@").setValues([meta]);
  return { ok: true };
}

function del_(p) {
  var id = String(p.id || "");
  if (!/^[A-Za-z0-9_-]{3,60}$/.test(id)) return { ok: false, reason: "معرّف غير صحيح" };
  dropData_(sheet_("data", DATA_HEAD), id);
  var msh = sheet_("sessions", META_HEAD), row = metaRow_(msh, id) || (msh.getLastRow() + 1);
  msh.getRange(row, 1, 1, META_HEAD.length).setNumberFormat("@").setValues([[id, "n", 0, "~", 0, Number(p.ts) || Date.now(), 0, "{}", "TRUE"]]);
  return { ok: true };
}


/* ===== إدارة المستخدمين (للمدير بس). كلمة السر مبترجعش أبداً ===== */
function admin_(act, p) {
  var sh = sheet_("users", ["username", "password", "name", "active", "tabs", "role"]); users_();
  var list = users_();
  if (act === "ulist") return { ok: true, users: list.map(function (x) { return { u: x.u, n: x.n, a: x.a, tabs: x.tabs, admin: x.admin }; }) };
  var un = String(p.u || "").trim().toLowerCase();
  if (!/^[a-z0-9_.-]{2,30}$/.test(un)) return { ok: false, reason: "اسم المستخدم حروف إنجليزي وأرقام بس" };
  var tabs = String(p.tabs || "").replace(/[^a-z]/g, ""), hit = null;
  list.forEach(function (x) { if (x.u === un) hit = x; });
  if (act === "uadd") {
    if (hit) return { ok: false, reason: "الاسم موجود" };
    var pw = String(p.pw || ""); if (pw.length < 4) return { ok: false, reason: "كلمة السر قصيرة" };
    sh.getRange(sh.getLastRow() + 1, 1, 1, 6).setNumberFormat("@").setValues([[un, pw, String(p.n || un).slice(0, 40), "TRUE", tabs, ""]]);
    return { ok: true };
  }
  if (act === "uset") {
    if (!hit) return { ok: false, reason: "مش موجود" };
    if (hit.admin && p.a === false) return { ok: false, reason: "مينفعش توقف المدير" };
    if (p.tabs != null) sh.getRange(hit.row, 5).setNumberFormat("@").setValue(tabs);
    if (p.a != null) sh.getRange(hit.row, 4).setNumberFormat("@").setValue(p.a ? "TRUE" : "FALSE");
    if (p.pw) { if (String(p.pw).length < 4) return { ok: false, reason: "كلمة السر قصيرة" }; sh.getRange(hit.row, 2).setNumberFormat("@").setValue(String(p.pw)); }
    return { ok: true };
  }
  return { ok: false, reason: "أمر غير معروف" };
}

/* ===== نقل الملفات عبر Google Drive (كل ملف مقسوم لأجزاء 3MB). كل مستخدم يشوف ملفاته بس، والمدير يشوف الكل ===== */
var FILE_HEAD = ["id", "owner", "name", "size", "mime", "chunks", "ts", "folder"];
function root_() {
  var pr = PropertiesService.getScriptProperties(), id = pr.getProperty("froot");
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var f = DriveApp.createFolder("toyota_transfer"); pr.setProperty("froot", f.getId()); return f;
}
function files_(act, p, U) {
  var owner = U.u;
  if (act === "flist") {
    var lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      var sh = sheet_("files", FILE_HEAD), n = sh.getLastRow(), out = [];
      if (n >= 2) sh.getRange(2, 1, n - 1, 8).getValues().forEach(function (r) {
        if (!r[0]) return; if (!U.admin && String(r[1]) !== owner) return;
        out.push({ id: String(r[0]), owner: String(r[1]), name: strip_(r[2]), size: Number(r[3]) || 0, mime: String(r[4]), chunks: Number(r[5]) || 0, ts: Number(r[6]) || 0 });
      });
      return { ok: true, files: out, admin: U.admin };
    } finally { try { lock.releaseLock(); } catch (x) {} }
  }
  var id = String(p.id || "");
  if (!/^[A-Za-z0-9_-]{6,60}$/.test(id)) return { ok: false, reason: "معرّف غير صحيح" };
  var pr = PropertiesService.getScriptProperties();
  if (act === "fput") {
    var idx = Number(p.idx) || 0, fk = "fd:" + id + ":" + owner, fid = pr.getProperty(fk);
    var folder; if (fid) folder = DriveApp.getFolderById(fid); else { folder = root_().createFolder(id); pr.setProperty(fk, folder.getId()); }
    var old = folder.getFilesByName(String(idx)); while (old.hasNext()) old.next().setTrashed(true);
    folder.createFile(Utilities.newBlob(Utilities.base64Decode(String(p.b64 || "")), "application/octet-stream", String(idx)));
    return { ok: true };
  }
  if (act === "fdone") {
    var fid2 = pr.getProperty("fd:" + id + ":" + owner); if (!fid2) return { ok: false, reason: "الرفع ما بدأش" };
    var lk = LockService.getScriptLock(); lk.waitLock(20000);
    try {
      var sh2 = sheet_("files", FILE_HEAD);
      sh2.getRange(sh2.getLastRow() + 1, 1, 1, 8).setNumberFormat("@").setValues([[id, owner, "~" + String(p.name || "file").slice(0, 150), Number(p.size) || 0, String(p.mime || "").slice(0, 80), Number(p.chunks) || 0, Date.now(), fid2]]);
    } finally { try { lk.releaseLock(); } catch (x) {} }
    return { ok: true };
  }
  var meta = null, sh3 = sheet_("files", FILE_HEAD), n3 = sh3.getLastRow(), row = 0;
  if (n3 >= 2) { var v = sh3.getRange(2, 1, n3 - 1, 8).getValues(); for (var i = 0; i < v.length; i++) if (String(v[i][0]) === id) { meta = v[i]; row = i + 2; break; } }
  if (!meta) return { ok: false, reason: "الملف مش موجود" };
  if (!U.admin && String(meta[1]) !== owner) return { ok: false, reason: "مش مسموح" };
  if (act === "fget") {
    var it = DriveApp.getFolderById(String(meta[7])).getFilesByName(String(Number(p.idx) || 0));
    if (!it.hasNext()) return { ok: false, reason: "جزء ناقص" };
    return { ok: true, b64: Utilities.base64Encode(it.next().getBlob().getBytes()) };
  }
  if (act === "fdel") {
    try { DriveApp.getFolderById(String(meta[7])).setTrashed(true); } catch (e) {}
    var lk2 = LockService.getScriptLock(); lk2.waitLock(20000);
    try { sh3.deleteRow(row); } finally { try { lk2.releaseLock(); } catch (x) {} }
    return { ok: true };
  }
  return { ok: false, reason: "أمر غير معروف" };
}
