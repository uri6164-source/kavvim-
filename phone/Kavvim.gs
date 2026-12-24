// ================================================================
//  חיבור המערכת הטלפונית למאגר קווים
//  כל דקה: שולח למאגר את העדכונים הפתוחים (תושבים, גמ"חים, הודעות), ומסמן כאן "טופל" את מה שאושר או נדחה שם.
//
//  התקנה (פעם אחת):
//  1. בעורך: + ליד "קבצים" > סקריפט > שם: Kavvim, ולהדביק את כל הקובץ הזה
//  2. הגדרות הפרויקט > מאפייני סקריפט: להוסיף KAVVIM_KEY ו-KAVVIM_TOKEN (מוצגים בתוכנה: מסך "חיבורים", שורת "המערכת הטלפונית")
//  3. להריץ את הפונקציה  kavvimSetup
//  להפסקה: להריץ  kavvimStop
//  לא צריך פריסה חדשה, ושום קובץ קיים לא משתנה.
// ================================================================
// כתובת המאגר. אם יש מאפיין סקריפט KAVVIM_URL, הוא קובע (כך מעבר למאגר אחר לא דורש לשנות את הקוד)
var KAVVIM_URL = 'https://nxtfyxcbphmsqnuzyszv.supabase.co';

function kavvimSetup() {
  var r = kavvimSync_();
  kavvimStop();
  ScriptApp.newTrigger('kavvimSync').timeBased().everyMinutes(1).create();
  Logger.log('✅ מחובר. נשלחו ' + r.sent + ' עדכונים פתוחים, וסומנו ' + r.marked + ' שכבר טופלו. הועברו ' + r.audio + ' הקלטות. מעכשיו זה רץ לבד כל דקה');
  if (typeof knownIndex_ === 'function' && knownIndex_ !== kvKnownIndex_)
    Logger.log('⚠️ הקובץ Kavvim צריך להיות ברשימת הקבצים אחרי Menu (גוררים אותו למטה), ואז להריץ שוב kavvimSetup');
  else Logger.log('✅ "תושב רשום": מקריאים כתובת רק ממה שאושר בתוכנה');
}

function kavvimStop() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'kavvimSync') ScriptApp.deleteTrigger(t); });
}

// רץ מהטריגר. אחרי 5 כישלונות ברצף נשלח מייל דרך מערכת ההתראות הקיימת
function kavvimSync() {
  var cache = CacheService.getScriptCache();
  if (cache.get('kavvim_busy')) return;
  cache.put('kavvim_busy', '1', 300);
  try {
    kavvimSync_();
    if (typeof okFor_ === 'function') okFor_('kavvim', 'החיבור למאגר קווים');
  } catch (e) {
    if (typeof failFor_ === 'function')
      failFor_('kavvim', e, 5, 'החיבור למאגר קווים נכשל', 'העדכונים נשמרים כאן בגיליון כרגיל, ויישלחו לבד כשהחיבור יחזור.');
    else throw e;
  } finally { cache.remove('kavvim_busy'); }
}

function kavvimSync_() {
  var items = [], where = {};
  ['reg', 'gemach', 'msg'].forEach(function (kind) {
    var sheet = adminSheetK_(kind), cfg = tabCfg_(kind), last = sheet.getLastRow();
    if (last < 2) return;
    var rows = sheet.getRange(2, 1, last - 1, cfg.width).getValues(), links = sheet.getRange(2, cfg.rec, last - 1, 1).getFormulas();
    rows.forEach(function (r, i) {
      if (!(r[0] instanceof Date) || r[cfg.done - 1] === true) return;
      var it = kavvimItem_(kind, r, (String(links[i][0]).match(/HYPERLINK\("([^"]+)"/) || [])[1] || '');
      items.push(it);
      where[it.id] = { kind: kind, sheet: sheet, row: i + 2, id: adminId_(r[0]), link: it.recording };
    });
  });
  var marked = 0, need = [], audio = 0, began = Date.now();
  for (var k = 0; k === 0 || k < items.length; k += 200) {                 // גם בלי עדכונים: כך התוכנה יודעת שהחיבור חי
    var ans = kavvimCall_('phone_sync', { p_items: items.slice(k, k + 200) });
    if (!ans || !ans.ok) throw new Error('תשובה לא צפויה מהמאגר');
    ans.handled.forEach(function (h) { if (where[h.id] && kavvimMark_(where[h.id], h)) marked++; });
    need = need.concat(ans.need_audio || []);
  }
  // הקלטות שעוד לא הגיעו למאגר. עד שתי דקות בכל הרצה, והשאר בהרצה הבאה. הקלטה שנכשלה לא מעכבת את האחרות
  need.forEach(function (id) {
    var m = where[id] && String(where[id].link).match(/\/d\/([-\w]{20,})/);
    if (!m || Date.now() - began > 120000) return;
    try {
      if (kavvimCall_('phone_audio', { p_id: id, p_data: Utilities.base64Encode(DriveApp.getFileById(m[1]).getBlob().getBytes()) })) audio++;
    } catch (e) { Logger.log('הקלטה לא הועברה (' + id + '): ' + e.message); }
  });
  return { sent: items.length, marked: marked, audio: audio };
}

// שורה בגיליון -> עדכון למאגר
function kavvimItem_(kind, r, link) {
  var s = function (c) { return String(r[c - 1] == null ? '' : r[c - 1]).trim(); }, tel = function (c) { return fixZero_(r[c - 1]); };
  var one = function (x) { return x ? [x] : []; };
  var it = { id: kind + '-' + adminId_(r[0]), at: r[0].toISOString(), recording: link };
  if (kind === 'reg') {
    it.section = 'resident';
    it.data = { name: s(COL_LAST), first_name: s(COL_FIRST) === '(לא זוהה)' ? '' : s(COL_FIRST), wife_name: s(COL_WIFE), street: s(COL_STREET), house: s(COL_HOUSE),
                phones: one(tel(COL_PHONE)), replace_phone: /הטלפון החדש מחליף את הקודם/.test(s(COL_NOTES)) };
    it.caller = tel(COL_PHONE + 1); it.heard = s(COL_PHONE + 2); it.notes = s(COL_NOTES);
  } else if (kind === 'gemach') {
    it.section = 'gemach';
    it.data = { name: s(G_FAMILY), street: s(G_STREET), house: s(G_HOUSE), categories: one(s(G_TYPE)), phones: one(tel(G_PHONE)) };
    it.caller = tel(G_CALLER); it.heard = s(G_HEARD); it.notes = s(G_NOTES);
  } else {
    it.section = 'message';
    it.data = { text: s(M_TEXT), phones: one(tel(M_PHONE)) };
    it.caller = tel(M_CALLER); it.notes = s(M_NOTES);
  }
  if (kind !== 'msg') it.data.status = s(kind === 'reg' ? COL_STATUS : G_STATUS);        // תקין / שם תוקן / שם לא מוכר / לבדיקה
  // כמה יחידות ירדו בימות על השיחה (נרשם בגיליון אחרי העתקת ההקלטה, כמו בלוח הניהול)
  var units = String(r[tabCfg_(kind).call - 1] || '').split('|')[3];
  if (units !== undefined && units !== '') it.data.units = units;
  return it;
}

// אושר: הפרטים הסופיים מהמאגר נכתבים לשורה, והיא עוברת לרשימה הקיימת כמו בסימון "טופל" בלוח. נדחה: "לא תקין"
function kavvimMark_(w, h) {
  var row;
  try { row = adminRow_(w.sheet, w.row, w.id); } catch (e) { return false; }      // השורה נמחקה בינתיים
  var sh = w.sheet, f = h.final, done = tabCfg_(w.kind).done;
  if (h.status === 'rejected') {
    if (w.kind !== 'msg') sh.getRange(row, w.kind === 'gemach' ? G_STATUS : COL_STATUS).setValue(STATUS_BAD);
    sh.getRange(row, done).setValue(true);
    return true;
  }
  var v = function (x) { return x == null ? '' : String(x); };
  if (f && w.kind === 'reg') {
    sh.getRange(row, COL_FIRST, 1, 5).setValues([[v(f.first_name), v(f.wife_name), v(f.name), v(f.street), v(f.house)]]);
    if (f.phone) sh.getRange(row, COL_PHONE).setValue("'" + f.phone);
    sh.getRange(row, COL_STATUS).setValue(STATUS_OK);
  } else if (f && w.kind === 'gemach') {
    sh.getRange(row, G_FAMILY, 1, 4).setValues([[v(f.name), v(f.street), v(f.house), v(f.category)]]);
    if (f.phone) sh.getRange(row, G_PHONE).setValue("'" + f.phone);
    sh.getRange(row, G_STATUS).setValue(STATUS_OK);
  }
  sh.getRange(row, done).setValue(true);
  if (w.kind !== 'msg') try { doneToList_(w.kind, sh, [row]); } catch (e) { Logger.log('העברה לרשימה נכשלה: ' + e); }
  return true;
}

function kavvimCall_(fn, body) {
  var p = PropertiesService.getScriptProperties(), key = String(p.getProperty('KAVVIM_KEY') || '').trim(), token = String(p.getProperty('KAVVIM_TOKEN') || '').trim();
  if (!key || !token) throw new Error('חסרים KAVVIM_KEY או KAVVIM_TOKEN במאפייני הסקריפט');
  body.p_token = token;
  var url = String(p.getProperty('KAVVIM_URL') || KAVVIM_URL).trim().replace(/\/+$/, '');
  var res = UrlFetchApp.fetch(url + '/rest/v1/rpc/' + fn, { method: 'post', contentType: 'application/json', headers: { apikey: key },
    payload: JSON.stringify(body), muteHttpExceptions: true });
  var j = null;
  try { j = JSON.parse(res.getContentText()); } catch (e) {}
  if (res.getResponseCode() !== 200) throw new Error('המאגר החזיר ' + res.getResponseCode() + ': ' + ((j && j.message) || res.getContentText().slice(0, 150)));
  return j;
}

// ================================================================
//  "תושב רשום" בטלפון: מקריאים כתובת רק ממה שאושר בתוכנה (הלשונית "תושבים קיימים").
//  עדכון שנכנס בשיחה ועוד לא אושר: המתקשר שומע שהעדכון ממתין לאישור, בלי שהפרטים מוקראים.
//  רישום שאושר ונמחק בתוכנה: נשכח מהטלפון, והשורות שלו נמחקות מהלשונית הראשונה.
//  הקוד הזה מחליף כמה פעולות מ-Menu.gs, לכן הקובץ Kavvim צריך להיות ברשימת הקבצים אחרי Menu.
// ================================================================
var KV_PEND_ONLY_ = 'שלום. העדכון שלכם מהמספר הזה כבר התקבל, והוא ממתין לאישור. לעדכון מחדש של הפרטים, הקישו 1. אם אין שינוי, הקישו 2';
var KV_PEND_ALSO_ = 'יש לכם עדכון שממתין לאישור';
var KV_PEND_OK_ = 'תודה רבה. העדכון יטופל בהקדם. יום טוב';

// שורה בלשונית הראשונה שעוד לא טופלה (לא אושרה ולא נדחתה)
function kvPendRow_(r) {
  return r[0] instanceof Date && r[COL_DONE - 1] !== true && r[COL_STATUS - 1] !== STATUS_BAD &&
         !!(r[COL_LAST - 1] || r[COL_FIRST - 1] || r[COL_STREET - 1]);
}
function kvPendInfo_(cur) { return cur && cur.s ? { f: cur.f, w: cur.w, l: cur.l, s: cur.s, h: cur.h, p: 1 } : { p: 1 }; }

function kvKnownIndex_() {
  var idx = {};
  if (typeof residentsRows_ === 'function') residentsRows_().forEach(function (r) {
    if (!r[R_STREET - 1] || !r[R_LAST - 1]) return;
    var info = { f: r[R_FIRST - 1], w: r[R_WIFE - 1], l: r[R_LAST - 1], s: r[R_STREET - 1], h: String(r[R_HOUSE - 1] || '') };
    [r[R_PHONE - 1], r[R_PHONE2 - 1]].forEach(function (p) { p = fixZero_(p); if (p.length >= 9) idx[p] = info; });
  });
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0], last = sheet.getLastRow();
  if (last >= 2) sheet.getRange(2, 1, last - 1, HEADERS.length).getValues().forEach(function (r) {
    if (!kvPendRow_(r)) return;
    [fixZero_(r[COL_PHONE - 1]), fixZero_(r[COL_PHONE])].forEach(function (p) {   // הטלפון שנמסר, והמספר שהתקשר
      p = String(p || '').replace(/\D/g, '');
      if (p.length >= 9) idx[p] = kvPendInfo_(idx[p]);
    });
  });
  return idx;
}

// חיפוש מהיר של טלפון אחד (כשאין עדיין זיכרון)
function kvQuickKnown_(phone) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), best = null, pend = false;
  var find = function (sh, col, n) {
    if (!sh || sh.getLastRow() < 2) return [];
    return sh.getRange(2, col, sh.getLastRow() - 1, n).createTextFinder(phone).matchEntireCell(true).findAll().map(function (c) { return c.getRow(); });
  };
  var rs = listSheet_('res', false);
  find(rs, R_PHONE, 2).some(function (row) {
    var r = rs.getRange(row, 1, 1, R_HEADERS.length).getValues()[0];
    if (!r[R_STREET - 1] || !r[R_LAST - 1]) return false;
    best = { f: r[R_FIRST - 1], w: r[R_WIFE - 1], l: r[R_LAST - 1], s: r[R_STREET - 1], h: String(r[R_HOUSE - 1] || '') };
    return true;
  });
  var reg = ss.getSheets()[0];
  find(reg, COL_PHONE, 2).some(function (row) { return pend = kvPendRow_(reg.getRange(row, 1, 1, HEADERS.length).getValues()[0]); });
  return pend ? kvPendInfo_(best) : best;
}

// שמירת עדכון מהטלפון: נכנס לזיכרון כ"ממתין לאישור", לא ככתובת מאושרת
var KV_SAVING_ = false;
function kvWrapKnown_() {
  if (typeof knownIndex_ !== 'function' || knownIndex_ === kvKnownIndex_) return;
  var save0 = saveRow_, patch0 = knownPatch_, prompt0 = knownPrompt_, answer0 = knownAnswer_;
  knownIndex_ = kvKnownIndex_;
  quickKnown_ = kvQuickKnown_;
  saveRow_ = function (s) { KV_SAVING_ = true; try { return save0(s); } finally { KV_SAVING_ = false; } };
  knownPatch_ = function (phones, info) {
    if (!KV_SAVING_) return patch0(phones, info);
    (phones || []).forEach(function (p) {
      p = String(p || '').replace(/\D/g, '');
      if (p.length >= 9) { var cur = null; try { cur = knownLookup_(p); } catch (e) {} patch0([p], kvPendInfo_(cur)); }
    });
  };
  knownPrompt_ = function (s, prefix) {
    var k = s.known || {};
    if (k.p && !k.s) return readTap_(msgs_(prefix, t_(KV_PEND_ONLY_)), nextParam_(s), 1, 1, '1.2');
    if (!k.p) return prompt0(s, prefix);
    return readTap_(msgs_(prefix, t_(msg_('knownIntro')), t_(fullName_({ first: k.f, wife: k.w, last: k.l })),
      t_(sayStreet_(k.s)), k.h ? n_(k.h) : '', t_(KV_PEND_ALSO_), t_(msg_('knownKeys3'))), nextParam_(s), 1, 1, '1.2.3.4');
  };
  knownAnswer_ = function (s, ans) {
    if (s.phase === 'known' && s.known && s.known.p && !s.known.s) {
      if (ans === '2') return hangupMsg_(t_(KV_PEND_OK_));
      if (ans === '1') { s.known = null; s.knownMode = ''; s.phase = s.knownBack || 'details'; s.empty = 0; return ask_(s, ''); }
      if (++s.empty >= MAX_EMPTY) return hangupMsg_(t_(msg_('noAnswer')));
      return knownPrompt_(s, '');
    }
    return answer0(s, ans);
  };
}
kvWrapKnown_();

// מספרים של תושבים שנמחקו בתוכנה: השורות שלהם בלשונית הראשונה (מלפני המחיקה) נמחקות
function kavvimForget_(list) {
  if (!list || !list.length) return 0;
  var when = {};
  list.forEach(function (x) { var n = fixZero_(x.n), t = Date.parse(x.at); if (n.length >= 9 && t) when[n] = Math.max(when[n] || 0, t); });
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return 0;
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0], last = sh.getLastRow();
    if (last < 2) return 0;
    var del = [];
    sh.getRange(2, 1, last - 1, COL_PHONE + 1).getValues().forEach(function (r, i) {
      if (!(r[0] instanceof Date)) return;
      if ([fixZero_(r[COL_PHONE - 1]), fixZero_(r[COL_PHONE])].some(function (p) { return p && when[p] && r[0].getTime() < when[p]; })) del.push(i + 2);
    });
    for (var j = del.length - 1; j >= 0; j--) {                  // מלמטה למעלה, וכמה שורות צמודות במחיקה אחת
      var end = del[j], start = end;
      while (j > 0 && del[j - 1] === start - 1) { start--; j--; }
      sh.deleteRows(start, end - start + 1);
    }
    if (del.length) {
      CacheService.getScriptCache().removeAll(['known_idx_v1', 'rm_v1']);
      if (typeof workerNeedFull_ === 'function') workerNeedFull_();
      Logger.log('נמחקו ' + del.length + ' שורות של תושבים שנמחקו בתוכנה');
    }
    return del.length;
  } finally { lock.releaseLock(); }
}
