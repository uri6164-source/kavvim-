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
    // תושב רשום (זוהה לפי הטלפון): העדכון מגיע לכרטיס הקיים
    var km = it.notes.match(/זוהה לפי הטלפון הרשום: (\d{9,10})/);
    if (km) it.data.known_phone = km[1];
    if (/המתקשר ביקש להוסיף גם את המספר שממנו התקשר/.test(it.notes) && it.caller && it.data.phones.indexOf(it.caller) < 0) it.data.phones.push(it.caller);
  } else if (kind === 'gemach') {
    it.section = 'gemach';
    it.data = { name: s(G_FAMILY), street: s(G_STREET), house: s(G_HOUSE), categories: one(s(G_TYPE)), phones: one(tel(G_PHONE)) };
    it.caller = tel(G_CALLER); it.heard = s(G_HEARD); it.notes = s(G_NOTES);
    // גמ"ח רשום (זוהה לפי הטלפון): מה לעשות בכרטיס הקיים
    var gm = it.notes.match(/זוהה לפי הטלפון הרשום: (\d{9,10})/), gc = it.notes.match(/הגמ"ח נסגר: ([^.]+)/);
    if (gm) {
      it.data.known_phone = gm[1];
      it.data.gaction = /כל הגמ"חים במקום נסגרו/.test(it.notes) ? 'closeall' : gc ? 'close' : /עדכון כתובת בלבד/.test(it.notes) ? 'addr' : /עדכון טלפון בלבד/.test(it.notes) ? 'phone' : 'add';
      if (gc) it.data.close_item = gc[1].trim();
      if (it.data.gaction !== 'add') it.data.categories = [];
      it.data.replace_phone = /הטלפון החדש מחליף את הקודם/.test(it.notes);
      if (/המתקשר ביקש להוסיף גם את המספר שממנו התקשר/.test(it.notes) && it.caller && it.data.phones.indexOf(it.caller) < 0) it.data.phones.push(it.caller);
    }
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
function kvPendInfo_(cur) { var o = cur && cur.s ? { f: cur.f, w: cur.w, l: cur.l, s: cur.s, h: cur.h, p: 1 } : { p: 1 }; if (cur && cur.gm) o.gm = cur.gm; return o; }   // גמ"ח באותו מספר נשאר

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
  // גמ"חים: לכל מספר - המקום והגמ"חים שבו (gm), כדי שהטלפון יזהה גמ"ח רשום
  try {
    listRows_('glist').forEach(function (r) {
      var t = String(r[3] || '').split(/\s+·\s+/).map(function (x) { return x.trim(); }).filter(String);
      [r[4], r[5]].forEach(function (p) {
        p = fixZero_(p); if (p.length < 9) return;
        var e = idx[p] = Object.assign({}, idx[p] || {});
        if (e.gm) e.gm = { n: e.gm.n, s: e.gm.s, h: e.gm.h, t: e.gm.t.concat(t.filter(function (x) { return e.gm.t.indexOf(x) < 0; })) };
        else e.gm = { n: String(r[0] || ''), s: String(r[1] || ''), h: String(r[2] || ''), t: t };
      });
    });
    var gs = tabSheet_('gemach'), gl = gs.getLastRow();
    if (gl >= 2) gs.getRange(2, 1, gl - 1, G_HEADERS.length).getValues().forEach(function (r) {
      if (!(r[0] instanceof Date) || r[G_DONE - 1] === true || r[G_STATUS - 1] === STATUS_BAD) return;
      [fixZero_(r[G_PHONE - 1]), fixZero_(r[G_CALLER - 1])].forEach(function (p) {
        p = String(p || '').replace(/\D/g, ''); if (p.length < 9) return;
        var e = idx[p] = Object.assign({}, idx[p] || {}); e.gm = Object.assign({}, e.gm || {}, { p: 1 });
      });
    });
  } catch (e) { Logger.log('גמ"חים לזיהוי: ' + e); }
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
  saveRow_ = function (s) { KV_SAVING_ = true; try { var row = save0(s); kvMarkKnown_(s, row); return row; } finally { KV_SAVING_ = false; } };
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

// עדכון של תושב רשום: בהערות נרשם הטלפון שלפיו זוהה, וכך בתוכנה זה מגיע כעדכון לכרטיס הקיים
function kvMarkKnown_(s, row) {
  if (!row || !s || !s.known || !s.knownPhone) return;
  try {
    var add = ['זוהה לפי הטלפון הרשום: ' + s.knownPhone], c = String(s.caller || '').replace(/\D/g, '');
    if (s.kvAddCaller && c && c !== s.knownPhone) add.push('המתקשר ביקש להוסיף גם את המספר שממנו התקשר: ' + c);
    var cell = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0].getRange(row, COL_NOTES), old = String(cell.getValue() || '');
    cell.setValue([old].concat(add).filter(Boolean).join('. '));
    knownPatch_([s.knownPhone]);                      // גם המספר הזה נכנס ל"ממתין לאישור"
  } catch (e) {}
}

// ---- עדכון תושב קיים כשהמספר שמתקשר לא מוכר: מבקשים את הטלפון שרשום אצלנו, ומקריאים את הפרטים
//      העדכון מסומן בטלפון שלפיו זוהה התושב, וכך מגיע בתוכנה כעדכון לכרטיס הקיים
var KV_WHO_ = 'לעדכון פרטים של תושב רשום, הקישו 1. לרישום תושב חדש, הקישו 2';
var KV_TYPE_ = 'אנא הקישו את מספר הטלפון שרשום אצלנו כיום, ובסיום סולמית';
var KV_MISS_ = 'המספר לא נמצא. להקשה מחדש, הקישו 1. לרישום כתושב חדש, הקישו 2';
var KV_MISS2_ = 'המספר לא נמצא. נעבור לרישום תושב חדש';
var KV_INTRO_ = 'הפרטים הרשומים אצלנו עבור המספר שהקשתם';
var KV_TPEND_ = 'עבור המספר שהקשתם כבר התקבל עדכון, והוא ממתין לאישור. לעדכון מחדש של הפרטים, הקישו 1. אם אין שינוי, הקישו 2';
function kvWrapWho_() {
  if (ask_.kvWho) return;
  var ask0 = ask_, ans0 = knownAnswer_, prompt0 = knownPrompt_, after0 = afterAddress_;
  var dig = function (x) { return String(x || '').replace(/\D/g, ''); };
  // מתקשר ממספר אחר, שאפשר להוסיף לפרטים
  var other = function (s) { var c = dig(s.caller); return s.kvTyped && validPhone_(c) && c !== s.knownPhone ? c : ''; };
  var keepD = function (s) { var k = s.known; s.d = { first: k.f || '', wife: k.w || '', last: k.l || '', street: k.s || '', house: k.h || '' }; };
  knownAsk_ = function (s, prefix) {
    s.knownChecked = true;
    if (settings_().known === false) return null;
    var c0 = dig(s.caller), k0 = null;
    if (validPhone_(c0)) { try { k0 = knownLookup_(c0); } catch (e) {} }
    // רק תושב (כתובת מאושרת או עדכון ממתין). מספר שרשום רק כגמ"ח - לא נחשב כאן
    if (k0 && (k0.s || k0.p)) { s.known = k0; s.knownBack = s.phase; s.phase = 'known'; s.knownPhone = c0; return knownPrompt_(s, prefix); }
    s.knownBack = s.phase; s.phase = 'kvWho'; s.empty = 0;
    return ask_(s, prefix);
  };
  // הקראת הפרטים כשהתושב זוהה לפי מספר שהקיש (בלי "שלום" ובלי "המספר הזה")
  knownPrompt_ = function (s, prefix) {
    var k = s.known || {};
    if (!s.kvTyped) return prompt0(s, prefix);
    if (k.p && !k.s) return readTap_(msgs_(prefix, t_(KV_TPEND_)), nextParam_(s), 1, 1, '1.2');
    return readTap_(msgs_(prefix, t_(KV_INTRO_), t_(fullName_({ first: k.f, wife: k.w, last: k.l })),
      t_(sayStreet_(k.s)), k.h ? n_(k.h) : '', k.p ? t_(KV_PEND_ALSO_) : '', t_(msg_('knownKeys3'))), nextParam_(s), 1, 1, '1.2.3.4');
  };
  ask_ = function (s, prefix) {
    switch (s.phase) {
      case 'kvWho': return readTap_(msgs_(prefix, t_(KV_WHO_)), nextParam_(s), 1, 1, '1.2');
      case 'kvPhone': return readTap_(msgs_(prefix, t_(KV_TYPE_)), nextParam_(s), 10, 9, '', 10);
      case 'kvMiss': return readTap_(msgs_(prefix, t_(KV_MISS_)), nextParam_(s), 1, 1, '1.2');
      case 'kvAdd':                                    // בסוף: להוסיף את המספר שממנו מתקשרים?
        return readTap_(msgs_(prefix, t_('המספר שממנו אתם מתקשרים'), d_(other(s)), t_('לא רשום אצלנו. להוספת המספר הזה לפרטים שלכם, כמספר נוסף, הקישו 1. אם לא, הקישו 2')),
          nextParam_(s), 1, 1, '1.2');
      case 'kvPhoneWhich':                             // עדכון טלפון ממספר אחר: להחליף, להוסיף, או מספר אחר
        return readTap_(msgs_(prefix, t_('המספר הרשום אצלנו הוא'), d_(s.knownPhone), t_('המספר שממנו אתם מתקשרים הוא'), d_(other(s)),
          t_('להחלפת המספר הרשום במספר שממנו אתם מתקשרים, הקישו 1. להוספת המספר שממנו אתם מתקשרים כמספר נוסף, הקישו 2. לעדכון למספר אחר, הקישו 3')),
          nextParam_(s), 1, 1, '1.2.3');
      case 'phoneHow':                                 // להחליף או להוסיף, עם המספרים עצמם
        if (s.known && s.knownPhone) return readTap_(msgs_(prefix, t_('להחלפת המספר הרשום'), d_(s.knownPhone), t_('במספר החדש'), d_(s.phone),
          t_('הקישו 1. להוספת המספר החדש כמספר נוסף, כך ששני המספרים יהיו רשומים, הקישו 2')), nextParam_(s), 1, 1, '1.2');
    }
    return ask0(s, prefix);
  };
  ask_.kvWho = true;
  // אחרי עדכון כתובת או כל הפרטים: המספר הרשום נשאר, ושואלים אם להוסיף את המספר שממנו מתקשרים
  afterAddress_ = function (s) {
    if (s.kvTyped && s.known && s.known.s && (s.knownMode === 'addr' || s.knownMode === 'all')) {
      s.phone = s.knownPhone;
      if (other(s)) { s.phase = 'kvAdd'; s.kvAfter = 'save'; s.empty = 0; return ask_(s, ''); }
      return finish_(s);
    }
    return after0(s);
  };
  knownAnswer_ = function (s, ans) {
    var back = function (pre) { s.phase = s.knownBack || 'details'; s.empty = 0; return ask_(s, pre || ''); };
    var again = function () { if (++s.empty >= MAX_EMPTY) return hangupMsg_(t_(msg_('noAnswer'))); return ask_(s, ''); };
    if (s.phase === 'kvWho' || s.phase === 'kvMiss') {
      if (ans === '2') return back();
      if (ans === '1') { s.phase = 'kvPhone'; s.empty = 0; return ask_(s, ''); }
      return again();
    }
    if (s.phase === 'kvPhone') {
      var p = dig(ans), k = null;
      if (!p) return again();
      s.empty = 0;
      if (validPhone_(p)) { try { k = knownLookup_(p); } catch (e) {} }
      if (k && (k.s || k.p)) { s.known = k; s.knownPhone = p; s.kvTyped = true; s.phase = 'known'; return knownPrompt_(s, ''); }
      s.kvMiss = (s.kvMiss || 0) + 1;
      if (s.kvMiss >= 2) return back(t_(KV_MISS2_));
      s.phase = 'kvMiss';
      return ask_(s, '');
    }
    if (s.phase === 'kvAdd') {
      if (ans !== '1' && ans !== '2') return again();
      s.kvAddCaller = ans === '1'; s.empty = 0;
      if (s.kvAfter === 'save') return finish_(s);
      if (!s.kvAddCaller) return hangupMsg_(t_(msg_('knownOk')));
      s.knownMode = 'phone'; s.phoneHow = 'add'; s.phone = other(s); keepD(s);   // "אין שינוי" + הוספת המספר
      return finish_(s);
    }
    if (s.phase === 'kvPhoneWhich') {
      s.empty = 0;
      if (ans === '1' || ans === '2') { s.phone = other(s); s.phoneHow = ans === '1' ? 'replace' : 'add'; return finish_(s); }
      if (ans === '3') { s.phase = 'phone'; return ask_(s, ''); }
      return again();
    }
    if (s.phase === 'known' && s.kvTyped && s.known && s.known.s && other(s)) {
      if (ans === '2') { s.knownMode = 'phone'; s.empty = 0; keepD(s); s.phase = 'kvPhoneWhich'; return ask_(s, ''); }
      if (ans === '4') { s.phase = 'kvAdd'; s.kvAfter = 'none'; s.empty = 0; return ask_(s, ''); }
    }
    return ans0(s, ans);
  };
}
kvWrapWho_();

// ---- גמ"ח רשום בטלפון (כמו בתושבים): מזהים לפי המספר שמתקשר, או לפי מספר שהמתקשר מקיש.
//      מקריאים את הגמ"חים שרשומים במקום, ומציעים: גמ"ח נוסף, כתובת, טלפון, גמ"ח שנסגר, או אין שינוי.
//      העדכון מסומן בטלפון שלפיו זוהה המקום, וכך מגיע בתוכנה כעדכון לכרטיס הקיים.
var GK_WHO_ = 'לעדכון גמ"ח רשום, הקישו 1. לרישום גמ"ח חדש, הקישו 2';
var GK_TYPE_ = 'אנא הקישו את מספר הטלפון של הגמ"ח, כפי שהוא רשום אצלנו, ובסיום סולמית';
var GK_MISS_ = 'המספר לא נמצא. להקשה מחדש, הקישו 1. לרישום גמ"ח חדש, הקישו 2';
var GK_MISS2_ = 'המספר לא נמצא. נעבור לרישום גמ"ח חדש';
var GK_KEYS_ = 'להוספת גמ"ח חדש באותו מקום, הקישו 1. לעדכון הכתובת, הקישו 2. לעדכון מספר הטלפון, הקישו 3. אם אחד הגמ"חים נסגר, הקישו 4. אם הכל נכון ואין שינוי, הקישו 5';
var GK_PEND_ = 'העדכון ששלחתם על הגמ"ח התקבל, והוא ממתין לאישור. לרישום עדכון נוסף, הקישו 1. אם אין, הקישו 2';
var GK_OK_ = 'תודה רבה. הפרטים נשארים כמו שהם. יום טוב';
function kvWrapGemach_() {
  if (ask_.kvGk) return;
  var ask0 = ask_, ans0 = knownAnswer_;
  var dig = function (x) { return String(x || '').replace(/\D/g, ''); };
  var nm = function (n) { n = String(n || '').trim(); return n && n !== '(בלי שם)' ? n : ''; };
  var other = function (s) { var c = dig(s.caller); return s.gkTyped && validPhone_(c) && c !== s.gkPhone ? c : ''; };
  var look = function (p) { var k = null; try { k = knownLookup_(p); } catch (e) {} return k && k.gm && (k.gm.s || k.gm.t || k.gm.p) ? k.gm : null; };
  var items = function (s) { return ((s.gk && s.gk.t) || []).filter(String); };
  var cleanType = function (t) { return String(t || '').replace(/גמ\s*["״׳']?\s*ח(ים)?/g, ' ').replace(/^\s*(של|עבור|ל|סוג)\s+/, '').replace(/\s+/g, ' ').trim(); };
  var addr = function (text) {
    var w = splitWords_(text).filter(function (x) { return !/^(כתובת|הכתובת|החדשה|רחוב|רח|ברחוב|מודיעין|עילית|בעיר|היא|זה)$/.test(x); });
    var hn = findHouseNumber_(w, 1), before = hn.index > 0 ? w.slice(0, hn.index) : w, st = bestStreetTail_(before);
    return { street: st ? st.street : '', house: hn.house || '', sure: !!st && st.score >= STREET_SURE_SCORE, heard: st ? st.heard : '' };
  };
  var place = function (s) { var g = s.gk || {}; return { family: nm(g.n), street: g.s || '', house: g.h || '' }; };
  // שמירה: שורה בלשונית הגמ"חים, עם הסימון בהערות (נוסף ב-saveGemach_ שבקובץ הזה)
  var save = function (s, act, extra) {
    var p = place(s); s.gAct = act; s.g = Object.assign({ family: p.family, street: p.street, house: p.house, gemach: '', checks: [] }, extra || {});
    if (act === 'close' || act === 'closeall') { s.gkClosed = s.g.gemach; s.g.gemach = ''; }   // מה שנסגר נרשם בהערות, לא כגמ"ח חדש
    s.checks = s.g.checks || []; if (!s.phone) s.phone = s.gkPhone;
    return finish_(s);
  };
  // לפני שמירה: אם מתקשרים ממספר אחר - להוסיף אותו?
  var maybeAdd = function (s, act, extra) {
    if (other(s)) { s.gkNext = { act: act, extra: extra || null }; s.phase = 'gkAdd'; s.empty = 0; return ask_(s, ''); }
    return save(s, act, extra);
  };
  var menu = function (s, pre) { s.phase = s.gk && !s.gk.s && !(s.gk.t || []).length ? 'gkPend' : 'gkMenu'; s.empty = 0; return ask_(s, pre || ''); };
  var start = function (s, pre) { s.phase = s.gkBack || phaseFor_('gemach'); s.empty = 0; s.gk = null; return ask0(s, pre || ''); };

  ask_ = function (s, prefix) {
    if (s.kind === 'gemach' && (s.phase === 'gDetails' || s.phase === 'gRecord') && !s.gkChecked) {
      s.gkChecked = true; s.gkBack = s.phase;
      if (settings_().known !== false) {
        var c = dig(s.caller), g = validPhone_(c) ? look(c) : null;
        if (g) { s.gk = g; s.gkPhone = c; return menu(s, prefix); }
        s.phase = 'gkWho'; s.empty = 0;
      }
    }
    var gk = s.gk || {}, list = items(s);
    switch (s.phase) {
      case 'gkWho': return readTap_(msgs_(prefix, t_(GK_WHO_)), nextParam_(s), 1, 1, '1.2');
      case 'gkPhone': return readTap_(msgs_(prefix, t_(GK_TYPE_)), nextParam_(s), 10, 9, '', 10);
      case 'gkMiss': return readTap_(msgs_(prefix, t_(GK_MISS_)), nextParam_(s), 1, 1, '1.2');
      case 'gkPend': return readTap_(msgs_(prefix, t_(GK_PEND_)), nextParam_(s), 1, 1, '1.2');
      case 'gkMenu':
        return readTap_(msgs_(prefix, t_(s.gkTyped ? 'הגמ"חים הרשומים אצלנו עבור המספר שהקשתם' : 'הגמ"חים הרשומים אצלנו עבור המספר הזה'),
          nm(gk.n) ? t_('משפחת ' + nm(gk.n)) : '', gk.s ? t_('ב' + sayStreet_(gk.s)) : '', gk.s && gk.h ? n_(gk.h) : '',
          list.length ? t_(list.map(function (x) { return 'גמ"ח ' + x; }).join('. ')) : '', gk.p ? t_(KV_PEND_ALSO_) : '', t_(GK_KEYS_)), nextParam_(s), 1, 1, '1.2.3.4.5');
      case 'gkType': return readVoiceLong_(msgs_(prefix, t_('אמרו בבקשה את סוג הגמ"ח החדש. למשל, גמ"ח חלות')), nextParam_(s));
      case 'gkTypeOk': return readTap_(msgs_(prefix, t_('גמ"ח ' + s.gkNew + '. אם נכון, הקישו 1. לומר שוב, 2')), nextParam_(s), 1, 1, '1.2');
      case 'gkAddr': return readVoiceLong_(msgs_(prefix, t_('אמרו בבקשה את הכתובת החדשה. שם הרחוב ומספר הבית')), nextParam_(s));
      case 'gkAddrOk': return readTap_(msgs_(prefix, t_('הכתובת החדשה'), t_(sayStreet_(s.gkA.street)), s.gkA.house ? n_(s.gkA.house) : '', t_('אם נכון, הקישו 1. לומר שוב, 2')), nextParam_(s), 1, 1, '1.2');
      case 'gkWhich':                                   // עדכון טלפון ממספר אחר
        return readTap_(msgs_(prefix, t_('המספר הרשום אצלנו הוא'), d_(s.gkPhone), t_('המספר שממנו אתם מתקשרים הוא'), d_(other(s)),
          t_('להחלפת המספר הרשום במספר שממנו אתם מתקשרים, הקישו 1. להוספת המספר שממנו אתם מתקשרים כמספר נוסף, הקישו 2. לעדכון למספר אחר, הקישו 3')), nextParam_(s), 1, 1, '1.2.3');
      case 'gkNum': return readTap_(msgs_(prefix, t_('הקישו בבקשה את מספר הטלפון החדש, ובסיום סולמית')), nextParam_(s), 10, 9, '', 10);
      case 'gkNumOk': return readTap_(msgs_(prefix, t_('הקשתם'), d_(s.gkNum), t_('אם נכון, הקישו 1. להקשה מחדש, 2')), nextParam_(s), 1, 1, '1.2');
      case 'gkHow':
        return readTap_(msgs_(prefix, t_('להחלפת המספר הרשום'), d_(s.gkPhone), t_('במספר החדש'), d_(s.gkNum),
          t_('הקישו 1. להוספת המספר החדש כמספר נוסף, כך ששני המספרים יהיו רשומים, הקישו 2')), nextParam_(s), 1, 1, '1.2');
      case 'gkClose':
        if (list.length <= 1) return readTap_(msgs_(prefix, t_(list.length ? 'לאישור שגמ"ח ' + list[0] + ' נסגר, הקישו 1. לחזרה לתפריט, הקישו 2' : 'לאישור שהגמ"ח נסגר, הקישו 1. לחזרה לתפריט, הקישו 2')), nextParam_(s), 1, 1, '1.2');
        if (list.length <= 8) return readTap_(msgs_(prefix, t_('איזה גמ"ח נסגר?'), t_(list.map(function (x, i) { return 'לגמ"ח ' + x + ', הקישו ' + (i + 1); }).join('. ')),
          t_('אם כל הגמ"חים במקום הזה נסגרו, הקישו 9. לחזרה לתפריט, הקישו 0')), nextParam_(s), 1, 1, list.map(function (x, i) { return i + 1; }).concat([9, 0]).join('.'));
        // יותר מ-8: כל גמ"ח עם מספר, ומקישים את המספר וסולמית
        return readTap_(msgs_(prefix, t_('איזה גמ"ח נסגר? הקישו את המספר שלו ובסיום סולמית.'), t_(list.map(function (x, i) { return (i + 1) + ', גמ"ח ' + x; }).join('. ')),
          t_('אם כל הגמ"חים במקום הזה נסגרו, הקישו 99 וסולמית. לחזרה לתפריט, הקישו 0 וסולמית')), nextParam_(s), 2, 1, '');
      case 'gkAdd':
        return readTap_(msgs_(prefix, t_('המספר שממנו אתם מתקשרים'), d_(other(s)), t_('לא רשום אצלנו. להוספת המספר הזה לגמ"ח, כמספר נוסף, הקישו 1. אם לא, הקישו 2')), nextParam_(s), 1, 1, '1.2');
    }
    return ask0(s, prefix);
  };
  ask_.kvGk = true;

  knownAnswer_ = function (s, ans) {
    if (!/^gk/.test(s.phase || '')) return ans0(s, ans);
    var again = function () { if (++s.empty >= MAX_EMPTY) return hangupMsg_(t_(msg_('noAnswer'))); return ask_(s, ''); };
    var list = items(s), stt = sttOn_();
    switch (s.phase) {
      case 'gkWho': case 'gkMiss':
        if (ans === '2') return start(s);
        if (ans === '1') { s.phase = 'gkPhone'; s.empty = 0; return ask_(s, ''); }
        return again();
      case 'gkPhone':
        var p = dig(ans), g = null;
        if (!p) return again();
        s.empty = 0;
        if (validPhone_(p)) g = look(p);
        if (g) { s.gk = g; s.gkPhone = p; s.gkTyped = true; return menu(s); }
        s.gkMissN = (s.gkMissN || 0) + 1;
        if (s.gkMissN >= 2) return start(s, t_(GK_MISS2_));
        s.phase = 'gkMiss'; return ask_(s, '');
      case 'gkPend':
        if (ans === '1') return start(s);
        if (ans === '2') return hangupMsg_(t_(KV_PEND_OK_));
        return again();
      case 'gkMenu':
        s.empty = 0;
        if (ans === '1') { if (!stt) { s.gAct = 'add'; return start(s); } s.phase = 'gkType'; return ask_(s, ''); }
        if (ans === '2') { if (!stt) { s.gAct = 'addr'; return start(s); } s.phase = 'gkAddr'; return ask_(s, ''); }
        if (ans === '3') { s.phase = other(s) ? 'gkWhich' : 'gkNum'; return ask_(s, ''); }
        if (ans === '4') { s.phase = 'gkClose'; return ask_(s, ''); }
        if (ans === '5') { if (other(s)) { s.gkNext = { act: 'none' }; s.phase = 'gkAdd'; return ask_(s, ''); } return hangupMsg_(t_(GK_OK_)); }
        return again();
      case 'gkType':
        if (isEmpty_(ans)) return again();
        s.empty = 0; addHeard_(s, ans); s.gkNew = cleanType(ans);
        if (!s.gkNew) return ask_(s, t_(msg_('notHeard')));
        s.phase = 'gkTypeOk'; return ask_(s, '');
      case 'gkTypeOk':
        if (ans === '1') return maybeAdd(s, 'add', { gemach: s.gkNew });
        if (ans === '2') { if (failed_(s)) return maybeAdd(s, 'add', { gemach: s.gkNew, checks: ['המתקשר ביקש לומר שוב פעמיים - להאזין להקלטה'] }); s.phase = 'gkType'; return ask_(s, ''); }
        return again();
      case 'gkAddr':
        if (isEmpty_(ans)) return again();
        s.empty = 0; addHeard_(s, ans); s.gkA = addr(ans);
        if (!s.gkA.street) { if (failed_(s)) return maybeAdd(s, 'addr', { street: '', house: '', checks: ['הכתובת החדשה לא זוהתה - להאזין להקלטה'] }); return ask_(s, t_('לא הצלחתי להבין את הכתובת. נסו שוב בבקשה')); }
        s.phase = 'gkAddrOk'; return ask_(s, '');
      case 'gkAddrOk':
        if (ans === '1') return maybeAdd(s, 'addr', { street: s.gkA.street, house: s.gkA.house, checks: (s.gkA.sure ? [] : ['הרחוב תוקן: נשמע "' + s.gkA.heard + '"']).concat(s.gkA.house ? [] : ['חסר מספר בית']) });
        if (ans === '2') { if (failed_(s)) return maybeAdd(s, 'addr', { street: s.gkA.street, house: s.gkA.house, checks: ['המתקשר ביקש לומר שוב פעמיים - להאזין להקלטה'] }); s.phase = 'gkAddr'; return ask_(s, ''); }
        return again();
      case 'gkWhich':
        s.empty = 0;
        if (ans === '1' || ans === '2') { s.phone = other(s); s.gkHow = ans === '1' ? 'replace' : 'add'; return save(s, 'phone'); }
        if (ans === '3') { s.phase = 'gkNum'; return ask_(s, ''); }
        return again();
      case 'gkNum':
        var n = dig(ans);
        if (!n) return again();
        if (!validPhone_(n)) return ask_(s, t_(msg_('badPhone')));
        s.empty = 0; s.gkNum = n; s.phase = 'gkNumOk'; return ask_(s, '');
      case 'gkNumOk':
        if (ans === '1') { s.phase = 'gkHow'; s.empty = 0; return ask_(s, ''); }
        if (ans === '2') { s.phase = 'gkNum'; s.empty = 0; return ask_(s, ''); }
        return again();
      case 'gkHow':
        if (ans !== '1' && ans !== '2') return again();
        s.phone = s.gkNum; s.gkHow = ans === '1' ? 'replace' : 'add';
        return other(s) ? maybeAdd(s, 'phone') : save(s, 'phone');
      case 'gkClose':
        s.empty = 0;
        if (list.length <= 1) {
          if (ans === '1') return maybeAdd(s, list.length ? 'close' : 'closeall', { gemach: list[0] || '' });
          if (ans === '2') return menu(s);
          return again();
        }
        var big = list.length > 8, a2 = String(ans || '').replace(/\D/g, '');
        if (a2 === '0') return menu(s);
        if (a2 === (big ? '99' : '9')) return maybeAdd(s, 'closeall', { gemach: list.join(' · ') });
        var i = parseInt(a2, 10) - 1;
        if (i >= 0 && i < list.length) return maybeAdd(s, 'close', { gemach: list[i] });
        return again();
      case 'gkAdd':
        if (ans !== '1' && ans !== '2') return again();
        s.kvAddCaller = ans === '1'; s.empty = 0;
        var nx = s.gkNext || { act: 'none' };
        if (nx.act === 'none') {
          if (!s.kvAddCaller) return hangupMsg_(t_(GK_OK_));
          s.phone = other(s); s.gkHow = 'add'; return save(s, 'phone');
        }
        return save(s, nx.act, nx.extra);
    }
    return ans0(s, ans);
  };
}
kvWrapGemach_();

// ---- גמ"ח: הסימון בהערות (לפיו התוכנה יודעת לאיזה כרטיס ומה לעשות), ו"ממתין לאישור" למספרים
function kvMarkGemach_(s, row) {
  if (!row || !s) return;
  var dig = function (x) { return String(x || '').replace(/\D/g, ''); };
  if (s.gAct && s.gkPhone) {
    var k = s.gk || {}, add = ['זוהה לפי הטלפון הרשום: ' + s.gkPhone], c = dig(s.caller);
    if (s.gAct === 'add') add.push('גמ"ח נוסף באותו מקום');
    else if (s.gAct === 'addr') add.push('עדכון כתובת בלבד' + (k.s ? '. הכתובת הקודמת: ' + [k.s, k.h].join(' ').trim() : ''));
    else if (s.gAct === 'phone') add.push('עדכון טלפון בלבד. ' + (s.gkHow === 'replace' ? 'הטלפון החדש מחליף את הקודם' : 'הטלפון החדש נוסף לקודם'));
    else if (s.gAct === 'close') add.push('הגמ"ח נסגר: ' + (s.gkClosed || ''));
    else if (s.gAct === 'closeall') add.push('כל הגמ"חים במקום נסגרו');
    if (s.kvAddCaller && c && c !== s.gkPhone) add.push('המתקשר ביקש להוסיף גם את המספר שממנו התקשר: ' + c);
    var cell = tabSheet_('gemach').getRange(row, G_NOTES);
    cell.setValue([String(cell.getValue() || '')].concat(add).filter(Boolean).join('. '));
  }
  kvGPend_([s.phone, s.caller, s.gkPhone]);
}
function kvGPend_(phones) {
  var was = KV_SAVING_; KV_SAVING_ = false;
  try {
    (phones || []).forEach(function (p) {
      p = String(p || '').replace(/\D/g, ''); if (p.length < 9) return;
      var cur = null; try { cur = knownLookup_(p); } catch (e) {} cur = cur || {};
      knownPatch_([p], Object.assign({}, cur, { gm: Object.assign({}, cur.gm || {}, { p: 1 }) }));
    });
  } finally { KV_SAVING_ = was; }
}
function kvWrapSaveG_() {
  if (saveGemach_.kv) return;
  var g0 = saveGemach_;
  saveGemach_ = function (s) { var row = g0(s); try { kvMarkGemach_(s, row); } catch (e) {} return row; };
  saveGemach_.kv = true;
}
kvWrapSaveG_();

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

// ================================================================
//  קבצי קול: המשפטים הקבועים מושמעים מקבצים מוכנים בימות, בלי המתנה להמרת טקסט לקול.
//  (שמות, כתובות וסוגי גמ"ח נשארים טקסט. נוסח ששונה בלוח - מוקרא כטקסט עד שיהיה לו קובץ)
//
//  voiceUpload    - מוריד את קבצי הקול מגיטהאב (phone/voices.zip), מעלה לשלוחה בימות,
//                   ומפעיל קודם רק לטלפון הבדיקה (מאפיין סקריפט VOICE_TEST = מספר הטלפון שלך)
//  voiceOnForAll  - אחרי שבדקת ונשמע טוב: מפעיל לכל המתקשרים
//  voiceOff       - חוזר להקראת טקסט בלבד (למקרה של בעיה)
//  voiceMissing   - מה עוד מוקרא כטקסט, כדי להכין לזה קבצים בפעם הבאה
// ================================================================
var VOICE_ZIP_URL = 'https://uri6164-source.github.io/kavvim-/phone/voices.zip';

function voiceUpload() {
  var p = PropertiesService.getScriptProperties();
  var test = String(p.getProperty('VOICE_TEST') || '').replace(/[^\d,]/g, '').split(',').filter(function (x) { return x.length >= 9; });
  if (!test.length) throw new Error('חסר מאפיין סקריפט VOICE_TEST: מספר הטלפון שממנו תבדוק (למשל 0527153295)');
  var h = workerHealth_();
  if (!h || h.ext == null) throw new Error('עוד לא ידוע באיזו שלוחה נמצאת המערכת. לעשות שיחה אחת למערכת ולהריץ שוב');
  var ext = String(h.ext).replace(/^\/+|\/+$/g, ''), dir = 'ivr2:/' + (ext ? ext + '/' : '');
  var res = UrlFetchApp.fetch(VOICE_ZIP_URL + '?t=' + Date.now(), { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('לא הצלחתי להוריד את קבצי הקול מגיטהאב (' + res.getResponseCode() + '). האם voices.zip הועלה לתיקייה phone?');
  var list = null, files = {};
  Utilities.unzip(res.getBlob()).forEach(function (b) {
    var n = b.getName().replace(/^.*\//, '');
    if (n === 'voices.json') list = JSON.parse(b.getDataAsString('UTF-8')); else files[n] = b;
  });
  if (!list) throw new Error('בקובץ voices.zip אין voices.json');
  var done = JSON.parse(p.getProperty('voice_done') || '{}'), t0 = Date.now(), n = 0;
  if (done._dir !== dir) done = { _dir: dir };
  for (var i = 0; i < list.length; i++) {
    var x = list[i];
    if (done[x.f] === x.h) continue;
    if (Date.now() - t0 > 4.5 * 60 * 1000) {                  // גוגל עוצר אחרי 6 דקות: שומרים ומבקשים להריץ שוב
      p.setProperty('voice_done', JSON.stringify(done));
      Logger.log('הועלו ' + n + ' קבצים. נשארו עוד - להריץ את voiceUpload שוב, והוא ימשיך מאיפה שעצר');
      return;
    }
    var blob = files[x.f + '.wav'];
    if (!blob) throw new Error('חסר בקובץ: ' + x.f + '.wav');
    var r = UrlFetchApp.fetch(yemotApi_() + 'UploadFile', { method: 'post', muteHttpExceptions: true,
      payload: { token: yemotToken_(), path: dir + x.f + '.wav', convertAudio: '1', file: blob.setName(x.f + '.wav') } });
    var txt = r.getContentText();
    if (!/"responseStatus"\s*:\s*"OK"/.test(txt)) {
      p.setProperty('voice_done', JSON.stringify(done));
      throw new Error('ימות לא קיבלה את הקובץ ' + x.f + ': ' + txt.slice(0, 300));
    }
    done[x.f] = x.h; n++;
    if (n % 10 === 0) p.setProperty('voice_done', JSON.stringify(done));
  }
  p.setProperty('voice_done', JSON.stringify(done));
  // בדיקה שהקבצים באמת בשלוחה
  var have = {}, miss = 0;
  try {
    var d = yemotGet_('GetIVR2Dir', { path: dir.replace(/\/$/, '') || 'ivr2:/' }).json;
    ((d && d.files) || []).forEach(function (f) { have[String(f.name || f.fileName || '').replace(/^.*\//, '')] = 1; });
    list.forEach(function (x) { if (!have[x.f + '.wav']) miss++; });
  } catch (e) { Logger.log('לא הצלחתי לבדוק את רשימת הקבצים בשלוחה: ' + e); }
  var map = {};
  list.forEach(function (x) { map[x.t] = x.f; });
  voicePush_({ map: map, test: test, all: false });
  Logger.log((miss ? '⚠ ' + miss + ' קבצים לא נמצאו ברשימת השלוחה. ' : '✅ ') + 'הועלו ' + list.length + ' קבצי קול לשלוחה ' + (ext || 'הראשית') +
             '. מופעל רק לטלפון ' + test.join(', ') + '. תתקשר ממנו ותבדוק. אם הכל נשמע טוב - להריץ voiceOnForAll');
}

function voicePush_(cfg) {
  PropertiesService.getScriptProperties().setProperty('voice_cfg', JSON.stringify(cfg));
  if (!workerPush_({ kv: { voices: JSON.stringify(cfg) } })) throw new Error('השרת הטלפוני לא קיבל את ההגדרה. לבדוק את החיבור לשרת');
}
function voiceCfg_() {
  var c = JSON.parse(PropertiesService.getScriptProperties().getProperty('voice_cfg') || 'null');
  if (!c) throw new Error('עוד לא הועלו קבצי קול. קודם להריץ voiceUpload');
  return c;
}
function voiceOnForAll() { var c = voiceCfg_(); c.all = true; voicePush_(c); Logger.log('✅ קבצי הקול פועלים עכשיו לכל המתקשרים'); }
function voiceOff() { var c = voiceCfg_(); c.all = false; c.test = []; voicePush_(c); Logger.log('קבצי הקול כבויים. המערכת מקריאה טקסט כמו קודם'); }
function voiceMissing() {
  var cfg = workerCfg_();
  if (!cfg) throw new Error('אין חיבור לשרת הטלפוני');
  var r = UrlFetchApp.fetch(cfg.url + '/said', { method: 'post', contentType: 'application/json', payload: JSON.stringify({ token: cfg.token }), muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error('השרת לא ענה (' + r.getResponseCode() + ')');
  var o = JSON.parse(r.getContentText()), keys = Object.keys(o).sort(function (a, b) { return o[b] - o[a]; });
  Logger.log(keys.length ? keys.slice(0, 120).map(function (k) { return o[k] + ' × ' + k; }).join('\n') : 'אין משפטים שהוקראו כטקסט');
}
// מדידת מהירות השרת הטלפוני
function workerSpeed() {
  var h = workerHealth_();
  Logger.log(h && h.speed ? JSON.stringify({ speed: h.speed, voices: h.voices, ext: h.ext }, null, 1) : 'אין נתונים');
}
