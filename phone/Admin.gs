// ================================================================
//  לוח ניהול - עמוד אינטרנט נוח לצפייה ולטיפול ברישומים
//  כדי לקבל את הקישור: להריץ פעם אחת את הפונקציה adminLink ולהעתיק את הקישור מהיומן.
//  הקישור כולל סיסמה אישית - לא להעביר אותו לאחרים.
//  (אחרי הדבקת הקובץ צריך פריסה בגרסה חדשה, כמו בכל שינוי בקוד)
// ================================================================

function adminToken_() {
  var p = PropertiesService.getScriptProperties();
  var tok = p.getProperty('adminToken');
  if (!tok) { tok = Utilities.getUuid().replace(/-/g, ''); p.setProperty('adminToken', tok); }
  return tok;
}

function adminUrl_() {
  return ScriptApp.getService().getUrl() + '?action=admin&p=' + adminToken_();
}

// להרצה מהעורך: מציג את הקישור ללוח הניהול
function adminLink() {
  Logger.log('הקישור ללוח הניהול (לשמור במועדפים):\n' + adminUrl_());
}

// להרצה מהעורך: מנקה את רשימת התושבים הרשומים מהזיכרון הזמני
// (למשל אחרי מחיקה ידנית של שורות בגיליון - כדי שהמערכת לא תזהה מספר שנמחק)
function clearKnownCache() {
  knownReset_();
  Logger.log('הזיכרון נוקה');
}
function knownReset_() { try { CacheService.getScriptCache().removeAll(['known_idx_v1', 'rm_v1']); workerNeedFull_(); } catch (e) {} }

// להרצה מהעורך אם הקישור דלף: יוצר סיסמה חדשה (הקישור הישן יפסיק לעבוד)
function adminNewLink() {
  PropertiesService.getScriptProperties().deleteProperty('adminToken');
  adminLink();
}

function adminPage_(v) {
  if (v.p !== adminToken_()) {
    return HtmlService.createHtmlOutput('<div dir="rtl" style="font-family:Arial;font-size:22px;padding:40px">הקישור אינו תקין</div>')
      .setTitle('ניהול עדכונים');
  }
  var html = ADMIN_HTML
    .replace('__PASS__', JSON.stringify(v.p))
    .replace('__STATUSES__', JSON.stringify({ reg: REG_STATUSES_(), gemach: [STATUS_OK, STATUS_CHECK, STATUS_BAD] }))
    .replace('__SHEET__', SpreadsheetApp.getActiveSpreadsheet().getUrl())
    .replace('__CITY__', CITY_NAME)
    .replace('__EXPORT__', JSON.stringify({ names: EXPORT_NAME_OPTS, addrs: EXPORT_ADDR_OPTS, rows: EXPORT_ROWS_OPTS,
                                            city: CITY_NAME, ok: STATUS_OK }));
  // ALLOWALL: מאפשר לפתוח את הלוח בתוך דף אחר (קובץ במחשב / אתר גוגל) - שם גוגל לא מוסיף את הפס האפור למעלה.
  // הלוח עדיין מוגן בסיסמה שבקישור
  return HtmlService.createHtmlOutput(html).setTitle('ניהול עדכונים')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function adminCheck_(p) {
  if (!p || p !== adminToken_()) throw new Error('אין הרשאה');
}

function adminSheet_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
}

function adminId_(v) {
  return v instanceof Date ? String(v.getTime()) : String(v);
}

// מוצא את השורה (גם אם השורות זזו מאז שהעמוד נטען)
function adminRow_(sheet, row, id) {
  var last = sheet.getLastRow();
  if (row >= 2 && row <= last && adminId_(sheet.getRange(row, 1).getValue()) === String(id)) return row;
  if (last < 2) throw new Error('הרישום לא נמצא');
  var ids = sheet.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (adminId_(ids[i][0]) === String(id)) return i + 2;
  throw new Error('הרישום לא נמצא. כדאי לרענן את העמוד');
}

function REG_STATUSES_() { return [STATUS_OK, STATUS_FIXED, STATUS_NAME, STATUS_CHECK, STATUS_BAD]; }

// kind: 'reg' (עדכוני כתובת), 'gemach', 'msg'
function adminKind_(kind) { return kind === 'gemach' || kind === 'msg' ? kind : 'reg'; }
function adminSheetK_(kind) { return adminKind_(kind) === 'reg' ? adminSheet_() : tabSheet_(kind); }

function adminData(p, kind) {
  adminCheck_(p);
  kind = adminKind_(kind);
  var sheet = adminSheetK_(kind), cfg = tabCfg_(kind);
  if (kind === 'reg') ensureLayout_(sheet);
  var last = sheet.getLastRow();
  if (last < 2) return { rows: [] };
  var vals = sheet.getRange(2, 1, last - 1, cfg.width).getValues();
  var recs = sheet.getRange(2, cfg.rec, last - 1, 1).getFormulas();
  var str = function (x) { return String(x == null ? '' : x); };
  var rows = [];
  vals.forEach(function (r, i) {
    if (!r[0]) return;
    var d = r[0] instanceof Date ? Utilities.formatDate(r[0], 'Asia/Jerusalem', 'dd/MM/yyyy HH:mm') : str(r[0]);
    var recText = str(r[cfg.rec - 1]);
    var o = {
      row: i + 2, id: adminId_(r[0]), date: d,
      isNew: !r[cfg.sent - 1], done: r[cfg.done - 1] === true,
      rec: /drive\.google\.com|\/d\//.test(recs[i][0] || '') || recText.indexOf('▶') === 0,
      waiting: recText.indexOf('בימות:') === 0,
      recUrl: ((recs[i][0] || '').match(/HYPERLINK\("([^"]+)"/) || [])[1] || '',
      units: String(r[cfg.call - 1] || '').split('|')[3] || ''
    };
    if (kind === 'reg') {
      // שורה בלי שם ובלי רחוב מוצגת בכל זאת אם יש בה טקסט מזוהה, הערות או הקלטה (למשל כשהזיהוי נכשל)
      if (!r[COL_FIRST - 1] && !r[COL_LAST - 1] && !r[COL_STREET - 1] &&
          !r[COL_NOTES - 2] && !r[COL_NOTES - 1] && !r[COL_REC - 1]) return;
      o.status = str(r[COL_STATUS - 1]);
      o.first = str(r[COL_FIRST - 1]); o.wife = str(r[COL_WIFE - 1]); o.last = str(r[COL_LAST - 1]);
      o.street = str(r[COL_STREET - 1]); o.house = str(r[COL_HOUSE - 1]);
      o.phone = fixZero_(r[COL_PHONE - 1]); o.caller = fixZero_(r[COL_PHONE]);
      o.heard = str(r[COL_NOTES - 2]); o.notes = str(r[COL_NOTES - 1]);
    } else if (kind === 'gemach') {
      o.status = str(r[G_STATUS - 1]);
      o.family = str(r[G_FAMILY - 1]); o.street = str(r[G_STREET - 1]); o.house = str(r[G_HOUSE - 1]);
      o.gtype = str(r[G_TYPE - 1]); o.phone = fixZero_(r[G_PHONE - 1]); o.caller = fixZero_(r[G_CALLER - 1]);
      o.heard = str(r[G_HEARD - 1]); o.notes = str(r[G_NOTES - 1]);
    } else {
      o.phone = fixZero_(r[M_PHONE - 1]); o.caller = fixZero_(r[M_CALLER - 1]);
      o.text = str(r[M_TEXT - 1]); o.notes = str(r[M_NOTES - 1]);
      var cl = r[M_CALLED - 1];
      o.called = cl instanceof Date ? Utilities.formatDate(cl, 'Asia/Jerusalem', 'dd/MM/yyyy HH:mm') : str(cl);
    }
    rows.push(o);
  });
  return { rows: rows };
}

// טעינת הלוח בקריאה אחת לשרת (במקום ארבע) - כל קריאה לגוגל עולה בערך שנייה
function adminBoot(p) {
  adminCheck_(p);
  var out = {};
  ['reg', 'gemach', 'msg'].forEach(function (k) { try { out[k] = adminData(p, k); } catch (e) { out[k] = null; } });
  try { out.units = adminUnits(p, false); } catch (e) { out.units = null; }
  return out;
}

function adminSetDone(p, row, id, val, kind) {
  adminCheck_(p);
  kind = adminKind_(kind);
  var sheet = adminSheetK_(kind), r = adminRow_(sheet, row, id);
  sheet.getRange(r, tabCfg_(kind).done).setValue(val === true);
  // עדכון שטופל נכנס לרשימת התושבים / הגמ"חים הקיימים
  var moved = null, undone = null;
  try {
    if (val === true) moved = doneToList_(kind, sheet, [r]);
    else undone = undoFromList_(kind, sheet, [r]);                    // החזרה לטיפול מבטלת את ההעברה לרשימה
  } catch (e) {}
  return { moved: moved, undone: undone };
}

function adminSetStatus(p, row, id, status, kind) {
  adminCheck_(p);
  kind = adminKind_(kind);
  var list = kind === 'gemach' ? [STATUS_OK, STATUS_CHECK, STATUS_BAD] : kind === 'reg' ? REG_STATUSES_() : [];
  if (list.indexOf(status) < 0) throw new Error('סטטוס לא מוכר');
  var sheet = adminSheetK_(kind);
  sheet.getRange(adminRow_(sheet, row, id), kind === 'gemach' ? G_STATUS : COL_STATUS).setValue(status);
  if (kind === 'reg') knownReset_();
  return true;
}

function adminSave(p, row, id, f, kind) {
  adminCheck_(p);
  kind = adminKind_(kind);
  var sheet = adminSheetK_(kind);
  var r = adminRow_(sheet, row, id);
  var s = function (x, n) { return String(x == null ? '' : x).trim().substring(0, n || 100); };
  var phone = s(f.phone).replace(/[^\d]/g, '');
  if (kind === 'reg') {
    sheet.getRange(r, COL_FIRST, 1, 5).setValues([[s(f.first), s(f.wife), s(f.last), s(f.street), s(f.house)]]);
    sheet.getRange(r, COL_PHONE).setValue(phone ? "'" + phone : '');
    knownReset_();                                   // הכתובת / הטלפון השתנו - רשימת התושבים הרשומים תיבנה מחדש
  } else if (kind === 'gemach') {
    sheet.getRange(r, G_FAMILY, 1, 4).setValues([[s(f.family), s(f.street), s(f.house), s(f.gtype)]]);
    sheet.getRange(r, G_PHONE).setValue(phone ? "'" + phone : '');
  } else {
    sheet.getRange(r, M_PHONE).setValue(phone ? "'" + phone : '');
    sheet.getRange(r, M_TEXT).setValue(s(f.text, 2000));
    sheet.getRange(r, M_NOTES).setValue(s(f.notes, 1000));
  }
  return true;
}

// תמלול הודעה בלחיצה (Gemini). מחליף תוכן קיים
function adminTranscribe(p, row, id) {
  adminCheck_(p);
  if (!geminiKey_()) throw new Error('התמלול עוד לא הוגדר: חסר מפתח GEMINI_KEY (ההוראות בראש החלק "תמלול" בקובץ Menu)');
  var sheet = adminSheetK_('msg');
  var r = adminRow_(sheet, row, id);
  sheet.getRange(r, M_TEXT).setValue('');
  var text = transcribeMessageRow_(sheet, r);
  if (!text) throw new Error('אין עדיין הקלטה להודעה הזאת');
  return { text: text, notes: String(sheet.getRange(r, M_NOTES).getValue() || '') };
}

// מחיקת עדכון (אחרי אישור בחלון קופץ בעמוד). ההקלטה עוברת לפח של הדרייב (אפשר לשחזר משם 30 יום)
function adminDelete(p, row, id, kind) {
  adminCheck_(p);
  kind = adminKind_(kind);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sheet = adminSheetK_(kind);
    var r = adminRow_(sheet, row, id);
    var f = sheet.getRange(r, tabCfg_(kind).rec).getFormula();
    var m = f.match(/\/d\/([-\w]{20,})/);
    if (m) { try { DriveApp.getFileById(m[1]).setTrashed(true); } catch (e) {} }
    sheet.deleteRow(r);
    if (kind === 'reg') { try { CacheService.getScriptCache().remove('known_idx_v1'); } catch (e) {} }
    return true;
  } finally { lock.releaseLock(); }
}

// פעולה על כמה עדכונים יחד: action = 'done' / 'undone' / 'delete'. items = [{row, id}]
function adminBulk(p, kind, items, action) {
  adminCheck_(p);
  kind = adminKind_(kind);
  if (['done', 'undone', 'delete'].indexOf(action) < 0) throw new Error('פעולה לא מוכרת');
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheet = adminSheetK_(kind), cfg = tabCfg_(kind), rows = [];
    (items || []).slice(0, 500).forEach(function (it) {
      try { rows.push(adminRow_(sheet, it.row, it.id)); } catch (e) {}
    });
    if (action === 'delete') {
      rows.sort(function (a, b) { return b - a; });                // מלמטה למעלה, כדי שהמספרים לא יזוזו
      rows.forEach(function (r) {
        var f = sheet.getRange(r, cfg.rec).getFormula(), m = f.match(/\/d\/([-\w]{20,})/);
        if (m) { try { DriveApp.getFileById(m[1]).setTrashed(true); } catch (e) {} }
        sheet.deleteRow(r);
      });
    } else {
      rows.forEach(function (r) { sheet.getRange(r, cfg.done).setValue(action === 'done'); });
      try {
        if (action === 'done') var moved = doneToList_(kind, sheet, rows);
        else var undone = undoFromList_(kind, sheet, rows);
      } catch (e) {}
    }
    if (kind === 'reg') { try { CacheService.getScriptCache().remove('known_idx_v1'); } catch (e) {} }
    return { n: rows.length, moved: moved || null, undone: undone || null };
  } finally { lock.releaseLock(); }
}

function adminStats(p, days) {
  adminCheck_(p);
  return statsData_(Math.min(Math.max(Number(days) || 30, 7), 90));
}

// הודעה: "חזרתי למתקשר" (val=true רושם את השעה עכשיו, false מוחק)
function adminSetCalled(p, row, id, val) {
  adminCheck_(p);
  var sheet = adminSheetK_('msg'), r = adminRow_(sheet, row, id);
  var now = new Date();
  sheet.getRange(r, M_CALLED).setValue(val ? now : '');
  return val ? Utilities.formatDate(now, 'Asia/Jerusalem', 'dd/MM/yyyy HH:mm') : '';
}

// טעויות זיהוי: רשימה, אישור כינוי לרחוב, הוספת שם
function adminMistakes(p) { adminCheck_(p); return mistakesData_(); }
function adminAddAlias(p, heard, street) { adminCheck_(p); addAlias_(heard, street); try { workerSyncSmall_(false); } catch (e) {} return mistakesData_(); }
function adminRemoveAlias(p, key) { adminCheck_(p); removeAlias_(key); try { workerSyncSmall_(false); } catch (e) {} return mistakesData_(); }
function adminAddName(p, name) { adminCheck_(p); addExtraName_(name); try { workerSyncSmall_(false); } catch (e) {} return mistakesData_(); }

// בדיקת מערכת: מחזיר את התוצאות ללוח, ואם send - גם שולח מייל
function adminStatus(p, send) {
  adminCheck_(p);
  SETTINGS_ = null;
  var r = statusReport_();
  if (send) {
    var to = alertTo_();
    if (!to) throw new Error('אין כתובת מייל. למלא בהגדרות > מייל והתראות');
    var m = statusEmail_(r);
    MailApp.sendEmail({ to: to, subject: m.subject, body: m.body });
    r.sentTo = to;
  }
  return r;
}

// רשימות קיימות (kind = 'res' תושבים / 'glist' גמ"חים): נתונים, הוספה/עריכה, מחיקה, העלאה מקובץ (בקבוצות)
function adminListData(p, kind, q, offset, limit) { adminCheck_(p); return listData_(kind, q, offset, limit); }
// כל הרשימה (נטענת ברקע פעם אחת, ונשמרת בדפדפן) - כדי שהחיפוש בלוח יהיה מיידי
function adminListAll(p, kind) { adminCheck_(p); var r = listData_(kind, '', 0, -1); r.streets = null; return r; }
// חיפוש בשתי הרשימות יחד (לחיפוש הכללי בראש הלוח)
function adminListSearch(p, q) {
  adminCheck_(p);
  if (String(q || '').trim().length < 2) return { res: null, glist: null };
  return { res: listData_('res', q, 0, 20), glist: listData_('glist', q, 0, 20) };
}
function adminListSave(p, kind, row, id, f) { adminCheck_(p); return listSave_(kind, row, id, f); }
function adminListDelete(p, kind, items) { adminCheck_(p); return listDelete_(kind, items); }
function adminImportList(p, kind, rows, replace, isFirst, isLast) {
  adminCheck_(p);
  return importList_(kind, rows, !!replace, !!isFirst, !!isLast);
}
// העברה חד-פעמית של כל מה שכבר סומן "טופל" (מלפני שהיתה העברה אוטומטית)
function adminMoveAllDone(p, kind) {
  adminCheck_(p);
  kind = adminKind_(kind);
  var sheet = adminSheetK_(kind), cfg = tabCfg_(kind), last = sheet.getLastRow(), rows = [];
  if (last < 2) return { added: 0, updated: 0 };
  sheet.getRange(2, cfg.done, last - 1, 1).getValues().forEach(function (v, i) { if (v[0] === true) rows.push(i + 2); });
  var SAVE = settings_().autoList; SETTINGS_.autoList = true;     // גם אם ההעברה האוטומטית כבויה - כאן ביקשו במפורש
  try { return doneToList_(kind, sheet, rows) || { added: 0, updated: 0 }; } finally { SETTINGS_.autoList = SAVE; }
}
function adminResidentDups(p) { adminCheck_(p); return checkResidentDups_(); }

// ---- השרת המהיר
function adminWorkerGet(p) {
  adminCheck_(p);
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('WORKER_TOKEN'))
    props.setProperty('WORKER_TOKEN', Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').substring(0, 8));
  var out = { url: String(props.getProperty('WORKER_URL') || ''), token: props.getProperty('WORKER_TOKEN'),
              gasUrl: ScriptApp.getService().getUrl(), key: KEY, health: null, error: '' };
  if (out.url) { try { out.health = workerHealth_(); } catch (e) { out.error = 'אין חיבור לשרת: ' + String(e.message || e).substring(0, 150); } }
  return out;
}
function adminWorkerConnect(p, url) {
  adminCheck_(p);
  url = String(url || '').trim().replace(/\/+$/, '');
  if (!/^https:\/\/[^\s\/]+/.test(url)) throw new Error('הכתובת צריכה להתחיל ב-https://');
  var props = PropertiesService.getScriptProperties();
  props.setProperty('WORKER_URL', url);
  var out = adminWorkerGet(p);
  if (out.error) return out;
  var h = out.health;
  if (!h.token || !h.gas) { out.error = 'בשרת ב-Cloudflare חסרים המשתנים: ' + (!h.token ? 'SYNC_TOKEN ' : '') + (!h.gas ? 'GAS_URL' : '') + '. להוסיף אותם (סעיפים 1 ו-2) ולפרוס מחדש'; return out; }
  try {
    if (!workerSyncSmall_(true)) { out.error = 'השרת דחה את הסנכרון - הסיסמה ב-SYNC_TOKEN לא זהה לסיסמה כאן (סעיף 1)'; return out; }
    workerSyncKnown_();
    out.health = workerHealth_();
  } catch (e) { out.error = 'הסנכרון נכשל: ' + String(e.message || e).substring(0, 150); }
  return out;
}

function adminBackupNow(p) {
  adminCheck_(p);
  return backupNow();
}

// יתרת היחידות בימות, ומצב זיהוי הדיבור (לראש העמוד)
function adminUnits(p, force) {
  adminCheck_(p);
  var info = null;
  try { info = refreshUnits_(!!force); } catch (e) { info = unitsInfo_(); }   // בלי force: מהזיכרון (מתעדכן כל 5 דקות)
  var st = settings_();
  return { info: info, stt: st.stt !== false, sttNow: sttOn_(), minUnits: Number(st.minUnits) };
}

// שליחת מייל ניסיון לכתובת שבהגדרות
function adminTestEmail(p) {
  adminCheck_(p);
  SETTINGS_ = null;
  var to = emailTo_();
  if (!to) throw new Error('קודם למלא כתובת מייל ולשמור');
  MailApp.sendEmail({ to: to, subject: '✅ מערכת העדכונים: מייל ניסיון',
    body: 'המייל הגיע - הכתובת תקינה.\n\nלוח הניהול: ' + adminUrl_() });
  return to;
}

// ---- הגדרות (נוסחים ותפריט)
function adminGetSettings(p) {
  adminCheck_(p);
  SETTINGS_ = null;
  var st = settings_();
  return {
    defs: TEXT_DEFS.map(function (d) { return { key: d.key, group: d.group, label: d.label, def: textDef_(d.key), big: !!d.big }; }),
    texts: st.texts, menu: st.menu, email: emailCfg_(), stt: st.stt !== false, minUnits: Number(st.minUnits),
    unitsInfo: unitsInfo_(), known: st.known !== false, backup: st.backup !== false, backupInfo: backupInfo_(),
    special: { on: !!st.special.on, from: st.special.from || '', to: st.special.to || '', text: st.special.text || '', close: st.special.close || {} },
    specialNow: !!specialNow_(), autoList: st.autoList !== false,
    menuDefs: MENU_DEFS.map(function (m) { return { kind: m.kind, label: m.label }; })
  };
}

function adminSaveSettings(p, data) {
  adminCheck_(p);
  data = data || {};
  var keys = {}, texts = {}, menu = {}, any = false;
  TEXT_DEFS.forEach(function (d) { keys[d.key] = true; });
  Object.keys(data.texts || {}).forEach(function (k) {
    var v = String(data.texts[k] == null ? '' : data.texts[k]).trim().substring(0, k === 'streetSay' ? 20000 : 600);
    if (keys[k] && v && v !== textDef_(k)) texts[k] = v;
  });
  MENU_DEFS.forEach(function (m) { menu[m.kind] = !(data.menu && data.menu[m.kind] === false); if (menu[m.kind]) any = true; });
  if (!any) throw new Error('צריך להשאיר לפחות אפשרות אחת בתפריט');
  var e = data.email || {}, email = {};
  var to = String(e.to || '').split(/[,;\s]+/).filter(String);
  to.forEach(function (a) { if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(a)) throw new Error('כתובת המייל לא תקינה: ' + a); });
  email.to = to.join(', ');
  var hr = Number(e.hour);
  email.hour = hr >= 0 && hr <= 23 ? Math.floor(hr) : EMAIL_HOUR;
  email.daily = e.daily !== false;
  email.alerts = e.alerts !== false;
  var minU = Number(data.minUnits);
  // הודעה מיוחדת לימים מסוימים
  var sp = data.special || {}, d8 = /^\d{4}-\d\d-\d\d$/;
  var special = { on: !!sp.on, from: d8.test(sp.from || '') ? sp.from : '', to: d8.test(sp.to || '') ? sp.to : '',
                  text: String(sp.text || '').trim().substring(0, 600), close: {} };
  MENU_DEFS.forEach(function (m) { if (sp.close && sp.close[m.kind]) special.close[m.kind] = true; });
  if (special.on && special.from && special.to && special.from > special.to) throw new Error('בהודעה המיוחדת: תאריך הסיום לפני תאריך ההתחלה');
  var allClosed = MENU_DEFS.every(function (m) { return !menu[m.kind] || special.close[m.kind]; });
  if (special.on && allClosed && !special.text) throw new Error('כשכל האפשרויות סגורות צריך לכתוב את ההודעה שהמתקשרים ישמעו');
  var props = PropertiesService.getScriptProperties(), old = {};
  try { old = JSON.parse(props.getProperty('ivr_settings') || '{}'); } catch (e2) {}
  props.setProperty('ivr_settings', JSON.stringify({ texts: texts, menu: menu, email: email,
    stt: data.stt !== false, minUnits: minU >= 0 && minU < 100000 ? minU : 5,
    known: data.known !== false, backup: data.backup !== false, special: special, autoList: data.autoList !== false,
    aliases: old.aliases || {} }));                                   // הכינויים לרחובות נשמרים בנפרד (מהסטטיסטיקה)
  SETTINGS_ = null;
  syncReportTrigger_();
  try { workerSyncSmall_(false); } catch (e) {}                      // ההגדרות החדשות - מיד גם לשרת הטלפוני
  try { ensureBackupTrigger_(); } catch (e) {}                       // השליחה היומית מתעדכנת לשעה שנבחרה
  return adminGetSettings(p);
}

// אם הקישור בתא נמחק (נשאר רק הטקסט "▶ האזנה") - מוצאים את הקובץ בדרייב לפי שעת השיחה ומחזירים את הקישור
function findRecordingFile_(sheet, r, kind) {
  var cfg = tabCfg_(adminKind_(kind));
  var vals = sheet.getRange(r, 1, 1, cfg.width).getValues()[0];
  var label = String(vals[cfg.rec - 1] || '');
  if (label.indexOf('▶') !== 0) return null;
  var start = Number(String(vals[cfg.call - 1] || '').split('|')[0]);
  if (!start) return null;
  var it = DriveApp.getFoldersByName(DRIVE_FOLDER);
  if (!it.hasNext()) return null;
  var folder = it.next(), best = null;
  // שם הקובץ מתחיל בשעת תחילת השיחה (בדיוק של דקה). בודקים גם דקה לפני/אחרי
  [0, -60, 60].some(function (shift) {
    var when = Utilities.formatDate(new Date((start + shift) * 1000), 'Asia/Jerusalem', 'yyyy-MM-dd HH-mm');
    var files = folder.searchFiles('title contains "' + when + '"');
    if (files.hasNext()) { best = files.next(); return true; }
    return false;
  });
  if (best) sheet.getRange(r, cfg.rec).setFormula('=HYPERLINK("' + best.getUrl() + '","' + label.replace(/"/g, '') + '")');
  return best;
}

// להרצה מהעורך: מחזיר את הקישורים לכל ההקלטות שהקישור שלהן נמחק
function fixRecordingLinks() {
  var sheet = adminSheet_(), last = sheet.getLastRow(), n = 0;
  if (last < 2) return;
  var forms = sheet.getRange(2, COL_REC, last - 1, 1).getFormulas();
  var vals = sheet.getRange(2, COL_REC, last - 1, 1).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (!forms[i][0] && String(vals[i][0]).indexOf('▶') === 0 && findRecordingFile_(sheet, i + 2)) n++;
  }
  Logger.log('הוחזרו ' + n + ' קישורים להקלטות');
}

// בדיקה: להרצה מהעורך. מציג לכל הקלטה בגיליון את פרטי הקובץ בדרייב ומה נשלח לנגן בלוח
function checkAdminAudio() {
  var sheet = adminSheet_(), last = sheet.getLastRow();
  if (last < 2) return;
  var forms = sheet.getRange(2, COL_REC, last - 1, 1).getFormulas();
  forms.forEach(function (f, i) {
    var m = (f[0] || '').match(/\/d\/([-\w]{20,})/);
    if (!m) return;
    var file = DriveApp.getFileById(m[1]), b = file.getBlob().getBytes();
    var chunks = [], p = 12;
    while (p + 8 <= b.length && chunks.length < 8) {
      var id = String.fromCharCode(b[p] & 0xff, b[p + 1] & 0xff, b[p + 2] & 0xff, b[p + 3] & 0xff);
      var size = u32_(b, p + 4);
      chunks.push(id + ':' + size + '@' + p);
      if (id === 'data') break;
      p += 8 + size + (size % 2);
    }
    var w = parseWav_(b), fm = w.fmt;
    var fmtInfo = 'פורמט ' + ((fm[0] & 0xff) | ((fm[1] & 0xff) << 8)) + ', ערוצים ' + (fm[2] & 0xff) +
                  ', דגימה ' + u32_(fm, 4) + ', בתים לשנייה ' + u32_(fm, 8) + ', ביטים ' + (fm[14] & 0xff);
    var out = wavForBrowser_(b);
    Logger.log('שורה ' + (i + 2) + ' | ' + file.getName() + ' | גודל ' + b.length + ' | ' + fmtInfo +
               ' | חלקים: ' + chunks.join(' ') + ' | שניות לפי הנתונים ' + (w.data.length / u32_(fm, 8)).toFixed(1) +
               ' | נשלח לנגן ' + out.length + ' בתים');
  });
}

// ההקלטה נשלחת לעמוד בחלקים קטנים, כל חלק "מעורבב" במפתח אקראי ועם סכום ביקורת.
// אם משהו בדרך (למשל סינון) משנה חלק - העמוד מזהה ומבקש אותו שוב עם מפתח אחר.
var AUDIO_CHUNK = 32000;

// בפעם הראשונה ההקלטה נקראת מהדרייב ונשמרת בזיכרון של גוגל ל-6 שעות (מחולקת לחלקים),
// כך שכל שאר החלקים - וכל האזנה חוזרת - נשלפים מיד בלי לקרוא שוב את הקובץ
function adminAudio(p, row, id, part, key, kind) {
  adminCheck_(p);
  kind = adminKind_(kind);
  var cache = CacheService.getScriptCache();
  part = part || 0; key = (key || 0) & 0xff;
  var ck = 'aud_' + kind + id;
  var meta = cache.get(ck), chunk = meta ? cache.get(ck + '_' + part) : null;
  if (!meta || chunk === null) {
    var sheet = adminSheetK_(kind);
    var r = adminRow_(sheet, row, id);
    var f = sheet.getRange(r, tabCfg_(kind).rec).getFormula();
    var m = f.match(/\/d\/([-\w]{20,})/) || f.match(/id=([-\w]{20,})/);
    var file = m ? DriveApp.getFileById(m[1]) : findRecordingFile_(sheet, r, kind);
    if (!file) throw new Error('לא נמצאה הקלטה לרישום הזה');
    var bytes = file.getBlob().getBytes();
    try { bytes = wavForBrowser_(bytes); } catch (e) {}
    var parts = Math.ceil(bytes.length / AUDIO_CHUNK), all = {};
    for (var k = 0; k < parts; k++) all[ck + '_' + k] = Utilities.base64Encode(bytes.slice(k * AUDIO_CHUNK, (k + 1) * AUDIO_CHUNK));
    meta = bytes.length + '|' + parts;
    all[ck] = meta;
    try { cache.putAll(all, 21600); } catch (e) {}
    chunk = all[ck + '_' + part] || '';
  }
  var size = Number(meta.split('|')[0]), count = Number(meta.split('|')[1]);
  var raw = Utilities.base64Decode(chunk);
  var hex = [], sum = 0, HEX = '0123456789abcdef';
  for (var i = 0; i < raw.length; i++) {
    var b = raw[i] & 0xff;
    sum = (sum + b * (i % 251 + 1)) % 1000000007;
    var x = b ^ key;
    hex.push(HEX.charAt(x >> 4) + HEX.charAt(x & 15));
  }
  return { size: size, parts: count, part: part, len: raw.length, sum: sum, key: key, data: hex.join('') };
}

// העיצוב של העמוד
var ADMIN_HTML = `<!DOCTYPE html>
<html dir="rtl" lang="he">
<head>
<base target="_top">
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
  :root{
    --bg:#f4f6fb; --card:#fff; --ink:#1d2433; --muted:#6b7385; --line:#e6e9f0;
    --brand:#3b5bdb; --brand2:#7048e8;
    --ok:#2f9e44; --okbg:#ebfbee;
    --fixed:#a17a00; --fixedbg:#fff6d6;
    --name:#1c7ed6; --namebg:#e3f0fd;
    --check:#d9480f; --checkbg:#fff0e6;
    --bad:#c92a2a; --badbg:#ffe8e8;
    --done:#2b8a3e; --donebg:#e6f6ea;
  }
  *{box-sizing:border-box}
  body{margin:0;background:var(--bg);color:var(--ink);font-family:"Segoe UI",Arial,"Noto Sans Hebrew",sans-serif;font-size:15px}
  header{background:linear-gradient(120deg,var(--brand),var(--brand2));color:#fff;padding:22px 24px 70px}
  .top{max-width:1100px;margin:0 auto;display:flex;align-items:center;gap:12px;flex-wrap:wrap}
  .top h1{margin:0;font-size:22px;font-weight:700;flex:1}
  .top small{display:block;font-weight:400;opacity:.85;font-size:13px;margin-top:2px}
  .hbtn{background:rgba(255,255,255,.16);border:1px solid rgba(255,255,255,.35);color:#fff;border-radius:10px;padding:8px 14px;font-size:14px;cursor:pointer;text-decoration:none;font-family:inherit}
  .hbtn:hover{background:rgba(255,255,255,.28)}
  main{max-width:1100px;margin:-50px auto 40px;padding:0 16px}
  .stats{display:grid;grid-template-columns:repeat(4,1fr);gap:12px}
  .stat{background:var(--card);border-radius:16px;padding:16px 18px;box-shadow:0 4px 18px rgba(30,40,80,.08);cursor:pointer;border:2px solid transparent;transition:.15s}
  .stat:hover{transform:translateY(-2px)}
  .stat.on{border-color:var(--brand)}
  .stat b{display:block;font-size:30px;line-height:1.1}
  .stat span{color:var(--muted);font-size:13px}
  .bar{display:flex;gap:10px;margin:18px 0 12px;flex-wrap:wrap;align-items:center}
  .search{flex:1;min-width:200px;position:relative}
  .search input{width:100%;padding:11px 40px 11px 14px;border-radius:12px;border:1px solid var(--line);font-size:15px;font-family:inherit;background:#fff}
  .search:before{content:"🔍";position:absolute;right:13px;top:10px;font-size:15px;opacity:.6}
  .chips{display:flex;gap:6px;flex-wrap:wrap}
  .chip{border:1px solid var(--line);background:#fff;border-radius:999px;padding:7px 13px;font-size:13px;cursor:pointer;font-family:inherit;color:var(--ink)}
  .chip.on{background:var(--ink);color:#fff;border-color:var(--ink)}
  .list{display:flex;flex-direction:column;gap:10px}
  .card{background:var(--card);border-radius:14px;box-shadow:0 2px 10px rgba(30,40,80,.06);display:flex;overflow:hidden;transition:.2s}
  .card .stripe{width:6px;flex:none}
  .card .body{flex:1;padding:14px 16px;min-width:0}
  .card.isdone{opacity:.72}
  .row1{display:flex;align-items:center;gap:8px;flex-wrap:wrap}
  .nm{font-size:18px;font-weight:700}
  .pill{font-size:12px;padding:3px 10px;border-radius:999px;font-weight:600;white-space:nowrap}
  .new{background:var(--brand);color:#fff}
  .when{margin-inline-start:auto;color:var(--muted);font-size:13px;white-space:nowrap}
  .row2{display:flex;gap:18px;margin-top:6px;color:#3a4256;flex-wrap:wrap}
  .row2 a{color:inherit;text-decoration:none;direction:ltr;unicode-bidi:embed}
  .note{margin-top:8px;font-size:13px;color:var(--muted);background:#f7f8fb;border-radius:8px;padding:6px 10px}
  .note b{color:#3a4256;font-weight:600}
  .acts{display:flex;gap:6px;margin-top:10px;flex-wrap:wrap;align-items:center}
  .btn{border:1px solid var(--line);background:#fff;border-radius:9px;padding:6px 12px;font-size:13px;cursor:pointer;font-family:inherit;color:var(--ink)}
  .btn:hover{background:#f1f3f8}
  .btn.done{background:var(--done);border-color:var(--done);color:#fff}
  .btn:disabled{opacity:.5;cursor:default}
  select.btn{padding:6px 8px}
  audio{height:40px;width:100%;max-width:520px;margin-top:8px;display:block}
  .edit{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;margin-top:10px}
  .edit label{font-size:12px;color:var(--muted);display:flex;flex-direction:column;gap:3px}
  .edit input{padding:8px 10px;border:1px solid var(--line);border-radius:8px;font-size:14px;font-family:inherit}
  .empty{text-align:center;color:var(--muted);padding:50px 0;font-size:16px}
  .toast{position:fixed;bottom:22px;left:50%;transform:translateX(-50%) translateY(90px);background:var(--ink);color:#fff;padding:11px 20px;border-radius:12px;transition:.25s;font-size:14px;z-index:9}
  .toast.show{transform:translateX(-50%) translateY(0)}
  .loading{text-align:center;padding:60px 0;color:var(--muted)}
  .spin{display:inline-block;width:22px;height:22px;border:3px solid #d0d6e6;border-top-color:var(--brand);border-radius:50%;animation:sp 0.8s linear infinite;vertical-align:middle;margin-left:8px}
  @keyframes sp{to{transform:rotate(360deg)}}
  .more{display:flex;justify-content:center;margin:16px 0}
  .exp{background:var(--card);border-radius:16px;box-shadow:0 4px 18px rgba(30,40,80,.08);padding:18px 20px}
  .exp-title{margin:0 0 14px;font-size:18px}
  .exp-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:12px}
  .exp label{font-size:13px;color:var(--muted);display:flex;flex-direction:column;gap:4px}
  .exp select{padding:9px 10px;border:1px solid var(--line);border-radius:10px;font-size:14px;font-family:inherit;background:#fff;color:var(--ink)}
  .exp-prev{margin-top:12px;font-size:13px;overflow-x:auto}
  .exp-prev table{border-collapse:collapse;width:100%}
  .exp-prev th{background:#1f4e78;color:#fff;font-weight:600;padding:6px 8px;text-align:right;white-space:nowrap}
  .exp-prev td{border-bottom:1px solid var(--line);padding:6px 8px;white-space:nowrap}
  .tabs{max-width:1100px;margin:16px auto 0;display:flex;gap:6px;flex-wrap:wrap}
  .tab{background:rgba(255,255,255,.14);border:1px solid rgba(255,255,255,.3);color:#fff;border-radius:999px;padding:8px 16px;font-size:14px;cursor:pointer;font-family:inherit}
  .tab.on{background:#fff;color:var(--brand);border-color:#fff;font-weight:700}
  .tab .cnt{display:inline-block;min-width:20px;padding:0 6px;margin-right:6px;border-radius:999px;background:rgba(0,0,0,.18);font-size:12px}
  .tab.on .cnt{background:var(--brand);color:#fff}
  .unitsbar{max-width:1100px;margin:10px auto 0;font-size:13px;opacity:.95;display:flex;gap:14px;flex-wrap:wrap}
  .unitsbar span{background:rgba(255,255,255,.16);border-radius:999px;padding:4px 12px}
  .unitsbar .warn{background:#ffe8a3;color:#7a4b00;font-weight:600}
  .upill{background:#fff4e6;color:#b35c00}
  .btn.del{color:var(--bad);border-color:#f3c4c4}
  .btn.del:hover{background:var(--badbg)}
  .modal{position:fixed;inset:0;background:rgba(20,25,40,.45);display:flex;align-items:center;justify-content:center;z-index:20;padding:16px}
  .modal .box{background:#fff;border-radius:16px;max-width:420px;width:100%;padding:22px;box-shadow:0 20px 60px rgba(0,0,0,.25)}
  .modal h3{margin:0 0 8px;font-size:18px}
  .modal p{margin:0 0 18px;color:var(--muted);line-height:1.5}
  .modal .acts{justify-content:flex-start}
  .btn.danger{background:var(--bad);border-color:var(--bad);color:#fff}
  .gtype{background:#f3f0ff;color:#5f3dc4;font-weight:600}
  .msgtext{margin-top:8px;font-size:15px;line-height:1.5}
  .msgtext.notext{color:var(--muted);font-style:italic;font-size:14px}
  .set h3{margin:22px 0 8px;font-size:16px;color:var(--brand)}
  .set .item{margin-bottom:12px}
  .set .item label{display:flex;flex-direction:row;justify-content:space-between;align-items:center;font-size:13px;color:var(--muted);margin-bottom:4px}
  .set textarea{width:100%;min-height:52px;padding:9px 11px;border:1px solid var(--line);border-radius:10px;font-size:14px;font-family:inherit;resize:vertical;line-height:1.45}
  .set .tin{width:100%;padding:9px 11px;border:1px solid var(--line);border-radius:10px;font-size:14px;font-family:inherit}
  .set textarea.changed{border-color:var(--brand);background:#f7f8ff}
  .set .mini{border:0;background:none;color:var(--brand);cursor:pointer;font-size:12px;font-family:inherit}
  .set .menuopts{display:flex;gap:18px;flex-wrap:wrap;margin:6px 0}
  .set .menuopts label{display:flex;flex-direction:row;gap:6px;align-items:center;font-size:15px;color:var(--ink);cursor:pointer}
  .set .hint{font-size:13px;color:var(--muted);background:#f7f8fb;border-radius:10px;padding:10px 12px;margin-top:6px}
  .savebar{position:sticky;bottom:0;background:var(--card);padding:12px 0 4px;border-top:1px solid var(--line);margin-top:16px}
  /* בחירה מרובה */
  .sel{width:18px;height:18px;margin:0 0 0 4px;cursor:pointer;accent-color:var(--brand)}
  .card.picked{box-shadow:0 0 0 2px var(--brand)}
  .bulk{position:sticky;top:0;z-index:5;background:var(--ink);color:#fff;border-radius:12px;padding:10px 14px;margin-bottom:10px;display:flex;gap:8px;align-items:center;flex-wrap:wrap}
  .bulk b{margin-left:8px}
  .bulk .btn{background:rgba(255,255,255,.12);border-color:rgba(255,255,255,.25);color:#fff}
  .bulk .btn:hover{background:rgba(255,255,255,.22)}
  /* סטטיסטיקה */
  .st-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:12px}
  .st-card{background:var(--card);border-radius:14px;padding:14px 16px;box-shadow:0 2px 10px rgba(30,40,80,.06)}
  .st-card b{display:block;font-size:26px}
  .st-card span{color:var(--muted);font-size:13px}
  .st-card small{display:block;color:var(--muted);font-size:12px;margin-top:4px}
  .chart{background:var(--card);border-radius:14px;padding:16px;margin-top:14px;box-shadow:0 2px 10px rgba(30,40,80,.06)}
  .bars{display:flex;align-items:flex-end;gap:3px;height:180px;margin-top:10px;direction:ltr}
  .bars .col{flex:1;display:flex;flex-direction:column-reverse;min-width:4px;position:relative}
  .bars .col div{width:100%}
  .bars .col:hover::after{content:attr(data-t);position:absolute;bottom:100%;left:50%;transform:translateX(-50%);background:var(--ink);color:#fff;font-size:11px;padding:3px 7px;border-radius:6px;white-space:nowrap;direction:rtl}
  .legend{display:flex;gap:14px;font-size:13px;color:var(--muted);margin-top:8px}
  .legend i{display:inline-block;width:10px;height:10px;border-radius:3px;margin-left:5px}
  .xlab{display:flex;justify-content:space-between;font-size:11px;color:var(--muted);margin-top:4px;direction:ltr}
  /* הגדרות */
  .setwrap{display:grid;grid-template-columns:210px 1fr;gap:16px;align-items:start}
  .setnav{background:var(--card);border-radius:16px;padding:8px;box-shadow:0 4px 18px rgba(30,40,80,.08);position:sticky;top:10px}
  .setnav button{display:block;width:100%;text-align:right;border:0;background:none;padding:10px 12px;border-radius:10px;font-size:14px;font-family:inherit;color:var(--ink);cursor:pointer}
  .setnav button:hover{background:#f1f3f8}
  .setnav button.on{background:#eef1ff;color:var(--brand);font-weight:700}
  .setnav .dot{display:inline-block;width:7px;height:7px;border-radius:50%;background:var(--brand);margin-right:6px;vertical-align:middle}
  .setpane{background:var(--card);border-radius:16px;padding:20px 22px;box-shadow:0 4px 18px rgba(30,40,80,.08)}
  .setpane h2{margin:0 0 4px;font-size:20px}
  .setpane .sub{color:var(--muted);font-size:14px;margin:0 0 16px}
  .row-set{display:flex;justify-content:space-between;align-items:center;gap:16px;padding:14px 0;border-bottom:1px solid var(--line)}
  .row-set:last-child{border-bottom:0}
  .row-set .t{font-weight:600}
  .row-set .d{color:var(--muted);font-size:13px;margin-top:3px;line-height:1.45}
  .sw{position:relative;width:44px;height:24px;flex:none}
  .sw input{opacity:0;width:0;height:0}
  .sw span{position:absolute;inset:0;background:#cfd5e3;border-radius:999px;transition:.2s;cursor:pointer}
  .sw span:before{content:"";position:absolute;width:18px;height:18px;right:3px;top:3px;background:#fff;border-radius:50%;transition:.2s}
  .sw input:checked+span{background:var(--brand)}
  .sw input:checked+span:before{transform:translateX(-20px)}
  .info{display:flex;gap:12px;flex-wrap:wrap;margin:6px 0 4px}
  .info div{background:#f7f8fb;border-radius:12px;padding:10px 14px;font-size:14px}
  .info b{display:block;font-size:20px}
  .grp{border:1px solid var(--line);border-radius:12px;margin-bottom:10px;overflow:hidden}
  .grp>summary{list-style:none;cursor:pointer;padding:12px 14px;font-weight:700;display:flex;justify-content:space-between;background:#fafbfd}
  .grp>summary::-webkit-details-marker{display:none}
  .grp>summary .c{font-weight:400;color:var(--muted);font-size:13px}
  .grp .in{padding:4px 14px 10px}
  .dirty{color:#b35c00;font-weight:600;font-size:14px}
  .gsearch{flex:0 1 320px;position:relative}
  .gsearch input{width:100%;padding:9px 36px 9px 12px;border-radius:10px;border:1px solid rgba(255,255,255,.4);background:rgba(255,255,255,.16);color:#fff;font-size:14px;font-family:inherit}
  .gsearch input::placeholder{color:rgba(255,255,255,.8)}
  .gsearch input:focus{outline:none;background:#fff;color:var(--ink)}
  .gsearch:before{content:"🔍";position:absolute;right:11px;top:8px;font-size:14px}
  .sres{background:var(--card);border-radius:12px;box-shadow:0 2px 10px rgba(30,40,80,.06);padding:12px 14px;margin-bottom:8px;cursor:pointer;display:flex;gap:10px;align-items:center;flex-wrap:wrap}
  .sres:hover{box-shadow:0 0 0 2px var(--brand)}
  .sres .k{font-size:12px;background:#eef1ff;color:var(--brand);border-radius:999px;padding:3px 10px;font-weight:600}
  .sgrp{margin:14px 0 8px;font-weight:700;color:var(--muted)}
  #searchview>.sgrp:first-child{color:#fff;margin-top:0}
  .hist{margin-top:8px;font-size:13px;background:#f3f0ff;color:#4b3a8f;border-radius:8px;padding:6px 10px}
  .card.flash{box-shadow:0 0 0 3px #fab005}
  .mk{width:100%;border-collapse:collapse;font-size:14px;margin-top:8px}
  .mk td,.mk th{padding:7px 8px;border-bottom:1px solid var(--line);text-align:right}
  .mk th{color:var(--muted);font-weight:600;font-size:13px}
  .mk select{padding:5px 6px;border:1px solid var(--line);border-radius:8px;font-family:inherit;font-size:13px;max-width:170px}
  .stl{list-style:none;padding:0;margin:8px 0 0}
  .stl li{display:flex;gap:10px;align-items:flex-start;padding:9px 0;border-bottom:1px solid var(--line)}
  .stl li:last-child{border-bottom:0}
  .stl .i{font-size:18px;line-height:1.2}
  .stl .d{color:var(--muted);font-size:13px;margin-top:2px}
  .modal .box.wide{max-width:620px;max-height:85vh;overflow:auto}
  .row-set>.btn,.row-set>button{white-space:nowrap}
  .ltab td,.ltab th{white-space:nowrap}
  .ltab tr:hover td{background:#fafbfd}
  .datein{padding:8px 10px;border:1px solid var(--line);border-radius:10px;font-family:inherit;font-size:14px}
  @media(max-width:800px){ .setwrap{grid-template-columns:1fr} .setnav{position:static;display:flex;overflow-x:auto;gap:4px} .setnav button{white-space:nowrap;width:auto} }
  @media(max-width:700px){
    .gsearch{flex:1 1 100%;order:5}
    .stats{grid-template-columns:repeat(2,1fr)}
    .edit{grid-template-columns:1fr 1fr}
    .exp-grid{grid-template-columns:1fr}
    .when{margin-inline-start:0;width:100%}
  }
</style>
</head>
<body>
<header>
  <div class="top">
    <h1>ניהול עדכונים<small>המערכת הקולית · __CITY__</small></h1>
    <div class="gsearch"><input id="gq" placeholder="חיפוש בכל הלשוניות: שם, טלפון, רחוב" oninput="gsearch()" autocomplete="off"></div>
    <button class="hbtn" onclick="load(true)">⟳ רענון</button>
    <button class="hbtn" id="expBtn" onclick="toggleExport()">⬇ ייצוא</button>
    <a class="hbtn" href="__SHEET__" target="_blank">📄 לגיליון</a>
  </div>
  <div class="tabs" id="tabs"></div>
  <div class="unitsbar" id="units"></div>
</header>
<main>
  <div class="stats" id="stats">
    <div class="stat" data-f="open"><b id="sOpen">–</b><span>ממתינים לטיפול</span></div>
    <div class="stat" data-f="new"><b id="sNew">–</b><span>חדשים מאז הדוח האחרון</span></div>
    <div class="stat" data-f="review"><b id="sReview">–</b><span>כדאי לבדוק</span></div>
    <div class="stat" data-f="done"><b id="sDone">–</b><span>טופלו</span></div>
  </div>

  <div class="exp" id="exp" style="display:none">
    <h2 class="exp-title" id="xTitle">ייצוא רשימה</h2>
    <div class="exp-grid">
      <label>איך לכתוב את השמות<select id="xName"></select></label>
      <label>איך לכתוב את הכתובת<select id="xAddr"></select></label>
      <label><span id="xRowsLbl">אילו רישומים</span><select id="xRows"></select></label>
      <label id="xSortBox" style="display:none">סדר הרשימה<select id="xSort"></select></label>
    </div>
    <div class="exp-prev" id="xPrev"></div>
    <div class="acts">
      <button class="btn done" onclick="downloadCsv()">⬇ הורדה לאקסל</button>
      <button class="btn" onclick="copyRows()">📋 העתקה (להדבקה במערכת אחרת)</button>
      <button class="btn" onclick="toggleExport()">חזרה לרשימה</button>
    </div>
  </div>

  <div class="set" id="settings" style="display:none"></div>
  <div id="statsview" style="display:none"></div>
  <div id="searchview" style="display:none"></div>
  <div id="listview" style="display:none"></div>
  <datalist id="streetsDL"></datalist>

  <div class="bar" id="bar">
    <div class="search"><input id="q" placeholder="חיפוש" oninput="render()"></div>
    <div class="chips" id="chips"></div>
  </div>

  <div id="bulk"></div>
  <div class="list" id="list"><div class="loading"><span class="spin"></span>טוען…</div></div>
  <div class="more" id="more"></div>
</main>
<div class="toast" id="toast"></div>

<script>
var PASS = __PASS__;
var STATUSES = __STATUSES__;            // {reg: [...], gemach: [...]}
var EXP = __EXPORT__;
var COLORS = {
  'תקין': ['var(--ok)', 'var(--okbg)'],
  'שם תוקן': ['var(--fixed)', 'var(--fixedbg)'],
  'שם לא מוכר': ['var(--name)', 'var(--namebg)'],
  'לבדיקה': ['var(--check)', 'var(--checkbg)'],
  'לא תקין': ['var(--bad)', 'var(--badbg)']
};
var FILTERS = [['open', 'לטיפול'], ['new', 'חדשים'], ['review', 'לבדיקה'], ['done', 'טופלו'], ['all', 'הכל']];
var KINDS = [['reg', '📋 עדכוני כתובת'], ['gemach', '🤝 גמ"חים'], ['msg', '✉ הודעות'], ['res', '👥 תושבים קיימים'], ['glist', '📚 גמ"חים קיימים'], ['stats', '📊 סטטיסטיקה'], ['settings', '⚙ הגדרות']];
var NOUN = { reg: 'רישומים', gemach: 'גמ"חים', msg: 'הודעות' };
var FIELDS = {
  reg: [['first', 'שם פרטי'], ['wife', 'שם האישה'], ['last', 'שם משפחה'], ['street', 'רחוב'], ['house', 'מספר בית'], ['phone', 'טלפון']],
  gemach: [['family', 'שם משפחה'], ['street', 'רחוב'], ['house', 'מספר בית'], ['gtype', 'סוג הגמ"ח'], ['phone', 'טלפון']],
  msg: [['text', 'תוכן ההודעה'], ['phone', 'טלפון'], ['notes', 'הערות']]
};
var KIND = 'reg', DATA = {}, rows = [], filter = 'open', editing = null, shown = 60, busy = {};

function esc(s) {
  return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
function toast(msg) {
  var t = document.getElementById('toast');
  t.textContent = msg; t.classList.add('show');
  clearTimeout(t._h); t._h = setTimeout(function () { t.classList.remove('show'); }, 2600);
}
function call(fn, args, ok, fail) {
  var r = google.script.run.withSuccessHandler(ok || function () {})
    .withFailureHandler(function (e) { toast('שגיאה: ' + (e && e.message ? e.message : e)); if (fail) fail(e); });
  r[fn].apply(r, [PASS].concat(args || []));
}
function load(manual, kind) {
  kind = kind || KIND;
  if (kind === 'settings') {
    if (manual && setDirty()) confirmBox('יש שינויים שלא נשמרו', 'רענון יבטל אותם. להמשיך?', 'לרענן בלי לשמור', showSettings);
    else if (manual) showSettings();
    return;
  }
  if (kind === 'stats') { if (manual) showStats(STATDAYS); return; }
  if (kind === 'res' || kind === 'glist') { loadList(kind, manual); return; }
  if (busy[kind]) return;
  busy[kind] = true;
  call('adminData', [kind], function (res) {
    busy[kind] = false;
    DATA[kind] = res.rows.reverse();
    if (kind === KIND) {
      rows = DATA[kind];
      render();
      if (document.getElementById('exp').style.display === 'block') preview();
      if (manual) toast('עודכן');
    }
    renderTabs();
  }, function () { busy[kind] = false; });
}
function renderTabs() {
  document.getElementById('tabs').innerHTML = KINDS.map(function (k) {
    var d = DATA[k[0]], open = d ? d.filter(function (r) { return !r.done; }).length : '';
    if (LDATA[k[0]]) open = LDATA[k[0]].total;
    return '<button class="tab' + (k[0] === KIND ? ' on' : '') + '" onclick="setKind(\\'' + k[0] + '\\')">' + k[1] +
      (open !== '' && k[0] !== 'settings' && k[0] !== 'stats' ? '<span class="cnt">' + open + '</span>' : '') + '</button>';
  }).join('');
}
function setKind(k) {
  if (KIND === 'settings' && k !== 'settings' && setDirty()) {
    confirmBox('יש שינויים בהגדרות שלא נשמרו', 'לצאת בלי לשמור? השינויים יאבדו.', 'לצאת בלי לשמור', function () { SET = null; setKind(k); });
    return;
  }
  if (document.getElementById('exp').style.display === 'block') toggleExport();
  KIND = k; editing = null; shown = 60; filter = 'open'; picked = {};
  document.getElementById('q').value = '';
  var isSet = k === 'settings', isStats = k === 'stats', isList = k === 'res' || k === 'glist';
  document.getElementById('settings').style.display = isSet ? 'block' : 'none';
  document.getElementById('statsview').style.display = isStats ? 'block' : 'none';
  document.getElementById('listview').style.display = isList ? 'block' : 'none';
  ['stats', 'bar', 'list', 'more', 'bulk'].forEach(function (id) { document.getElementById(id).style.display = isSet || isStats || isList ? 'none' : ''; });
  document.getElementById('expBtn').style.display = (k === 'reg' || k === 'gemach') ? '' : 'none';
  renderTabs();
  if (isSet) { showSettings(); return; }
  if (isStats) { showStats(30); return; }
  if (isList) { LEDIT = null; if (fullReady(k)) localPage(k, false); else if (!LDATA[k] || LDATA[k].q !== LQ.trim()) loadList(k); drawList(); return; }
  rows = DATA[k] || [];
  render();
  if (!DATA[k]) { document.getElementById('list').innerHTML = '<div class="loading"><span class="spin"></span>טוען…</div>'; load(false, k); }
}
function needsReview(r) { return KIND !== 'msg' && r.status && r.status !== 'תקין'; }
function pass(r) {
  if (filter === 'nocall') return !r.done && !r.called;
  if (filter === 'open') return !r.done;
  if (filter === 'new') return r.isNew && !r.done;
  if (filter === 'review') return !r.done && needsReview(r);
  if (filter === 'done') return r.done;
  return true;
}
function fullName(r) {
  var a = r.first && r.wife ? r.first + ' ו' + r.wife : (r.first || r.wife || '');
  return [a, r.last].filter(Boolean).join(' ') || '(ללא שם)';
}
function title(r, k) {
  k = k || KIND;
  if (k === 'res') return fullName(r);
  if (k === 'glist') return r.family ? 'משפחת ' + r.family : '(ללא שם)';
  if (k === 'gemach') return r.family ? 'משפחת ' + r.family : '(שם משפחה לא זוהה)';
  if (k === 'msg') return 'הודעה' + (r.phone ? ' מ-' + r.phone : '');
  return fullName(r);
}
function searchText(r, k) {
  return [title(r, k), r.first, r.wife, r.last, r.family, r.street, r.house, r.phone, r.caller, r.gtype, r.text, r.notes].join(' ');
}
function render() {
  var c = { open: 0, 'new': 0, review: 0, done: 0 };
  rows.forEach(function (r) {
    if (r.done) c.done++; else { c.open++; if (r.isNew) c['new']++; if (needsReview(r)) c.review++; }
  });
  document.getElementById('sOpen').textContent = c.open;
  document.getElementById('sNew').textContent = c['new'];
  document.getElementById('sReview').textContent = KIND === 'msg' ? '–' : c.review;
  document.getElementById('sDone').textContent = c.done;
  [].forEach.call(document.querySelectorAll('.stat'), function (el) { el.classList.toggle('on', el.dataset.f === filter); });
  var fl = KIND === 'msg' ? FILTERS.filter(function (f) { return f[0] !== 'review'; }).concat([['nocall', '📞 לא חזרו אליהם']]) : FILTERS;
  document.getElementById('chips').innerHTML = fl.map(function (f) {
    return '<button class="chip' + (f[0] === filter ? ' on' : '') + '" onclick="setFilter(\\'' + f[0] + '\\')">' + f[1] + '</button>';
  }).join('');

  var q = document.getElementById('q').value.trim();
  var qw = swords(q), qd = q.replace(/\\D/g, '');
  var list = rows.filter(pass).filter(function (r) { return !q || lmatch(r, KIND, qw, qd); });
  var el = document.getElementById('list');
  if (!list.length) {
    VISIBLE = []; drawBulk();
    el.innerHTML = '<div class="empty">' + (filter === 'open' && !q ? '✨ אין ' + NOUN[KIND] + ' שממתינים לטיפול' : 'לא נמצאו ' + NOUN[KIND]) + '</div>';
    document.getElementById('more').innerHTML = '';
    return;
  }
  VISIBLE = list;
  buildHist();
  el.innerHTML = list.slice(0, shown).map(card).join('');
  drawBulk();
  document.getElementById('more').innerHTML = list.length > shown
    ? '<button class="btn" onclick="shown+=60;render()">הצגת עוד (' + (list.length - shown) + ')</button>' : '';
}
function card(r) {
  var col = KIND === 'msg' ? ['var(--brand)', '#eef1ff'] : (COLORS[r.status] || ['#adb5bd', '#f1f3f5']);
  var h = '<div class="card' + (r.done ? ' isdone' : '') + (picked[r.row] ? ' picked' : '') + '" id="c' + r.row + '">' +
    '<div class="stripe" style="background:' + (r.done ? 'var(--done)' : col[0]) + '"></div><div class="body">' +
    '<div class="row1"><input type="checkbox" class="sel" title="בחירה" onclick="pick(' + r.row + ',this.checked)"' + (picked[r.row] ? ' checked' : '') + '><span class="nm">' + esc(title(r)) + '</span>' +
    (KIND !== 'msg' ? '<span class="pill" style="color:' + col[0] + ';background:' + col[1] + '">' + esc(r.status || '—') + '</span>' : '') +
    (KIND === 'gemach' && r.gtype ? '<span class="pill gtype">🤝 ' + esc(r.gtype) + '</span>' : '') +
    (KIND === 'msg' && /תומלל אוטומטית/.test(r.notes || '') ? '<span class="pill gtype">✨ תמלול אוטומטי</span>' : '') +
    (r.units ? '<span class="pill upill" title="יחידות שירדו בשיחה (לפי ימות)">💰 ' + esc(r.units) + ' יח\\'</span>' : '') +
    (/הוקלט בלי זיהוי דיבור/.test(r.notes || '') ? '<span class="pill gtype">🎙 הוקלט</span>' : '') +
    (KIND === 'msg' && r.called ? '<span class="pill" style="color:var(--ok);background:var(--okbg)">📞 חזרו אליו ' + esc(r.called) + '</span>' : '') +
    (KIND === 'msg' && !r.called && !r.done ? '<span class="pill" style="color:var(--check);background:var(--checkbg)">עוד לא חזרו</span>' : '') +
    (/ברשימה רשום תושב באותם שמות/.test(r.notes || '') ? '<span class="pill" style="color:#5f3dc4;background:#f3f0ff">👥 אותם שמות ברשימה</span>' : '') +
    (/^עדכון טלפון בלבד|\\. עדכון טלפון בלבד/.test(r.notes || '') ? '<span class="pill gtype">☎ ' + (/מחליף את הקודם/.test(r.notes) ? 'החלפת טלפון' : /נוסף לקודם/.test(r.notes) ? 'הוספת טלפון' : 'עדכון טלפון בלבד') + '</span>' : '') +
    (/^עדכון כתובת בלבד|\\. עדכון כתובת בלבד/.test(r.notes || '') ? '<span class="pill gtype">📍 עדכון כתובת בלבד</span>' : '') +
    (/כפול\\? כבר רשום במערכת הקיימת/.test(r.notes || '') ? '<span class="pill" style="color:var(--check);background:var(--checkbg)">📥 קיים כבר במערכת הקיימת</span>' : '') +
    (r.isNew && !r.done ? '<span class="pill new">חדש</span>' : '') +
    (r.done ? '<span class="pill" style="color:var(--done);background:var(--donebg)">✓ טופל</span>' : '') +
    '<span class="when"><span dir="ltr">' + esc(r.date) + '</span></span></div>';
  if (KIND === 'msg') {
    h += '<div class="msgtext' + (r.text ? '' : ' notext') + '">' + (r.text ? esc(r.text) : 'עוד לא נכתב תוכן. אפשר להאזין ולכתוב בעריכה') + '</div>';
  } else {
    h += '<div class="row2"><span>📍 ' + esc([r.street, r.house].join(' ').trim() || 'ללא כתובת') + '</span>' +
      (r.phone ? '<span>☎ <a href="tel:' + esc(r.phone) + '">' + esc(r.phone) + '</a></span>' : '') + '</div>';
  }
  if (r.notes) h += '<div class="note"><b>הערות: </b>' + esc(r.notes) + '</div>';
  if (r.heard && needsReview(r)) h += '<div class="note"><b>מה שנשמע: </b>' + esc(r.heard) + '</div>';
  if (KIND === 'reg') h += histHtml(r);

  if (editing === r.row) {
    h += '<div class="edit">' + FIELDS[KIND].map(function (f) { return field(f[0], f[1], r[f[0]]); }).join('') +
      '</div><div class="acts"><button class="btn done" onclick="saveEdit(' + r.row + ')">שמירה</button>' +
      '<button class="btn" onclick="editing=null;render()">ביטול</button></div>';
  } else {
    var sts = STATUSES[KIND];
    h += '<div class="acts">' +
      (r.rec ? '<button class="btn" id="p' + r.row + '" onclick="play(' + r.row + ')">▶ האזנה</button>' : '') +
      (!r.rec && r.waiting ? '<span class="btn" style="cursor:default;opacity:.7">⏳ ההקלטה בדרך</span>' : '') +
      (r.recUrl ? '<a class="btn" style="text-decoration:none" href="' + esc(r.recUrl) + '" target="_blank">↗ בדרייב</a>' : '') +
      (KIND === 'msg' && r.rec ? '<button class="btn" id="tr' + r.row + '" onclick="transcribeMsg(' + r.row + ')">✨ ' + (r.text ? 'תמלול מחדש' : 'תמלול') + '</button>' : '') +
      (KIND === 'msg' && r.phone ? '<a class="btn" style="text-decoration:none" href="tel:' + esc(r.phone) + '">☎ חיוג</a>' : '') +
      (KIND === 'msg' ? '<button class="btn" onclick="toggleCalled(' + r.row + ')">' + (r.called ? '↺ ביטול "חזרתי"' : '📞 חזרתי למתקשר') + '</button>' : '') +
      '<button class="btn" onclick="editing=' + r.row + ';render()">✎ ' + (KIND === 'msg' ? 'כתיבת תוכן / עריכה' : 'עריכה') + '</button>' +
      (sts ? '<select class="btn" onchange="setStatus(' + r.row + ',this.value)">' +
        sts.map(function (s) { return '<option' + (s === r.status ? ' selected' : '') + '>' + esc(s) + '</option>'; }).join('') +
        '</select>' : '') +
      '<button class="btn' + (r.done ? '' : ' done') + '" onclick="toggleDone(' + r.row + ')">' +
      (r.done ? '↺ החזרה לטיפול' : '✓ סימון כטופל') + '</button>' +
      '<button class="btn del" onclick="askDelete(' + r.row + ')">🗑 מחיקה</button>' +
      '</div><div id="a' + r.row + '"></div>';
  }
  return h + '</div></div>';
}
function field(k, label, v) {
  return '<label' + (k === 'text' ? ' style="grid-column:1/-1"' : '') + '>' + label + '<input id="e_' + k + '" value="' + esc(v) + '"></label>';
}
// ---- מחיקה: חלון אישור לפני שמוחקים
function askDelete(row) {
  var r = find(row), what = KIND === 'msg' ? 'ההודעה' + (r.phone ? ' מ-' + r.phone : '') : (KIND === 'gemach' ? 'הגמ"ח של ' : 'העדכון של ') + title(r);
  var m = document.createElement('div');
  m.className = 'modal'; m.id = 'modal';
  m.innerHTML = '<div class="box"><h3>למחוק את ' + esc(what) + '?</h3>' +
    '<p>השורה תימחק מהגיליון ולא תופיע יותר בלוח. ההקלטה תעבור לפח של הדרייב (אפשר לשחזר משם עד 30 יום).</p>' +
    '<div class="acts"><button class="btn danger" id="delYes">כן, למחוק</button><button class="btn" id="delNo">ביטול</button></div></div>';
  document.body.appendChild(m);
  var close = function () { m.remove(); };
  m.onclick = function (e) { if (e.target === m) close(); };
  document.getElementById('delNo').onclick = close;
  document.getElementById('delYes').onclick = function () {
    this.disabled = true; this.innerHTML = 'מוחק…';
    var k = KIND;
    call('adminDelete', [row, r.id, k], function () {
      close();
      DATA[k] = (DATA[k] || []).filter(function (x) { return x !== r; });
      if (k === KIND) rows = DATA[k];
      render(); renderTabs(); toast('נמחק');
      load(false, k);                              // מספרי השורות השתנו - טוענים מחדש
    }, close);
  };
}
// ---- היסטוריה: עדכונים קודמים מאותו טלפון
var HIST = {};
function buildHist() {
  HIST = {};
  if (KIND !== 'reg') return;
  (DATA.reg || []).forEach(function (x) {
    [x.phone, x.caller].filter(Boolean).forEach(function (p, i, a) { if (a.indexOf(p) === i) (HIST[p] = HIST[p] || []).push(x); });
  });
}
function histHtml(r) {
  var seen = {}, others = [];
  [r.phone, r.caller].filter(Boolean).forEach(function (p) {
    (HIST[p] || []).forEach(function (x) { if (x !== r && !seen[x.row]) { seen[x.row] = 1; others.push(x); } });
  });
  if (!others.length) return '';
  others.sort(function (a, b) { return Number(b.id) - Number(a.id); });
  return '<div class="hist"><b>📜 עדכונים נוספים מאותו טלפון: </b>' + others.slice(0, 4).map(function (x) {
    return '<span dir="ltr">' + esc(String(x.date).split(' ')[0]) + '</span> - ' + esc(([x.street, x.house].join(' ').trim() || 'ללא כתובת')) +
      (fullName(x) !== fullName(r) ? ' (' + esc(fullName(x)) + ')' : '');
  }).join(' · ') + (others.length > 4 ? ' ועוד ' + (others.length - 4) : '') + '</div>';
}
// ---- הודעה: חזרתי למתקשר
function toggleCalled(row) {
  var r = find(row), val = !r.called;
  r.called = val ? '…' : ''; render();
  call('adminSetCalled', [row, r.id, val], function (when) { r.called = when; render(); toast(val ? 'נרשם שחזרת למתקשר' : 'בוטל'); });
}
// ---- חיפוש בכל הלשוניות
var GQ = '', BEFORE = null;
function gsearch() {
  var q = document.getElementById('gq').value.trim();
  var box = document.getElementById('searchview');
  var ids = ['stats', 'bar', 'list', 'more', 'bulk', 'exp', 'settings', 'statsview', 'listview'];
  if (q.length < 2) {
    if (GQ) { GQ = ''; box.style.display = 'none'; setKind(KIND); }
    return;
  }
  if (!GQ && document.getElementById('exp').style.display === 'block') toggleExport();
  // הרשימות הקיימות (יכולות להיות עשרות אלפים) - חיפוש בשרת, אחרי הפסקה קצרה בהקלדה
  clearTimeout(gsearch._t);
  if ((!GL || GL.q !== q) && !(LFULL.res && LFULL.glist)) gsearch._t = setTimeout(function () {
    call('adminListSearch', [q], function (r) {
      GL = { q: q, res: r.res ? toObjs(r.res) : [], glist: r.glist ? toObjs(r.glist) : [], mres: r.res ? r.res.matched : 0, mgl: r.glist ? r.glist.matched : 0 };
      if (GQ === q) gsearch();
    });
  }, 350);
  GQ = q;
  ids.forEach(function (id) { document.getElementById(id).style.display = 'none'; });
  box.style.display = 'block';
  var LBL = { reg: '📋 עדכון כתובת', gemach: '🤝 גמ"ח', msg: '✉ הודעה', res: '👥 תושב קיים', glist: '📚 גמ"ח קיים' }, total = 0, h = '';
  ['reg', 'gemach', 'msg', 'res', 'glist'].forEach(function (k) {
    var isL = k === 'res' || k === 'glist';
    var hits = isL ? (GL && GL.q === q ? GL[k] : []) : (DATA[k] || []).filter(function (r) { return lmatch(r, k, swords(q), q.replace(/\\D/g, '')); });
    if (isL && LFULL[k] && (!GL || GL.q !== q)) {           // יש עותק מלא בדפדפן - בלי לחכות לשרת
      var ws = swords(q), qd = q.replace(/\\D/g, '');
      hits = LFULL[k].rows.filter(function (r) { return lmatch(r, k, ws, qd); });
    }
    if (isL && GL && GL.q === q && (k === 'res' ? GL.mres : GL.mgl) > hits.length) hits.more = (k === 'res' ? GL.mres : GL.mgl) - hits.length;
    total += hits.length;
    if (!hits.length) return;
    h += '<div class="sgrp">' + LBL[k] + ' (' + (hits.length + (hits.more || 0)) + ')</div>' + hits.slice(0, 30).map(function (r) {
      var sub = k === 'msg' ? (r.text || '').substring(0, 70) : [r.street, r.house].join(' ').trim();
      return '<div class="sres" onclick="openHit(\\'' + k + '\\',' + r.row + ')"><span class="k">' + LBL[k] + '</span><b>' + esc(title(r, k)) + '</b>' +
        (sub ? '<span>' + esc(sub) + '</span>' : '') + (r.phone ? '<span dir="ltr">' + esc(r.phone) + '</span>' : '') +
        (r.done ? '<span class="pill" style="color:var(--done);background:var(--donebg)">✓ טופל</span>' : '') +
        '<span class="when"><span dir="ltr">' + esc(r.date) + '</span></span></div>';
    }).join('') + (hits.length > 30 || hits.more ? '<div class="note">ועוד ' + (Math.max(hits.length - 30, 0) + (hits.more || 0)) + ' - כדאי לדייק את החיפוש</div>' : '');
  });
  var pending = (!GL || GL.q !== q) && !(LFULL.res && LFULL.glist);
  box.innerHTML = (total ? h : (pending ? '' : '<div class="empty">לא נמצא שום דבר עבור "' + esc(q) + '"</div>')) +
    (pending ? '<div class="loading" style="padding:16px 0"><span class="spin"></span>מחפש גם בתושבים ובגמ"חים הקיימים…</div>' : '');
}
function openHit(k, row) {
  var gq = document.getElementById('gq').value.trim();
  document.getElementById('gq').value = ''; GQ = '';
  document.getElementById('searchview').style.display = 'none';
  if (k === 'res' || k === 'glist') { LQ = gq; setKind(k); return; }
  setKind(k);
  filter = 'all';
  var r = null; (DATA[k] || []).forEach(function (x) { if (x.row === row) r = x; });
  var idx = VISIBLE.indexOf(r);
  render();
  idx = VISIBLE.indexOf(r);
  if (idx >= shown) { shown = idx + 10; render(); }
  var el = document.getElementById('c' + row);
  if (el) { el.scrollIntoView({ block: 'center' }); el.classList.add('flash'); setTimeout(function () { el.classList.remove('flash'); }, 2500); }
}
function find(row) { for (var i = 0; i < rows.length; i++) if (rows[i].row === row) return rows[i]; }
function setFilter(f) { filter = f; shown = 60; render(); }
function toggleDone(row) {
  var r = find(row), k = KIND; r.done = !r.done; render(); renderTabs();
  call('adminSetDone', [row, r.id, r.done, k], function (res) { toast(r.done ? 'סומן כטופל' + movedText(res && res.moved, k) : 'הוחזר לטיפול' + undoneText(res && res.undone, k)); });
}
function setStatus(row, s) {
  var r = find(row); r.status = s; render();
  call('adminSetStatus', [row, r.id, s, KIND], function () { toast('הסטטוס עודכן'); });
}
function saveEdit(row) {
  var r = find(row), f = {};
  FIELDS[KIND].forEach(function (x) { var k = x[0]; f[k] = document.getElementById('e_' + k).value.trim(); r[k] = f[k]; });
  r._s = null;
  editing = null; render();
  call('adminSave', [row, r.id, f, KIND], function () { toast('נשמר'); });
}
function transcribeMsg(row) {
  var r = find(row), b = document.getElementById('tr' + row);
  if (r.text && b.dataset.sure !== '1') { b.dataset.sure = '1'; b.innerHTML = '✨ התוכן הקיים יוחלף - ללחוץ שוב לאישור'; return; }
  b.disabled = true; b.innerHTML = '<span class="spin" style="width:14px;height:14px;border-width:2px"></span>מתמלל…';
  call('adminTranscribe', [row, r.id], function (res) {
    r.text = res.text; r.notes = res.notes; render(); toast('ההודעה תומללה');
  }, function () { b.disabled = false; b.innerHTML = '✨ תמלול'; });
}
var AUDIO = {};                                    // הקלטות שכבר נטענו - נפתחות מיד בפעם הבאה
function play(row) {
  var r = find(row), b = document.getElementById('p' + row), kind = KIND, akey = kind + ':' + r.id;
  if (AUDIO[akey]) {
    b.style.display = 'none';
    document.getElementById('a' + row).innerHTML = '<audio controls autoplay src="' + AUDIO[akey] + '"></audio>';
    return;
  }
  var chunks = [], parts = 0, done = 0, failed = false;
  b.disabled = true; b.innerHTML = '<span class="spin" style="width:14px;height:14px;border-width:2px"></span>טוען';
  function ask(k, tries) {
    call('adminAudio', [row, r.id, k, Math.floor(Math.random() * 255) + 1, kind], function (a) { got(a, tries); });
  }
  function got(a, tries) {
    if (failed) return;
    var arr = null;
    if (a.data.length === a.len * 2 && !/[^0-9a-f]/.test(a.data)) {
      var t = new Uint8Array(a.len), sum = 0, key = a.key & 0xff;
      for (var i = 0; i < a.len; i++) {
        t[i] = parseInt(a.data.substr(i * 2, 2), 16) ^ key;
        sum = (sum + t[i] * (i % 251 + 1)) % 1000000007;
      }
      if (sum === a.sum) arr = t;                   // סכום הביקורת תקין - החלק הגיע שלם
    }
    if (!arr) {                                     // החלק השתבש בדרך - מבקשים שוב, עם מפתח אחר
      if (tries < 6) return ask(a.part, tries + 1);
      failed = true;
      b.disabled = false; b.innerHTML = '▶ האזנה';
      document.getElementById('a' + row).innerHTML = '<div class="note"><b>ההקלטה לא הגיעה שלמה גם אחרי כמה ניסיונות.</b>' +
        (r.recUrl ? ' <a href="' + esc(r.recUrl) + '" target="_blank">האזנה בדרייב</a>' : '') + '</div>';
      return;
    }
    if (!chunks[a.part]) { chunks[a.part] = arr; done++; }
    if (a.part === 0) { parts = a.parts; for (var k = 1; k < parts; k++) ask(k, 1); }
    if (done < parts) {
      b.innerHTML = '<span class="spin" style="width:14px;height:14px;border-width:2px"></span>טוען ' + Math.round(100 * done / parts) + '%';
      return;
    }
    b.style.display = 'none';
    AUDIO[akey] = URL.createObjectURL(new Blob(chunks, { type: 'audio/wav' }));
    var box = document.getElementById('a' + row);
    if (box) box.innerHTML = '<audio controls autoplay src="' + AUDIO[akey] + '"></audio>';
  }
  ask(0, 1);
}
// ---- חלון אישור כללי
function confirmBox(title, text, yes, onYes, danger) {
  var m = document.createElement('div');
  m.className = 'modal';
  m.innerHTML = '<div class="box"><h3>' + esc(title) + '</h3><p>' + esc(text) + '</p>' +
    '<div class="acts"><button class="btn ' + (danger === false ? 'done' : 'danger') + '" id="cbYes">' + esc(yes) + '</button><button class="btn" id="cbNo">ביטול</button></div></div>';
  document.body.appendChild(m);
  var close = function () { m.remove(); };
  m.onclick = function (e) { if (e.target === m) close(); };
  m.querySelector('#cbNo').onclick = close;
  m.querySelector('#cbYes').onclick = function () { close(); onYes(); };
}

// ---- בחירה מרובה
var picked = {}, VISIBLE = [];
function pick(row, on) {
  if (on) picked[row] = true; else delete picked[row];
  var c = document.getElementById('c' + row); if (c) c.classList.toggle('picked', !!on);
  drawBulk();
}
function pickAll(on) {
  picked = {};
  if (on) VISIBLE.slice(0, shown).forEach(function (r) { picked[r.row] = true; });
  render();
}
function drawBulk() {
  var n = Object.keys(picked).length, el = document.getElementById('bulk');
  if (!n) {
    el.innerHTML = VISIBLE.length > 1 ? '<div style="margin:-4px 0 8px"><button class="chip" onclick="pickAll(true)">☑ בחירת כל המוצגים (' + Math.min(VISIBLE.length, shown) + ')</button></div>' : '';
    return;
  }
  el.innerHTML = '<div class="bulk"><b>נבחרו ' + n + '</b>' +
    '<button class="btn" onclick="bulk(\\'done\\')">✓ סימון כטופל</button>' +
    '<button class="btn" onclick="bulk(\\'undone\\')">↺ החזרה לטיפול</button>' +
    '<button class="btn" onclick="bulk(\\'delete\\')">🗑 מחיקה</button>' +
    '<button class="btn" onclick="pickAll(true)">☑ כל המוצגים</button>' +
    '<button class="btn" onclick="pickAll(false)">ביטול הבחירה</button></div>';
}
function bulk(action) {
  var items = rows.filter(function (r) { return picked[r.row]; }).map(function (r) { return { row: r.row, id: r.id }; });
  if (!items.length) return;
  var k = KIND;
  var run = function () {
    toast('מעדכן ' + items.length + '…');
    call('adminBulk', [k, items, action], function (res) {
      var n = res && res.n != null ? res.n : res;
      picked = {};
      toast(action === 'delete' ? 'נמחקו ' + n : action === 'done' ? n + ' סומנו כטופלו' + movedText(res.moved, k) : n + ' הוחזרו לטיפול' + undoneText(res.undone, k));
      load(false, k);
    });
  };
  if (action === 'delete') confirmBox('למחוק ' + items.length + ' ' + NOUN[k] + '?', 'השורות יימחקו מהגיליון, וההקלטות יעברו לפח של הדרייב (אפשר לשחזר משם עד 30 יום).', 'כן, למחוק את כולם', run);
  else run();
}

// ---- סטטיסטיקה
var STATDAYS = 30;
function showStats(days) {
  STATDAYS = days;
  var box = document.getElementById('statsview');
  box.innerHTML = '<div class="loading"><span class="spin"></span>מחשב…</div>';
  call('adminStats', [days], function (s) { drawStats(s); });
}
function drawStats(s) {
  var t = s.totals, all = t.reg + t.gemach + t.msg;
  var pct = t.reg ? Math.round(100 * s.regOk / t.reg) : 0;
  var maxv = 1;
  s.byDay.forEach(function (d) { maxv = Math.max(maxv, d.reg + d.gemach + d.msg); });
  var C = { reg: 'var(--brand)', gemach: '#7048e8', msg: '#20c997' };
  var dayLbl = function (k) { var p = k.split('-'); return p[2] + '/' + p[1]; };
  var h = '<div class="bar" style="margin-top:0"><div class="chips">' + [7, 30, 90].map(function (d) {
      return '<button class="chip' + (d === s.days ? ' on' : '') + '" onclick="showStats(' + d + ')">' + d + ' ימים אחרונים</button>'; }).join('') + '</div>' +
    '<button class="btn" style="margin-inline-start:auto" onclick="showStatus(false)">🩺 בדיקת מערכת</button></div>' +
    '<div class="st-grid">' +
    '<div class="st-card"><b>' + all + '</b><span>שיחות שנשמרו</span><small>' + t.reg + ' כתובת · ' + t.gemach + ' גמ"ח · ' + t.msg + ' הודעות</small></div>' +
    '<div class="st-card"><b>' + pct + '%</b><span>עדכוני כתובת שזוהו בלי צורך בבדיקה</span><small>' + s.regOk + ' מתוך ' + t.reg + '</small></div>' +
    '<div class="st-card"><b>' + s.regRec + '</b><span>הוקלטו בלי זיהוי דיבור</span><small>כשזיהוי הדיבור כבוי או שנגמרו יחידות</small></div>' +
    '<div class="st-card"><b>' + s.units + '</b><span>יחידות בתקופה</span><small>' + (s.unitCalls ? 'בממוצע ' + (Math.round(100 * s.units / s.unitCalls) / 100) + ' לשיחה' : '') + '</small></div>' +
    '<div class="st-card"><b>' + s.unitsMonth + '</b><span>יחידות מתחילת החודש</span>' +
      (s.unitsInfo && s.unitsInfo.units != null ? '<small>יתרה: ' + s.unitsInfo.units + '</small>' : '') + '</div>' +
    '</div>' +
    '<div class="chart"><b>שיחות לפי יום</b><div class="bars">' + s.byDay.map(function (d) {
      var tot = d.reg + d.gemach + d.msg;
      return '<div class="col" data-t="' + dayLbl(d.day) + ': ' + tot + ' (' + d.reg + ' כתובת, ' + d.gemach + ' גמ&quot;ח, ' + d.msg + ' הודעות)">' +
        ['reg', 'gemach', 'msg'].map(function (k) { return d[k] ? '<div style="height:' + (170 * d[k] / maxv) + 'px;background:' + C[k] + '"></div>' : ''; }).join('') + '</div>';
    }).join('') + '</div>' +
    '<div class="xlab"><span>' + dayLbl(s.byDay[0].day) + '</span><span>' + dayLbl(s.byDay[s.byDay.length - 1].day) + '</span></div>' +
    '<div class="legend"><span><i style="background:' + C.reg + '"></i>עדכוני כתובת</span><span><i style="background:' + C.gemach + '"></i>גמ"חים</span><span><i style="background:' + C.msg + '"></i>הודעות</span></div></div>' +
    '<div class="chart" id="mistakes"><b>🔎 טעויות זיהוי</b><div class="loading" style="padding:20px 0"><span class="spin"></span>בודק…</div></div>';
  document.getElementById('statsview').innerHTML = h;
  call('adminMistakes', [], drawMistakes);
}
// ---- טעויות זיהוי: מאשרים כינוי לרחוב, או מוסיפים שם לרשימה - והמערכת לא תטעה שוב
var MK = null;
function drawMistakes(m) {
  MK = m;
  var el = document.getElementById('mistakes');
  if (!el) return;
  var opts = function (sel) { return m.streetList.map(function (x) { return '<option' + (x === sel ? ' selected' : '') + '>' + esc(x) + '</option>'; }).join(''); };
  var h = '<b>🔎 טעויות זיהוי</b><p class="sub" style="margin:4px 0 0;color:var(--muted);font-size:13px">מה שהמערכת התבלבלה בו הכי הרבה. אישור כאן מלמד אותה - מעכשיו זה יזוהה נכון.</p>';
  h += '<h4 style="margin:16px 0 0">רחובות שתוקנו</h4>';
  h += m.streets.length ? '<table class="mk"><tr><th>מה שנשמע</th><th>הרחוב הנכון</th><th>פעמים</th><th></th></tr>' + m.streets.map(function (x, i) {
      return '<tr><td>"' + esc(x.heard) + '"</td><td><select id="mks' + i + '">' + opts(x.street) + '</select></td><td>' + x.n + '</td>' +
        '<td><button class="btn" onclick="addAlias(' + i + ')">✓ ללמד את המערכת</button></td></tr>';
    }).join('') + '</table>' : '<div class="note">אין תיקוני רחוב שמחכים לאישור</div>';
  h += '<h4 style="margin:18px 0 0">שמות שלא נמצאו ברשימות</h4>';
  h += m.names.length ? '<table class="mk"><tr><th>השם</th><th>סוג</th><th>פעמים</th><th></th></tr>' + m.names.map(function (x, i) {
      return '<tr><td>' + esc(x.name) + '</td><td>' + (x.sur ? 'שם משפחה' : 'שם פרטי') + '</td><td>' + x.n + '</td>' +
        '<td><button class="btn" onclick="addName(' + i + ')">➕ להוסיף לרשימה</button></td></tr>';
    }).join('') + '</table>' : '<div class="note">אין שמות שמחכים להוספה</div>';
  if (m.failed.length) h += '<h4 style="margin:18px 0 0">שיחות שהכתובת בהן לא זוהתה (האחרונות)</h4><div class="note">' +
    m.failed.map(esc).join('<br>') + '</div><div class="note">רחוב שחסר ברשימה מוסיפים בלשונית "רחובות" בגיליון.</div>';
  if (m.aliases.length) h += '<h4 style="margin:18px 0 0">כינויים שאושרו</h4><table class="mk">' + m.aliases.map(function (a) {
      return '<tr><td>' + esc(a.key) + '</td><td>← ' + esc(a.street) + '</td><td><button class="btn del" onclick="removeAlias(\\'' + esc(a.key).replace(/'/g, '') + '\\')">✕ ביטול</button></td></tr>';
    }).join('') + '</table>';
  el.innerHTML = h;
}
function addAlias(i) {
  var x = MK.streets[i], st = document.getElementById('mks' + i).value;
  call('adminAddAlias', [x.heard, st], function (m) { drawMistakes(m); toast('מעכשיו "' + x.heard + '" יזוהה כ' + st); });
}
function removeAlias(key) { call('adminRemoveAlias', [key], function (m) { drawMistakes(m); toast('הכינוי בוטל'); }); }
function addName(i) {
  var x = MK.names[i];
  call('adminAddName', [x.name], function (m) { drawMistakes(m); toast('"' + x.name + '" נוסף לרשימת השמות'); });
}
// ---- בדיקת מערכת ומייל סטטוס
function showStatus(send) {
  var m = document.createElement('div');
  m.className = 'modal';
  m.innerHTML = '<div class="box wide"><h3>🩺 בדיקת מערכת</h3><div class="loading" style="padding:30px 0"><span class="spin"></span>בודק את כל החלקים… (כמה שניות)</div></div>';
  document.body.appendChild(m);
  var close = function () { m.remove(); };
  m.onclick = function (e) { if (e.target === m) close(); };
  call('adminStatus', [!!send], function (r) {
    var ic = { ok: '✅', warn: '⚠️', bad: '❌' };
    m.querySelector('.box').innerHTML = '<h3>🩺 בדיקת מערכת - ' + (r.bad ? r.bad + ' לא עובד' : r.warn ? r.warn + ' לשים לב' : 'הכל תקין') + '</h3>' +
      '<ul class="stl">' + r.items.map(function (x) { return '<li><span class="i">' + ic[x.level] + '</span><div><b>' + esc(x.title) + '</b><div class="d">' + esc(x.detail) + '</div></div></li>'; }).join('') + '</ul>' +
      '<div class="acts" style="margin-top:14px">' + (r.sentTo ? '<span class="note">✉ נשלח מייל אל ' + esc(r.sentTo) + '</span>' : '<button class="btn done" id="stSend">✉ שליחה במייל</button>') +
      '<button class="btn" id="stClose">סגירה</button></div>';
    m.querySelector('#stClose').onclick = close;
    var sb = m.querySelector('#stSend');
    if (sb) sb.onclick = function () { close(); showStatus(true); };
  }, close);
}

// ---- הגדרות
var SET = null, SETSEC = 'general', SETDRAFT = null;
var SECTIONS = [['general', '🏠 כללי ותפריט'], ['stt', '🎙 זיהוי דיבור ויחידות'], ['email', '📧 מייל והתראות'],
                ['special', '🗓 הודעה מיוחדת'], ['worker', '⚡ שרת מהיר'], ['backup', '💾 גיבוי'], ['texts', '💬 נוסחים בטלפון'], ['streets', '🗣 הגיית רחובות']];
function showSettings() {
  var box = document.getElementById('settings');
  box.innerHTML = '<div class="loading"><span class="spin"></span>טוען הגדרות…</div>';
  call('adminGetSettings', [], function (s) { SET = s; SETDRAFT = draftFrom(s); drawSettings(); });
}
// עותק עבודה של ההגדרות - כל שינוי נרשם כאן, ונשמר רק בלחיצה על "שמירה"
function draftFrom(s) {
  var texts = {};
  s.defs.forEach(function (d) { texts[d.key] = s.texts[d.key] != null && String(s.texts[d.key]).trim() ? s.texts[d.key] : d.def; });
  return { texts: texts, menu: JSON.parse(JSON.stringify(s.menu)), email: JSON.parse(JSON.stringify(s.email)),
           stt: s.stt, minUnits: s.minUnits, known: s.known, backup: s.backup, autoList: s.autoList, special: JSON.parse(JSON.stringify(s.special || {})) };
}
function setDirty() {
  if (!SET || !SETDRAFT) return false;
  return SECTIONS.some(function (x) { return secDirty(x[0]); });
}
// סגירת הלשונית / רענון כשיש שינויים בהגדרות שלא נשמרו - הדפדפן שואל קודם
window.addEventListener('beforeunload', function (e) { if (KIND === 'settings' && setDirty()) { e.preventDefault(); e.returnValue = ''; } });
function sw(id, on, fn) {
  return '<label class="sw"><input type="checkbox" id="' + id + '"' + (on ? ' checked' : '') + ' onchange="' + fn + '"><span></span></label>';
}
function rowSet(title, desc, ctl) {
  return '<div class="row-set"><div><div class="t">' + title + '</div>' + (desc ? '<div class="d">' + desc + '</div>' : '') + '</div>' + ctl + '</div>';
}
function groupKeys(sec) {
  return SET.defs.filter(function (d) { return sec === 'streets' ? d.key === 'streetSay' : sec === 'texts' ? d.key !== 'streetSay' : false; });
}
// אילו שדות שייכים לכל חלק - כדי לסמן נקודה רק ליד חלק שיש בו שינויים שעוד לא נשמרו
function secDirty(sec) {
  var D = SETDRAFT, B = draftFrom(SET), j = JSON.stringify;
  if (sec === 'general') return j(D.menu) !== j(B.menu) || D.known !== B.known || D.autoList !== B.autoList;
  if (sec === 'stt') return D.stt !== B.stt || Number(D.minUnits) !== Number(B.minUnits);
  if (sec === 'email') return j(D.email) !== j(B.email);
  if (sec === 'backup') return D.backup !== B.backup;
  if (sec === 'special') return j(D.special) !== j(B.special);
  if (sec === 'worker') return false;
  return groupKeys(sec).some(function (d) { return String(D.texts[d.key]).trim() !== String(B.texts[d.key]).trim(); });
}
function navHtml() {
  return SECTIONS.map(function (x) {
    return '<button class="' + (x[0] === SETSEC ? 'on' : '') + '" onclick="SETSEC=\\'' + x[0] + '\\';drawSettings()">' + x[1] +
      (secDirty(x[0]) ? '<span class="dot" title="יש כאן שינויים שעוד לא נשמרו"></span>' : '') + '</button>';
  }).join('');
}
function drawSettings() {
  var s = SET, D = SETDRAFT, h = '<div class="setwrap"><div class="setnav" id="setnav">' + navHtml() + '</div><div class="setpane">';
  if (SETSEC === 'general') {
    h += '<h2>כללי ותפריט</h2><p class="sub">מה המתקשר שומע בתחילת השיחה.</p>' +
      s.menuDefs.map(function (m, i) {
        return rowSet(esc(m.label), 'אפשרות בתפריט הפתיחה', sw('mn_' + m.kind, D.menu[m.kind] !== false, 'SETDRAFT.menu[\\'' + m.kind + '\\']=this.checked;drawSettings()'));
      }).join('') +
      '<div class="hint">האפשרויות ממוספרות לפי הסדר (1, 2, 3). אם מופעלת רק אפשרות אחת - אין תפריט, והמתקשר עובר ישר אליה.</div>' +
      rowSet('זיהוי תושב רשום', 'אם המספר המזוהה כבר רשום עם כתובת - המערכת מקריאה את הכתובת ושואלת אם לעדכן. חוסך יחידות ושיחות מיותרות.',
             sw('st_known', D.known, 'SETDRAFT.known=this.checked;drawSettings()')) +
      rowSet('העברה אוטומטית לרשימות', 'עדכון כתובת שמסומן "טופל" נכנס ללשונית "תושבים קיימים" (או מעדכן את התושב שכבר שם), וגמ"ח שמסומן "טופל" - ללשונית "גמ"חים קיימים".',
             sw('st_autolist', D.autoList, 'SETDRAFT.autoList=this.checked;drawSettings()'));
  } else if (SETSEC === 'stt') {
    var u = s.unitsInfo;
    h += '<h2>זיהוי דיבור ויחידות</h2><p class="sub">זיהוי הדיבור של ימות עולה בערך חצי יחידה לכל פעם שהמתקשר מדבר.</p>' +
      '<div class="info"><div><b>' + (u && u.units != null ? u.units : '—') + '</b>יחידות בימות</div>' +
      (u && u.expire ? '<div><b>' + esc(u.expire) + '</b>בתוקף עד</div>' : '') +
      (u && u.units != null ? '<div><b>~' + Math.floor(u.units / 1.2) + '</b>עדכונים שנשארו בערך</div>' : '') + '</div>' +
      rowSet('זיהוי דיבור', 'כשכבוי - בעדכון כתובת ובגמ"ח המתקשר פשוט מקליט את הפרטים, כמו בהודעה. העדכון נשמר "לבדיקה" עם ההקלטה, והפרטים ממולאים מתוך התמלול.',
             sw('st_stt', D.stt, 'SETDRAFT.stt=this.checked;drawSettings()')) +
      rowSet('מעבר אוטומטי להקלטה', 'כשנשארות פחות יחידות מהמספר הזה - עוברים להקלטה לבד, ונשלח מייל. כשמוסיפים יחידות - חוזר לבד.',
             '<input class="tin" style="width:90px" type="number" min="0" value="' + esc(D.minUnits) + '" oninput="SETDRAFT.minUnits=Number(this.value);markDirty()">');
  } else if (SETSEC === 'email') {
    var E = D.email;
    h += '<h2>מייל והתראות</h2><p class="sub">דוח יומי על מה שנכנס, והתראה כשמשהו לא עובד.</p>' +
      '<div class="row-set" style="display:block"><div class="t">כתובת למשלוח</div><div class="d">אפשר כמה כתובות, מופרדות בפסיק</div>' +
      '<input class="tin" dir="ltr" style="margin-top:8px" value="' + esc(E.to || '') + '" placeholder="name@gmail.com" oninput="SETDRAFT.email.to=this.value;markDirty()"></div>' +
      rowSet('דוח יומי', 'נשלח רק כשיש עדכונים חדשים.', sw('em_daily', E.daily !== false, 'SETDRAFT.email.daily=this.checked;drawSettings()')) +
      rowSet('שעת הדוח', '', '<select class="btn" onchange="SETDRAFT.email.hour=Number(this.value);markDirty()">' + Array.apply(null, Array(24)).map(function (x, i) {
        return '<option value="' + i + '"' + (Number(E.hour) === i ? ' selected' : '') + '>' + (i < 10 ? '0' : '') + i + ':00</option>'; }).join('') + '</select>') +
      rowSet('התראות על תקלות', 'למשל כשההקלטות לא מועתקות, שיחה נכשלה, או שהיחידות כמעט נגמרו. ומייל נוסף כשזה חוזר לעבוד.',
             sw('em_alerts', E.alerts !== false, 'SETDRAFT.email.alerts=this.checked;drawSettings()')) +
      rowSet('מייל ניסיון', 'נשלח לכתובת השמורה (אם שיניתם - קודם לשמור).', '<button class="btn" onclick="testEmail()">✉ שליחה</button>') +
      rowSet('מייל סטטוס עכשיו', 'בודק את כל החלקים האוטומטיים (ימות, יחידות, העתקת ההקלטות, דוח יומי, גיבוי, תמלול, תקלות) ושולח את התוצאה למייל.',
             '<button class="btn done" onclick="showStatus(true)">🩺 בדיקה ושליחה</button>');
  } else if (SETSEC === 'worker') {
    h += workerPane();
  } else if (SETSEC === 'special') {
    var sp = D.special;
    sp.close = sp.close || {};
    h += '<h2>הודעה מיוחדת</h2><p class="sub">למשל לפני חג: הודעה שנשמעת אחרי ברכת הפתיחה בימים שבוחרים, ואפשר לסגור זמנית חלק מהאפשרויות.</p>' +
      (SET.specialNow ? '<div class="hint" style="background:#fff4e6;color:#b35c00">● ההודעה פעילה עכשיו</div>' : '') +
      rowSet('הפעלה', 'כשכבוי - אין שום שינוי בשיחה.', sw('sp_on', sp.on, 'SETDRAFT.special.on=this.checked;drawSettings()')) +
      rowSet('מתאריך', 'ריק = מהיום', '<input type="date" class="datein" value="' + esc(sp.from || '') + '" onchange="SETDRAFT.special.from=this.value;markDirty()">') +
      rowSet('עד תאריך (כולל)', 'ריק = עד שמכבים', '<input type="date" class="datein" value="' + esc(sp.to || '') + '" onchange="SETDRAFT.special.to=this.value;markDirty()">') +
      '<div class="row-set" style="display:block"><div class="t">הנוסח</div><div class="d">למשל: לקראת חג הפסח, המענה הטלפוני לגמ"חים סגור עד אחרי החג</div>' +
      '<textarea class="tin" style="margin-top:8px;min-height:70px" oninput="SETDRAFT.special.text=this.value;markDirty()">' + esc(sp.text || '') + '</textarea></div>' +
      SET.menuDefs.map(function (m) {
        return rowSet('לסגור זמנית: ' + esc(m.label), D.menu[m.kind] === false ? 'האפשרות כבויה ממילא בתפריט' : 'בזמן ההודעה האפשרות לא תוצע',
                      sw('spc_' + m.kind, !!sp.close[m.kind], 'SETDRAFT.special.close[\\'' + m.kind + '\\']=this.checked;drawSettings()'));
      }).join('') +
      '<div class="hint">אם כל האפשרויות סגורות - המתקשר שומע את ברכת הפתיחה ואת ההודעה, והשיחה מסתיימת.</div>';

  } else if (SETSEC === 'backup') {
    var b = s.backupInfo;
    h += '<h2>גיבוי</h2><p class="sub">עותק מלא של הגיליון (כולל הקוד) נשמר בתיקייה "גיבויים - מערכת עדכונים" בדרייב. נשמרים 8 העותקים האחרונים.</p>' +
      rowSet('גיבוי שבועי אוטומטי', 'כל יום ראשון בלילה.', sw('st_backup', D.backup, 'SETDRAFT.backup=this.checked;drawSettings()')) +
      rowSet('הגיבוי האחרון', b ? new Date(b.at).toLocaleString('he-IL') + ' · <a href="' + esc(b.folder) + '" target="_blank">פתיחת תיקיית הגיבויים</a>' : 'עדיין לא נעשה גיבוי',
             '<button class="btn done" id="bkBtn" onclick="backupNow()">💾 גיבוי עכשיו</button>') +
      '<div class="hint">לשחזור: פותחים את העותק מתיקיית הגיבויים ומעתיקים ממנו את מה שצריך, או ממשיכים לעבוד ישר מהעותק.</div>';
  } else if (SETSEC === 'texts') {
    var groups = [], by = {};
    groupKeys('texts').forEach(function (d) { if (!by[d.group]) { by[d.group] = []; groups.push(d.group); } by[d.group].push(d); });
    h += '<h2>נוסחים בטלפון</h2><p class="sub">מה המערכת אומרת. נקודה = הפסקה קצרה. שדה שנמחק חוזר לנוסח המקורי. ניקוד עוזר לקריין להגות נכון.</p>' +
      '<div class="search" style="margin-bottom:12px"><input id="txq" placeholder="חיפוש נוסח" value="' + esc(TXQ) + '" oninput="TXQ=this.value;filterTexts()"></div>';
    groups.forEach(function (g) {
      var n = by[g].filter(function (d) { return D.texts[d.key] !== d.def; }).length;
      h += '<details class="grp"' + (TXOPEN[g] || TXQ ? ' open' : '') + ' ontoggle="TXOPEN[\\'' + g.replace(/'/g, '') + '\\']=this.open"><summary>' + esc(g) +
        '<span class="c">' + by[g].length + ' נוסחים' + (n ? ' · ' + n + ' נערכו' : '') + '</span></summary><div class="in">' +
        by[g].map(textItem).join('') + '</div></details>';
    });
  } else if (SETSEC === 'streets') {
    h += '<h2>הגיית רחובות</h2><p class="sub">כל שורה: שם הרחוב = איך הקריין יגיד אותו. משמש רק להקראה - בגיליון הרחוב נשמר בכתיב הרגיל.</p>' +
      groupKeys('streets').map(textItem).join('');
  }
  if (SETSEC !== 'worker') h += '<div class="savebar acts"><button class="btn done" onclick="saveSettings()">💾 שמירה</button>' +
       '<button class="btn" onclick="SETDRAFT=draftFrom(SET);drawSettings()">ביטול שינויים</button>' +
       '<span class="dirty" id="dirtyMark">' + (setDirty() ? '● יש שינויים שלא נשמרו' : '') + '</span></div>';
  h += '</div></div>';
  document.getElementById('settings').innerHTML = h;
  if (SETSEC === 'texts') filterTexts();
}
var TXQ = '', TXOPEN = {};
function textItem(d) {
  var v = SETDRAFT.texts[d.key];
  return '<div class="item" data-k="' + esc(d.label + ' ' + v) + '"><label><span>' + esc(d.label) + '</span>' +
    '<button class="mini" onclick="resetText(\\'' + d.key + '\\')">↺ לנוסח המקורי</button></label>' +
    '<textarea id="tx_' + d.key + '" oninput="SETDRAFT.texts[\\'' + d.key + '\\']=this.value;markText(\\'' + d.key + '\\')"' + (v !== d.def ? ' class="changed"' : '') +
    (d.big ? ' style="min-height:380px;font-size:15px;line-height:1.7"' : '') + '>' + esc(v) + '</textarea></div>';
}
function filterTexts() {
  var q = TXQ.trim();
  [].forEach.call(document.querySelectorAll('.grp'), function (g) {
    var any = false;
    [].forEach.call(g.querySelectorAll('.item'), function (it) {
      var ok = !q || it.getAttribute('data-k').indexOf(q) >= 0;
      it.style.display = ok ? '' : 'none'; if (ok) any = true;
    });
    g.style.display = any ? '' : 'none';
    if (q && any) g.open = true;
  });
}
function markDirty() {
  var m = document.getElementById('dirtyMark'); if (m) m.textContent = setDirty() ? '● יש שינויים שלא נשמרו' : '';
  var n = document.getElementById('setnav'); if (n) n.innerHTML = navHtml();
}
function defOf(key) { for (var i = 0; i < SET.defs.length; i++) if (SET.defs[i].key === key) return SET.defs[i].def; return ''; }
function markText(key) {
  var el = document.getElementById('tx_' + key);
  el.classList.toggle('changed', el.value.trim() !== defOf(key));
  markDirty();
}
function resetText(key) { SETDRAFT.texts[key] = defOf(key); document.getElementById('tx_' + key).value = defOf(key); markText(key); }
function saveSettings() {
  var D = SETDRAFT, texts = {}, any = false;
  SET.defs.forEach(function (d) { var v = String(D.texts[d.key] || '').trim(); if (v && v !== d.def) texts[d.key] = v; });
  SET.menuDefs.forEach(function (m) { if (D.menu[m.kind] !== false) any = true; });
  if (!any) { toast('צריך להשאיר לפחות אפשרות אחת בתפריט'); SETSEC = 'general'; drawSettings(); return; }
  call('adminSaveSettings', [{ texts: texts, menu: D.menu, email: D.email, stt: D.stt, minUnits: Number(D.minUnits),
                               known: D.known, backup: D.backup, special: D.special, autoList: D.autoList }], function (s) {
    SET = s; SETDRAFT = draftFrom(s); drawSettings(); loadUnits(); toast('נשמר. השינויים יישמעו מהשיחה הבאה');
  });
}
// ---- השרת המהיר (Cloudflare): כתובת, סיסמה משותפת, חיבור וסנכרון
var WK = null;
function workerPane() {
  if (!WK) { call('adminWorkerGet', [], function (w) { WK = w; if (SETSEC === 'worker') drawSettings(); }); return '<div class="loading"><span class="spin"></span>טוען…</div>'; }
  var hl = WK.health, st = '';
  if (WK.error) st = '<div class="hint" style="background:var(--badbg);color:var(--bad)">❌ ' + esc(WK.error) + '</div>';
  else if (hl) st = '<div class="hint" style="background:' + (hl.synced && hl.knownAt ? 'var(--okbg);color:var(--ok)' : '#fff4e6;color:#b35c00') + '">' +
    (hl.synced && hl.knownAt ? '✅ השרת מחובר ומסונכרן' : '⚠️ השרת מחובר אבל עוד לא סונכרן - ללחוץ "חיבור וסנכרון"') +
    ' · גרסה ' + esc(hl.version) + ' · ממתינים לשמירה בגיליון: ' + hl.outbox +
    (!hl.token ? ' · ❌ בשרת חסר SYNC_TOKEN' : '') + (!hl.gas ? ' · ❌ בשרת חסר GAS_URL' : '') +
    (hl.lastError ? '<br>תקלה אחרונה: ' + esc(hl.lastError) : '') + '</div>';
  var copyRow = function (t, d, v) {
    return '<div class="row-set" style="display:block"><div class="t">' + t + '</div><div class="d">' + d + '</div>' +
      '<div style="display:flex;gap:8px;margin-top:8px"><input class="tin" dir="ltr" readonly value="' + esc(v) + '" onclick="this.select()">' +
      '<button class="btn" onclick="copyText(' + esc(JSON.stringify(v)) + ')">📋 העתקה</button></div></div>';
  };
  return '<h2>שרת מהיר</h2><p class="sub">השיחות רצות בשרת של Cloudflare (מהיר בהרבה מגוגל), וכל עדכון נשמר כאן בגיליון כרגיל. ההגדרות, הרחובות ורשימת "תושב רשום" נשלחים אליו לבד.</p>' + st +
    copyRow('1. סיסמה משותפת', 'להעתיק לשרת ב-Cloudflare: Settings ← Variables and Secrets ← Add ← סוג Secret, שם SYNC_TOKEN', WK.token) +
    copyRow('2. כתובת הגיליון', 'להעתיק לשרת ב-Cloudflare: אותו מקום, סוג Text, שם GAS_URL', WK.gasUrl) +
    '<div class="row-set" style="display:block"><div class="t">3. כתובת השרת ב-Cloudflare</div><div class="d">למשל https://ivr.שם-החשבון.workers.dev (מופיעה בעמוד של השרת ב-Cloudflare)</div>' +
    '<div style="display:flex;gap:8px;margin-top:8px"><input class="tin" dir="ltr" id="wkUrl" value="' + esc(WK.url) + '" placeholder="https://ivr.....workers.dev">' +
    '<button class="btn done" id="wkGo" onclick="workerConnect()">⚡ חיבור וסנכרון</button></div></div>' +
    (WK.url ? copyRow('4. הכתובת לימות', 'בהגדרות השלוחה בימות (api_link) - במקום הכתובת של גוגל. כדאי לנסות קודם בשלוחת ניסיון', WK.url + '/?key=' + WK.key) : '');
}
function copyText(t) {
  var ta = document.createElement('textarea'); ta.value = t; document.body.appendChild(ta); ta.select();
  var ok = false; try { ok = document.execCommand('copy'); } catch (e) {}
  ta.remove();
  if (!ok && navigator.clipboard) navigator.clipboard.writeText(t).then(function () { toast('הועתק'); }); else toast(ok ? 'הועתק' : 'לא הצליח להעתיק - לסמן ולהעתיק ידנית');
}
function workerConnect() {
  var b = document.getElementById('wkGo'), url = document.getElementById('wkUrl').value.trim();
  b.disabled = true; b.innerHTML = '<span class="spin" style="width:14px;height:14px;border-width:2px"></span>מתחבר…';
  call('adminWorkerConnect', [url], function (w) { WK = w; drawSettings(); toast(w.error ? 'יש בעיה - הפרטים בעמוד' : 'השרת המהיר מחובר ומסונכרן'); },
       function () { b.disabled = false; b.innerHTML = '⚡ חיבור וסנכרון'; });
}
function testEmail() {
  toast('שולח…');
  call('adminTestEmail', [], function (to) { toast('נשלח מייל ניסיון אל ' + to); });
}
function backupNow() {
  var b = document.getElementById('bkBtn');
  b.disabled = true; b.innerHTML = '<span class="spin" style="width:14px;height:14px;border-width:2px"></span>מגבה…';
  call('adminBackupNow', [], function (info) { SET.backupInfo = info; drawSettings(); toast('הגיבוי נשמר'); },
       function () { b.disabled = false; b.innerHTML = '💾 גיבוי עכשיו'; });
}
function undoneText(u, k) {
  if (!u || !(u.removed || u.restored || u.missing)) return '';
  if (k === 'reg') LDATA.res = null; else LDATA.glist = null;
  var where = k === 'reg' ? 'מהתושבים הקיימים' : 'מהגמ"חים הקיימים';
  return ' · ' + (u.removed ? u.removed + ' הוסרו ' + where + ' ' : '') + (u.restored ? u.restored + ' הוחזרו לפרטים הקודמים ' : '') +
    (u.missing ? '(' + u.missing + ' נערכו בינתיים ברשימה - לא שונו)' : '');
}
function movedText(m, k) {
  if (!m || !(m.added || m.updated)) return '';
  if (k === 'reg') LDATA.res = null; else LDATA.glist = null;
  var where = k === 'reg' ? 'בתושבים הקיימים' : 'בגמ"חים הקיימים';
  return ' · ' + (m.added ? m.added + ' נוספו ' : '') + (m.updated ? m.updated + ' עודכנו ' : '') + where;
}

// ---- רשימות קיימות: תושבים / גמ"חים (הוספה ידנית, עריכה, מחיקה, העלאה מקובץ, חיפוש)
var LDATA = {}, LQ = '', LSHOWN = 100, LEDIT = null, LIMP = false, lbusy = {};
var LF = {
  res: [['first', 'שם פרטי'], ['wife', 'שם האישה'], ['last', 'שם משפחה'], ['street', 'רחוב'], ['house', 'מס\\' בית'], ['phone', 'טלפון'], ['phone2', 'טלפון נוסף']],
  glist: [['family', 'שם משפחה'], ['street', 'רחוב'], ['house', 'מס\\' בית'], ['gtype', 'סוג הגמ"ח'], ['phone', 'טלפון'], ['phone2', 'טלפון נוסף']]
};
var LNAME = { res: 'תושבים', glist: 'גמ"חים' };
var GL = null;                                     // תוצאות החיפוש הכללי ברשימות הקיימות
function toObjs(res) {                             // מערכים מהשרת -> אובייקטים
  return res.rows.map(function (a) {
    var o = { row: a[0], id: a[1] };
    res.keys.forEach(function (k, j) { o[k] = a[j + 2]; });
    return o;
  });
}
// הרשימה נטענת בדפים של 100 (החדשים קודם). החיפוש נעשה בשרת - כך גם 50,000 תושבים נטענים מהר
function loadList(kind, manual, more) {
  if (more && fullReady(kind)) { localPage(kind, true); drawListRows(); return; }
  var q = LQ.trim(), cur = LDATA[kind], key = kind + '|' + q + '|' + (more ? cur.rows.length : 0);
  if (lbusy[kind] === key) return;
  lbusy[kind] = key;
  call('adminListData', [kind, q, more && cur ? cur.rows.length : 0, 100], function (res) {
    if (lbusy[kind] !== key) return;                 // בינתיים הוקלד חיפוש אחר
    lbusy[kind] = false;
    res.rows = toObjs(res);
    if (more && cur && cur.q === res.q) { cur.rows = cur.rows.concat(res.rows); cur.matched = res.matched; cur.total = res.total; }
    else { if (!res.streets && cur) res.streets = cur.streets; LDATA[kind] = res; }
    if (res.streets) document.getElementById('streetsDL').innerHTML = res.streets.map(function (x) { return '<option value="' + esc(x) + '">'; }).join('');
    if (KIND === kind) { if (more) drawListRows(); else drawList(); if (manual) toast('עודכן'); }
    renderTabs();
    ensureFull(kind);
  }, function () { lbusy[kind] = false; });
}
function listSearch(v) {
  LQ = v; clearTimeout(listSearch._t);
  if (fullReady(KIND)) { localPage(KIND, false); drawListRows(); drawListInfo(); return; }   // מיידי - מהעותק שבדפדפן
  var el = document.getElementById('ltable');
  if (el) el.style.opacity = .5;
  listSearch._t = setTimeout(function () { loadList(KIND); }, 350);
}
// ---- עותק מלא של הרשימה בדפדפן: נטען ברקע פעם אחת (ונשמר בדפדפן לפעם הבאה), ואז חיפוש ודפדוף בלי לחכות לשרת
var LFULL = {}, lfullBusy = {};
function lstamp(d) { return (d && d.info && d.info.last ? d.info.last.at : 0) + '|' + (d ? d.total : 0); }
function fullReady(k) { return !!(LFULL[k] && LDATA[k] && LFULL[k].stamp === lstamp(LDATA[k])); }
// העותק המלא נטען בחלקים של 2000 שורות (כמה בקשות במקביל) - מהיר ובטוח יותר מבקשה אחת ענקית
function ensureFull(k) {
  var d = LDATA[k]; if (!d || fullReady(k) || lfullBusy[k]) return;
  var stamp = lstamp(d);
  try {                                                 // קודם מהדפדפן (אם הרשימה לא השתנתה מאז)
    var saved = JSON.parse(localStorage.getItem('lfull_' + k) || 'null');
    if (saved && saved.stamp === stamp) { LFULL[k] = { stamp: stamp, rows: toObjs(saved) }; fullDone(k); return; }
  } catch (e) {}
  // בזה אחר זה (לא במקביל), וכל חלק קורא מהגיליון רק את השורות שלו - כדי לא להעמיס על גוגל
  var size = 2500, parts = Math.max(Math.ceil(d.total / size), 1), rows = [], keys = null, i = 0, tries = 0;
  lfullBusy[k] = { done: 0, parts: parts };
  fullProgress(k);
  var ask = function () {
    call('adminListData', [k, '', i * size, size], function (res) {
      keys = res.keys; rows = rows.concat(res.rows); i++; tries = 0;
      lfullBusy[k].done = i; fullProgress(k);
      if (i < parts) return setTimeout(ask, 200);
      lfullBusy[k] = false;
      LFULL[k] = { stamp: stamp, rows: toObjs({ keys: keys, rows: rows }) };
      try { localStorage.setItem('lfull_' + k, JSON.stringify({ stamp: stamp, keys: keys, rows: rows })); } catch (e) {}
      fullDone(k);
    }, function () { if (++tries < 3) setTimeout(ask, 3000); else { lfullBusy[k] = false; fullProgress(k); } });
  };
  ask();
}
function fullProgress(k) {
  var el = document.getElementById('lfast'); if (!el || KIND !== k) return;
  var b = lfullBusy[k];
  el.innerHTML = b ? ' · <span class="spin" style="width:11px;height:11px;border-width:2px"></span> מכין חיפוש מהיר… ' + Math.round(100 * b.done / b.parts) + '%' :
                 (LFULL[k] ? ' · ⚡ חיפוש מהיר מוכן' : '');
}
function fullDone(k) {
  fullProgress(k);
  if (KIND === k && LQ.trim()) listSearch(LQ);           // אם כבר מחפשים - מעדכנים מיד
  if (GQ) gsearch();
}
function swords(q) {
  return snorm(q).trim().split(' ').filter(function (w) { return w && w !== 'משפחת' && !/^\\d+$/.test(w) || /^\\d{1,3}$/.test(w); });
}
function snorm(t) { return ' ' + String(t || '').replace(/["'״׳\`]/g, '').replace(/[-–,.()]/g, ' ').replace(/\\s+/g, ' ').trim() + ' '; }
// כל המילים צריכות להופיע, בכל סדר. "ולאה" מוצא גם "לאה". מספר של 4 ספרות ומעלה - מחפש בטלפונים
function lmatch(r, k, words, qd) {
  if (r._s == null) r._s = snorm(searchText(r, k));
  if (words.length && words.every(function (w) { return r._s.indexOf(w) >= 0 || (w.length > 2 && w.charAt(0) === 'ו' && r._s.indexOf(w.slice(1)) >= 0); })) return true;
  return qd.length >= 4 && ((r.phone || '') + ' ' + (r.phone2 || '')).indexOf(qd) >= 0;
}
function localPage(k, more) {
  var q = LQ.trim(), words = swords(q), qd = q.replace(/\\D/g, ''), d = LDATA[k];
  var all = q ? LFULL[k].rows.filter(function (r) { return lmatch(r, k, words, qd); }) : LFULL[k].rows;
  var shown = more && d.q === q ? d.rows.length + 100 : 100;
  LDATA[k] = { keys: d.keys, rows: all.slice(0, shown), total: d.total, matched: all.length, q: q, info: d.info, streets: d.streets };
}
function drawListInfo() {
  var el = document.getElementById('linfo'), d = LDATA[KIND];
  if (el && d) el.innerHTML = d.total + ' ' + LNAME[KIND] + ' ברשימה' + (d.q ? ' · נמצאו ' + d.matched + ' עבור "' + esc(d.q) + '"' : '');
}
function drawList() {
  var k = KIND, box = document.getElementById('listview'), d = LDATA[k];
  if (!d) { box.innerHTML = '<div class="loading"><span class="spin"></span>טוען…</div>'; return; }
  var h = '<div class="exp" style="margin-bottom:12px"><div class="bar" style="margin:0">' +
    '<div class="search"><input id="lq" placeholder="' + esc('חיפוש ב' + LNAME[k] + ' (שם, רחוב, טלפון)') + '" value="' + esc(LQ) + '" oninput="listSearch(this.value)"></div>' +
    '<button class="btn done" onclick="LEDIT=\\'new\\';LIMP=false;drawList()">➕ הוספה ידנית</button>' +
    '<button class="btn" onclick="LIMP=!LIMP;LEDIT=null;RES=null;drawList()">📥 העלאה מקובץ אקסל</button>' +
    (k === 'res' ? '<button class="btn" id="dupBtn" onclick="resDups()" title="משווה את עדכוני הכתובת שלא טופלו לרשימה">🔍 בדיקת כפילויות</button>' : '') +
    (d.info.count ? '<a class="btn" style="text-decoration:none" href="' + esc(d.info.sheetUrl) + '" target="_blank">📄 בגיליון</a>' : '') +
    '<button class="btn" id="mvBtn" onclick="moveAllDone()" title="מעביר לכאן את כל מה שסומן טופל עד היום">⤵ העברת כל מה שכבר טופל</button>' +
    '</div><div style="color:var(--muted);font-size:13px;margin-top:8px"><span id="linfo">' + d.total + ' ' + LNAME[k] + ' ברשימה' + (d.q ? ' · נמצאו ' + d.matched + ' עבור "' + esc(d.q) + '"' : '') + '</span><span id="lfast"></span>' +
    (d.info.last ? ' · עודכנה לאחרונה ' + new Date(d.info.last.at).toLocaleString('he-IL') : '') +
    ' · ' + (k === 'res' ? 'עדכון כתובת' : 'גמ"ח') + ' שמסומן "טופל" נכנס לכאן לבד</div></div>';
  if (LIMP) h += '<div class="exp" style="margin-bottom:12px">' + importPane() + '</div>';
  h += '<div id="ltable"></div>';
  box.innerHTML = h;
  drawListRows();
  fullProgress(k);
}
function lform(r) {
  return '<div class="edit" style="grid-template-columns:repeat(auto-fit,minmax(130px,1fr))">' + LF[KIND].map(function (f) {
    return '<label>' + f[1] + '<input id="lf_' + f[0] + '" value="' + esc(r ? r[f[0]] : '') + '"' + (f[0] === 'street' ? ' list="streetsDL"' : '') +
      (/phone/.test(f[0]) ? ' dir="ltr" inputmode="tel"' : '') + '></label>';
  }).join('') + '</div><div class="acts"><button class="btn done" onclick="lsave(' + (r ? r.row : 0) + ')">💾 שמירה</button><button class="btn" onclick="LEDIT=null;drawListRows()">ביטול</button></div>';
}
function drawListRows() {
  var k = KIND, d = LDATA[k], el = document.getElementById('ltable');
  if (!d || !el) return;
  el.style.opacity = 1;
  var q = d.q, list = d.rows;
  var h = '';
  if (LEDIT === 'new') h += '<div class="card"><div class="stripe" style="background:var(--ok)"></div><div class="body"><b>➕ ' + (k === 'res' ? 'תושב חדש' : 'גמ"ח חדש') + '</b>' + lform(null) + '</div></div>';
  if (!list.length) { el.innerHTML = h + '<div class="empty">' + (q ? 'לא נמצאו ' + LNAME[k] : 'הרשימה ריקה. אפשר להוסיף ידנית או להעלות קובץ אקסל') + '</div>'; return; }
  h += '<div class="exp" style="padding:6px 10px;overflow-x:auto"><table class="mk ltab"><tr>' + LF[k].map(function (f) { return '<th>' + f[1] + '</th>'; }).join('') +
    '<th>מקור</th><th>עודכן</th><th></th></tr>' + list.slice(0, LSHOWN).map(function (r) {
      if (LEDIT === r.row) return '<tr><td colspan="' + (LF[k].length + 3) + '">' + lform(r) + '</td></tr>';
      return '<tr>' + LF[k].map(function (f) {
        var v = r[f[0]];
        return '<td' + (/phone/.test(f[0]) ? ' dir="ltr" style="text-align:right"' : '') + '>' + (/phone/.test(f[0]) && v ? '<a href="tel:' + esc(v) + '" style="color:inherit">' + esc(v) + '</a>' : esc(v)) + '</td>';
      }).join('') + '<td><span class="pill" style="background:#f1f3f5;color:var(--muted)">' + esc(r.source || '—') + '</span></td>' +
        '<td style="color:var(--muted);font-size:12px;white-space:nowrap">' + esc(r.updated) + '</td>' +
        '<td style="white-space:nowrap"><button class="btn" onclick="LEDIT=' + r.row + ';drawListRows()">✎</button> <button class="btn del" onclick="ldel(' + r.row + ')">🗑</button></td></tr>';
    }).join('') + '</table></div>';
  if (d.matched > list.length) h += '<div class="more"><button class="btn" onclick="this.disabled=true;this.textContent=\\'טוען…\\';loadList(KIND,false,true)">הצגת עוד (' + (d.matched - list.length) + ')</button></div>';
  el.innerHTML = h;
}
function moveAllDone() {
  var k = KIND, b = document.getElementById('mvBtn');
  b.disabled = true; b.innerHTML = '<span class="spin" style="width:14px;height:14px;border-width:2px"></span>מעביר…';
  call('adminMoveAllDone', [k === 'res' ? 'reg' : 'gemach'], function (m) {
    toast(m && (m.added || m.updated) ? m.added + ' נוספו, ' + m.updated + ' עודכנו' : 'אין מה להעביר - הכל כבר ברשימה');
    loadList(k);
  }, function () { b.disabled = false; b.innerHTML = '⤵ העברת כל מה שכבר טופל'; });
}
function lfind(row) { var r = null; LDATA[KIND].rows.forEach(function (x) { if (x.row === row) r = x; }); return r; }
function lsave(row) {
  var k = KIND, r = row ? lfind(row) : null, f = {};
  LF[k].forEach(function (x) { f[x[0]] = document.getElementById('lf_' + x[0]).value.trim(); });
  call('adminListSave', [k, row, r ? r.id : '', f], function (o) {
    if (r) { Object.keys(o).forEach(function (x) { r[x] = o[x]; }); r._s = null; } else { LDATA[k].rows.unshift(o); LDATA[k].total++; LDATA[k].matched++; if (LFULL[k]) LFULL[k].rows.unshift(o); }
    LEDIT = null; drawListRows(); renderTabs();
    toast(r ? 'נשמר' : (k === 'res' ? 'התושב נוסף' : 'הגמ"ח נוסף'));
  });
}
function ldel(row) {
  var k = KIND, r = lfind(row);
  confirmBox('למחוק את ' + title(r, k) + '?', 'השורה תימחק מהלשונית "' + (k === 'res' ? 'תושבים קיימים' : 'גמ"חים קיימים') + '".', 'כן, למחוק', function () {
    call('adminListDelete', [k, [{ row: row, id: r.id }]], function () { toast('נמחק'); loadList(k); });
  });
}

// ---- העלאת קובץ אקסל / CSV (נקרא כאן בדפדפן, ונשלח לגיליון בקבוצות)
var RES = null, RESFILE = null, RESMAP = {};
var PH1 = /טל|נייד|פלאפון|phone/i, PH2 = /טל.*2|נוסף|נייד/;
var RF = {
  res: [['first', 'שם פרטי', /שם\\s*פרטי|^פרטי|שם\\s*הבעל|^שם\\s*האב/], ['wife', 'שם האישה', /אש[הת]|אישה|רעיה|שם\\s*האם/],
        ['last', 'שם משפחה', /משפחה/], ['full', 'שם מלא (אם השם בעמודה אחת)', /שם\\s*מלא|^שם$|^שמות$/],
        ['street', 'רחוב', /רחוב/], ['house', 'מספר בית', /מס.*בית|מספר\\s*בית|^בית$|^מס'?$/],
        ['addr', 'כתובת מלאה (רחוב ומספר בעמודה אחת)', /כתובת/], ['phone', 'טלפון', PH1], ['phone2', 'טלפון נוסף', PH2]],
  glist: [['family', 'שם משפחה', /משפחה|^שם$|שם\\s*מלא|^שמות$/], ['street', 'רחוב', /רחוב/], ['house', 'מספר בית', /מס.*בית|מספר\\s*בית|^בית$|^מס'?$/],
          ['addr', 'כתובת מלאה (רחוב ומספר בעמודה אחת)', /כתובת/], ['gtype', 'סוג הגמ"ח', /סוג|גמ"?ח|תחום|תיאור|פריט/],
          ['phone', 'טלפון', PH1], ['phone2', 'טלפון נוסף', PH2]]
};
function importPane() {
  var F = RF[KIND], h = '<h3 style="margin:0 0 6px">📥 העלאה מקובץ</h3>';
  if (!RES) {
    return h + '<div class="d" style="color:var(--muted);font-size:13px">אקסל (xlsx) או CSV. השורה הראשונה - כותרות העמודות. אפשר אלפי שורות.</div>' +
      '<input type="file" accept=".xlsx,.csv,.txt" style="margin-top:10px" onchange="readResFile(this.files[0])">';
  }
  var opts = function (sel) {
    return '<option value="-1">—</option>' + RES.head.map(function (x, i) { return '<option value="' + i + '"' + (i === sel ? ' selected' : '') + '>' + esc(x || ('עמודה ' + (i + 1))) + '</option>'; }).join('');
  };
  h += '<div class="t" style="font-weight:600">📄 ' + esc(RESFILE) + ' - ' + RES.rows.length + ' שורות</div>' +
    '<div style="color:var(--muted);font-size:13px">בחרו איזו עמודה בקובץ מתאימה לכל שדה (רוב השדות נבחרו לבד לפי הכותרות):</div>' +
    '<table class="mk">' + F.map(function (f) {
      return '<tr><td>' + f[1] + '</td><td><select onchange="RESMAP.' + f[0] + '=Number(this.value);drawList()">' + opts(RESMAP[f[0]]) + '</select></td></tr>';
    }).join('') + '</table>';
  var sample = RES.rows.slice(0, 4).map(resObj);
  h += '<div class="exp-prev"><table><tr>' + F.map(function (f) { return '<th>' + f[1].replace(/ \\(.*/, '') + '</th>'; }).join('') + '</tr>' +
    sample.map(function (o) { return '<tr>' + F.map(function (f) { return '<td>' + esc(o[f[0]]) + '</td>'; }).join('') + '</tr>'; }).join('') +
    '</table><div style="color:var(--muted);margin-top:6px">דוגמה מ-4 השורות הראשונות</div></div>';
  h += rowSet('מה לעשות עם הרשימה הקודמת', '', '<select class="btn" id="resMode"><option value="0">להוסיף לה את החדשים</option><option value="1">להחליף אותה ברשימה החדשה</option></select>') +
    '<div class="acts" style="margin-top:12px"><button class="btn done" id="resGo" onclick="uploadRes()">⬆ העלאה לגיליון</button><button class="btn" onclick="RES=null;drawList()">ביטול</button>' +
    '<span id="resProg" class="note" style="display:none"></span></div>';
  return h;
}
function resObj(r) {
  var o = {};
  RF[KIND].forEach(function (f) { var i = RESMAP[f[0]]; o[f[0]] = i >= 0 ? String(r[i] == null ? '' : r[i]).trim() : ''; });
  return o;
}
function autoMap(head) {
  RESMAP = {}; var used = {};
  RF[KIND].forEach(function (f) {
    RESMAP[f[0]] = -1;
    for (var i = 0; i < head.length; i++) if (!used[i] && f[2].test(String(head[i] || '').trim())) { RESMAP[f[0]] = i; used[i] = 1; break; }
  });
  if (RESMAP.last >= 0 && RESMAP.full >= 0) RESMAP.full = -1;
}
function readResFile(file) {
  if (!file) return;
  RESFILE = file.name;
  toast('קורא את הקובץ…');
  var done = function (table) {
    table = table.filter(function (r) { return r.some(function (c) { return String(c || '').trim(); }); });
    var hi = 0; while (hi < table.length - 1 && table[hi].filter(function (c) { return String(c || '').trim(); }).length < 2) hi++;
    if (table.length < hi + 2) { toast('לא נמצאו שורות בקובץ'); return; }
    RES = { head: table[hi].map(function (c) { return String(c || '').trim(); }), rows: table.slice(hi + 1) };
    autoMap(RES.head);
    drawList();
  };
  var fail = function (e) { toast('לא הצלחתי לקרוא את הקובץ: ' + (e && e.message ? e.message : e)); };
  if (/\\.xlsx$/i.test(file.name)) file.arrayBuffer().then(readXlsx).then(done).catch(fail);
  else file.arrayBuffer().then(function (buf) {
    var t = new TextDecoder('utf-8').decode(buf);
    if (t.indexOf('\\uFFFD') >= 0) t = new TextDecoder('windows-1255').decode(buf);       // CSV מאקסל ישן בעברית
    done(parseCsv(t.replace(/^﻿/, '')));
  }).catch(fail);
}
function parseCsv(t) {
  var sep = (t.split('\\n')[0].match(/\\t/g) || []).length > (t.split('\\n')[0].match(/,/g) || []).length ? '\\t' : ',';
  var rows = [], row = [], cur = '', q = false;
  for (var i = 0; i < t.length; i++) {
    var ch = t[i];
    if (q) { if (ch === '"') { if (t[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += ch; }
    else if (ch === '"') q = true;
    else if (ch === sep) { row.push(cur); cur = ''; }
    else if (ch === '\\n' || ch === '\\r') { if (ch === '\\r' && t[i + 1] === '\\n') i++; row.push(cur); rows.push(row); row = []; cur = ''; }
    else cur += ch;
  }
  if (cur || row.length) { row.push(cur); rows.push(row); }
  return rows;
}
// קורא קובץ xlsx (שהוא בעצם zip של קבצי XML) - בלי ספריות חיצוניות
function readXlsx(buf) {
  var b = new Uint8Array(buf), dv = new DataView(buf), files = {};
  var e = b.length - 22; while (e >= 0 && dv.getUint32(e, true) !== 0x06054b50) e--;
  if (e < 0) throw new Error('הקובץ לא נראה כמו אקסל (xlsx)');
  var n = dv.getUint16(e + 10, true), p = dv.getUint32(e + 16, true);
  for (var k = 0; k < n; k++) {
    var method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true), nl = dv.getUint16(p + 28, true),
        xl = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true), off = dv.getUint32(p + 42, true);
    var name = new TextDecoder().decode(b.subarray(p + 46, p + 46 + nl));
    var ds = off + 30 + dv.getUint16(off + 26, true) + dv.getUint16(off + 28, true);
    files[name] = { method: method, data: b.subarray(ds, ds + csize) };
    p += 46 + nl + xl + cl;
  }
  var text = function (name) {
    var f = files[name]; if (!f) return Promise.resolve('');
    if (f.method === 0) return Promise.resolve(new TextDecoder().decode(f.data));
    return new Response(new Blob([f.data]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).text();
  };
  var sheetName = Object.keys(files).filter(function (x) { return /^xl\\/worksheets\\/sheet\\d+\\.xml$/.test(x); })
    .sort(function (a, c) { return parseInt(a.match(/\\d+/)) - parseInt(c.match(/\\d+/)); })[0];
  if (!sheetName) throw new Error('לא נמצא גיליון בקובץ');
  return Promise.all([text('xl/sharedStrings.xml'), text(sheetName)]).then(function (x) {
    var P = new DOMParser(), ss = [];
    if (x[0]) [].forEach.call(P.parseFromString(x[0], 'application/xml').getElementsByTagName('si'), function (si) {
      ss.push([].map.call(si.getElementsByTagName('t'), function (t) { return t.textContent; }).join(''));
    });
    var out = [];
    [].forEach.call(P.parseFromString(x[1], 'application/xml').getElementsByTagName('row'), function (row) {
      var r = [];
      [].forEach.call(row.getElementsByTagName('c'), function (c) {
        var ref = c.getAttribute('r') || '', col = 0, m = ref.match(/^[A-Z]+/);
        if (m) for (var i = 0; i < m[0].length; i++) col = col * 26 + m[0].charCodeAt(i) - 64;
        var t = c.getAttribute('t'), v = c.getElementsByTagName('v')[0], val = '';
        if (t === 's') val = v ? ss[Number(v.textContent)] || '' : '';
        else if (t === 'inlineStr') val = [].map.call(c.getElementsByTagName('t'), function (z) { return z.textContent; }).join('');
        else val = v ? v.textContent : '';
        r[(col || r.length + 1) - 1] = val;
      });
      for (var i = 0; i < r.length; i++) if (r[i] == null) r[i] = '';
      out.push(r);
    });
    return out;
  });
}
var RESUP = null;                                  // העלאה שנעצרה באמצע - ממשיכים מאותו מקום
function uploadRes() {
  var k = KIND, objs = RES.rows.map(resObj), replace = document.getElementById('resMode').value === '1';
  if (!RF[k].some(function (f) { return !/phone/.test(f[0]) && RESMAP[f[0]] >= 0; })) { toast('צריך לבחור לפחות עמודה של שם או כתובת'); return; }
  var size = 1000, parts = Math.ceil(objs.length / size);
  var resume = RESUP && RESUP.file === RESFILE && RESUP.kind === k && RESUP.parts === parts;
  var go = function () {
    var i = resume ? RESUP.i : 0, added = resume ? RESUP.added : 0, skipped = resume ? RESUP.skipped : 0, tries = 0;
    var btn = document.getElementById('resGo'), prog = document.getElementById('resProg');
    btn.disabled = true; prog.style.display = '';
    var next = function () {
      prog.innerHTML = '<span class="spin" style="width:14px;height:14px;border-width:2px"></span> מעלה… ' + Math.round(100 * i / parts) + '% (' + (i * size) + ' מתוך ' + objs.length + ')';
      call('adminImportList', [k, objs.slice(i * size, (i + 1) * size), replace && i === 0, i === 0, i === parts - 1], function (r) {
        added += r.added; skipped += r.skipped; i++; tries = 0;
        RESUP = { file: RESFILE, kind: k, parts: parts, i: i, added: added, skipped: skipped };
        if (i < parts) return next();
        RESUP = null; RES = null; LIMP = false; loadList(k);
        toast('הועלו ' + added + ' ' + LNAME[k] + (skipped ? ' (' + skipped + ' שורות ריקות דולגו)' : '') + '. סה"כ ברשימה: ' + r.total);
      }, function (e) {
        if (++tries < 3) return setTimeout(next, 3000);              // תקלה רגעית - מנסים שוב לבד
        RESUP = { file: RESFILE, kind: k, parts: parts, i: i, added: added, skipped: skipped };
        btn.disabled = false; btn.innerHTML = '⬆ המשך ההעלאה מ-' + (i * size);
        prog.textContent = 'ההעלאה נעצרה ב-' + (i * size) + ' מתוך ' + objs.length + ': ' + (e && e.message ? e.message : e) + '. לחיצה על הכפתור ממשיכה מאותו מקום.';
      });
    };
    next();
  };
  if (!resume && replace && LDATA[k] && LDATA[k].rows.length) confirmBox('להחליף את כל הרשימה?', 'כל ' + LDATA[k].rows.length + ' ה' + LNAME[k] + ' שברשימה עכשיו יימחקו (כולל מה שנוסף ידנית או מהעדכונים), ובמקומם ייכנסו השורות מהקובץ.', 'כן, להחליף', go);
  else go();
}
function resDups() {
  var b = document.getElementById('dupBtn');
  b.disabled = true; b.innerHTML = '<span class="spin" style="width:14px;height:14px;border-width:2px"></span>בודק…';
  call('adminResidentDups', [], function (r) {
    b.disabled = false; b.innerHTML = '🔍 בדיקת כפילויות';
    DATA.reg = null;
    confirmBox('בדיקת הכפילויות הסתיימה', r.same + ' עדכונים כבר קיימים ברשימה באותה כתובת (סומנו "לבדיקה"). ' + r.diff + ' עדכונים של תושבים מהרשימה בכתובת חדשה (נוספה הערה).', 'מעבר לעדכונים', function () { setKind('reg'); }, false);
  }, function () { b.disabled = false; b.innerHTML = '🔍 בדיקת כפילויות'; });
}

// ---- ייצוא: לעדכוני כתובת - אותן אפשרויות כמו בלשונית "לייצוא" בגיליון. לגמ"חים - אפשרויות משלהם
var EXPG = {
  names: ['משפחת לוי', 'לוי'],
  rows: ['תקינים וטופלו', 'רק מה שסומן טופל', 'כל הגמ"חים (חוץ מ"לא תקין")'],
  sort: ['לפי סוג הגמ"ח', 'לפי רחוב', 'לפי תאריך']
};
function expLists() {
  return KIND === 'gemach' ? { xName: EXPG.names, xAddr: EXP.addrs, xRows: EXPG.rows, xSort: EXPG.sort }
                           : { xName: EXP.names, xAddr: EXP.addrs, xRows: EXP.rows };
}
function fillExport() {
  var L = expLists();
  ['xName', 'xAddr', 'xRows', 'xSort'].forEach(function (id) {
    var el = document.getElementById(id), list = L[id] || [];
    el.innerHTML = list.map(function (o) { return '<option>' + esc(o) + '</option>'; }).join('');
    try { var saved = localStorage.getItem('exp_' + KIND + id); if (saved && list.indexOf(saved) >= 0) el.value = saved; } catch (e) {}
    el.onchange = function () { try { localStorage.setItem('exp_' + KIND + id, el.value); } catch (e) {} preview(); };
  });
  var g = KIND === 'gemach';
  document.getElementById('xSortBox').style.display = g ? '' : 'none';
  document.getElementById('xTitle').textContent = g ? 'ייצוא גמ"חים' : 'ייצוא רשימה';
  document.getElementById('xRowsLbl').textContent = g ? 'אילו גמ"חים' : 'אילו רישומים';
}
// בזמן ייצוא מוצג רק חלון הייצוא - שאר הדף מוסתר
function toggleExport() {
  var e = document.getElementById('exp'), open = e.style.display === 'none';
  if (open) fillExport();
  e.style.display = open ? 'block' : 'none';
  ['stats', 'bar', 'list', 'more', 'bulk'].forEach(function (id) { document.getElementById(id).style.display = open ? 'none' : ''; });
  document.getElementById('expBtn').innerHTML = open ? '✕ חזרה לרשימה' : '⬇ ייצוא';
  if (open) { preview(); window.scrollTo(0, 0); }
}
function expOpts() {
  var L = expLists(), v = function (id) { return Math.max(0, (L[id] || []).indexOf(document.getElementById(id).value)); };
  return { n: v('xName'), a: v('xAddr'), r: v('xRows'), s: v('xSort') };
}
function expHead(o) {
  var addr = o.a === 1 ? ['רחוב', 'מספר בית'] : ['כתובת'];
  if (KIND === 'gemach') return ['שם'].concat(addr, ['סוג הגמ"ח', 'טלפון']);
  var names = [['שם פרטי', 'שם האישה', 'שם משפחה'], ['שם'], ['שם'], ['שמות', 'שם משפחה']][o.n];
  return names.concat(addr, ['טלפון']);
}
function expAddr(r, o) {
  var both = (r.street + ' ' + r.house).trim();
  return o.a === 1 ? [r.street, r.house] : [o.a === 2 && r.street ? both + ', ' + EXP.city : both];
}
function expRows(o) {
  var list = rows.slice().reverse().filter(function (r) {
    if (o.r === 1) return r.done;
    if (o.r === 2) return KIND === 'gemach' ? r.status !== 'לא תקין' : !!(r.first || r.wife || r.last || r.street);
    return r.status === EXP.ok || r.done;
  });
  if (KIND === 'gemach') {
    if (o.s < 2) {
      var key = o.s === 0 ? function (r) { return (r.gtype || 'תתת') + '|' + r.family; }
                          : function (r) { return (r.street || 'תתת') + '|' + ('0000' + r.house).slice(-4); };
      list.sort(function (a, b) { return key(a).localeCompare(key(b), 'he'); });
    }
    return list.map(function (r) {
      return [o.n === 0 && r.family ? 'משפחת ' + r.family : r.family].concat(expAddr(r, o), [r.gtype, r.phone]);
    });
  }
  return list.map(function (r) {
    var pair = r.first && r.wife ? r.first + ' ו' + r.wife : (r.first || '') + (r.wife || '');
    var names = [[r.first, r.wife, r.last], [(pair + ' ' + r.last).trim()], [(r.last + ' ' + pair).trim()], [pair, r.last]][o.n];
    return names.concat(expAddr(r, o), [r.phone]);
  });
}
function preview() {
  var o = expOpts(), list = expRows(o);
  document.getElementById('xPrev').innerHTML = '<table><tr>' + expHead(o).map(function (x) { return '<th>' + esc(x) + '</th>'; }).join('') + '</tr>' +
    list.slice(0, 3).map(function (l) { return '<tr>' + l.map(function (x) { return '<td>' + esc(x) + '</td>'; }).join('') + '</tr>'; }).join('') +
    '</table><div style="color:var(--muted);margin-top:6px">' + list.length + ' ' + NOUN[KIND] + (list.length > 3 ? ' (מוצגים 3 ראשונים לדוגמה)' : '') + '</div>';
}
function downloadCsv() {
  var o = expOpts(), list = expRows(o);
  var lines = [expHead(o)].concat(list).map(function (l) {
    return l.map(function (v) { return '"' + String(v == null ? '' : v).replace(/"/g, '""') + '"'; }).join(',');
  });
  var a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob(['\\ufeff' + lines.join('\\r\\n')], { type: 'text/csv;charset=utf-8' }));
  a.download = KIND === 'gemach' ? 'גמחים.csv' : 'רשימה לייצוא.csv';
  document.body.appendChild(a); a.click(); a.remove();
  toast('הורדו ' + list.length + ' ' + NOUN[KIND]);
}
function copyRows() {
  var o = expOpts(), list = expRows(o);
  var text = [expHead(o)].concat(list).map(function (l) { return l.join('\\t'); }).join('\\n');
  var ta = document.createElement('textarea');
  ta.value = text; document.body.appendChild(ta); ta.select();
  var ok = false;
  try { ok = document.execCommand('copy'); } catch (e) {}
  ta.remove();
  if (!ok && navigator.clipboard) { navigator.clipboard.writeText(text).then(function () { toast('הועתקו ' + list.length + ' רישומים'); }); return; }
  toast(ok ? 'הועתקו ' + list.length + ' ' + NOUN[KIND] + '. אפשר להדביק באקסל או במערכת אחרת' : 'ההעתקה לא הצליחה');
}
fillExport();
[].forEach.call(document.querySelectorAll('.stat'), function (el) { el.onclick = function () { if (KIND === 'msg' && el.dataset.f === 'review') return; setFilter(el.dataset.f); }; });
function loadUnits(force) { call('adminUnits', [!!force], drawUnits, function () {}); }
function drawUnits(u) {
  if (!u) return;
  {
    var el = document.getElementById('units'), h = '';
    if (u.info && u.info.units != null) h += '<span>💰 יתרה בימות: ' + u.info.units + ' יחידות' + (u.info.expire ? ' (עד ' + esc(u.info.expire) + ')' : '') + '</span>';
    if (!u.stt) h += '<span class="warn">🎙 זיהוי דיבור כבוי בהגדרות - העדכונים מוקלטים</span>';
    else if (!u.sttNow) h += '<span class="warn">🎙 נשארו מעט יחידות - העדכונים מוקלטים בלי זיהוי דיבור</span>';
    else h += '<span>🎙 זיהוי דיבור פעיל</span>';
    el.innerHTML = h;
  }
}
// טעינה ראשונה: הכל בקריאה אחת לשרת
renderTabs();
busy.reg = busy.gemach = busy.msg = true;
call('adminBoot', [], function (b) {
  busy.reg = busy.gemach = busy.msg = false;
  ['reg', 'gemach', 'msg'].forEach(function (k) { if (b[k]) DATA[k] = b[k].rows.reverse(); else load(false, k); });
  if (KIND === 'reg' || KIND === 'gemach' || KIND === 'msg') { rows = DATA[KIND] || []; render(); }
  renderTabs();
  drawUnits(b.units);
}, function () {
  busy.reg = busy.gemach = busy.msg = false;
  loadUnits(); load(); load(false, 'gemach'); load(false, 'msg');
});
setInterval(function () { if (editing === null && !document.hidden && KIND !== 'settings' && KIND !== 'stats' && KIND !== 'res' && KIND !== 'glist' && !GQ && !Object.keys(picked).length) load(); }, 60000);
</script>
</body>
</html>
`;
