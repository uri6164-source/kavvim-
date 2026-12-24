// ================================================================
//  קווים - הלשונית "מערכת טלפונית" בתוכנה
//  התוכנה של קווים מדברת עם הסקריפט הזה: מצב, סטטיסטיקה, תיקוני שמיעה והגדרות.
//  ובנוסף: רשימות "תושבים קיימים" ו"גמ"חים קיימים" מתעדכנות לבד מהמאגר של קווים.
//
//  התקנה (פעם אחת):
//  1. בעורך: + קובץ > סקריפט, שם: KavvimPanel. מדביקים את כל הקובץ הזה ושומרים.
//     ובהגדרות הפרויקט ← מאפייני הסקריפט מוסיפים KAVVIM_PANEL_VIEW ו-KAVVIM_PANEL_TECH (מהתוכנה).
//  2. בקובץ Code.gs, בפונקציה doPost, מוסיפים שורה ראשונה בתוכה (ההוראות בתוכנה).
//  3. למעלה בוחרים kavvimListsSetup ולוחצים "הפעלה". גוגל תבקש אישור.
//  4. פריסה > ניהול פריסות > עריכה (העיפרון) > גרסה: גרסה חדשה > פריסה.
//
//  אין בקובץ סיסמאות. הן במאפייני הסקריפט.
// ================================================================

// שתי הסיסמאות לא כתובות בקוד. הן במאפייני הסקריפט (הגדרות הפרויקט ← מאפייני הסקריפט):
//   KAVVIM_PANEL_VIEW (מנהלים: צפייה), KAVVIM_PANEL_TECH (מנהל טכני: גם הגדרות). מעתיקים מהתוכנה
var KAVVIM_PANEL_VIEW = String(PropertiesService.getScriptProperties().getProperty('KAVVIM_PANEL_VIEW') || '').trim();
var KAVVIM_PANEL_TECH = String(PropertiesService.getScriptProperties().getProperty('KAVVIM_PANEL_TECH') || '').trim();
var KAVVIM_PANEL_VER = '1';

// כל פנייה מהתוכנה מגיעה לכאן (מתוך doPost, כשבכתובת יש action=kavvim)
function kavvimPanel_(e) {
  var out;
  try {
    var q = JSON.parse((e && e.postData && e.postData.contents) || '{}'), k = String(q.k || '');
    var lvl = k && k === KAVVIM_PANEL_TECH ? 'tech' : k && k === KAVVIM_PANEL_VIEW ? 'view' : '';
    if (!lvl || k.indexOf('__') === 0) throw new Error('אין הרשאה');
    out = { ok: true, data: kavvimPanelDo_(String(q.act || ''), q.args || {}, lvl) };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err).substring(0, 300) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function kavvimPanelDo_(act, a, lvl) {
  var p = adminToken_(), tech = lvl === 'tech';
  var need = function () { if (!tech) throw new Error('רק למנהל הטכני'); };
  switch (act) {
    case 'ping':
      return { ver: KAVVIM_PANEL_VER, level: lvl, at: Date.now(), sheet: SpreadsheetApp.getActiveSpreadsheet().getName() };
    case 'status':                                             // מצב כל החלקים + יתרה
      return { items: adminStatus(p, false), units: adminUnits(p, !!a.force), lists: kavvimListsInfo_() };
    case 'stats':
      return adminStats(p, a.days);
    case 'mistakes':
      return adminMistakes(p);
    case 'settings':
      return adminGetSettings(p);
    // ---- רק למנהל הטכני
    case 'status_send':  need(); return adminStatus(p, true);
    case 'settings_save': need(); return adminSaveSettings(p, a.data);
    case 'alias_add':    need(); return adminAddAlias(p, String(a.heard || ''), String(a.street || ''));
    case 'alias_remove': need(); return adminRemoveAlias(p, String(a.key || ''));
    case 'name_add':     need(); return adminAddName(p, String(a.name || ''));
    case 'backup_now':   need(); return adminBackupNow(p);
    case 'test_email':   need(); return adminTestEmail(p);
    case 'lists_sync':   need(); return kavvimListsSync();
  }
  throw new Error('פעולה לא מוכרת: ' + act);
}

// ---------------------------------------------------------------- רשימות מהמאגר של קווים
// מחליף את "תושבים קיימים" ו"גמ"חים קיימים" בתושבים ובגמ"חים שבמאגר (במודיעין עילית).
// רץ לבד כל 6 שעות, ואפשר גם מהתוכנה. עדכון שמאושר בתוכנה נכנס לרשימה גם מיד, כמו היום
function kavvimListsSync() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return kavvimListsInfo_();       // כבר רץ
  lock.releaseLock();                                      // importList_ נועל בעצמו בכל קבוצה
  var d = kavvimCall_('phone_lists', {}), out = {};
  ['res', 'glist'].forEach(function (kind) {
    var rows = d[kind] || [], sh = listSheet_(kind, true), have = Math.max(sh.getLastRow() - 1, 0);
    // הגנה: אם מהמאגר הגיעה רשימה כמעט ריקה וכאן יש הרבה, לא מוחקים
    if (have > 50 && rows.length < have / 5) throw new Error('מהמאגר הגיעו רק ' + rows.length + ' שורות ל' + listCfg_(kind).sheet + ', וכאן יש ' + have + '. לא עודכן, ליתר ביטחון');
    var res = null;
    if (!rows.length) res = importList_(kind, [], true, true, true);
    for (var i = 0; i < rows.length; i += 2500) res = importList_(kind, rows.slice(i, i + 2500), true, i === 0, i + 2500 >= rows.length);
    out[kind] = res ? res.total : 0;
  });
  // מקור השורות: "קווים" (ולא "אקסל")
  ['res', 'glist'].forEach(function (kind) {
    var sh = listSheet_(kind, false), c = listCfg_(kind), col = c.keys.indexOf('source') + 1, n = sh ? sh.getLastRow() - 1 : 0;
    if (n > 0 && col > 0) sh.getRange(2, col, n, 1).setValue('קווים');
  });
  // תושבים שנמחקו בתוכנה: השורות שלהם בלשונית הראשונה נמחקות (הפעולה נמצאת בקובץ Kavvim)
  try { if (typeof kavvimForget_ === 'function') out.forgot = kavvimForget_(d.forget || []); } catch (e) { Logger.log('מחיקת שורות של תושבים שנמחקו נכשלה: ' + e.message); }
  var info = { at: Date.now(), res: out.res, glist: out.glist, forgot: out.forgot || 0 };
  PropertiesService.getScriptProperties().setProperty('kavvim_lists', JSON.stringify(info));
  return info;
}
function kavvimListsInfo_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('kavvim_lists') || 'null'); } catch (e) { return null; }
}
// להרצה פעם אחת מהעורך: עדכון ראשון של הרשימות, ואחר כך בדיקה כל דקה.
// הרשימות מועתקות רק כשמשהו השתנה בתוכנה (תושבים, גמ"חים או רחובות), ולפחות פעם ב-6 שעות
function kavvimListsSetup() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'kavvimListsAuto') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('kavvimListsAuto').timeBased().everyMinutes(1).create();
  var r = kavvimListsSync(), fp = kavvimListsFp_();
  if (fp !== null) PropertiesService.getScriptProperties().setProperty('kavvim_lists_fp', fp);
  Logger.log('✅ הרשימות עודכנו מהמאגר: ' + r.res + ' תושבים, ' + r.glist + ' גמ"חים. מעכשיו: דקה-שתיים אחרי כל שינוי בתוכנה.');
}
// "טביעת אצבע" של התושבים והגמ"חים במאגר. בלי עדכון 47 במאגר: null, ואז רק פעם ב-6 שעות
function kavvimListsFp_() { try { return String(kavvimCall_('phone_changed', {})); } catch (e) { return null; } }
function kavvimListsAuto() {
  var P = PropertiesService.getScriptProperties(), info = kavvimListsInfo_() || {}, fp = kavvimListsFp_();
  var changed = fp !== null && fp !== P.getProperty('kavvim_lists_fp'), old = Date.now() - (info.at || 0) > 6 * 3600000;
  if (!changed && !old) return;
  try { kavvimListsSync(); if (fp !== null) P.setProperty('kavvim_lists_fp', fp); if (typeof okFor_ === 'function') okFor_('kavvim_lists', 'עדכון הרשימות מקווים'); }
  catch (e) { if (typeof failFor_ === 'function') failFor_('kavvim_lists', e, 3, 'עדכון הרשימות מקווים נכשל', 'הרשימות נשארו כמו שהיו.'); else throw e; }
}
