// ================================================================
//  הקלטות: מעתיק את ההקלטות מימות (סל מחזור / ApiVoice) לגוגל דרייב,
//  מחבר את כל ההקלטות של אותה שיחה לקובץ שמע אחד,
//  ומוסיף בגיליון קישור "▶ האזנה" ליד כל רישום.
//
//  הגדרה חד פעמית:
//  1. בעורך: הגדרות הפרויקט (גלגל השיניים משמאל) > מאפייני סקריפט > הוספת מאפיין:
//       אם קיבלת מימות טוקן API קבוע:  שם: YEMOT_TOKEN   ערך: הטוקן  (ואז אין צורך בשני הבאים)
//       שם:  YEMOT_USER      ערך: מספר המערכת בימות (למשל 0772521006)
//       שם:  YEMOT_PASS      ערך: הסיסמה של המערכת
//  2. להריץ את הפונקציה  testYemot  - בודקת חיבור ומציגה כמה הקלטות נמצאו
//  3. להריץ את הפונקציה  setupRecordings  - מפעילה העתקה אוטומטית (כל דקה)
// ================================================================

// השרת של ימות: לפי הכתובת שבה נפתח אתר הניהול של המערכת.
//   private.call2all.co.il  ->  מאפיין YEMOT_SERVER = private   (ברירת מחדל)
//   call2all.co.il / www    ->  מאפיין YEMOT_SERVER = www
function yemotApi_() {
  var srv = String(PropertiesService.getScriptProperties().getProperty('YEMOT_SERVER') || 'private').trim().toLowerCase();
  return srv === 'www' ? 'https://www.call2all.co.il/ym/api/' : 'https://private.call2all.co.il/ym/api/';
}
var REC_PATH = 'ivr2:/Trash/ApiVoice';         // התיקייה בימות שבה נשמרות ההקלטות
var DRIVE_FOLDER = 'הקלטות רישום';             // שם התיקייה בגוגל דרייב
var REC_BEFORE_SEC = 10;                        // הקלטה ששייכת לשיחה: מ-10 שניות לפני תחילת השיחה
var REC_AFTER_SEC = 120;                        // ועד 2 דקות אחרי שמירת הרישום
var REC_GIVE_UP_HOURS = 3;                      // אחרי 3 שעות בלי הקלטה - מסמנים "לא נמצאה הקלטה" ומפסיקים לחפש
var REC_EVERY_MINUTES = 1;                       // כל כמה דקות לבדוק הקלטות חדשות (אפשר: 1, 5, 10, 15, 30)

// ---------------------------------------------------------------- הפעלה
function setupRecordings() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'syncRecordings') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('syncRecordings').timeBased().everyMinutes(REC_EVERY_MINUTES).create();
  syncRecordings();
  Logger.log('ההעתקה האוטומטית הופעלה (כל ' + REC_EVERY_MINUTES + ' דקות)');
}

function stopRecordings() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'syncRecordings') ScriptApp.deleteTrigger(t);
  });
}

// מבטל את ההמתנה של שעה אחרי התחברות שנכשלה (להריץ רק אחרי שתיקנת את הפרטים / ימות שחררו את הנעילה)
function resetYemotLogin() {
  CacheService.getScriptCache().remove('yemot_login_failed');
  Logger.log('אפשר לנסות שוב: להריץ testYemot');
}

// בדיקת חיבור: מתחבר לימות ומציג את ההקלטות שנמצאו
function testYemot() {
  var files = listRecordings_();
  var p = PropertiesService.getScriptProperties();
  Logger.log('החיבור לימות תקין (מערכת ' + (p.getProperty('YEMOT_USER') || 'טוקן') + ', שרת ' + yemotApi_() + '). נמצאו ' +
             files.length + ' הקלטות בתיקייה ' + REC_PATH);
  files.slice(0, 5).forEach(function (f) {
    Logger.log(f.name + '   טלפון: ' + f.phone + '   שעה: ' +
               Utilities.formatDate(new Date(f.time * 1000), 'Asia/Jerusalem', 'dd/MM/yyyy HH:mm:ss'));
  });
}

// ---------------------------------------------------------------- העבודה עצמה
// רץ כל דקה. עוטף את העבודה עצמה: אם היא נכשלת 3 פעמים ברצף - נשלחת התראה במייל
function syncRecordings() {
  // לא נועלים את כל המערכת בזמן ההעתקה (היא יכולה לקחת דקות) - אחרת שמירה בסוף שיחה מחכה לה, והמתקשר שומע רק מנגינה.
  // רק מונעים שתי העתקות במקביל
  var cache = CacheService.getScriptCache();
  if (cache.get('sync_busy')) return;
  cache.put('sync_busy', '1', 330);
  try {
    syncRecordingsWork_();
    if (typeof okFor_ === 'function') okFor_('sync', 'העתקת ההקלטות');
    try { CacheService.getScriptCache().put('sync_last_ok', String(Date.now()), 21600); } catch (e) {}   // לבדיקת המערכת
  } catch (e) {
    if (typeof failFor_ === 'function')
      failFor_('sync', e, 3, 'העתקת ההקלטות מימות נכשלת',
        'ההקלטות החדשות לא מגיעות ללוח, אבל הרישומים עצמם נשמרים כרגיל. ' +
        'אם השגיאה מדברת על זיהוי / סיסמה / locked - לבדוק את YEMOT_USER ו-YEMOT_PASS במאפייני הסקריפט, ואחר כך להריץ resetYemotLogin. ' +
        'אם מופיע "Blocked by NetFree" - לפנות לנטפרי. אחרת - כנראה תקלה זמנית בימות, וזה יסתדר לבד.');
    else throw e;
  } finally {
    cache.remove('sync_busy');
  }
}

// השורה עדיין במקום? (אם מחקו שורות בלוח בזמן ההעתקה - מחפשים אותה לפי שעת השמירה)
function syncRow_(t) {
  var same = function (v) {
    var ms = v && v.getTime ? v.getTime() : (v ? new Date(v).getTime() : NaN);
    return !isNaN(ms) && Math.abs(ms / 1000 - t.saved) < 1;
  };
  if (same(t.sheet.getRange(t.row, 1).getValue())) return t.row;
  var last = t.sheet.getLastRow();
  if (last < 2) return 0;
  var ids = t.sheet.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (same(ids[i][0])) return i + 2;
  return 0;                                                      // נמחקה
}

function syncRecordingsWork_() {
  try { if (typeof refreshUnits_ === 'function') refreshUnits_(); } catch (e) {}
  try { if (typeof flushCallFails_ === 'function') flushCallFails_(); } catch (e) {}
  try { if (typeof warmCaches_ === 'function') warmCaches_(); } catch (e) {}
  var began = Date.now();
  {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var now = Date.now() / 1000;
    // כל הלשוניות: רישומים, גמ"חים, הודעות
    var jobs = [];
    ['reg', 'gemach', 'msg'].forEach(function (kind) {
      var cfg = typeof tabCfg_ === 'function' ? tabCfg_(kind) : null;
      if (kind !== 'reg' && !cfg) return;
      if (!cfg) cfg = { kind: 'reg', rec: COL_REC, call: COL_CALL, name: function (r) { return rowFullName_(r); } };
      var sheet = kind === 'reg' ? ss.getSheets()[0] : ss.getSheetByName(kind === 'gemach' ? G_SHEET : M_SHEET);
      if (!sheet || sheet.getLastRow() < 2) return;
      var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, Math.max(cfg.call, cfg.rec)).getValues();
      rows.forEach(function (r, i) {
        var rec = String(r[cfg.rec - 1] || '');
        if (rec && rec.indexOf('בימות:') !== 0) return;          // כבר יש קישור או סימון
        var call = String(r[cfg.call - 1] || '').split('|');
        var start = Number(call[0]);
        var saved = r[0] instanceof Date ? r[0].getTime() / 1000 : new Date(r[0]).getTime() / 1000;
        if (!start || !saved) return;
        if (now - saved < 60) return;                             // מחכים דקה שימות תסיים לשמור
        jobs.push({ sheet: sheet, cfg: cfg, row: i + 2, start: start, saved: saved, phone: call[1] || '',
                    path: call[2] || '', name: cfg.name(r), call: call });
      });
    });
    if (!jobs.length) return;

    var missing = [];
    var files = null;                              // רשימת ApiVoice נטענת רק אם צריך
    var folder = driveFolder_();
    var used = {};

    jobs.forEach(function (t) {
      if (Date.now() - began > 4 * 60 * 1000) return;   // קרוב למגבלת הזמן של גוגל - השאר בהרצה הבאה
      var parts = [], count = 0, cell = null;
      if (t.path) {                                // הקלטה רגילה (הודעה, או עדכון בלי זיהוי דיבור): הקובץ נשמר בשם ידוע
        try { parts = [downloadPath_(t.path)]; count = 1; } catch (e) { parts = []; }
      } else {
        if (!files) files = listRecordings_();
        var mine = files.filter(function (f) {
          return !used[f.name] &&
                 f.time >= t.start - REC_BEFORE_SEC && f.time <= t.saved + REC_AFTER_SEC &&
                 (!t.phone || f.phone === t.phone);
        }).sort(function (a, b) { return a.time - b.time; });
        mine.forEach(function (f) { used[f.name] = true; });
        parts = mine.map(function (f) { return downloadFile_(f.name); });
        count = mine.length;
      }
      if (!parts.length) {
        if (now - t.saved > REC_GIVE_UP_HOURS * 3600 && (t.row = syncRow_(t))) {
          t.sheet.getRange(t.row, t.cfg.rec).setValue('לא נמצאה הקלטה'); missing.push(t.name || ('שורה ' + t.row));
        }
        return;
      }
      t.row = syncRow_(t);
      if (!t.row) return;                                        // השורה נמחקה בינתיים
      cell = t.sheet.getRange(t.row, t.cfg.rec);
      var wav = joinWav_(parts);
      var when = Utilities.formatDate(new Date(t.start * 1000), 'Asia/Jerusalem', 'yyyy-MM-dd HH-mm');
      var file = folder.createFile(Utilities.newBlob(wav, 'audio/wav', when + ' ' + clean_(t.name) + '.wav'));
      cell.setFormula('=HYPERLINK("' + file.getUrl() + '","▶ האזנה (' + count + ')")');
      // כמה יחידות ירדו בשיחה (אם ימות רושמת את זה ברשימת התנועות)
      if (typeof callUnits_ === 'function') {
        var u = callUnits_(t.start, t.saved, t.phone);
        if (u !== null) {
          var cc = t.call.slice(0, 3); while (cc.length < 3) cc.push('');
          t.sheet.getRange(t.row, t.cfg.call).setValue(cc.join('|') + '|' + u);
        }
      }
      // עדכון שהוקלט בלי זיהוי דיבור: תמלול ומילוי הפרטים
      if (t.path && t.cfg.kind !== 'msg' && typeof fillFromRecording_ === 'function') {
        try { fillFromRecording_(t.cfg.kind, t.sheet, t.row, wav); } catch (e) {}
      }
      // הודעה: תמלול אוטומטי (אם הוגדר מפתח Gemini). כישלון לא עוצר את שאר ההקלטות
      if (t.cfg.kind === 'msg' && typeof transcribeMessageRow_ === 'function') {
        try { if (transcribeMessageRow_(t.sheet, t.row, wav) && typeof okFor_ === 'function') okFor_('gemini', 'התמלול האוטומטי'); }
        catch (e) {
          if (typeof failFor_ === 'function')
            failFor_('gemini', e, 3, 'התמלול האוטומטי של ההודעות נכשל',
              'ההודעות וההקלטות נשמרות כרגיל, רק בלי טקסט. אפשר לתמלל אחר כך בכפתור "תמלול" בלוח. ' +
              'אם השגיאה מדברת על API key / 403 - לבדוק את GEMINI_KEY. אם על quota / 429 - נגמרה המכסה החינמית להיום, וזה יחזור מחר.');
          var nc = t.sheet.getRange(t.row, M_NOTES);
          nc.setValue((nc.getValue() ? nc.getValue() + '. ' : '') + 'התמלול האוטומטי נכשל - אפשר ללחוץ "תמלול" בלוח');
        }
      }
    });
    if (missing.length && typeof sendAlert_ === 'function')
      sendAlert_('norec', 'לא נמצאו הקלטות',
        ['ל-' + missing.length + ' רישומים לא נמצאה הקלטה בימות גם אחרי ' + REC_GIVE_UP_HOURS + ' שעות: ' + missing.join(', '), '',
         'הפרטים עצמם נשמרו בגיליון. אם זה קורה לכל השיחות - כנראה ההגדרה api_save_file=yes חסרה בשלוחה בימות. ' +
         'אם זה קורה פה ושם - כנראה המתקשר ניתק לפני שדיבר.']);
  }
}

// הורדת קובץ לפי המיקום שימות החזירה (למשל /5/msg-123.wav)
function downloadPath_(path) {
  path = String(path || '').trim();
  if (!path) throw new Error('אין מיקום קובץ');
  if (path.indexOf('ivr2:') !== 0) path = 'ivr2:' + (path.charAt(0) === '/' ? '' : '/') + path;
  var tries = /\.(wav|mp3|ogg)$/i.test(path) ? [path] : [path + '.wav', path];
  for (var i = 0; i < tries.length; i++) {
    var r = yemotGet_('DownloadFile', { path: tries[i] });
    if (!r.json && r.res.getResponseCode() === 200 && r.res.getContent().length > 44) return r.res.getContent();
  }
  throw new Error('הורדת ' + path + ' נכשלה');
}

// ---------------------------------------------------------------- ימות
// זיהוי מול ימות: מספר המערכת והסיסמה נשלחים ישירות בכל בקשה (token=מספר:סיסמה), בלי פקודת Login נפרדת
function yemotToken_() {
  var p = PropertiesService.getScriptProperties();
  if (CacheService.getScriptCache().get('yemot_login_failed'))
    throw new Error('הזיהוי מול ימות נכשל לאחרונה. ניסיון נוסף יתאפשר בעוד שעה (או להריץ resetYemotLogin)');
  // טוקן API קבוע מימות (אם יש) - עדיף על מספר וסיסמה
  var tok = String(p.getProperty('YEMOT_TOKEN') || '').trim();
  if (tok) return tok;
  var user = String(p.getProperty('YEMOT_USER') || '').trim();
  var pass = String(p.getProperty('YEMOT_PASS') || '').trim();
  if (!user || !pass) throw new Error('חסרים YEMOT_USER או YEMOT_PASS במאפייני הסקריפט');
  if (CacheService.getScriptCache().get('yemot_login_failed'))
    throw new Error('הזיהוי מול ימות נכשל לאחרונה. ניסיון נוסף יתאפשר בעוד שעה (או להריץ resetYemotLogin)');
  return user + ':' + pass;
}

// בקשה לימות. אם ימות דוחה את הזיהוי - מפסיקים לנסות לשעה, כדי לא לגרום לנעילת החשבון
function yemotGet_(action, params) {
  var q = 'token=' + encodeURIComponent(yemotToken_());
  Object.keys(params).forEach(function (k) { q += '&' + k + '=' + encodeURIComponent(params[k]); });
  var res = UrlFetchApp.fetch(yemotApi_() + action + '?' + q, { muteHttpExceptions: true });
  var text = res.getContentText();
  var isJson = /^\s*\{/.test(text);
  if (isJson) {
    var j = JSON.parse(text);
    if (j.responseStatus && j.responseStatus !== 'OK') {
      if (/FORBIDDEN|token|login|password|locked/i.test(text))
        CacheService.getScriptCache().put('yemot_login_failed', '1', 3600);
      throw new Error('ימות החזירה שגיאה: ' + text);
    }
    return { json: j, res: res };
  }
  return { json: null, res: res };
}

// רשימת ההקלטות: [{name, phone, time}]
// שם קובץ לדוגמה: 1795370412-DID-0796066494-Phone-0527153295-Folder-7-in.wav
function listRecordings_() {
  var j = yemotGet_('GetIVR2Dir', { path: REC_PATH }).json;
  if (!j) throw new Error('תשובה לא צפויה מימות בקריאת התיקייה');
  var list = (j.files || []).concat(j.ini || []);
  return list.map(function (f) {
    var name = f.name || f.fileName || '';
    var ph = name.match(/Phone-(\d+)/);
    // השעה (שניות מאז 1970) בתחילת השם (כך זה מגיע מה-API) או בסופו (כך זה מוצג באתר הניהול)
    var tm = name.match(/^(\d{9,11})-/) || name.match(/-(\d{9,11})$/);
    return { name: name, phone: ph ? ph[1] : '', time: tm ? Number(tm[1]) : 0 };
  }).filter(function (f) { return f.time && /\.wav/i.test(f.name); });
}

function downloadFile_(name) {
  var r = yemotGet_('DownloadFile', { path: REC_PATH + '/' + name });
  if (r.json || r.res.getResponseCode() !== 200) throw new Error('הורדת ' + name + ' נכשלה');
  return r.res.getContent();
}

function driveFolder_() {
  var it = DriveApp.getFoldersByName(DRIVE_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(DRIVE_FOLDER);
}

// ---------------------------------------------------------------- חיבור קבצי WAV
// מחבר כמה קבצי WAV (באותו פורמט) לקובץ אחד, עם חצי שנייה שקט ביניהם.
// גם קובץ בודד עובר כאן - כדי לתקן את הכותרת שלו, כך שינוגן עד הסוף בכל נגן
function joinWav_(files) {
  var fmt = null, datas = [];
  files.forEach(function (bytes) {
    var w = parseWav_(bytes);
    if (!fmt) fmt = w.fmt;
    datas.push(w.data);
  });

  var audioFormat = (fmt[0] & 0xff) | ((fmt[1] & 0xff) << 8);
  var byteRate = u32_(fmt, 8);
  var silenceByte = audioFormat === 7 ? -1 : (audioFormat === 6 ? 0x55 : 0);   // u-law / a-law / PCM
  var gap = [];
  for (var g = 0; g < Math.floor(byteRate / 2); g++) gap.push(silenceByte);

  var data = [];
  datas.forEach(function (d, i) {
    if (i) Array.prototype.push.apply(data, gap);
    for (var k = 0; k < d.length; k++) data.push(d[k]);
  });

  var out = [];
  pushStr_(out, 'RIFF'); pushU32_(out, 4 + (8 + fmt.length) + (8 + data.length)); pushStr_(out, 'WAVE');
  pushStr_(out, 'fmt '); pushU32_(out, fmt.length); Array.prototype.push.apply(out, fmt);
  pushStr_(out, 'data'); pushU32_(out, data.length);
  for (var m = 0; m < data.length; m++) out.push(data[m]);
  return out;
}

function parseWav_(b) {
  var p = 12, fmt = null, data = null;
  while (p + 8 <= b.length) {
    var id = String.fromCharCode(b[p] & 0xff, b[p + 1] & 0xff, b[p + 2] & 0xff, b[p + 3] & 0xff);
    var size = u32_(b, p + 4);
    if (id === 'fmt ') fmt = b.slice(p + 8, p + 8 + size);
    if (id === 'data') {
      // בהקלטות של ימות הגודל שרשום בכותרת לפעמים קטן מהאמת (הקובץ נכתב בזמן השיחה).
      // לכן לוקחים עד סוף הקובץ, אלא אם אחרי הגודל הרשום מתחיל עוד חלק מוכר (LIST וכד')
      var end = p + 8 + size, next = end + (size % 2);
      var nextId = next + 4 <= b.length ? String.fromCharCode(b[next] & 0xff, b[next + 1] & 0xff, b[next + 2] & 0xff, b[next + 3] & 0xff) : '';
      if (!/^(LIST|id3 |ID3 |cue |fact|smpl|bext|JUNK)$/.test(nextId)) end = b.length;
      data = b.slice(p + 8, end);
      break;
    }
    p += 8 + size + (size % 2);
  }
  if (!fmt || !data) throw new Error('קובץ WAV לא תקין');
  return { fmt: fmt, data: data };
}

function u32_(b, i) {
  return ((b[i] & 0xff) | ((b[i + 1] & 0xff) << 8) | ((b[i + 2] & 0xff) << 16) | ((b[i + 3] & 0xff) << 24)) >>> 0;
}
function pushU32_(out, n) {
  for (var i = 0; i < 4; i++) { var v = (n >>> (8 * i)) & 0xff; out.push(v > 127 ? v - 256 : v); }
}
function pushStr_(out, s) { for (var i = 0; i < s.length; i++) out.push(s.charCodeAt(i)); }

// בדיקה: מציג מה ימות מחזירה בכמה נתיבים, כדי לוודא איפה נמצאות ההקלטות
function debugYemot() {
  var p = PropertiesService.getScriptProperties();
  Logger.log('מערכת: ' + (p.getProperty('YEMOT_USER') || 'טוקן') + '   שרת: ' + yemotApi_());
  ['ivr2:/Trash/ApiVoice', 'ivr2:Trash/ApiVoice', 'ivr2:/Trash', 'ivr2:/'].forEach(function (path) {
    try {
      var j = yemotGet_('GetIVR2Dir', { path: path }).json || {};
      var files = (j.files || []).map(function (f) { return f.name; });
      var dirs = (j.dirs || []).map(function (d) { return d.name; });
      Logger.log(path + '  ->  תיקיות: [' + dirs.slice(0, 15).join(', ') + ']   קבצים (' + files.length + '): [' +
                 files.slice(0, 5).join(', ') + ']   שדות בתשובה: ' + Object.keys(j).join(','));
    } catch (e) {
      Logger.log(path + '  ->  שגיאה: ' + e.message.slice(0, 200));
    }
  });
}

// בדיקה: להרצה מהעורך אם הקלטה חסרה או חלקית.
// מציג לכל אחד מ-3 הרישומים האחרונים את כל הקבצים בימות מאותו טלפון (חצי שעה לפני ואחרי),
// כמה שניות כל קובץ, ואיזה קבצים נכנסו להקלטה בדרייב.
function checkRecordings() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  var last = sheet.getLastRow();
  if (last < 2) { Logger.log('אין רישומים'); return; }
  var j = yemotGet_('GetIVR2Dir', { path: REC_PATH }).json || {};
  var raw = (j.files || []).concat(j.ini || []);
  Logger.log('בתיקייה בימות יש ' + raw.length + ' קבצים. דוגמה לנתוני קובץ: ' + JSON.stringify(raw[raw.length - 1] || {}));
  var files = listRecordings_();
  var from = Math.max(2, last - 2);
  var rows = sheet.getRange(from, 1, last - from + 1, HEADERS.length).getValues();
  rows.forEach(function (r, i) {
    var call = String(r[COL_CALL - 1] || '').split('|');
    var start = Number(call[0]), phone = call[1] || '';
    var saved = r[0] && r[0].getTime ? r[0].getTime() / 1000 : 0;
    Logger.log('---- שורה ' + (from + i) + ': ' + rowFullName_(r) + ' | טלפון ' + phone +
               ' | השיחה התחילה ' + fmtSec_(start) + ' | נשמר ' + fmtSec_(saved));
    files.filter(function (f) { return f.phone === phone && Math.abs(f.time - start) < 1800; })
      .forEach(function (f) {
        var inWindow = f.time >= start - REC_BEFORE_SEC && f.time <= saved + REC_AFTER_SEC;
        var secs = '?';
        try { var w = parseWav_(downloadFile_(f.name)); secs = (w.data.length / u32_(w.fmt, 8)).toFixed(1); } catch (e) { secs = 'שגיאה: ' + e.message; }
        Logger.log('   ' + f.name + ' | ' + fmtSec_(f.time) + ' | ' + secs + ' שניות | ' + (inWindow ? 'נכלל' : 'לא נכלל (מחוץ לזמן השיחה)'));
      });
  });
}

function fmtSec_(s) {
  return s ? Utilities.formatDate(new Date(s * 1000), 'Asia/Jerusalem', 'HH:mm:ss') : '-';
}

// לנגן בדפדפן: מתקן את הכותרת, וממיר u-law / a-law (פורמט טלפוני) ל-PCM שכל דפדפן מנגן
function wavForBrowser_(bytes) {
  var w = parseWav_(bytes);
  var fmt = w.fmt, format = (fmt[0] & 0xff) | ((fmt[1] & 0xff) << 8);
  if (format !== 6 && format !== 7) return joinWav_([bytes]);
  var ch = (fmt[2] & 0xff) | ((fmt[3] & 0xff) << 8), rate = u32_(fmt, 4);
  var out = [];
  pushStr_(out, 'RIFF'); pushU32_(out, 36 + w.data.length * 2); pushStr_(out, 'WAVE');
  pushStr_(out, 'fmt '); pushU32_(out, 16);
  out.push(1, 0, ch & 0xff, 0); pushU32_(out, rate); pushU32_(out, rate * ch * 2); out.push(ch * 2, 0, 16, 0);
  pushStr_(out, 'data'); pushU32_(out, w.data.length * 2);
  for (var i = 0; i < w.data.length; i++) {
    var s = format === 7 ? ulaw_(w.data[i] & 0xff) : alaw_(w.data[i] & 0xff);
    var lo = s & 0xff, hi = (s >> 8) & 0xff;
    out.push(lo > 127 ? lo - 256 : lo, hi > 127 ? hi - 256 : hi);
  }
  return out;
}
function ulaw_(u) {
  u = ~u & 0xff;
  var t = ((u & 0x0f) << 3) + 0x84;
  t <<= (u & 0x70) >> 4;
  return (u & 0x80) ? (0x84 - t) : (t - 0x84);
}
function alaw_(a) {
  a ^= 0x55;
  var t = (a & 0x0f) << 4, seg = (a & 0x70) >> 4;
  if (seg === 0) t += 8; else if (seg === 1) t += 0x108; else { t += 0x108; t <<= seg - 1; }
  return (a & 0x80) ? t : -t;
}