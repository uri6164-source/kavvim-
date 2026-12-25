// ================================================================
//  השרת המהיר של המערכת הטלפונית (Cloudflare Worker)
//  גרסה 20261225-6: משפטים קבועים מקבצי קול (בלי המתנה להמרת טקסט). 20261225-5: מדידת מהירות (בכתובת /health). 20261225-4: סגירת גמ"ח כשיש יותר מ-8 (מקישים מספר וסולמית). 20261225-3: גמ"ח רשום בטלפון (זיהוי, הקראה, גמ"ח נוסף/כתובת/טלפון/נסגר). 20261225-2: הודעות ברורות בעדכון טלפון (להחליף/להוסיף, עם המספרים). 20261225-1: עדכון תושב קיים ממספר לא מוכר (הקשת הטלפון הרשום), והעדכון מגיע לכרטיס הקיים. 20261224-1: עדכון שעוד לא אושר לא מוקרא.
//  גרסה 20261216-1: תשובה מהירה יותר אחרי דיבור, 2 שניות שקט במקום 3, וסיסמה מתוך המשתנה IVR_KEY.
//  נוצר אוטומטית מהקוד של Apps Script. כל הלוגיקה של השיחה היא אותו קוד של Apps Script,
//  ורק השמירה לגיליון נעשית ברקע (המתקשר לא מחכה לגוגל).
//  צריך: חיבור D1 בשם DB, ומשתנים SECRET ו-GAS_URL (ההוראות במדריך).
// ================================================================
const WORKER_VERSION = '20261225-6';

const APP = (function () {
  // ---- תחליפים לשירותי גוגל (בזמן שיחה לא פונים לגוגל בכלל)
  var MEM = {}, PROPS = {}, QUEUE = [];
  var NO = function (name) { return new Proxy({}, { get: function (t, k) { throw new Error('לא זמין בשרת המהיר: ' + name + '.' + String(k)); } }); };
  var CacheService = { getScriptCache: function () { return CACHE_; } };
  var CACHE_ = {
    get: function (k) { return Object.prototype.hasOwnProperty.call(MEM, k) ? MEM[k] : null; },
    put: function (k, v) { MEM[k] = String(v); },
    remove: function (k) { MEM[k] = null; },
    getAll: function (a) { var o = {}; a.forEach(function (k) { if (MEM[k] != null) o[k] = MEM[k]; }); return o; },
    putAll: function (o) { Object.keys(o).forEach(function (k) { MEM[k] = String(o[k]); }); },
    removeAll: function (a) { a.forEach(function (k) { MEM[k] = null; }); }
  };
  var PropertiesService = { getScriptProperties: function () { return {
    getProperty: function (k) { return Object.prototype.hasOwnProperty.call(PROPS, k) ? PROPS[k] : null; },
    setProperty: function (k, v) { PROPS[k] = String(v); }, deleteProperty: function (k) { delete PROPS[k]; },
    getKeys: function () { return Object.keys(PROPS); } }; } };
  var Utilities = {
    formatDate: function (d, tz, fmt) {
      var p = {};
      new Intl.DateTimeFormat('en-GB', { timeZone: tz || 'Asia/Jerusalem', year: 'numeric', month: '2-digit', day: '2-digit',
        hour: '2-digit', minute: '2-digit', second: '2-digit', hour12: false }).formatToParts(new Date(d)).forEach(function (x) { p[x.type] = x.value; });
      if (p.hour === '24') p.hour = '00';
      return fmt.replace(/yyyy|MM|dd|HH|mm|ss/g, function (m) { return { yyyy: p.year, MM: p.month, dd: p.day, HH: p.hour, mm: p.minute, ss: p.second }[m]; });
    },
    getUuid: function () { return crypto.randomUUID(); }
  };
  var Logger = { log: function (x) { console.log(x); } };
  var SpreadsheetApp = NO('SpreadsheetApp'), MailApp = NO('MailApp'), UrlFetchApp = NO('UrlFetchApp'), DriveApp = NO('DriveApp'),
      LockService = NO('LockService'), ScriptApp = NO('ScriptApp'), HtmlService = NO('HtmlService'), ContentService = NO('ContentService'),
      Session = NO('Session');

  
// ======== Code.gs
// ================================================================
//  מערכת רישום טלפונית - ימות המשיח + גיליון גוגל
//  המתקשר אומר ברצף: "דוד ואתי כהן חזון איש 12"
//  המערכת מפרקת לשם, שם האישה, משפחה, רחוב ומספר בית,
//  ומקבלת רק רחובות מתוך הלשונית "רחובות" (מודיעין עילית).
//
//  יש לשנות רק את הסיסמה בשורה הבאה:
// ================================================================
var KEY = '';                       // הסיסמה נבדקת בתחתית הקובץ, לפי המשתנה IVR_KEY ב-Cloudflare

// ---- שליחה במייל ----
var EMAIL_TO = '';               // כתובת המייל לקבלת הדוח, למשל 'name@gmail.com'. כמה כתובות - מופרדות בפסיק
var EMAIL_HOUR = 20;             // באיזו שעה לשלוח כל יום (0 עד 23)

// מספרים שלא ייחשבו כטלפון של המתקשר (למשל המספר של מרכזיה שמעבירה שיחות). לדוגמה: ['0291234567']
var IGNORE_CALLERS = [];

var CITY_NAME = 'מודיעין עילית';
var STT_LANG = 'he-IL';
var MAX_EMPTY = 3;
var MAX_PARSE_FAILS = 2;         // אחרי 2 ניסיונות שלא הצליחו - שומרים את כל מה שנאמר, ומסמנים "לבדיקה"
var SILENCE_SEC = 2;             // כמה שניות שקט עד שהמערכת מחליטה שהמתקשר סיים לדבר
var MAX_STREET_TRIES = 3;        // כמה פעמים לנסות לזהות רחוב לפני ששומרים את הפרטים לבדיקה
var STREET_SURE_SCORE = 0.85;    // רחוב שתוקן יותר מזה (דמיון נמוך מ-0.85) מסומן "לבדיקה"
var STREET_MIN_SCORE = 0.7;      // כמה דומה צריך להיות שם הרחוב (0 עד 1)

// הנוסחים שהמערכת משמיעה. נקודה = הפסקה קצרה בדיבור, כדי שיישמע טבעי יותר
var MSG = {
  welcome: 'שלום, הגעתם למערכת הרישום הקולית',
  askDetails: 'אחרי הצליל, אמרו בבקשה ברצף, את השם, שם האישה, שם המשפחה, הרחוב ומספר הבית. למשל, דוד ואתי כהן, חזון איש 12',
  notHeard: 'לא שמעתי אתכם. נסו שוב בבקשה, אחרי הצליל',
  noNames: 'לא הצלחתי להבין את השמות. אמרו שוב בבקשה, לפי הסדר, שם פרטי, שם משפחה, רחוב ומספר בית',
  noStreet: 'לא מצאתי את הרחוב הזה במודיעין עילית. אמרו בבקשה שוב את כל הפרטים',
  askHouse: 'הקישו בבקשה את מספר הבית, ובסיום סולמית',
  stepStreet: 'עכשיו אמרו בבקשה רק את שם הרחוב ומספר הבית',
  rawSaved: 'תודה רבה. קיבלתי את הפרטים, והם יבדקו',
  onlyStreet: 'את הרחוב לא הצלחתי להבין',
  unknownStreet: 'לא מצאתי רחוב בשם הזה במודיעין עילית',
  rawNote: 'לא הצלחתי לזהות את כל הפרטים. אל דאגה, הם יועברו לבדיקה',
  onlyNames: 'את השמות לא הצלחתי להבין. אמרו בבקשה רק את השם, שם האישה ושם המשפחה',
  askPhone: 'הקישו בבקשה את מספר הטלפון, ובסיום סולמית',
  badPhone: 'המספר הזה לא נראה תקין. ננסה שוב',
  saved: 'מצוין, הפרטים נשמרו. תודה רבה, ויום טוב',
  noAnswer: 'לא קיבלתי תשובה. אפשר להתקשר שוב בכל עת. להתראות'
};

var HEADERS = ['תאריך ושעה', 'סטטוס', 'שם פרטי', 'שם האישה', 'שם משפחה', 'רחוב', 'מספר בית', 'עיר',
               'טלפון', 'התקשר ממספר', 'מה שזוהה בדיבור', 'הערות', 'נשלח במייל', 'טופל', 'הקלטה', 'נתוני שיחה'];
var COL_STATUS = 2, COL_FIRST = 3, COL_WIFE = 4, COL_LAST = 5, COL_STREET = 6, COL_HOUSE = 7, COL_PHONE = 9,
    COL_NOTES = 12, COL_SENT = 13, COL_DONE = 14, COL_REC = 15, COL_CALL = 16;
var STATUS_OK = 'תקין', STATUS_CHECK = 'לבדיקה', STATUS_NAME = 'שם לא מוכר', STATUS_FIXED = 'שם תוקן';
var STATUS_BAD = 'לא תקין';      // סימון ידני: רישום שהמערכת חשבה לתקין, ואתה קבעת שלא
var COLOR_BAD = '#f4cccc';       // אדום בהיר
var COLOR_DONE = '#d9ead3';      // ירוק: סומן "טופל"
var COLOR_CHECK = '#fce5cd';     // כתום: "לבדיקה" (לא אושר / ספק בכתובת / כפול)
var COLOR_FIXED = '#fff2cc';     // צהוב: "שם תוקן" - נבחר הכתיב הנפוץ (למשל תלי -> טלי), כדאי להעיף מבט
var COLOR_NAME = '#cfe2f3';      // תכלת: "שם לא מוכר" - הפרטים אושרו, אבל שם פרטי או שם משפחה לא ברשימה
// רחובות מודיעין עילית (מובנה בקוד). אפשר להוסיף/למחוק גם בלשונית "רחובות" בגיליון.
var STREETS = [
  'אבי דוד', 'אבי עזרי', 'אבני נזר', 'אור החיים', 'אורחות צדיקים', 'אמרי בינה',
  'אשר לשלמה', 'בית יוסף', 'בן איש חי', 'בני בינה', 'בעל הטורים', 'בעש"ט',
  'דברות משה', 'דעת תבונה', 'דרך קרית ספר', 'הגר"א', 'המהרי"ץ', 'הסבא מסלבודקא',
  'הרב אלישיב', 'זכרון שמואל', 'חזון איש', 'חזון דוד', 'חפץ חיים', 'חת"ם סופר',
  'טורי זהב', 'יערות דבש', 'ישועת דוד', 'כף החיים', 'מבוא בשמת',
  'מהר"י קאפח', 'מהרי"ל', 'מנחת חינוך', 'מנחת שלמה', 'מסילת יוסף', 'מסילת ישרים',
  'מרומי שדה', 'משך חכמה', 'משעול רבי אמי', 'משעול רבי טרפון', 'נודע ביהודה', 'נתיבות המשפט',
  'נתיבות שלום', 'סמטת אחיעזר', 'עיון התלמוד', 'פרי חדש', 'פרי מגדים', 'קדושת הלוי',
  'קהילות יעקב', 'קול יהודה', 'קצות החושן', 'ראב"ד', 'ראשית חכמה', 'רב ושמואל',
  'רבי יהודה הנשיא', 'רבי עקיבא', 'רבי שמעון בר יוחאי', 'ריטב"א', 'רמ"א', 'רמב"ם',
  'רמב"ן', 'רש"י', 'רשב"א', 'רשב"ם', 'שאגת אריה', 'שבזי',
  'שדרות אביי ורבא', 'שדרות בית שמאי', 'שדרות הלל ושמאי', 'שדרות הרב מפוניבז\'', 'שדרות יחזקאל', 'שדי חמד',
  'שער המלך', 'שערי תשובה', 'שפתי הכהן', 'שתילי זהב', 'שתילי זיתים',
  // נוספו מרשם הרחובות הממשלתי
  'אבודרהם', 'אבן גבירול', 'המאירי', 'השל"ה', 'חובת הלבבות', 'מנחת יהודה', 'מעלות שמחה', 'קרית דגל התורה', 'רבי נתן צבי', 'רבינו תם'
];

// שמות שיש להם כמה צורות כתיב. האיות הראשון בכל שורה הוא ברירת המחדל.
// אפשר להוסיף ולערוך גם בלשונית "איותים" בגיליון (כל איות בעמודה נפרדת).
var SPELLINGS = [
  'וייס|ויס|וויס',
  'שוורץ|שווארץ',
  'קליין|קלין',
  'הורוביץ|הורוויץ',
  'רבינוביץ|רבינוביטש',
  'שפירא|שפירו',
  'לנדאו|לנדא',
  'הלפרין|הלפרן',
  'טייטלבאום|טייטלבוים',
  'שטרן|שטערן',
  'פולק|פאלק',
  'ניימן|נוימן',
  'פרנקל|פרענקל',
  'שלזינגר|שלעזינגער',
  'בורנשטיין|בורנשטין',
  'רובינשטיין|רובינשטין',
  'אפשטיין|אפשטין',
  'גולדשטיין|גולדשטין',
  'ברנשטיין|ברנשטין',
  'גרינשטיין|גרינשטין',
  'פיינשטיין|פינשטיין',
  'ליכטנשטיין|ליכטנשטין',
  'וינגרטן|ויינגרטן',
  'לוינסון|לווינסון',
  'וייסברג|ויסברג',
  'וייסמן|ויסמן',
  'קליינמן|קלינמן',
  'שטיינברג|שטינברג',
  'שטיינר|שטינר',
  'וינר|ווינר',
  'וינטר|ווינטר',
  'וולך|וואלך',
  'פרייס|פריס',
  'פריינד|פרוינד',
  'ברויער|ברייער',
  'שוורצמן|שווארצמן',
  'גוטליב|גוטלייב',
  'יעקובוביץ|יעקבוביץ',
  'אברמוביץ|אברהמוביץ',
  'מנדלבאום|מנדלבוים',
  'גרינבאום|גרינבוים',
  'נוסבאום|נוסבוים',
  'קירשנבאום|קירשנבוים',
  'בירנבאום|בירנבוים',
  'רוזנבאום|רוזנבוים',
  'טננבאום|טננבוים',
  'בלוי|בלאו',
  'קרויס|קראוס',
  'שטראוס|שטרוס',
  'כהנא|כהנה',
  'בלומנטל|בלומנטאל',
  'רוזנטל|רוזנטאל',
  'לוינטל|לווינטל',
  'אוירבך|אויערבך|אורבך',
  'דויטש|דייטש',
  'הרשקוביץ|הירשקוביץ',
  'ליבוביץ|לייבוביץ',
  'מושקוביץ|מושקוביטש',
  'דוידוביץ|דבידוביץ',
  'גרינוולד|גרינוואלד',
  'ויינברג|וינברג',
  'גולדברג|גולדבערג',
  'רוזנברג|רוזנבערג',
  'גרינברג|גרינבערג',
  'אייזנברג|איזנברג',
  'אהרן|אהרון',
  'פנחס|פינחס',
  'דב|דוב',
  'גדליה|גדליהו',
  'ישעיהו|ישעיה',
  'ירמיהו|ירמיה',
  'זכריה|זכריהו',
  'נחמיה|נחמיהו',
  'מתתיהו|מתתיה',
  'חיה|חייה',
  'חוה|חווה',
  'צביה|צבייה',
  'בתיה|בתייה'
];
// ---------------------------------------------------------------- כניסה
function doGet(e) {
  var v = (e && e.parameter) || {};
  if (v.action === 'done') return markDonePage_(v);
  if (v.action === 'admin') return adminPage_(v);
  var t0 = Date.now(), body = safeRoute_(v);
  // מעקב: פנייה מימות שלקחה יותר מ-4 שניות (המתקשר שמע מנגינה) - מופיע בבדיקת המערכת
  var ms = Date.now() - t0;
  if (ms > 4000 && v.hangup !== 'yes') { try { noteSlow_(ms, v); } catch (e) {} }
  return out_(body);
}
function noteSlow_(ms, v) {
  var cache = CacheService.getScriptCache(), list = [];
  try { list = JSON.parse(cache.get('slow_calls') || '[]'); } catch (e) {}
  var st = null;
  try { st = JSON.parse(cache.get(v.ApiCallId) || 'null'); } catch (e) {}
  list.push({ t: Date.now(), ms: ms, ph: st ? st.phase : 'כניסה' });
  cache.put('slow_calls', JSON.stringify(list.slice(-40)), 21600);
}
function doPost(e) {
  var v = (e && e.parameter) || {};
  if (v.action === 'worker' && typeof workerReceive_ === 'function') return out_(workerReceive_(e));   // עדכונים מהשרת הטלפוני
  return out_(safeRoute_(v));
}

// גם אם קורה משהו לא צפוי (למשל לפני שהשיחה נטענה) - המתקשר לא נשאר בשקט
function safeRoute_(v) {
  try { return route_(v); }
  catch (err) {
    try { if (typeof callFailed_ === 'function') callFailed_(err, null, v); } catch (e2) {}
    return hangupMsg_(t_('אירעה תקלה זמנית. אנא נסו שוב מאוחר יותר'));
  }
}

function out_(body) {
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.TEXT);
}

function route_(v) {
  if (KEY && v.key !== KEY) return hangupMsg_(t_('גישה נדחתה'));
  var callId = v.ApiCallId;
  if (!callId) return hangupMsg_(t_('שגיאה'));

  var cache = CacheService.getScriptCache();
  var raw = cache.get(callId);
  if (v.hangup === 'yes') {
    // ניתוק באמצע השיחה: שומרים את מה שכבר נאמר / הוקלט, כדי שלא יאבד (מסומן "לבדיקה")
    try {
      var hs = raw ? JSON.parse(raw) : null;
      if (hs && typeof saveOnHangup_ === 'function') saveOnHangup_(hs);
    } catch (e) {}
    cache.remove(callId);
    return '';
  }

  var caller = String(v.ApiPhone || '').replace(/\D/g, '');
  if (IGNORE_CALLERS.indexOf(caller) >= 0) caller = '';
  var s = raw ? JSON.parse(raw) : newState_(caller);
  if (!s.start) { s.start = Math.floor(Date.now() / 1000); s.rawPhone = String(v.ApiPhone || '').replace(/\D/g, ''); }
  if (!s.ext && v.ApiExtension) s.ext = String(v.ApiExtension);   // מיקום השלוחה בימות (בשביל הקלטת הודעות)

  var body;
  try {
    if (s.waiting && v.hasOwnProperty(s.waiting)) body = answer_(s, v[s.waiting]);
    else body = ask_(s, '');
  } catch (err) {
    // תקלה באמצע שיחה: המתקשר שומע הודעה מסודרת, ונשלחת התראה עם מה שנאמר עד עכשיו
    try { if (typeof callFailed_ === 'function') callFailed_(err, s, v); } catch (e2) {}
    cache.remove(callId);
    return hangupMsg_(t_('אירעה תקלה זמנית. אנא נסו שוב מאוחר יותר. סליחה על אי הנעימות'));
  }

  if (/go_to_folder=hangup$/.test(body)) cache.remove(callId);
  else cache.put(callId, JSON.stringify(s), 21600);
  return body;
}

// ---------------------------------------------------------------- תחביר ימות
function clean_(x) {
  return String(x == null ? '' : x).replace(/[.\-'"&=,\n\r\t*#״׳]/g, ' ').replace(/\s+/g, ' ').trim();
}
// כל משפט נשלח כקטע נפרד, כך שהקריין עוצר בין המשפטים ולא מקריא הכל בנשימה אחת
function t_(x) {
  // גמ"ח: הגרשיים נמחקים בניקוי, אז כותבים "גמח" כדי שהקריין יקרא מילה אחת
  var parts = String(x == null ? '' : x).replace(/גמ["״׳']ח/g, 'גמח').split(/[.!?:;]+\s*/).map(clean_).filter(Boolean);
  return parts.length ? parts.map(function (p) { return 't-' + p; }).join('.') : 't-';
}
function d_(x) { return 'd-' + String(x || '').replace(/\D/g, ''); }
function n_(x) { return 'n-' + String(x || '').replace(/\D/g, ''); }
function msgs_() {
  return Array.prototype.slice.call(arguments)
    .filter(function (p) { return p && !/^[tdn]-$/.test(p); }).join('.');
}
function readVoiceLong_(prompts, param) {
  // param, לבקש שוב, voice, שפה, חסימת הקשות, מקס' ספרות, מנוע הקלטות, שניות שקט לסיום, אורך מקס'
  return 'read=' + prompts + '=' + [param, 'no', 'voice', STT_LANG, 'yes', '', 'yes', SILENCE_SEC, '40'].join(',');
}
function readTap_(prompts, param, maxD, minD, allowed, secWait) {
  var o = [param, 'no', maxD, minD, secWait || 7, 'No', 'yes', 'no', '', allowed || '', '', 'no', '', ''];
  return 'read=' + prompts + '=' + o.join(',');
}
// הקלדת טקסט בעברית במקשי הטלפון (מקלדת עברית של ימות)
function readKeyboard_(prompts, param) {
  var o = [param, 'no', '', 1, 25, 'HebrewKeyboard', 'no', 'no', '', '', '', 'no', '', ''];
  return 'read=' + prompts + '=' + o.join(',');
}
function hangupMsg_() {
  return 'id_list_message=' + msgs_.apply(null, arguments) + '&go_to_folder=hangup';
}

// ---------------------------------------------------------------- לוגיקת השיחה
// שלבים: details (או שאלות נפרדות אחרי 2 כישלונות) -> (house) -> confirm -> [3: שמיעת איות לכל שם -> אישור / איות אחר / הקלדה] -> טלפון -> (house) -> caller / phone -> phoneConfirm -> שמירה
function newState_(caller) {
  var f = typeof firstPhase_ === 'function' ? firstPhase_() : { phase: 'details', kind: 'reg' };
  return { phase: f.phase, kind: f.kind, seq: 0, empty: 0, d: {}, heard: '', phone: '', pending: '',
           waiting: '', caller: caller, welcomed: false };
}
function nextParam_(s) { s.seq++; s.waiting = 'p' + s.seq; return s.waiting; }
function validPhone_(n) { return /^0\d{8,9}$/.test(n || ''); }

function ask_(s, prefix) {
  if (!s.welcomed) {
    var sp = typeof specialNow_ === 'function' ? specialNow_() : null;
    prefix = msgs_(t_(msg_('welcome')), sp && sp.text ? t_(sp.text) : '', prefix);
    s.welcomed = true;
  }
  if (s.phase === 'closed') return hangupMsg_(prefix);   // כל האפשרויות סגורות זמנית
  // תושב שכבר רשום: מקריאים את הכתובת הקיימת ושואלים אם לעדכן
  if (typeof knownAsk_ === 'function' && (s.phase === 'details' || s.phase === 'rRecord') && !s.knownChecked) {
    var kn = knownAsk_(s, prefix);
    if (kn) return kn;
  }
  switch (s.phase) {
    case 'menu':
      return menuAsk_(s, prefix);
    case 'details':
      return readVoiceLong_(msgs_(prefix, t_(msg_('askDetails'))), nextParam_(s));
    case 'stepNames':
      return readVoiceLong_(msgs_(prefix, t_(msg_('onlyNames'))), nextParam_(s));
    case 'stepStreet':
      return readVoiceLong_(msgs_(prefix, t_(msg_(s.knownMode === 'addr' ? 'knownAddr' : 'stepStreet'))), nextParam_(s));
    case 'house':
      return readTap_(msgs_(prefix, t_('רחוב'), t_(s.d.street), t_(msg_('askHouse'))), nextParam_(s), 4, 1, '', 10);
    case 'spell': {
      // ברירת המחדל מוקראת ראשונה ("לאישור הקש 1"), אחריה האיותים האחרים, ו-9 להקלדה
      var q = s.spellQ[0];
      var parts = [prefix, t_(FIELD_LABEL[q.field]), t_(q.options[0]), t_('נכתב'),
                   t_(spellOut_(q.options[0])), t_('אם זה נכון, הקישו 1')];
      var keys = [1];
      q.options.slice(1).forEach(function (opt, i) {
        parts.push(t_('לאיות, ' + spellOut_(opt) + ', הקישו ' + (i + 2)));
        keys.push(i + 2);
      });
      parts.push(t_('להקלדת השם במקשים, הקישו 9'));
      keys.push(9);
      return readTap_(msgs_.apply(null, parts), nextParam_(s), 1, 1, keys.join('.'), 10);
    }
    case 'type':
      return readKeyboard_(msgs_(prefix, t_('נא להקליד את ' + FIELD_LABEL[s.typeTarget.field] +
                                    ' במקלדת הטלפון ובסיום להקיש סולמית')), nextParam_(s));
    case 'confirm':
      return readTap_(msgs_(prefix, t_(msg_('confirmIntro')),
        s.d.first ? t_(msg_('lblFirst')) : '', s.d.first ? t_(s.d.first) : '',
        s.d.wife ? t_(msg_('lblWife')) : '', s.d.wife ? t_(s.d.wife) : '',
        t_(msg_('lblLast')), t_(s.d.last),
        s.d.street ? t_(msg_('lblAddr')) : '', s.d.street ? t_(typeof sayStreet_ === 'function' ? sayStreet_(s.d.street) : s.d.street) : '', s.d.street ? n_(s.d.house) : '',
        t_(msg_('confirmKeys'))), nextParam_(s), 1, 1, '1.2.3');
    case 'caller':
      return readTap_(msgs_(prefix, t_(msg_('askCaller')), d_(s.caller),
        t_(msg_('callerKeys'))), nextParam_(s), 1, 1, '1.2');
    case 'phone':
      return readTap_(msgs_(prefix, t_(msg_('askPhone'))), nextParam_(s), 10, 9, '', 10);
    case 'phoneConfirm':
      return readTap_(msgs_(prefix, t_('הקשתם'), d_(s.pending),
        t_('אם נכון, הקישו 1. להקשה מחדש, 2')), nextParam_(s), 1, 1, '1.2');
    case 'phoneHow':                                     // עדכון טלפון לתושב רשום: להחליף את הקודם או להוסיף
      return readTap_(msgs_(prefix, t_(msg_('knownPhoneHow'))), nextParam_(s), 1, 1, '1.2');
  }
  var extra = gemachAsk_(s, prefix) || messageAsk_(s, prefix) || recordAsk_(s, prefix);
  if (extra) return extra;
  return hangupMsg_(t_('שגיאה'));
}

// אחרי הפירוק: קודם בחירת איותים (אם יש), אחר כך מספר בית (אם חסר), ואז אישור
function nextAfterParse_(s) {
  if (s.spellQ && s.spellQ.length) s.phase = 'spell';
  else if (!s.d.house) s.phase = 'house';
  else s.phase = 'confirm';
  return ask_(s, '');
}

function afterAddress_(s) {
  s.phase = validPhone_(s.caller) ? 'caller' : 'phone';
  return ask_(s, '');
}

function statusColor_(st) {
  return st === STATUS_CHECK ? COLOR_CHECK : st === STATUS_NAME ? COLOR_NAME :
         st === STATUS_FIXED ? COLOR_FIXED : st === STATUS_BAD ? COLOR_BAD : null;
}

function statusRule_() {
  return SpreadsheetApp.newDataValidation()
    .requireValueInList([STATUS_OK, STATUS_FIXED, STATUS_NAME, STATUS_CHECK, STATUS_BAD], true)
    .setAllowInvalid(true).build();
}

// צבע השורה נקבע לפי הסטטוס, ומשתנה לבד כשמשנים את הסטטוס ידנית
function applyStatusFormatting_(sheet) {
  var maxRows = Math.max(sheet.getMaxRows(), 2);
  var rng = sheet.getRange(2, 1, maxRows - 1, HEADERS.length);
  rng.setBackground(null);                                        // צבעים קבועים ישנים מתבטלים
  var colL = String.fromCharCode(64 + COL_STATUS);
  var keep = sheet.getConditionalFormatRules().filter(function (r) {
    var f = r.getBooleanCondition && r.getBooleanCondition();
    var vals = f ? f.getCriteriaValues() : [];
    return !(vals.length && String(vals[0]).indexOf('=$' + colL + '2=') === 0);
  });
  var doneL = String.fromCharCode(64 + COL_DONE);
  keep = keep.filter(function (r) {
    var f = r.getBooleanCondition && r.getBooleanCondition();
    var vals = f ? f.getCriteriaValues() : [];
    return !(vals.length && String(vals[0]) === '=$' + doneL + '2=TRUE');
  });
  keep.push(SpreadsheetApp.newConditionalFormatRule()                 // "טופל" קודם לכל צבע אחר
    .whenFormulaSatisfied('=$' + doneL + '2=TRUE').setBackground(COLOR_DONE).setRanges([rng]).build());
  [STATUS_BAD, STATUS_CHECK, STATUS_NAME, STATUS_FIXED].forEach(function (st) {
    keep.push(SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$' + colL + '2="' + st + '"')
      .setBackground(statusColor_(st)).setRanges([rng]).build());
  });
  sheet.setConditionalFormatRules(keep);
  sheet.getRange(2, COL_STATUS, maxRows - 1, 1).setDataValidation(statusRule_());
}

function isEmpty_(ans) { return !clean_(ans) || String(ans).toLowerCase() === 'none'; }

function addHeard_(s, ans) { s.heard = (s.heard ? s.heard + ' | ' : '') + ans; }

// סופר ניסיון שלא הצליח. מחזיר true כשהגענו למקסימום
function failed_(s) {
  s.fails = (s.fails || 0) + 1;
  return s.fails >= MAX_PARSE_FAILS;
}

// אחרי 2 ניסיונות: לא שואלים יותר. שומרים את מה שיש + כל מה שנאמר, ומסמנים "לבדיקה"
function rawSave_(s, partial, reason) {
  s.d = partial || {};
  applyDefaultSpellings_(s.d);
  s.nameNotes = typeof fixGivenNames_ === 'function' ? fixGivenNames_(s.d) : [];
  if (!fullName_(s.d)) s.d.last = '';
  s.raw = true;
  s.checks = [reason + ' - להאזין להקלטה'];
  s.phase = validPhone_(s.caller) ? 'caller' : 'phone';   // שואלים על הטלפון גם כאן
  return ask_(s, t_(msg_('rawNote')));
}

function finish_(s) {
  if (s.kind === 'gemach') { saveGemach_(s); return hangupMsg_(t_(msg_('gSaved'))); }
  if (s.kind === 'msg') { saveMessage_(s); return hangupMsg_(t_(msg_('mSaved'))); }
  saveRow_(s);
  return hangupMsg_(t_(s.raw ? msg_('rawSaved') : msg_('saved')));
}

function answer_(s, ans) {
  ans = String(ans == null ? '' : ans).trim();

  if (s.phase === 'menu') return menuAnswer_(s, ans);
  var extra = knownAnswer_(s, ans) || gemachAnswer_(s, ans) || messageAnswer_(s, ans) || recordAnswer_(s, ans);
  if (extra) return extra;

  switch (s.phase) {
    case 'details': {
      if (isEmpty_(ans)) {
        if (++s.empty >= MAX_EMPTY) return hangupMsg_(t_(msg_('noAnswer')));
        return ask_(s, t_(msg_('notHeard')));
      }
      s.empty = 0;
      addHeard_(s, ans);
      var r = parseDetails_(ans, getStreets_());
      if (r.error === 'street' && r.names) {               // השמות זוהו - מבקשים רק את הרחוב
        s.streetTries = 1;
        applyDefaultSpellings_(r.names);
        s.nameNotes = typeof fixGivenNames_ === 'function' ? fixGivenNames_(r.names) : [];
        s.d = r.names; s.d.house = '';                      // מספר הבית שנאמר עם רחוב שגוי לא נשמר
        s.phase = 'stepStreet';
        return ask_(s, t_(msg_('onlyStreet')));
      }
      if (r.error === 'names') {                            // הרחוב זוהה - מבקשים רק את השמות
        if (failed_(s)) return rawSave_(s, { street: r.street, house: r.house }, 'השמות לא זוהו');
        s.d = { street: r.street, house: r.house };
        s.phase = 'stepNames';
        return ask_(s, '');
      }
      if (r.error) {
        if (failed_(s)) return rawSave_(s, null, 'הפרטים לא זוהו');
        return ask_(s, t_(r.error === 'street' ? msg_('noStreet') : msg_('noNames')));
      }
      applyDefaultSpellings_(r);
      s.nameNotes = typeof fixGivenNames_ === 'function' ? fixGivenNames_(r) : [];
      s.d = r;
      s.checks = r.checks || [];
      s.spellQ = [];
      return nextAfterParse_(s);
    }
    case 'stepNames': {
      if (isEmpty_(ans)) {
        if (++s.empty >= MAX_EMPTY) return hangupMsg_(t_(msg_('noAnswer')));
        return ask_(s, t_(msg_('notHeard')));
      }
      s.empty = 0;
      addHeard_(s, ans);
      var nm = parseNames_(splitWords_(ans).filter(function (w) { return !/^\d+$/.test(w); }));
      if (!nm) return rawSave_(s, s.d, 'השמות לא זוהו');
      applyDefaultSpellings_(nm);
      s.nameNotes = typeof fixGivenNames_ === 'function' ? fixGivenNames_(nm) : [];
      s.d.first = nm.first; s.d.wife = nm.wife; s.d.last = nm.last;
      s.checks = (s.checks || []).concat(nm.checks || []);
      s.spellQ = [];
      return nextAfterParse_(s);
    }
    case 'stepStreet': {
      if (isEmpty_(ans)) {
        if (++s.empty >= MAX_EMPTY) return hangupMsg_(t_(msg_('noAnswer')));
        return ask_(s, t_(msg_('notHeard')));
      }
      s.empty = 0;
      addHeard_(s, ans);
      var st = matchStreet_(splitWords_(ans), getStreets_());
      if (!st) {
        s.streetTries = (s.streetTries || 1) + 1;
        if (s.streetTries >= MAX_STREET_TRIES) return rawSave_(s, s.d, 'הרחוב לא זוהה ' + MAX_STREET_TRIES + ' פעמים');
        return ask_(s, t_(msg_('unknownStreet')));
      }
      s.d.street = st.street;
      s.d.house = st.house || '';
      s.checks = (s.checks || []).concat(st.checks || []);
      applyDefaultSpellings_(s.d);
      s.spellQ = [];
      return nextAfterParse_(s);
    }
    case 'spell': {
      var q = s.spellQ[0];
      if (ans === '9') {
        s.typeTarget = { field: q.field, index: q.index, back: 'spell' };
        s.phase = 'type';
        return ask_(s, '');
      }
      var idx = parseInt(ans, 10) - 1;
      if (!(idx >= 0 && idx < q.options.length)) return ask_(s, '');
      setWord_(s.d, q.field, q.index, q.options[idx]);
      s.spellQ.shift();
      return nextAfterParse_(s);
    }
    case 'type': {
      var typed = clean_(ans);
      if (!typed || /^\d+$/.test(typed)) {
        s.typeFails = (s.typeFails || 0) + 1;
        if (s.typeFails < 2) return ask_(s, t_('לא התקבל שם'));
        typed = '';                                               // אחרי 2 ניסיונות - משאירים את האיות הקיים
      }
      s.typeFails = 0;
      if (!typed) { s.spellQ.shift(); return nextAfterParse_(s); }
      var tt = s.typeTarget;
      if (tt.index >= 0) setWord_(s.d, tt.field, tt.index, typed);
      else s.d[tt.field] = typed;
      s.spellQ.shift();
      return nextAfterParse_(s);
    }
    case 'house': {
      var h = ans.replace(/\D/g, '');
      if (!h) return ask_(s, '');
      s.d.house = h;
      return nextAfterParse_(s);
    }
    case 'confirm':
      if (ans === '1') return afterAddress_(s);
      if (ans === '3') { s.spellQ = buildSpellQueue_(s.d); s.nameNotes = []; return nextAfterParse_(s); }
      if (ans !== '2') return ask_(s, '');                       // מקש אחר - שואלים שוב
      if (failed_(s)) return rawSave_(s, s.d, 'המתקשר ביקש לומר שוב פעמיים');
      s.checks = [];
      if (s.knownMode === 'addr') { s.d.street = ''; s.d.house = ''; s.streetTries = 1; s.phase = 'stepStreet'; return ask_(s, ''); }
      s.phase = 'details';
      return ask_(s, '');
    case 'caller':
      if (ans === '1') { s.phone = s.caller; return finish_(s); }
      if (ans !== '2') return ask_(s, '');
      s.phase = 'phone';
      return ask_(s, '');
    case 'phone': {
      var p = ans.replace(/\D/g, '');
      if (!validPhone_(p)) return ask_(s, t_(p ? msg_('badPhone') : 'לא הוקש מספר'));
      s.pending = p;
      s.phase = 'phoneConfirm';
      return ask_(s, '');
    }
    case 'phoneHow':
      if (ans !== '1' && ans !== '2') return ask_(s, '');
      s.phoneHow = ans === '1' ? 'replace' : 'add';
      return finish_(s);
    case 'phoneConfirm':
      if (ans === '1' && s.knownMode === 'phone') { s.phone = s.pending; s.phase = 'phoneHow'; return ask_(s, ''); }
      if (ans === '1') { s.phone = s.pending; return finish_(s); }
      if (ans !== '2') return ask_(s, '');
      s.phase = 'phone';
      return ask_(s, '');
  }
  return ask_(s, '');
}
// ---------------------------------------------------------------- פירוק המשפט
// "דוד ואתי כהן חזון איש 12" -> first, wife, last, street, house
function parseDetails_(text, streets) {
  var words = splitWords_(text);
  words = words.filter(function (w) { return !/^(רחוב|רח|ברחוב|גר|גרים|בעיר|מודיעין|עילית|כתובת)$/.test(w); });

  // מספר הבית: נלקח מסוף המשפט (כדי ששם כמו "בת שבע" לא ייחשב למספר)
  var hn = findHouseNumber_(words, 2);
  var numIdx = hn.index, house = hn.house;
  var before = numIdx >= 0 ? words.slice(0, numIdx) : words;
  var extra = numIdx >= 0 ? extraWords_(words.slice(numIdx + 1)) : '';

  // הרחוב: 1 עד 4 המילים האחרונות לפני המספר, הדומות ביותר לרחוב ברשימה
  var best = null;
  for (var k = 1; k <= 4 && k <= before.length; k++) {
    var cand = before.slice(before.length - k).join(' ');
    streets.forEach(function (st) {
      var sc = similarity_(cand, st);
      if (!best || sc > best.score + 0.001 || (Math.abs(sc - best.score) <= 0.001 && k > best.k))
        best = { street: st, score: sc, k: k };
    });
  }
  if (!best || best.score < STREET_MIN_SCORE) {
    // הרחוב לא זוהה - מנחשים את השמות, כדי לבקש מהמתקשר רק את הרחוב
    return { error: 'street', names: guessNames_(before), house: house };
  }

  var nm = parseNames_(before.slice(0, before.length - best.k));
  if (!nm) return { error: 'names', street: best.street, house: house };
  nm.street = best.street;
  nm.house = house;
  if (best.score < STREET_SURE_SCORE)
    nm.checks.push('הרחוב תוקן: נשמע "' + before.slice(before.length - best.k).join(' ') + '"');
  if (extra) nm.checks.push('נאמר גם: ' + extra);
  return nm;
}

// ["דוד","ואתי","כהן"] -> {first, wife, last}. מחזיר null אם אין לפחות שם ושם משפחה
function parseNames_(names) {
  names = names.slice();
  // תואר בתחילת המשפט (הרב, מר, גברת...) - מדלגים עליו
  if (/^(הרב|הר|רבי|ר|מר|האדון|גברת|הגברת|מרת|גב)$/.test(names[0] || '')) names = names.slice(1);
  if (names.length < 2) return null;

  // שם המשפחה נאמר ראשון: "אטינגר נתנאל ורחל" / "כהן משה"
  var sf = surnameFirst_(names);
  if (sf) return withNameChecks_(sf);

  // זוג: המילה הראשונה (לא הראשונה במשפט) שמתחילה ב-ו היא שם האישה
  for (var j = 1; j < names.length - 1; j++) {
    if (/^ו/.test(names[j]) && names[j].length > 2) {
      return withNameChecks_({ first: names.slice(0, j).join(' '), wife: names[j].replace(/^ו/, ''),
                               last: names.slice(j + 1).join(' ') });
    }
  }
  // אדם אחד: המילה האחרונה היא שם המשפחה (כולל "בן", "בר" וכו' שלפניה)
  var cut = names.length - 1;
  if (cut >= 2 && /^(בן|בר|אבן|די|דה|אל|בית)$/.test(names[cut - 1])) cut--;
  return withNameChecks_({ first: names.slice(0, cut).join(' '), wife: '', last: names.slice(cut).join(' ') });
}

// זיהוי סדר הפוך (משפחה ואז שם), לפי רשימות השמות הפרטיים ושמות המשפחה
function nameCount_(w) {
  if (typeof namesIndex_ !== 'function') return 0;
  var e = namesIndex_().first[normSpell_(w)];
  return e ? e.c : 0;
}
function isSurname_(w) {
  return typeof namesIndex_ === 'function' && !!namesIndex_().sur[normSpell_(w)];
}
// מילה שהיא כנראה שם משפחה ולא שם פרטי
function looksSurname_(w) { return isSurname_(w) && nameCount_(w) < 50; }

function surnameFirst_(names) {
  if (typeof namesIndex_ !== 'function') return null;
  var n = names.length, lastW = names[n - 1];
  // "אטינגר נתנאל ורחל": השמות נגמרים ב-ו+שם פרטי מוכר, אז שם המשפחה נאמר בהתחלה
  if (n >= 3 && /^ו/.test(lastW) && lastW.length > 2 && nameCount_(lastW.slice(1)) >= 50 && !isSurname_(lastW)) {
    return { first: names[n - 2], wife: lastW.slice(1), last: names.slice(0, n - 2).join(' ') };
  }
  // "כהן משה": שם משפחה ואז שם פרטי נפוץ
  if (n === 2 && looksSurname_(names[0]) && nameCount_(names[1]) >= 200 && !looksSurname_(names[1])) {
    return { first: names[1], wife: '', last: names[0] };
  }
  return null;
}

// שם פרטי או שם משפחה של יותר משתי מילים - כנראה נכנסו מילים מיותרות
function withNameChecks_(nm) {
  nm.checks = [];
  if (nm.first.split(' ').length > 2 || nm.last.split(' ').length > 2)
    nm.checks.push('שמות ארוכים מהרגיל - לבדוק');
  return nm;
}

// מילים שנאמרו אחרי מספר הבית. מילות נימוס לא נחשבות
function extraWords_(ws) {
  return ws.filter(function (w) {
    return !/^(תודה|רבה|שלום|זהו|זה|הכל|כן|אה|אמ|אממ|בבקשה|יום|טוב|ו?להתראות)$/.test(w);
  }).join(' ');
}

// כשהרחוב לא זוהה: זוג = עד המילה שאחרי שם האישה. אדם אחד = שתי המילים הראשונות
function guessNames_(words) {
  var w = words.slice();
  if (/^(הרב|הר|רבי|ר|מר|האדון|גברת|הגברת|מרת|גב)$/.test(w[0] || '')) w = w.slice(1);
  for (var j = 1; j < w.length - 1; j++)
    if (/^ו/.test(w[j]) && w[j].length > 2) {
      // "אטינגר נתנאל ורחל ..." - משפחה קודם: השמות נגמרים בשם האישה
      if (j >= 2 && isSurname_(w[0]) && nameCount_(w[0]) < nameCount_(w[j - 1])) return parseNames_(w.slice(0, j + 1));
      return parseNames_(w.slice(0, j + 2));
    }
  return w.length >= 2 ? parseNames_(w.slice(0, 2)) : null;
}

// ---------------------------------------------------------------- איותים
function findGroup_(word) {
  var key = normSpell_(word), groups = getSpellGroups_();
  for (var g = 0; g < groups.length; g++)
    if (groups[g].some(function (v) { return normSpell_(v) === key; })) return groups[g];
  return null;
}

// כל שם שיש לו כמה צורות כתיב נשמר אוטומטית באיות ברירת המחדל
function applyDefaultSpellings_(d) {
  ['first', 'wife', 'last'].forEach(function (field) {
    if (!d[field]) return;
    d[field] = d[field].split(' ').map(function (w) {
      var g = findGroup_(w);
      return g ? g[0] : w;
    }).join(' ');
  });
}

// שמיעת איות: כל מילה בכל שם. האיות הנוכחי ראשון, אחריו איותים אחרים מהרשימה (אם יש)
function buildSpellQueue_(d) {
  var q = [];
  ['first', 'wife', 'last'].forEach(function (field) {
    if (!d[field]) return;
    d[field].split(' ').forEach(function (word, i) {
      var g = findGroup_(word) || [];
      var opts = [word].concat(g.filter(function (v) { return normSpell_(v) !== normSpell_(word); }));
      q.push({ field: field, index: i, word: word, options: opts.slice(0, 8) });
    });
  });
  return q;
}

var FIELD_LABEL = { first: 'השם', wife: 'שם האישה', last: 'שם המשפחה' };

function setWord_(d, field, index, word) {
  var ws = d[field].split(' ');
  ws[index] = word;
  d[field] = ws.join(' ');
}

function normSpell_(x) {
  return String(x || '').replace(/["'״׳\s]/g, '').replace(/ך/g, 'כ').replace(/ם/g, 'מ')
    .replace(/ן/g, 'נ').replace(/ף/g, 'פ').replace(/ץ/g, 'צ');
}

var LETTER_NAMES = { 'א': 'אלף', 'ב': 'בית', 'ג': 'גימל', 'ד': 'דלת', 'ה': 'הא', 'ו': 'וו', 'ז': 'זין',
  'ח': 'חית', 'ט': 'טית', 'י': 'יוד', 'כ': 'כף', 'ך': 'כף סופית', 'ל': 'למד', 'מ': 'מם', 'ם': 'מם סופית',
  'נ': 'נון', 'ן': 'נון סופית', 'ס': 'סמך', 'ע': 'עין', 'פ': 'פא', 'ף': 'פא סופית', 'צ': 'צדי',
  'ץ': 'צדי סופית', 'ק': 'קוף', 'ר': 'ריש', 'ש': 'שין', 'ת': 'תו' };

// "וייס" -> "וו יוד יוד סמך"
function spellOut_(word) {
  return String(word).split('').map(function (ch) { return LETTER_NAMES[ch] || ''; })
    .filter(String).join(' ');
}

function getSpellGroups_() {
  var cache = CacheService.getScriptCache();
  var c = cache.get('spell_v2');
  if (c) return JSON.parse(c);
  var groups = [];
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('איותים');
  if (sh && sh.getLastRow() > 1) {
    groups = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues()
      .map(function (row) { return row.map(function (x) { return String(x).trim(); }).filter(String); })
      .filter(function (g) { return g.length > 1; });
  }
  if (!groups.length) groups = SPELLINGS.map(function (g) { return g.split('|'); });
  cache.put('spell_v2', JSON.stringify(groups), 600);
  return groups;
}

function createSpellTab_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName('איותים') || ss.insertSheet('איותים');
  if (sh.getLastRow() > 1) return;
  sh.clear();
  sh.setRightToLeft(true);
  sh.getRange(1, 1, 1, 3).setValues([['איות 1', 'איות 2', 'איות 3 (אפשר עוד עמודות)']]).setFontWeight('bold');
  var rows = SPELLINGS.map(function (g) { var a = g.split('|'); while (a.length < 3) a.push(''); return a.slice(0, 3); });
  sh.getRange(1, 1, 1, 3).setValues([['ברירת מחדל', 'איות נוסף', 'איות נוסף']]);
  sh.getRange(2, 1, rows.length, 3).setValues(rows);
}

// לשלב הנפרד: "חזון איש 12" -> {street, house}
function matchStreet_(words, streets) {
  words = words.filter(function (w) { return !/^(רחוב|רח|ברחוב|מודיעין|עילית)$/.test(w); });
  var hn = findHouseNumber_(words, 1);
  var numIdx = hn.index, house = hn.house;
  var cand = (numIdx >= 0 ? words.slice(0, numIdx) : words).join(' ');
  var best = null;
  streets.forEach(function (st) {
    var sc = similarity_(cand, st);
    if (!best || sc > best.score) best = { street: st, score: sc };
  });
  if (!best || best.score < STREET_MIN_SCORE) return null;
  var checks = [];
  if (best.score < STREET_SURE_SCORE) checks.push('הרחוב תוקן: נשמע "' + cand + '"');
  if (numIdx >= 0) { var ex = extraWords_(words.slice(numIdx + 1)); if (ex) checks.push('נאמר גם: ' + ex); }
  return { street: best.street, house: house, checks: checks };
}

function norm_(x) {
  x = String(x == null ? '' : x).replace(/["'״׳]/g, '');
  return clean_(x).replace(/^שד /, 'שדרות ').replace(/ך/g, 'כ').replace(/ם/g, 'מ').replace(/ן/g, 'נ').replace(/ף/g, 'פ')
                  .replace(/ץ/g, 'צ').replace(/\s+/g, ' ').trim();
}
// שמות אחרים שאנשים אומרים לרחוב -> השם הרשמי ברשימה
var STREET_ALIASES = {
  'רשבי': 'רבי שמעון בר יוחאי', 'רבי שמעון': 'רבי שמעון בר יוחאי', 'שמעון בר יוחאי': 'רבי שמעון בר יוחאי',
  'בעל שם טוב': 'בעש"ט', 'הבעל שם טוב': 'בעש"ט',
  'הגאון מוילנא': 'הגר"א', 'הגאון מווילנא': 'הגר"א', 'הגאון מוילנה': 'הגר"א', 'הגאון מווילנה': 'הגר"א',
  'שך': 'שפתי הכהן', 'הש ך': 'שפתי הכהן', 'השך': 'שפתי הכהן', 'ש ך': 'שפתי הכהן',
  'טז': 'טורי זהב', 'הטז': 'טורי זהב', 'ט ז': 'טורי זהב', 'הט ז': 'טורי זהב',
  'יהודה הנשיא': 'רבי יהודה הנשיא', 'רי הנשיא': 'רבי יהודה הנשיא', 'ר י הנשיא': 'רבי יהודה הנשיא', 'רבי הנשיא': 'רבי יהודה הנשיא',
  'רבי נתן': 'רבי נתן צבי',
  'רבנו תם': 'רבינו תם', 'רבינו תם': 'רבינו תם', 'השלה': 'השל"ה', 'שלה': 'השל"ה', 'השלה הקדוש': 'השל"ה',
  'דגל התורה': 'קרית דגל התורה', 'אבן גבירול': 'אבן גבירול', 'אבודרהם': 'אבודרהם', 'אבודרהם': 'אבודרהם'
};
function streetAlias_(a) {
  var k = String(a || '').replace(/["'״׳]/g, '').replace(/\s+/g, ' ').trim();
  var n = k.replace(/ /g, '');                // "רשב י" (הגרשיים פיצלו את המילה) -> "רשבי"
  var hit = STREET_ALIASES[k] || STREET_ALIASES[k.replace(/^ה/, '')] || STREET_ALIASES[n] || STREET_ALIASES[n.replace(/^ה/, '')];
  if (hit) return hit;
  // כינויים שאושרו בלוח (סטטיסטיקה > טעויות זיהוי): מה שנשמע -> הרחוב הנכון
  var my = typeof settings_ === 'function' ? settings_().aliases || {} : {};
  return my[aliasKey_(a)] || '';
}
function aliasKey_(a) {
  return String(a || '').replace(/["'״׳\s]/g, '').replace(/ך/g, 'כ').replace(/ם/g, 'מ').replace(/ן/g, 'נ').replace(/ף/g, 'פ').replace(/ץ/g, 'צ');
}

function similarity_(a, b) {
  var al = streetAlias_(a);
  if (al) return al === b ? 1 : 0;           // שם חלופי מוכר - רק הרחוב שלו מתאים
  a = norm_(a); b = norm_(b);
  var best = 0;
  var strip = function (x) { return x.replace(/^(שדרות|משעול|סמטת|דרך|רחוב) /, '').replace(/^(רבי|הרב|רב|ר) /, ''); };
  [[a, b], [a.replace(/^ה/, ''), b.replace(/^ה/, '')], [a.replace(/ /g, ''), b.replace(/ /g, '')],
   [strip(a), strip(b)]]
    .forEach(function (p) {
      var m = Math.max(p[0].length, p[1].length);
      if (m) best = Math.max(best, 1 - levenshtein_(p[0], p[1]) / m);
    });
  return best;
}
function levenshtein_(a, b) {
  var prev = [], cur, i, j;
  for (j = 0; j <= b.length; j++) prev[j] = j;
  for (i = 1; i <= a.length; i++) {
    cur = [i];
    for (j = 1; j <= b.length; j++)
      cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
    prev = cur;
  }
  return prev[b.length];
}

// מפרק משפט למילים. "ו" שנכתבה כמילה נפרדת ("דוד ו אתי") מוצמדת למילה שאחריה
function splitWords_(text) {
  var ws = clean_(text).replace(/(\d+)/g, ' $1 ').split(' ').filter(String), out = [];
  for (var i = 0; i < ws.length; i++) {
    if (ws[i] === 'ו' && i + 1 < ws.length && !/^\d/.test(ws[i + 1])) { out.push('ו' + ws[i + 1]); i++; }
    else out.push(ws[i]);
  }
  return out;
}

// מספר הבית: המספר הראשון בספרות (ספרות לא מופיעות בשמות). אם אין ספרות - מספר במילים
// באחת משלוש המילים האחרונות בלבד, כדי ששם כמו "בת שבע" לא ייחשב למספר
function findHouseNumber_(words, minIdx) {
  for (var i = minIdx; i < words.length; i++)
    if (/^\d+$/.test(words[i])) return { index: i, house: words[i] };
  for (var j = Math.max(minIdx, words.length - 3); j < words.length; j++) {
    var n = hebNum_(words.slice(j));
    if (n) return { index: j, house: String(n) };
  }
  return { index: -1, house: '' };
}

// מספרים במילים: "שתים עשרה", "עשרים ושלוש" וכו'
function hebNum_(ws) {
  var U = { 'אחד': 1, 'אחת': 1, 'שתיים': 2, 'שתים': 2, 'שניים': 2, 'שנים': 2, 'שלוש': 3, 'שלושה': 3,
            'ארבע': 4, 'ארבעה': 4, 'חמש': 5, 'חמישה': 5, 'שש': 6, 'שישה': 6, 'שבע': 7, 'שבעה': 7,
            'שמונה': 8, 'תשע': 9, 'תשעה': 9, 'עשר': 10, 'עשרה': 10 };
  var T = { 'עשרים': 20, 'שלושים': 30, 'ארבעים': 40, 'חמישים': 50, 'שישים': 60, 'שבעים': 70,
            'שמונים': 80, 'תשעים': 90, 'מאה': 100 };
  var a = ws[0], b = (ws[1] || '').replace(/^ו/, '');
  if (T[a]) return T[a] + (U[b] && U[b] < 10 ? U[b] : 0);
  if (U[a]) return (U[a] < 10 && (ws[1] === 'עשרה' || ws[1] === 'עשר')) ? U[a] + 10 : U[a];
  return 0;
}

// ---------------------------------------------------------------- רשימת הרחובות
// אם יש לשונית "רחובות" עם שמות - משתמשים בה. אחרת - ברשימה המובנית בקוד.
function getStreets_() {
  var cache = CacheService.getScriptCache();
  var c = cache.get('streets_v2');
  if (c) return JSON.parse(c);
  var list = [];
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('רחובות');
  if (sh && sh.getLastRow() > 1) {
    list = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues()
      .map(function (r) { return String(r[0]).trim(); }).filter(String);
  }
  // הרחובות שבלשונית + הרשימה המובנית (כך רחוב שנוסף לקוד לא "נעלם" אם הלשונית נוצרה לפניו)
  var seen = {};
  list.forEach(function (s) { seen[s] = true; });
  STREETS.forEach(function (s) { if (!seen[s]) list.push(s); });
  cache.put('streets_v2', JSON.stringify(list), 600);
  return list;
}

// יוצר לשונית "רחובות" עם הרשימה המובנית, כדי שיהיה אפשר לערוך אותה בגיליון
function createStreetsTab_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName('רחובות') || ss.insertSheet('רחובות');
  if (sh.getLastRow() > 1) {                       // הלשונית קיימת: מוסיפים לה רק רחובות שחסרים בה
    var have = {};
    sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r) { have[String(r[0]).trim()] = true; });
    var add = STREETS.filter(function (s) { return !have[s]; });
    if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 1).setValues(add.map(function (n) { return [n]; }));
    return;
  }
  sh.clear();
  sh.setRightToLeft(true);
  sh.getRange(1, 1).setValue('רחובות ' + CITY_NAME + ' (אפשר להוסיף ולמחוק)').setFontWeight('bold');
  sh.getRange(2, 1, STREETS.length, 1).setValues(STREETS.map(function (n) { return [n]; }));
  sh.setColumnWidth(1, 260);
}
// ---------------------------------------------------------------- שמירה לגיליון
function saveRow_(s) {
  var lock = LockService.getScriptLock();
  // לא מפילים שיחה בגלל המתנה לנעילה: אחרי 15 שניות שומרים גם בלי (הוספת שורה בגיליון בטוחה גם במקביל)
  var locked = lock.tryLock(15000);
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    ensureLayout_(sheet);
    var d = s.d || {};
    var notes = (s.checks || []).slice();
    // תושב רשום שבחר לעדכן: זה לא כפול, זה עדכון. רושמים את הכתובת הקודמת בהערות
    var dup = s.known ? '' : findDuplicate_(sheet, s);
    if (dup) notes.push(dup);
    var unknown = typeof unknownGivenNames_ === 'function' ? unknownGivenNames_(d) : [];
    var fixedNotes = s.nameNotes || [];
    // סדר עדיפות: לבדיקה (כתום) > שם לא מוכר (תכלת) > שם תוקן (צהוב) > תקין
    var status = notes.length ? STATUS_CHECK : (unknown.length ? STATUS_NAME : (fixedNotes.length ? STATUS_FIXED : STATUS_OK));
    if (unknown.length) notes.push('שם לא מוכר: ' + unknown.join(', '));
    notes = notes.concat(fixedNotes);
    if (s.known && s.knownMode === 'phone') notes.push('עדכון טלפון בלבד (השמות והכתובת מהרשימה). המספר שהתקשר: ' + (s.caller || '') +
      (s.phoneHow === 'replace' ? '. הטלפון החדש מחליף את הקודם' : s.phoneHow === 'add' ? '. הטלפון החדש נוסף לקודם' : ''));
    else if (s.known && s.knownMode === 'addr') notes.push('עדכון כתובת בלבד (השמות מהרשימה). הכתובת הקודמת: ' + [s.known.s, s.known.h].join(' ').trim());
    else if (s.known) notes.push('עדכון לתושב רשום. הכתובת הקודמת: ' + [s.known.s, s.known.h].join(' ').trim());   // מידע בלבד, לא משנה סטטוס
    // השוואה לרשימת התושבים הקיימים (מהקובץ שהועלה): אותה כתובת = כפול, כתובת אחרת = מידע
    var rn = null;
    try { if (typeof residentMatch_ === 'function' && !s.raw && s.knownMode !== 'phone') rn = residentNote_(residentMatch_(d, [s.phone, s.caller])); } catch (e) {}
    if (rn && rn.dup && status !== STATUS_CHECK) status = STATUS_CHECK;
    if (rn && (rn.dup || !s.known)) notes.push(rn.note);
    var first = d.first || (s.raw && !fullName_(d) ? '(לא זוהה)' : '');
    // הגרש (') לפני הטלפון שומר עליו כטקסט, כך שה-0 בהתחלה לא נמחק (הגרש לא מוצג בגיליון)
    sheet.appendRow([new Date(), status, first, d.wife || '', d.last || '', d.street || '', d.house || '', CITY_NAME,
                     s.phone ? "'" + s.phone : '', s.caller ? "'" + s.caller : '', s.heard || '',
                     notes.join('. '), '', false,
                     recordingHint_(s), (s.start || '') + '|' + (s.rawPhone || '') + (s.recPath ? '|' + s.recPath : '')]);
    var row = sheet.getLastRow();
    sheet.getRange(row, COL_DONE).insertCheckboxes();
    // התושב נכנס מיד לזיכרון של "תושב רשום" (בלי לבנות את כל הרשימה מחדש - זה מה שהאט את השיחה הבאה)
    try {
      if (typeof knownPatch_ === 'function' && status !== STATUS_BAD && d.street && d.last)
        knownPatch_([s.phone, s.caller], { f: d.first || '', w: d.wife || '', l: d.last, s: d.street, h: String(d.house || '') });
    } catch (e) {}
    sheet.getRange(row, COL_STATUS).setDataValidation(statusRule_());   // רשימה נפתחת לשינוי ידני
    return row;
  } finally {
    if (locked) lock.releaseLock();
  }
}

// השם המלא של שורה בגיליון
function rowFullName_(r) {
  return fullName_({ first: r[COL_FIRST - 1], wife: r[COL_WIFE - 1], last: r[COL_LAST - 1] });
}

// "אורי וטלי ברגמן" / "אורי ברגמן" - כמו במדריך
function fullName_(d) {
  var given = d.first && d.wife ? d.first + ' ו' + d.wife : (d.first || d.wife || '');
  return (given + ' ' + (d.last || '')).trim();
}

// מוודא שהגיליון במבנה הנוכחי. גיליון במבנה ישן מסודר מחדש אוטומטית לפי שמות העמודות
function ensureLayout_(sheet) {
  if (sheet.getLastRow() === 0) { setupSheet_(sheet); return; }
  var width = sheet.getLastColumn();
  var oldHead = sheet.getRange(1, 1, 1, width).getValues()[0].map(function (x) { return String(x).trim(); });
  if (oldHead[0] !== 'תאריך ושעה') return;                     // מבנה לא מוכר - לא נוגעים
  var same = HEADERS.every(function (h, i) { return oldHead[i] === h; });
  if (same) return;
  if (oldHead.slice(0, HEADERS.length).every(function (h, i) { return !h || h === HEADERS[i]; }) &&
      HEADERS.slice(0, width).every(function (h, i) { return oldHead[i] === h; })) {
    setupSheet_(sheet);                                          // רק עמודות חדשות בסוף
    return;
  }

  var col = function (name) { return oldHead.indexOf(name); };
  var last = sheet.getLastRow();
  var rows = last > 1 ? sheet.getRange(2, 1, last - 1, width).getValues() : [];
  var forms = last > 1 ? sheet.getRange(2, 1, last - 1, width).getFormulas() : [];
  var pick = function (r, name) { var k = col(name); return k >= 0 ? r[k] : ''; };
  var out = rows.map(function (r) {
    var nm = { first: pick(r, 'שם פרטי'), wife: pick(r, 'שם האישה'), last: pick(r, 'שם משפחה') };
    if (col('שם מלא') >= 0) {                               // "אורי וטלי ברגמן" -> שלוש עמודות
      var full = String(pick(r, 'שם מלא') || '');
      var p = parseNames_(splitWords_(full));
      nm = p ? { first: p.first, wife: p.wife, last: p.last } : { first: full, wife: '', last: '' };
    }
    var notes = pick(r, 'הערות');
    var status = pick(r, 'סטטוס') || (notes ? STATUS_CHECK : STATUS_OK);
    return [r[0], status, nm.first || '', nm.wife || '', nm.last || '',
            col('רחוב') >= 0 ? pick(r, 'רחוב') : pick(r, 'כתובת'),
            pick(r, 'מספר בית'), pick(r, 'עיר') || CITY_NAME,
            fixZero_(pick(r, 'טלפון')), fixZero_(pick(r, 'התקשר ממספר')),
            pick(r, 'מה שזוהה בדיבור'), notes, pick(r, 'נשלח במייל'),
            pick(r, 'טופל') === true, pick(r, 'הקלטה'), pick(r, 'נתוני שיחה')];
  });
  // הקישורים להקלטות הם נוסחאות - שומרים אותן כדי שלא יהפכו לטקסט רגיל
  var recForms = forms.map(function (f) { var k = col('הקלטה'); return k >= 0 ? f[k] : ''; });
  sheet.getRange(1, 1, last, Math.max(width, HEADERS.length)).clearContent().clearDataValidations().setBackground(null);
  try { sheet.showColumns(1, Math.max(width, HEADERS.length)); } catch (e) {}
  setupSheet_(sheet);
  if (out.length) {
    sheet.getRange(2, COL_PHONE, out.length, 2).setNumberFormat('@');
    sheet.getRange(2, 1, out.length, HEADERS.length).setValues(out);
    sheet.getRange(2, COL_DONE, out.length, 1).insertCheckboxes();
    recForms.forEach(function (f, i) { if (f) sheet.getRange(i + 2, COL_REC).setFormula(f); });

  }
}

// עד שהסקריפט של ההקלטות מעתיק את הקובץ - הסבר איך למצוא את ההקלטה בימות
function recordingHint_(s) {
  var t = s.start ? Utilities.formatDate(new Date(s.start * 1000), 'Asia/Jerusalem', 'HH:mm') : '';
  return 'בימות: Trash / ApiVoice, טלפון ' + (s.rawPhone || '?') + ', שעה ' + t;
}

function fixZero_(v) {
  var x = String(v == null ? '' : v).replace(/\D/g, '');
  return (x.length === 8 || x.length === 9) && x[0] !== '0' ? '0' + x : x;
}

// להרצה פעם אחת: מחזיר את ה-0 שנמחק במספרי הטלפון בשורות הקיימות
function fixPhones() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  var last = sheet.getLastRow();
  if (last < 2) return;
  var rng = sheet.getRange(2, COL_PHONE, last - 1, 2);
  var vals = rng.getValues().map(function (r) {
    return r.map(function (v) { var x = fixZero_(v); return x ? "'" + x : ''; });
  });
  rng.setNumberFormat('@').setValues(vals.map(function (r) { return r.map(function (v) { return v.replace(/^'/, ''); }); }));
  Logger.log('תוקנו ' + vals.length + ' שורות');
}

// רישום כפול: אותו טלפון, או אותו שם משפחה באותה כתובת
function findDuplicate_(sheet, s) {
  var last = sheet.getLastRow();
  if (last < 2) return '';
  var rows = sheet.getRange(2, 1, last - 1, COL_PHONE).getValues();
  var d = s.d || {};
  var key = normSpell_(fullName_(d)) + '|' + (d.street || '') + '|' + (d.house || '');
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (s.phone && fixZero_(r[COL_PHONE - 1]) === s.phone) return 'כפול? הטלפון כבר רשום בשורה ' + (i + 2);
    if (fullName_(d) && normSpell_(rowFullName_(r)) + '|' + r[COL_STREET - 1] + '|' + r[COL_HOUSE - 1] === key)
      return 'כפול? אותו שם ואותה כתובת בשורה ' + (i + 2);
  }
  return '';
}

function setupSheet_(sheet) {
  sheet.setRightToLeft(true);
  sheet.getRange('I:J').setNumberFormat('@');   // טלפון כטקסט - שומר על ה-0
  sheet.getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm');
  sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  sheet.getRange(1, 1, 1, HEADERS.length)
       .setFontWeight('bold').setFontColor('#ffffff').setBackground('#1f4e78')
       .setHorizontalAlignment('center');
  sheet.setFrozenRows(1);
  sheet.getRange('M:M').setNumberFormat('dd/MM/yyyy HH:mm');
  if (sheet.getLastRow() > 1) sheet.getRange(2, COL_DONE, sheet.getLastRow() - 1, 1).insertCheckboxes();
  try { sheet.hideColumns(COL_CALL); } catch (e) {}
  [140, 80, 100, 100, 120, 140, 70, 100, 110, 110, 260, 260, 120, 60, 260, 120].forEach(function (w, i) { sheet.setColumnWidth(i + 1, w); });
  applyStatusFormatting_(sheet);
}

// להרצה ידנית: מאשר הרשאות, מכין את הגיליון ומוריד את רשימת הרחובות
function setup() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  ensureLayout_(sheet);
  setupSheet_(sheet);   // כותב את הכותרות בשורה 1
  createStreetsTab_();
  createSpellTab_();
  if (typeof createNamesTab_ === 'function') createNamesTab_();
  installMenu();
  createExportTab_();
  if (typeof createExtraTabs_ === 'function') createExtraTabs_();
  if (typeof ensureBackupTrigger_ === 'function') ensureBackupTrigger_();
  CacheService.getScriptCache().remove('streets_v2');
  CacheService.getScriptCache().remove('spell_v2');
  Logger.log('הכל מוכן');
}
// ---------------------------------------------------------------- מייל
// להרצה פעם אחת: מפעיל שליחה יומית אוטומטית, ושולח דוח ניסיון מיד
function setupEmail() {
  var to = typeof emailTo_ === 'function' ? emailTo_() : EMAIL_TO;
  if (!to) throw new Error('יש למלא כתובת מייל בלוח הניהול (לשונית הגדרות) או במשתנה EMAIL_TO בראש הקוד');
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  ensureLayout_(sheet);
  stopEmail();
  if (typeof syncReportTrigger_ === 'function') { PropertiesService.getScriptProperties().deleteProperty('report_hour'); syncReportTrigger_(); }
  else ScriptApp.newTrigger('sendReport').timeBased().everyDays(1).atHour(EMAIL_HOUR).inTimezone('Asia/Jerusalem').create();
  sendReport(true);
  Logger.log('השליחה היומית הופעלה. נשלח דוח ניסיון אל ' + to);
}

function stopEmail() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'sendReport') ScriptApp.deleteTrigger(t);
  });
}

function markToken_() {
  var p = PropertiesService.getScriptProperties();
  var tok = p.getProperty('markToken');
  if (!tok) { tok = Utilities.getUuid().replace(/-/g, ''); p.setProperty('markToken', tok); }
  return tok;
}
// הדוח היומי: נשלח רק אם יש רישומים חדשים. כולל את כל מה שלא סומן "טופל", החדשים מודגשים
function sendReport(force) {
  try { if (typeof healthCheck_ === 'function') healthCheck_(); } catch (e) {}
  var MAIL_TO = typeof emailTo_ === 'function' ? emailTo_() : EMAIL_TO;
  if (!MAIL_TO) return;
  if (force !== true && typeof emailCfg_ === 'function' && !emailCfg_().daily) return;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheets()[0];
  ensureLayout_(sheet);
  var last = sheet.getLastRow();
  var data = last > 1 ? sheet.getRange(2, 1, last - 1, HEADERS.length).getValues() : [];

  var open = [], newCount = 0;
  data.forEach(function (r, i) {
    if (r[COL_DONE - 1] === true) return;
    var isNew = !r[COL_SENT - 1];
    if (isNew) newCount++;
    open.push({ row: i + 2, isNew: isNew, values: r.slice(0, COL_NOTES) });
  });
  var gem = typeof countNewAndMark_ === 'function' ? countNewAndMark_('gemach', null) : { fresh: 0, open: 0 };
  var msgsN = typeof countNewAndMark_ === 'function' ? countNewAndMark_('msg', null) : { fresh: 0, open: 0 };
  if (newCount === 0 && gem.fresh === 0 && msgsN.fresh === 0 && force !== true) return;     // אין חדשים - לא שולחים

  var now = new Date();
  var stamp = Utilities.formatDate(now, 'Asia/Jerusalem', 'dd-MM-yyyy');
  var attachments = [];
  if (open.length) attachments.push(buildReportFile_(open, stamp));

  var markUrl = ScriptApp.getService().getUrl() + '?action=done&t=' + now.getTime() + '&token=' + markToken_();
  var body = 'רישומים חדשים: ' + newCount + '\n' +
             'רישומים קודמים שעדיין לא סומנו כטופלו: ' + (open.length - newCount) + '\n' +
             'גמ"חים חדשים: ' + gem.fresh + ' (לא טופלו בסך הכל: ' + gem.open + ')\n' +
             'הודעות חדשות: ' + msgsN.fresh + ' (לא טופלו בסך הכל: ' + msgsN.open + ')\n\n';
  if (open.length) {
    body += 'בקובץ המצורף החדשים מודגשים בירוק.\n\n' +
            'אחרי שרשמת במערכת, לסימון כל ' + open.length + ' הרישומים שבדוח כטופלו יש ללחוץ כאן:\n' +
            markUrl + '\n\n' +
            'אפשר גם לסמן רישומים בודדים בעמודה טופל בגיליון.\n\n';
  } else {
    body += 'אין רישומים פתוחים.\n\n';
  }
  if (typeof adminUrl_ === 'function') body += 'לוח הניהול (האזנה להקלטות, עריכה וסימון):\n' + adminUrl_() + '\n\n';
  body += 'פתיחת הגיליון:\n' + ss.getUrl();

  var subj = 'דוח עדכונים - ' + newCount + ' רישומים' + (gem.fresh ? ', ' + gem.fresh + ' גמ"חים' : '') +
             (msgsN.fresh ? ', ' + msgsN.fresh + ' הודעות' : '') + ' (' + stamp + ')';
  MailApp.sendEmail({ to: MAIL_TO, subject: subj,
                      body: body, attachments: attachments });

  // מסמנים מתי כל רישום חדש נשלח לראשונה
  open.forEach(function (o) { if (o.isNew) sheet.getRange(o.row, COL_SENT).setValue(now); });
  if (typeof countNewAndMark_ === 'function') { countNewAndMark_('gemach', now); countNewAndMark_('msg', now); }
}
// בונה קובץ אקסל עם הרישומים הפתוחים בלבד. החדשים מודגשים בירוק.
// הקובץ נכתב ישירות מהקוד (פורמט Excel XML), בלי הורדה ובלי קבצים זמניים.
function buildReportFile_(open, stamp) {
  var head = ['בדוח'].concat(HEADERS.slice(0, COL_NOTES));
  var widths = [70, 110, 60, 90, 90, 100, 110, 55, 85, 85, 85, 220, 220];

  var xml = '<?xml version="1.0" encoding="UTF-8"?>\n' +
    '<?mso-application progid="Excel.Sheet"?>\n' +
    '<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" ' +
    'xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet" ' +
    'xmlns:x="urn:schemas-microsoft-com:office:excel">\n' +
    '<Styles>' +
    '<Style ss:ID="Default"><Font ss:FontName="Arial" ss:Size="11"/>' +
    '<Alignment ss:Horizontal="Right" ss:Vertical="Center"/></Style>' +
    '<Style ss:ID="h"><Font ss:FontName="Arial" ss:Size="11" ss:Bold="1" ss:Color="#FFFFFF"/>' +
    '<Interior ss:Color="#1F4E78" ss:Pattern="Solid"/><Alignment ss:Horizontal="Center"/></Style>' +
    '<Style ss:ID="n"><Font ss:FontName="Arial" ss:Size="11" ss:Bold="1"/>' +
    '<Interior ss:Color="#D9EAD3" ss:Pattern="Solid"/></Style>' +
    '<Style ss:ID="c"><Interior ss:Color="#FCE5CD" ss:Pattern="Solid"/></Style>' +
    '<Style ss:ID="u"><Interior ss:Color="#CFE2F3" ss:Pattern="Solid"/></Style>' +
    '<Style ss:ID="y"><Interior ss:Color="#FFF2CC" ss:Pattern="Solid"/></Style>' +
    '<Style ss:ID="r"><Interior ss:Color="#F4CCCC" ss:Pattern="Solid"/></Style>' +
    '<Style ss:ID="rn"><Font ss:FontName="Arial" ss:Size="11" ss:Bold="1"/>' +
    '<Interior ss:Color="#F4CCCC" ss:Pattern="Solid"/></Style>' +
    '<Style ss:ID="yn"><Font ss:FontName="Arial" ss:Size="11" ss:Bold="1"/>' +
    '<Interior ss:Color="#FFF2CC" ss:Pattern="Solid"/></Style>' +
    '<Style ss:ID="un"><Font ss:FontName="Arial" ss:Size="11" ss:Bold="1"/>' +
    '<Interior ss:Color="#CFE2F3" ss:Pattern="Solid"/></Style>' +
    '<Style ss:ID="cn"><Font ss:FontName="Arial" ss:Size="11" ss:Bold="1"/>' +
    '<Interior ss:Color="#FCE5CD" ss:Pattern="Solid"/></Style>' +
    '</Styles>\n' +
    '<Worksheet ss:Name="נרשמים"><Table>\n';

  widths.forEach(function (w) { xml += '<Column ss:Width="' + w + '"/>'; });
  xml += '\n' + xmlRow_(head, 'h');

  open.forEach(function (o) {
    var v = o.values.slice();
    v[0] = v[0] ? Utilities.formatDate(new Date(v[0]), 'Asia/Jerusalem', 'dd/MM/yyyy HH:mm') : '';
    v[COL_PHONE - 1] = fixZero_(v[COL_PHONE - 1]);
    v[COL_PHONE] = fixZero_(v[COL_PHONE]);
    var st = v[COL_STATUS - 1];
    var style = st === STATUS_CHECK ? 'c' : st === STATUS_NAME ? 'u' : st === STATUS_FIXED ? 'y' : st === STATUS_BAD ? 'r' : '';
    xml += xmlRow_([o.isNew ? 'חדש' : 'נשלח בעבר'].concat(v), style ? style + (o.isNew ? 'n' : '') : (o.isNew ? 'n' : ''));
  });

  xml += '</Table>\n' +
    '<WorksheetOptions xmlns="urn:schemas-microsoft-com:office:excel">' +
    '<DisplayRightToLeft/><FreezePanes/><FrozenNoSplit/>' +
    '<SplitHorizontal>1</SplitHorizontal><TopRowBottomPane>1</TopRowBottomPane>' +
    '<ActivePane>2</ActivePane></WorksheetOptions>' +
    '</Worksheet></Workbook>';

  return Utilities.newBlob(xml, 'application/vnd.ms-excel', 'נרשמים ' + stamp + '.xls');
}

function xmlRow_(cells, style) {
  var st = style ? ' ss:StyleID="' + style + '"' : '';
  return '<Row>' + cells.map(function (c) {
    return '<Cell' + st + '><Data ss:Type="String">' + xmlEsc_(c) + '</Data></Cell>';
  }).join('') + '</Row>\n';
}

function xmlEsc_(v) {
  return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
// הכפתור במייל: מסמן "טופל" על כל הרישומים שהיו בדוח (כל מה שנשלח עד שעת הדוח)
function markDonePage_(v) {
  var msg;
  if (v.token !== markToken_()) {
    msg = 'הקישור אינו תקין';
  } else {
    var t = Number(v.t) + 1000;
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    var last = sheet.getLastRow(), n = 0;
    if (last > 1) {
      var rng = sheet.getRange(2, COL_SENT, last - 1, 2);
      var vals = rng.getValues();
      var marked = [];
      vals.forEach(function (r, i) {
        if (r[1] !== true && r[0] && new Date(r[0]).getTime() <= t) { r[1] = true; n++; marked.push(i + 2); }
      });
      sheet.getRange(2, COL_DONE, last - 1, 1).setValues(vals.map(function (r) { return [r[1]]; }));
      try { if (typeof doneToList_ === 'function') doneToList_('reg', sheet, marked); } catch (e) {}
    }
    msg = n ? 'סומנו ' + n + ' רישומים כטופלו. הם לא יישלחו שוב.' : 'הרישומים שבדוח כבר סומנו כטופלו.';
  }
  return HtmlService.createHtmlOutput('<div dir="rtl" style="font-family:Arial;font-size:22px;padding:40px">' +
                                      msg + '</div>').setTitle('רישום');
}

// ---------------------------------------------------------------- תפריט וייצוא
// תפריט "רישום" בתוך הגיליון. נבנה ע"י טריגר שמותקן פעם אחת (installMenu / setup),
// כי בחלק מהחשבונות הפונקציה האוטומטית onOpen לא רצה.
function buildMenu() {
  SpreadsheetApp.getUi().createMenu('📋 רישום')
    .addItem('ייצוא רשימה נקייה (שם, כתובת, טלפון)', 'exportClean')
    .addItem('שליחת הדוח היומי עכשיו', 'sendReportNow')
    .addItem('הצגת רשימות השמות (לצפייה)', 'showNameLists')
    .addToUi();
}

// להרצה פעם אחת מהעורך: מתקין את התפריט כך שיופיע בכל פתיחה של הגיליון
function installMenu() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'buildMenu') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('buildMenu').forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet()).onOpen().create();
  Logger.log('התפריט הותקן. יש לרענן את הגיליון (F5)');
}

function sendReportNow() { sendReport(true); notify_('הדוח נשלח למייל'); }

// הלשונית "לייצוא": נוסחה שמתעדכנת לבד - כל הרישומים "תקין" וכל מה שסומן "טופל". רק שם, כתובת וטלפון.
// לא צריך תפריט ולא צריך להריץ שוב: כל רישום חדש מופיע בה מיד.
// ---------------------------------------------------------------- ייצוא
// הלשונית "לייצוא": בראש הלשונית 3 תיבות בחירה. כל שינוי בהן מעדכן מיד את הרשימה שמתחת.
var EXPORT_NAME_OPTS = ['שם פרטי | שם האישה | שם משפחה', 'אורי וטלי ברגמן', 'ברגמן אורי וטלי', 'אורי וטלי | ברגמן'];
var EXPORT_ADDR_OPTS = ['קצות החושן 22', 'קצות החושן | 22', 'קצות החושן 22 + שם העיר'];
var EXPORT_ROWS_OPTS = ['תקינים וטופלו', 'רק מה שסומן טופל', 'כל הרישומים'];
var EXPORT_FIRST_ROW = 6;                                    // שורת הכותרת של הרשימה

function exportOpts_(out) {
  var o = { name: EXPORT_NAME_OPTS[0], addr: EXPORT_ADDR_OPTS[0], rows: EXPORT_ROWS_OPTS[0] };
  if (out && out.getLastRow() >= 3) {
    var v = out.getRange(1, 2, 3, 1).getValues();
    if (EXPORT_NAME_OPTS.indexOf(v[0][0]) >= 0) o.name = v[0][0];
    if (EXPORT_ADDR_OPTS.indexOf(v[1][0]) >= 0) o.addr = v[1][0];
    if (EXPORT_ROWS_OPTS.indexOf(v[2][0]) >= 0) o.rows = v[2][0];
  }
  return o;
}

// כותרות העמודות לפי הבחירה
function exportHead_(o) {
  var n = EXPORT_NAME_OPTS.indexOf(o.name), a = EXPORT_ADDR_OPTS.indexOf(o.addr);
  var names = [['שם פרטי', 'שם האישה', 'שם משפחה'], ['שם'], ['שם'], ['שמות', 'שם משפחה']][n < 0 ? 0 : n];
  var addr = a === 1 ? ['רחוב', 'מספר בית'] : ['כתובת'];
  return names.concat(addr, ['טלפון']);
}

// שורה אחת מהגיליון -> שורת ייצוא (אותו חישוב כמו הנוסחה בלשונית)
function exportRow_(r, o) {
  var f = String(r[COL_FIRST - 1] || ''), w = String(r[COL_WIFE - 1] || ''), l = String(r[COL_LAST - 1] || '');
  var st = String(r[COL_STREET - 1] || ''), h = String(r[COL_HOUSE - 1] || '');
  var pair = f && w ? f + ' ו' + w : f + w;
  var n = EXPORT_NAME_OPTS.indexOf(o.name), a = EXPORT_ADDR_OPTS.indexOf(o.addr);
  var names = [[f, w, l], [(pair + ' ' + l).trim()], [(l + ' ' + pair).trim()], [pair, l]][n < 0 ? 0 : n];
  var both = (st + ' ' + h).trim();
  var addr = a === 1 ? [st, h] : [a === 2 && st ? both + ', ' + CITY_NAME : both];
  return names.concat(addr, [fixZero_(r[COL_PHONE - 1])]);
}

function exportWanted_(r, o) {
  var done = r[COL_DONE - 1] === true;
  if (o.rows === EXPORT_ROWS_OPTS[1]) return done;
  if (o.rows === EXPORT_ROWS_OPTS[2]) return !!(r[COL_FIRST - 1] || r[COL_WIFE - 1] || r[COL_LAST - 1] || r[COL_STREET - 1]);
  return r[COL_STATUS - 1] === STATUS_OK || done;
}

// הנוסחה שבלשונית - מתעדכנת לבד עם כל רישום חדש
function exportFormula_(main, o) {
  var s = "'" + main.getName().replace(/'/g, "''") + "'!";
  var col = function (k) { var L = String.fromCharCode(64 + k); return s + L + '2:' + L; };
  var F = col(COL_FIRST), W = col(COL_WIFE), Ln = col(COL_LAST), S = col(COL_STREET), H = col(COL_HOUSE);
  var pair = 'IF((' + F + '<>"")*(' + W + '<>""),' + F + '&" ו"&' + W + ',' + F + '&' + W + ')';
  var n = EXPORT_NAME_OPTS.indexOf(o.name), a = EXPORT_ADDR_OPTS.indexOf(o.addr);
  var names = [F + ',' + W + ',' + Ln,
               'TRIM(' + pair + '&" "&' + Ln + ')',
               'TRIM(' + Ln + '&" "&' + pair + ')',
               pair + ',' + Ln][n < 0 ? 0 : n];
  var both = 'TRIM(' + S + '&" "&' + H + ')';
  var addr = a === 1 ? S + ',' + H : (a === 2 ? both + '&IF(' + S + '<>"",", ' + CITY_NAME + '","")' : both);
  var cond = o.rows === EXPORT_ROWS_OPTS[1] ? '(' + col(COL_DONE) + '=TRUE)'
           : o.rows === EXPORT_ROWS_OPTS[2] ? '(' + F + '&' + W + '&' + Ln + '&' + S + '<>"")'
           : '(' + col(COL_STATUS) + '="' + STATUS_OK + '")+(' + col(COL_DONE) + '=TRUE)';
  return '=ARRAYFORMULA(IFERROR(FILTER({' + names + ',' + addr + ',' + col(COL_PHONE) + '},' + cond + '),""))';
}

function createExportTab_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var main = ss.getSheets()[0];
  var out = ss.getSheetByName('לייצוא') || ss.insertSheet('לייצוא');
  var o = exportOpts_(out);
  out.clear();
  out.getRange(1, 1, out.getMaxRows(), 2).clearDataValidations();
  out.setRightToLeft(true);
  // תיבות הבחירה
  out.getRange(1, 1, 3, 2).setValues([['איך לכתוב את השמות:', o.name], ['איך לכתוב את הכתובת:', o.addr], ['אילו רישומים:', o.rows]]);
  out.getRange(1, 1, 3, 1).setFontWeight('bold').setHorizontalAlignment('left');
  [EXPORT_NAME_OPTS, EXPORT_ADDR_OPTS, EXPORT_ROWS_OPTS].forEach(function (list, i) {
    out.getRange(i + 1, 2).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(list, true)
      .setAllowInvalid(false).build()).setBackground('#fff8e1').setFontWeight('bold');
  });
  out.getRange(4, 1).setValue('לשינוי - בוחרים בתיבות הצהובות, והרשימה מתעדכנת לבד. להורדה: קובץ ← הורדה ← Microsoft Excel (הלשונית הזאת בלבד: CSV)')
    .setFontColor('#6b7385').setFontSize(9);
  var head = exportHead_(o);
  out.getRange(EXPORT_FIRST_ROW, 1, 1, head.length).setValues([head]).setFontWeight('bold')
     .setFontColor('#ffffff').setBackground('#1f4e78');
  out.getRange(EXPORT_FIRST_ROW + 1, 1).setFormula(exportFormula_(main, o));
  out.getRange(EXPORT_FIRST_ROW + 1, head.length, out.getMaxRows() - EXPORT_FIRST_ROW, 1).setNumberFormat('@');
  out.setFrozenRows(EXPORT_FIRST_ROW);
  for (var k = 1; k <= 6; k++) out.setColumnWidth(k, k <= head.length ? (k === 1 ? 190 : 140) : 100);
  out.setColumnWidth(2, 230);
}

// שינוי באחת מתיבות הבחירה בלשונית "לייצוא" - בונה מחדש את הרשימה (רץ לבד, בלי תפריט)
function onEdit(e) {
  try {
    var r = e && e.range;
    if (!r) return;
    // סימון "טופל" ישירות בגיליון: גם אז העדכון נכנס לרשימת התושבים / הגמ"חים הקיימים
    var sh = r.getSheet(), nm = sh.getName();
    var kind = nm === 'לייצוא' ? '' : sh.getIndex() === 1 ? 'reg' : (typeof G_SHEET !== 'undefined' && nm === G_SHEET ? 'gemach' : '');
    if (kind && typeof doneToList_ === 'function' && r.getRow() > 1) {
      var col = tabCfg_(kind).done;
      if (r.getColumn() <= col && r.getLastColumn() >= col) {
        var rows = [], back = [], vals = sh.getRange(r.getRow(), col, r.getNumRows(), 1).getValues();
        vals.forEach(function (v, i) { (v[0] === true ? rows : back).push(r.getRow() + i); });
        if (rows.length) doneToList_(kind, sh, rows);
        if (back.length) undoFromList_(kind, sh, back);                    // הסרת הסימון = ביטול ההעברה
      }
      return;
    }
    if (nm !== 'לייצוא') return;
    if (r.getColumn() <= 2 && r.getLastColumn() >= 2 && r.getRow() <= 3) createExportTab_();
  } catch (err) {}
}

// מייצר את הלשונית (אם צריך) ושולח את הרשימה כקובץ אקסל למייל, לפי הבחירות שבלשונית
function exportClean() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheets()[0];
  ensureLayout_(sheet);
  createExportTab_();
  var o = exportOpts_(ss.getSheetByName('לייצוא'));
  var last = sheet.getLastRow();
  var data = last > 1 ? sheet.getRange(2, 1, last - 1, HEADERS.length).getValues() : [];
  var rows = data.filter(function (r) { return exportWanted_(r, o); }).map(function (r) { return exportRow_(r, o); });
  var head = exportHead_(o);
  var sent = false;
  var exTo = typeof emailTo_ === 'function' ? emailTo_() : EMAIL_TO;
  if (exTo && rows.length) {
    var stamp = Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'dd-MM-yyyy');
    MailApp.sendEmail({ to: exTo, subject: 'רשימה לייצוא - ' + rows.length + ' רישומים (' + stamp + ')',
                        body: 'מצורפת הרשימה (' + o.rows + ').',
                        attachments: [simpleXls_(head, rows, head.map(function () { return 130; }), 'רשימה ' + stamp)] });
    sent = true;
  }
  notify_('נמצאו ' + rows.length + ' רישומים. הלשונית "לייצוא" מתעדכנת לבד' + (sent ? ', ונשלח קובץ אקסל למייל.' : '.'));
}

// קובץ אקסל פשוט (כותרת כחולה, מימין לשמאל), בלי פנייה לשום אתר
function simpleXls_(head, rows, widths, name) {
  var xml = '<?xml version="1.0" encoding="UTF-8"?>\n<?mso-application progid="Excel.Sheet"?>\n' +
    '<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" ' +
    'xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet" xmlns:x="urn:schemas-microsoft-com:office:excel">\n' +
    '<Styles><Style ss:ID="Default"><Font ss:FontName="Arial" ss:Size="11"/>' +
    '<Alignment ss:Horizontal="Right" ss:Vertical="Center"/></Style>' +
    '<Style ss:ID="h"><Font ss:FontName="Arial" ss:Size="11" ss:Bold="1" ss:Color="#FFFFFF"/>' +
    '<Interior ss:Color="#1F4E78" ss:Pattern="Solid"/><Alignment ss:Horizontal="Center"/></Style></Styles>\n' +
    '<Worksheet ss:Name="רשימה"><Table>\n';
  widths.forEach(function (w) { xml += '<Column ss:Width="' + w + '"/>'; });
  xml += '\n' + xmlRow_(head, 'h');
  rows.forEach(function (r) { xml += xmlRow_(r, ''); });
  xml += '</Table>\n<WorksheetOptions xmlns="urn:schemas-microsoft-com:office:excel"><DisplayRightToLeft/>' +
    '<FreezePanes/><FrozenNoSplit/><SplitHorizontal>1</SplitHorizontal><TopRowBottomPane>1</TopRowBottomPane>' +
    '<ActivePane>2</ActivePane></WorksheetOptions></Worksheet></Workbook>';
  return Utilities.newBlob(xml, 'application/vnd.ms-excel', name + '.xls');
}

// הודעה קצרה בגיליון (כשמריצים מהתפריט), או ביומן (כשמריצים מהעורך)
function notify_(msg) {
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); }
}

// מציג את רשימות השמות שבקוד בשתי לשוניות לצפייה. המערכת לא קוראת מהן - הוספת שמות נעשית ב"שמות נוספים"
function showNameLists() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var lists = [['צפייה - שמות פרטיים', typeof FIRST_NAMES_DATA !== 'undefined' ? FIRST_NAMES_DATA : ''],
               ['צפייה - שמות משפחה', typeof SURNAMES_DATA !== 'undefined' ? SURNAMES_DATA : '']];
  var counts = [];
  lists.forEach(function (l) {
    if (!l[1]) return;
    var rows = l[1].split('|').map(function (p) {
      var i = p.lastIndexOf(':');
      return [p.slice(0, i), Number(p.slice(i + 1))];
    });
    var sh = ss.getSheetByName(l[0]) || ss.insertSheet(l[0]);
    sh.clear();
    sh.setRightToLeft(true);
    sh.getRange(1, 1, 1, 2).setValues([['שם', 'כמה אנשים נושאים אותו']]).setFontWeight('bold')
      .setFontColor('#ffffff').setBackground('#1f4e78');
    sh.getRange(2, 1, rows.length, 2).setValues(rows);
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 200); sh.setColumnWidth(2, 170);
    counts.push(l[0] + ': ' + rows.length);
  });
  notify_('נוצרו לשוניות לצפייה (' + counts.join(', ') + ').\n' +
          'השינויים בהן לא משפיעים על המערכת. שם שחסר - מוסיפים בלשונית "שמות נוספים".');
}

// ======== Menu.gs
// ================================================================
//  תפריט פתיחה, עדכון גמ"ח, הודעות למערכת, והגדרות שנערכות מלוח הניהול
//
//  בתחילת השיחה: "לעדכון כתובת הקישו 1, לעדכון גמ"ח 2, להשארת הודעה 3"
//   1 - עדכון כתובת (המסלול הקיים)
//   2 - גמ"ח: "משפחת כהן, חזון איש 12, גמ"ח כלי שבת" -> לשונית "גמחים"
//   3 - הודעה: הקלטה רגילה (בלי זיהוי דיבור) -> לשונית "הודעות", להאזנה בלוח הניהול
//  את הנוסחים, ואילו אפשרויות מופיעות בתפריט, עורכים בלוח הניהול (לשונית "הגדרות")
// ================================================================

var MSG_MAX_SEC = 180;                     // אורך מקסימלי להודעה מוקלטת (שניות)

// ---------------------------------------------------------------- נוסחים שאפשר לערוך מהלוח
// key: שם פנימי | group: קבוצה בלוח | label: תיאור | def: ברירת המחדל (null = הנוסח שב-MSG בקובץ Code)
var TEXT_DEFS = [
  { key: 'welcome', group: 'פתיחה ותפריט', label: 'ברכת פתיחה', def: 'שלום, הגעתם למערכת העדכונים הקולית' },
  { key: 'menuReg', group: 'פתיחה ותפריט', label: 'אפשרות בתפריט: עדכון כתובת', def: 'לעדכון כתובת' },
  { key: 'menuGemach', group: 'פתיחה ותפריט', label: 'אפשרות בתפריט: גמ"ח', def: 'לעדכון גמ"ח' },
  { key: 'menuMsg', group: 'פתיחה ותפריט', label: 'אפשרות בתפריט: הודעה', def: 'להשארת הודעה למערכת' },
  { key: 'menuPress', group: 'פתיחה ותפריט', label: 'המילים שאחרי כל אפשרות (לפני המספר)', def: 'הקישו' },

  { key: 'askDetails', group: 'עדכון כתובת', label: 'בקשת הפרטים', def: null },
  { key: 'confirmIntro', group: 'עדכון כתובת', label: 'לפני הקראת הפרטים לאישור', def: 'רק לוודא שהבנתי נכון' },
  { key: 'lblFirst', group: 'עדכון כתובת', label: 'בהקראה לאישור: המילה לפני השם הפרטי (ניקוד = הגייה נכונה)', def: 'שֵׁם' },
  { key: 'lblWife', group: 'עדכון כתובת', label: 'בהקראה לאישור: לפני שם האישה', def: 'שֵׁם הָאִשָּׁה' },
  { key: 'lblLast', group: 'עדכון כתובת', label: 'בהקראה לאישור: לפני שם המשפחה', def: 'שֵׁם מִשְׁפָּחָה' },
  { key: 'lblAddr', group: 'עדכון כתובת', label: 'בהקראה לאישור: לפני הכתובת', def: 'כְּתוֹבֶת' },
  { key: 'confirmKeys', group: 'עדכון כתובת', label: 'אפשרויות באישור', def: 'אם הכל נכון, הקישו 1. לומר שוב, 2. לשמיעת האיות ותיקון, 3' },
  { key: 'noNames', group: 'עדכון כתובת', label: 'כשהשמות לא הובנו', def: null },
  { key: 'noStreet', group: 'עדכון כתובת', label: 'כשהרחוב לא נמצא', def: null },
  { key: 'onlyNames', group: 'עדכון כתובת', label: 'בקשה לומר רק את השמות', def: null },
  { key: 'onlyStreet', group: 'עדכון כתובת', label: 'כשרק הרחוב לא הובן', def: null },
  { key: 'stepStreet', group: 'עדכון כתובת', label: 'בקשה לומר רק רחוב ומספר', def: null },
  { key: 'unknownStreet', group: 'עדכון כתובת', label: 'רחוב שלא נמצא (ניסיון חוזר)', def: null },
  { key: 'askHouse', group: 'עדכון כתובת', label: 'בקשת מספר בית', def: null },
  { key: 'rawNote', group: 'עדכון כתובת', label: 'כשלא הכל זוהה (לפני שאלת הטלפון)', def: null },
  { key: 'rawSaved', group: 'עדכון כתובת', label: 'סיום - כשהפרטים נשמרו לבדיקה', def: null },
  { key: 'saved', group: 'עדכון כתובת', label: 'סיום - כשהכל נשמר', def: null },

  { key: 'rRecAsk', group: 'עדכון כתובת', label: 'כשזיהוי הדיבור כבוי: בקשה להקליט את הפרטים', def: 'אחרי הצליל, אמרו בבקשה את השם, שם האישה, שם המשפחה, הרחוב ומספר הבית. בסיום, הקישו סולמית' },
  { key: 'gAsk', group: 'גמ"ח', label: 'בקשת פרטי הגמ"ח', def: 'אחרי הצליל, אמרו בבקשה ברצף, את שם המשפחה, הכתובת, וסוג הגמ"ח. למשל, משפחת כהן, חזון איש 12, גמ"ח כלי שבת' },
  { key: 'lblFamily', group: 'גמ"ח', label: 'בהקראה לאישור: לפני שם המשפחה', def: 'משפחת' },
  { key: 'lblGemach', group: 'גמ"ח', label: 'בהקראה לאישור: לפני סוג הגמ"ח', def: 'גמ"ח' },
  { key: 'gRecAsk', group: 'גמ"ח', label: 'כשזיהוי הדיבור כבוי: בקשה להקליט את פרטי הגמ"ח', def: 'אחרי הצליל, אמרו בבקשה את שם המשפחה, הכתובת, וסוג הגמ"ח. בסיום, הקישו סולמית' },
  { key: 'gConfirmKeys', group: 'גמ"ח', label: 'אפשרויות באישור', def: 'אם נכון, הקישו 1. לומר שוב, 2' },
  { key: 'gNotUnderstood', group: 'גמ"ח', label: 'כשלא הובן כלום', def: 'לא הצלחתי להבין. נסו שוב בבקשה, לפי הסדר, שם המשפחה, הכתובת וסוג הגמ"ח' },
  { key: 'gSaved', group: 'גמ"ח', label: 'סיום', def: 'תודה רבה, פרטי הגמ"ח נשמרו. יום טוב' },

  { key: 'mAsk', group: 'הודעה למערכת', label: 'בקשה להקליט', def: 'השאירו את ההודעה אחרי הצליל. בסיום, הקישו סולמית' },
  { key: 'mEmpty', group: 'הודעה למערכת', label: 'כשלא הוקלט כלום', def: 'לא נקלטה הודעה. נסו שוב בבקשה' },
  { key: 'mSaved', group: 'הודעה למערכת', label: 'סיום', def: 'ההודעה התקבלה. תודה רבה, ויום טוב' },

  { key: 'knownIntro', group: 'תושב רשום', label: 'לפני הקראת הכתובת הקיימת', def: 'שלום. הכתובת הרשומה אצלנו עבור המספר הזה היא' },
  { key: 'knownKeys3', group: 'תושב רשום', label: 'אפשרויות (1 כתובת, 2 טלפון, 3 הכל, 4 אין שינוי)', def: 'לעדכון כתובת, הקישו 1. לעדכון מספר טלפון, הקישו 2. לעדכון כל הפרטים, הקישו 3. אם הכל נכון ואין שינוי, הקישו 4' },
  { key: 'knownPhoneHow', group: 'תושב רשום', label: 'בעדכון טלפון: להחליף או להוסיף', def: 'להחלפת המספר הקודם במספר החדש, הקישו 1. להוספת המספר החדש כמספר נוסף, הקישו 2' },
  { key: 'knownAddr', group: 'תושב רשום', label: 'בקשת הכתובת החדשה (בעדכון כתובת בלבד)', def: 'אמרו בבקשה את הכתובת החדשה: שם הרחוב ומספר הבית' },
  { key: 'knownOk', group: 'תושב רשום', label: 'סיום, כשהכתובת נכונה', def: 'תודה רבה, הכתובת נשארת כמו שהיא. יום טוב' },

  { key: 'askCaller', group: 'טלפון', label: 'שאלה על המספר המזוהה (לפני המספר)', def: 'לרשום את מספר הטלפון' },
  { key: 'callerKeys', group: 'טלפון', label: 'אפשרויות (אחרי המספר)', def: 'אם כן, הקישו 1. למספר אחר, 2' },
  { key: 'askPhone', group: 'טלפון', label: 'בקשת מספר טלפון', def: null },
  { key: 'badPhone', group: 'טלפון', label: 'מספר לא תקין', def: null },

  { key: 'streetSay', group: 'הגיית רחובות', label: 'כל שורה: שם הרחוב = איך הקריין יגיד אותו (ניקוד עוזר להגייה נכונה)', def: null, big: true },

  { key: 'notHeard', group: 'כללי', label: 'כשלא נשמע כלום', def: null },
  { key: 'noAnswer', group: 'כללי', label: 'ניתוק אחרי שלא הייתה תשובה', def: null }
];
// איך הקריין יגיד כל רחוב (עם ניקוד, וראשי תיבות במילים). אפשר לערוך בלוח: הגדרות > הגיית רחובות
var STREET_SAY_DEF = [
  "אבי דוד = אֲבִי דָּוִד",
  "אבי עזרי = אֲבִי עֶזְרִי",
  "אבני נזר = אַבְנֵי נֵזֶר",
  "אור החיים = אוֹר הַחַיִּים",
  "אורחות צדיקים = אָרְחוֹת צַדִּיקִים",
  "אמרי בינה = אִמְרֵי בִינָה",
  "אשר לשלמה = אֲשֶׁר לִשְׁלֹמֹה",
  "בית יוסף = בֵּית יוֹסֵף",
  "בן איש חי = בֶּן אִישׁ חַי",
  "בני בינה = בְּנֵי בִינָה",
  "בעל הטורים = בַּעַל הַטּוּרִים",
  "בעש\"ט = בַּעַל שֵׁם טוֹב",
  "דברות משה = דִּבְּרוֹת מֹשֶׁה",
  "דעת תבונה = דַּעַת תְּבוּנָה",
  "דרך קרית ספר = דֶּרֶךְ קִרְיַת סֵפֶר",
  "הגר\"א = הַגְּרָא",
  "המהרי\"ץ = הַמַּהֲרִיץ",
  "הסבא מסלבודקא = הַסַּבָּא מִסְּלוֹבּוֹדְקָא",
  "הרב אלישיב = הָרַב אֶלְיָשִׁיב",
  "זכרון שמואל = זִכְרוֹן שְׁמוּאֵל",
  "חזון איש = חֲזוֹן אִישׁ",
  "חזון דוד = חֲזוֹן דָּוִד",
  "חפץ חיים = חָפֵץ חַיִּים",
  "חת\"ם סופר = חֲתַם סוֹפֵר",
  "טורי זהב = טוּרֵי זָהָב",
  "יערות דבש = יַעֲרוֹת דְּבַשׁ",
  "ישועת דוד = יְשׁוּעַת דָּוִד",
  "כף החיים = כַּף הַחַיִּים",
  "מבוא בשמת = מְבוֹא בָּשְׂמַת",
  "מהר\"י קאפח = מַהֲרִי קָאפַח",
  "מהרי\"ל = מַהֲרִיל",
  "מנחת חינוך = מִנְחַת חִנּוּךְ",
  "מנחת שלמה = מִנְחַת שְׁלֹמֹה",
  "מסילת יוסף = מְסִלַּת יוֹסֵף",
  "מסילת ישרים = מְסִלַּת יְשָׁרִים",
  "מרומי שדה = מְרוֹמֵי שָׂדֶה",
  "משך חכמה = מֶשֶׁךְ חָכְמָה",
  "משעול רבי אמי = מִשְׁעוֹל רַבִּי אַמִּי",
  "משעול רבי טרפון = מִשְׁעוֹל רַבִּי טַרְפוֹן",
  "נודע ביהודה = נוֹדָע בִּיהוּדָה",
  "נתיבות המשפט = נְתִיבוֹת הַמִּשְׁפָּט",
  "נתיבות שלום = נְתִיבוֹת שָׁלוֹם",
  "סמטת אחיעזר = סִמְטַת אַחִיעֶזֶר",
  "עיון התלמוד = עִיּוּן הַתַּלְמוּד",
  "פרי חדש = פְּרִי חָדָשׁ",
  "פרי מגדים = פְּרִי מְגָדִים",
  "קדושת הלוי = קְדֻשַּׁת הַלֵּוִי",
  "קהילות יעקב = קְהִלּוֹת יַעֲקֹב",
  "קול יהודה = קוֹל יְהוּדָה",
  "קצות החושן = קְצוֹת הַחֹשֶׁן",
  "ראב\"ד = רַאֲבַד",
  "ראשית חכמה = רֵאשִׁית חָכְמָה",
  "רב ושמואל = רַב וּשְׁמוּאֵל",
  "רבי יהודה הנשיא = רַבִּי יְהוּדָה הַנָּשִׂיא",
  "רבי עקיבא = רַבִּי עֲקִיבָא",
  "רבי שמעון בר יוחאי = רַבִּי שִׁמְעוֹן בַּר יוֹחַאי",
  "ריטב\"א = רִיטְבָּא",
  "רמ\"א = רָמָא",
  "רמב\"ם = רַמְבַּם",
  "רמב\"ן = רַמְבַּן",
  "רש\"י = רַשִׁי",
  "רשב\"א = רַשְׁבָּא",
  "רשב\"ם = רַשְׁבָּם",
  "שאגת אריה = שַׁאֲגַת אַרְיֵה",
  "שבזי = שַׁבָּזִי",
  "שדרות אביי ורבא = שְׂדֵרוֹת אַבַּיֵּי וְרָבָא",
  "שדרות בית שמאי = שְׂדֵרוֹת בֵּית שַׁמַּאי",
  "שדרות הלל ושמאי = שְׂדֵרוֹת הִלֵּל וְשַׁמַּאי",
  "שדרות הרב מפוניבז' = שְׂדֵרוֹת הָרַב מִפּוֹנֵיבֶז",
  "שדרות יחזקאל = שְׂדֵרוֹת יְחֶזְקֵאל",
  "שדי חמד = שְׂדֵי חֶמֶד",
  "שער המלך = שַׁעַר הַמֶּלֶךְ",
  "שערי תשובה = שַׁעֲרֵי תְשׁוּבָה",
  "שפתי הכהן = שִׂפְתֵי הַכֹּהֵן",
  "שתילי זהב = שְׁתִילֵי זָהָב",
  "שתילי זיתים = שְׁתִילֵי זֵיתִים",
  "אבודרהם = אַבּוּדַרְהַם",
  "אבן גבירול = אִבְּן גְּבִירוֹל",
  "המאירי = הַמְּאִירִי",
  "השל\"ה = הַשְּׁלָה",
  "חובת הלבבות = חוֹבַת הַלְּבָבוֹת",
  "מנחת יהודה = מִנְחַת יְהוּדָה",
  "מעלות שמחה = מַעֲלוֹת שִׂמְחָה",
  "קרית דגל התורה = קִרְיַת דֶּגֶל הַתּוֹרָה",
  "רבי נתן צבי = רַבִּי נָתָן צְבִי",
  "רבינו תם = רַבֵּנוּ תָּם"
].join('\n');

var MENU_DEFS = [
  { kind: 'reg', textKey: 'menuReg', label: 'עדכון כתובת' },
  { kind: 'gemach', textKey: 'menuGemach', label: 'עדכון גמ"ח' },
  { kind: 'msg', textKey: 'menuMsg', label: 'הודעה למערכת' }
];

var SETTINGS_ = null;
function settings_() {
  if (SETTINGS_) return SETTINGS_;
  var raw = PropertiesService.getScriptProperties().getProperty('ivr_settings');
  try { SETTINGS_ = raw ? JSON.parse(raw) : {}; } catch (e) { SETTINGS_ = {}; }
  SETTINGS_.texts = SETTINGS_.texts || {};
  SETTINGS_.menu = SETTINGS_.menu || { reg: true, gemach: true, msg: true };
  SETTINGS_.email = SETTINGS_.email || {};
  if (SETTINGS_.stt == null) SETTINGS_.stt = true;
  if (SETTINGS_.minUnits == null) SETTINGS_.minUnits = 5;
  if (SETTINGS_.known == null) SETTINGS_.known = true;
  if (SETTINGS_.backup == null) SETTINGS_.backup = true;
  if (SETTINGS_.autoList == null) SETTINGS_.autoList = true;
  SETTINGS_.special = SETTINGS_.special || {};
  SETTINGS_.aliases = SETTINGS_.aliases || {};
  return SETTINGS_;
}

// הנוסח שיושמע: מה שנערך בלוח, ואם לא נערך - ברירת המחדל
function msg_(key) {
  var t = settings_().texts[key];
  if (t != null && String(t).trim()) return String(t);
  return textDef_(key);
}
// ברירת המחדל של נוסח (חלק מהנוסחים לקוחים מ-MSG שבקובץ Code)
function textDef_(key) {
  if (key === 'streetSay') return STREET_SAY_DEF;
  for (var i = 0; i < TEXT_DEFS.length; i++)
    if (TEXT_DEFS[i].key === key && TEXT_DEFS[i].def != null) return TEXT_DEFS[i].def;
  return MSG[key] || '';
}

// האפשרויות הפעילות בתפריט, ממוספרות לפי הסדר (1, 2, 3)
function menuOptions_() {
  var m = settings_().menu, sp = specialNow_(), closed = sp ? sp.close || {} : {};
  return MENU_DEFS.filter(function (d) { return m[d.kind] !== false && !closed[d.kind]; });
}

// ---------------------------------------------------------------- הודעה מיוחדת לימים מסוימים (נקבעת בלוח)
// בין התאריכים שנבחרו: הנוסח נשמע אחרי ברכת הפתיחה, ואפשר לסגור זמנית חלק מהאפשרויות.
// אם כל האפשרויות סגורות - המתקשר שומע את ההודעה והשיחה מסתיימת
function specialNow_() {
  var sp = settings_().special || {};
  if (!sp.on) return null;
  var today = Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'yyyy-MM-dd');
  if (sp.from && today < sp.from) return null;
  if (sp.to && today > sp.to) return null;
  return sp;
}

// ---------------------------------------------------------------- התפריט
function menuAsk_(s, prefix) {
  var opts = menuOptions_(), parts = [prefix], keys = [];
  opts.forEach(function (o, i) {
    parts.push(t_(msg_(o.textKey) + ', ' + msg_('menuPress') + ' ' + (i + 1)));
    keys.push(i + 1);
  });
  return readTap_(msgs_.apply(null, parts), nextParam_(s), 1, 1, keys.join('.'), 10);
}

// מתחילים את המסלול שנבחר
function startKind_(s, kind, prefix) {
  s.kind = kind;
  s.phase = phaseFor_(kind);
  return ask_(s, prefix || '');
}

// השלב הראשון של כל מסלול. בלי זיהוי דיבור (כבוי בהגדרות, או שהיחידות כמעט נגמרו) - הקלטה רגילה
function phaseFor_(kind) {
  if (kind === 'msg') return 'mRecord';
  var stt = sttOn_();
  if (kind === 'gemach') return stt ? 'gDetails' : 'gRecord';
  return stt ? 'details' : 'rRecord';
}

function menuAnswer_(s, ans) {
  var opts = menuOptions_();
  var o = opts[parseInt(ans, 10) - 1];
  if (!o) {
    if (++s.empty >= MAX_EMPTY) return hangupMsg_(t_(msg_('noAnswer')));
    return ask_(s, '');
  }
  s.empty = 0;
  return startKind_(s, o.kind, '');
}

// השלב הראשון בשיחה: תפריט, או ישר למסלול אם רק אפשרות אחת פעילה
function firstPhase_() {
  var opts = menuOptions_();
  if (!opts.length) return { phase: 'closed', kind: '' };
  if (opts.length === 1) return { phase: phaseFor_(opts[0].kind), kind: opts[0].kind };
  return { phase: 'menu', kind: '' };
}

// ---------------------------------------------------------------- גמ"ח
var G_SHEET = 'גמחים';
var G_HEADERS = ['תאריך ושעה', 'סטטוס', 'שם משפחה', 'רחוב', 'מספר בית', 'סוג הגמ"ח', 'טלפון', 'התקשר ממספר',
                 'מה שזוהה בדיבור', 'הערות', 'נשלח במייל', 'טופל', 'הקלטה', 'נתוני שיחה'];
var G_STATUS = 2, G_FAMILY = 3, G_STREET = 4, G_HOUSE = 5, G_TYPE = 6, G_PHONE = 7, G_CALLER = 8, G_HEARD = 9,
    G_NOTES = 10, G_SENT = 11, G_DONE = 12, G_REC = 13, G_CALL = 14;

// "משפחת כהן חזון איש 12 גמ"ח כלי שבת" -> {family, street, house, gemach, checks}
// סלחני: גם אם משהו לא זוהה מחזיר את מה שיש, וההערות מסמנות מה לבדוק
function parseGemach_(text) {
  var t = String(text || '').replace(/גמ\s*["״׳']?\s*ח(ים)?/g, 'גמח').replace(/גמילות\s+חס[דת](ים)?/g, 'גמח');
  var words = splitWords_(t).filter(function (w) {
    return !/^(משפחת|משפחה|מש|של|כתובת|רחוב|רח|ברחוב|גר|גרים|מודיעין|עילית|בעיר|סוג|הגמח|הסוג)$/.test(w);
  });
  var checks = [];
  var kIdx = -1;
  for (var i = 0; i < words.length; i++) if (/^[והבל]?גמח$/.test(words[i])) { kIdx = i; break; }

  var addrWords, gemach;
  if (kIdx > 0) {                                   // "... גמ"ח <סוג>"
    addrWords = words.slice(0, kIdx);
    gemach = words.slice(kIdx + 1).join(' ');
  } else if (kIdx === 0) {                          // התחילו מהגמ"ח: "גמ"ח כלי שבת, משפחת כהן, חזון איש 12"
    var hn0 = findHouseNumber_(words, 1);
    addrWords = []; gemach = '';
    if (hn0.index > 0) {
      // מחפשים את הרחוב לפני המספר; מה שלפניו - סוג הגמ"ח ושם המשפחה ביחד (נבדוק ידנית)
      var b0 = words.slice(1, hn0.index), st0 = bestStreetTail_(b0);
      var rest0 = st0 ? b0.slice(0, b0.length - st0.k) : b0;
      return finishGemach_(rest0.slice(-1).join(' '), st0, hn0.house, rest0.slice(0, -1).join(' '),
                           ['הסדר היה שונה - כדאי לוודא שם משפחה וסוג הגמ"ח']);
    }
    gemach = words.slice(1).join(' ');
  } else {                                          // לא נאמר "גמ"ח": הסוג = מה שאחרי מספר הבית
    var hn1 = findHouseNumber_(words, 1);
    addrWords = hn1.index >= 0 ? words.slice(0, hn1.index + 1) : words;
    gemach = hn1.index >= 0 ? words.slice(hn1.index + 1).join(' ') : '';
  }
  var hn = findHouseNumber_(addrWords, 1);
  var before = hn.index >= 0 ? addrWords.slice(0, hn.index) : addrWords;
  var st = bestStreetTail_(before.length > 1 ? before.slice(1) : []);   // מילה ראשונה = שם משפחה לפחות
  var family = st ? before.slice(0, before.length - st.k).join(' ') : before.slice(0, 1).join(' ');
  if (!st && before.length > 1) checks.push('הכתובת לא זוהתה: נשמע "' + before.slice(1).join(' ') + '"');
  return finishGemach_(family, st, hn.house, gemach, checks);
}

// הרחוב הטוב ביותר מבין 1 עד 4 המילים האחרונות
function bestStreetTail_(words) {
  var best = null, streets = getStreets_();
  for (var k = 1; k <= 4 && k <= words.length; k++) {
    var cand = words.slice(words.length - k).join(' ');
    streets.forEach(function (st) {
      var sc = similarity_(cand, st);
      if (!best || sc > best.score + 0.001 || (Math.abs(sc - best.score) <= 0.001 && k > best.k))
        best = { street: st, score: sc, k: k, heard: cand };
    });
  }
  return best && best.score >= STREET_MIN_SCORE ? best : null;
}

function finishGemach_(family, st, house, gemach, checks) {
  checks = checks || [];
  gemach = String(gemach || '').replace(/^(של|עבור|ל|סוג)\s+/, '').trim();
  if (st && st.score < STREET_SURE_SCORE) checks.push('הרחוב תוקן: נשמע "' + st.heard + '"');
  if (!family) checks.push('שם המשפחה לא זוהה');
  if (!st) checks.push('הרחוב לא זוהה');
  else if (!house) checks.push('חסר מספר בית');
  if (!gemach) checks.push('סוג הגמ"ח לא זוהה');
  return { family: family || '', street: st ? st.street : '', house: house || '', gemach: gemach || '', checks: checks };
}

function gemachAsk_(s, prefix) {
  if (s.phase === 'gDetails') return readVoiceLong_(msgs_(prefix, t_(msg_('gAsk'))), nextParam_(s));
  if (s.phase === 'gConfirm') {
    var g = s.g || {};
    return readTap_(msgs_(prefix, t_(msg_('confirmIntro')),
      g.family ? t_(msg_('lblFamily') + ' ' + g.family) : '',
      g.street ? t_(sayStreet_(g.street)) : '', g.street && g.house ? n_(g.house) : '',
      g.gemach ? t_(msg_('lblGemach') + ' ' + g.gemach) : '',
      t_(msg_('gConfirmKeys'))), nextParam_(s), 1, 1, '1.2');
  }
  return null;
}

function gemachAnswer_(s, ans) {
  if (s.phase === 'gDetails') {
    if (isEmpty_(ans)) {
      if (++s.empty >= MAX_EMPTY) return hangupMsg_(t_(msg_('noAnswer')));
      return ask_(s, t_(msg_('notHeard')));
    }
    s.empty = 0;
    addHeard_(s, ans);
    var g = parseGemach_(ans);
    if (!g.family && !g.street && !g.gemach) {
      if (failed_(s)) { s.g = g; s.checks = ['לא זוהה - להאזין להקלטה']; s.raw = true; return afterAddress_(s); }
      return ask_(s, t_(msg_('gNotUnderstood')));
    }
    s.g = g;
    s.checks = g.checks;
    s.phase = 'gConfirm';
    return ask_(s, '');
  }
  if (s.phase === 'gConfirm') {
    if (ans === '1') return afterAddress_(s);
    if (ans !== '2') return ask_(s, '');
    if (failed_(s)) { s.checks = (s.checks || []).concat(['המתקשר ביקש לומר שוב פעמיים - להאזין להקלטה']); s.raw = true; return afterAddress_(s); }
    s.phase = 'gDetails';
    return ask_(s, '');
  }
  return null;
}

function saveGemach_(s) {
  var lock = LockService.getScriptLock();
  // לא מפילים שיחה בגלל המתנה לנעילה: אחרי 15 שניות שומרים גם בלי (הוספת שורה בגיליון בטוחה גם במקביל)
  var locked = lock.tryLock(15000);
  try {
    var sheet = tabSheet_('gemach');
    var g = s.g || {}, notes = (s.checks || []).slice();
    var status = notes.length || s.raw ? STATUS_CHECK : STATUS_OK;
    try {                                                                   // השוואה לרשימת הגמ"חים הקיימים
      var gn = s.raw ? null : gemachListNote_(g, [s.phone, s.caller]);
      if (gn) { notes.push(gn); if (/^כפול/.test(gn)) status = STATUS_CHECK; }
    } catch (e) {}
    sheet.appendRow([new Date(), status, g.family || '', g.street || '', g.house || '',
                     g.gemach || '', s.phone ? "'" + s.phone : '', s.caller ? "'" + s.caller : '', s.heard || '',
                     notes.join('. '), '', false, 'בימות: ' + REC_HINT_,
                     (s.start || '') + '|' + (s.rawPhone || '') + (s.recPath ? '|' + s.recPath : '')]);
    var row = sheet.getLastRow();
    sheet.getRange(row, G_DONE).insertCheckboxes();
    return row;
  } finally { if (locked) lock.releaseLock(); }
}
var REC_HINT_ = 'ממתין להקלטה';

// ---------------------------------------------------------------- הודעה למערכת (הקלטה רגילה)
var M_SHEET = 'הודעות';
var M_HEADERS = ['תאריך ושעה', 'טלפון', 'התקשר ממספר', 'תוכן ההודעה (לכתוב אחרי האזנה)', 'הערות', 'נשלח במייל', 'טופל',
                 'הקלטה', 'נתוני שיחה', 'חזרתי למתקשר'];
var M_PHONE = 2, M_CALLER = 3, M_TEXT = 4, M_NOTES = 5, M_SENT = 6, M_DONE = 7, M_REC = 8, M_CALL = 9, M_CALLED = 10;

// הקלטה בימות: נשמרת בתיקיית השלוחה בשם קבוע לכל שיחה. אחרי סולמית ימות משמיעה תפריט קצר
// (לשמיעה / אישור / הקלטה מחדש). גם אם המתקשר מנתק באמצע - ההקלטה נשמרת
function readRecord_(prompts, param, fileName) {
  // שם, לבקש שוב, record, תיקייה (ריק = השלוחה הנוכחית), שם קובץ, תפריט אישור, לשמור בניתוק, להוסיף לקיים, מינימום, מקסימום
  return 'read=' + prompts + '=' + [param, 'no', 'record', '', fileName, 'yes', 'yes', 'no', 1, MSG_MAX_SEC].join(',');
}

function messageAsk_(s, prefix) {
  if (s.phase !== 'mRecord') return null;
  s.msgFile = s.msgFile || ('msg-' + (s.start || Math.floor(Date.now() / 1000)) + '-' + (s.rawPhone || '0'));
  return readRecord_(msgs_(prefix, t_(msg_('mAsk'))), nextParam_(s), s.msgFile);
}

function messageAnswer_(s, ans) {
  if (s.phase !== 'mRecord') return null;
  if (isEmpty_(ans)) {
    if (++s.empty >= 2) return hangupMsg_(t_(msg_('noAnswer')));
    return ask_(s, t_(msg_('mEmpty')));
  }
  // ימות מחזירה את מיקום הקובץ שנשמר. אם חזר משהו אחר - המיקום לפי השלוחה ושם הקובץ
  var p = String(ans).trim();
  s.msgPath = /\//.test(p) ? p : (s.ext || '') + '/' + (/\.wav$/i.test(p) ? p : s.msgFile);
  if (validPhone_(s.caller)) { s.phone = s.caller; return finish_(s); }   // מספר מזוהה - לא שואלים
  s.phase = 'phone';
  return ask_(s, '');
}

function saveMessage_(s) {
  var lock = LockService.getScriptLock();
  // לא מפילים שיחה בגלל המתנה לנעילה: אחרי 15 שניות שומרים גם בלי (הוספת שורה בגיליון בטוחה גם במקביל)
  var locked = lock.tryLock(15000);
  try {
    var sheet = tabSheet_('msg');
    sheet.appendRow([new Date(), s.phone ? "'" + s.phone : '', s.caller ? "'" + s.caller : '', '', s.notes || '', '', false,
                     'בימות: ' + REC_HINT_, (s.start || '') + '|' + (s.rawPhone || '') + '|' + (s.msgPath || s.msgFile || '')]);
    var row = sheet.getLastRow();
    sheet.getRange(row, M_DONE).insertCheckboxes();
    return row;
  } finally { if (locked) lock.releaseLock(); }
}

// ---------------------------------------------------------------- ניתוק באמצע השיחה
// המתקשר ניתק לפני הסוף: אם כבר נאמר או הוקלט משהו - שומרים אותו (לבדיקה), כדי שלא יאבד
var HANGUP_NOTE = 'המתקשר ניתק לפני סוף השיחה - לבדוק';
function saveOnHangup_(s) {
  if (!s || !s.kind) return false;
  var phone = s.phone || (validPhone_(s.pending) ? s.pending : '') || (validPhone_(s.caller) ? s.caller : '');
  // הקלטה שהתחילה (ימות שומרת אותה גם בניתוק)
  var recording = s.phase === 'mRecord' || s.phase === 'rRecord' || s.phase === 'gRecord';
  if (s.kind === 'msg') {
    if (!s.msgPath && !(recording && s.msgFile)) return false;
    s.msgPath = s.msgPath || (s.ext || '') + '/' + s.msgFile;
    s.phone = phone;
    s.notes = recording ? 'המתקשר ניתק בזמן ההקלטה' : HANGUP_NOTE;
    saveMessage_(s);
    return true;
  }
  if (recording && s.recFile && !s.recPath) s.recPath = (s.ext || '') + '/' + s.recFile;
  var said = !!(s.heard || s.recPath);
  if (!said) return false;                                    // לא נאמר כלום - אין מה לשמור
  s.phone = phone;
  s.raw = true;
  s.checks = (s.checks || []).concat(s.recPath && !s.heard ? [REC_NOTE, HANGUP_NOTE] : [HANGUP_NOTE]);
  if (s.kind === 'gemach') { s.g = s.g || (s.heard ? parseGemach_(s.heard.split(' | ').pop()) : {}); saveGemach_(s); }
  else { s.d = s.d || {}; saveRow_(s); }
  return true;
}

// ---------------------------------------------------------------- הלשוניות
// kind: 'reg' (רישומים - הלשונית הראשונה), 'gemach', 'msg'
function tabSheet_(kind) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (kind === 'reg') return ss.getSheets()[0];
  var name = kind === 'gemach' ? G_SHEET : M_SHEET;
  var sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); setupTab_(kind, sh); }
  else if (kind === 'msg' && sh.getLastColumn() < M_CALLED) {              // לשונית מגרסה קודמת: מוסיפים את העמודה "חזרתי למתקשר"
    sh.getRange(1, M_CALLED).setValue(M_HEADERS[M_CALLED - 1]).setFontWeight('bold').setFontColor('#ffffff')
      .setBackground('#1f4e78').setHorizontalAlignment('center');
    sh.getRange(1, M_CALLED, sh.getMaxRows(), 1).setNumberFormat('dd/MM/yyyy HH:mm');
  }
  return sh;
}

function setupTab_(kind, sh) {
  var head = kind === 'gemach' ? G_HEADERS : M_HEADERS;
  sh.setRightToLeft(true);
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setFontColor('#ffffff')
    .setBackground('#1f4e78').setHorizontalAlignment('center');
  sh.setFrozenRows(1);
  sh.getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm');
  if (kind === 'gemach') {
    sh.getRange('G:H').setNumberFormat('@');
    sh.getRange('K:K').setNumberFormat('dd/MM/yyyy HH:mm');
    [140, 80, 120, 140, 70, 180, 110, 110, 260, 260, 120, 60, 200, 120].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
    var rng = sh.getRange(2, 1, Math.max(sh.getMaxRows(), 2) - 1, head.length);
    sh.setConditionalFormatRules([
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$L2=TRUE').setBackground(COLOR_DONE).setRanges([rng]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$B2="' + STATUS_BAD + '"').setBackground(COLOR_BAD).setRanges([rng]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$B2="' + STATUS_CHECK + '"').setBackground(COLOR_CHECK).setRanges([rng]).build()
    ]);
    sh.getRange(2, G_STATUS, Math.max(sh.getMaxRows(), 2) - 1, 1).setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList([STATUS_OK, STATUS_CHECK, STATUS_BAD], true).setAllowInvalid(true).build());
    try { sh.hideColumns(G_CALL); } catch (e) {}
  } else {
    sh.getRange('B:C').setNumberFormat('@');
    sh.getRange('F:F').setNumberFormat('dd/MM/yyyy HH:mm');
    sh.getRange('J:J').setNumberFormat('dd/MM/yyyy HH:mm');
    [140, 110, 110, 320, 220, 120, 60, 200, 160, 130].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
    var rng2 = sh.getRange(2, 1, Math.max(sh.getMaxRows(), 2) - 1, head.length);
    sh.setConditionalFormatRules([
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$G2=TRUE').setBackground(COLOR_DONE).setRanges([rng2]).build()
    ]);
    try { sh.hideColumns(M_CALL); } catch (e) {}
  }
}

// להרצה מ-setup: יוצר את שתי הלשוניות אם חסרות
function createExtraTabs_() {
  tabSheet_('gemach');
  tabSheet_('msg');
}

// ---------------------------------------------------------------- תיאור הלשוניות (להקלטות, ללוח ולמייל)
function tabCfg_(kind) {
  if (kind === 'gemach') return { kind: kind, rec: G_REC, call: G_CALL, done: G_DONE, sent: G_SENT, width: G_HEADERS.length,
    name: function (r) { return 'גמח ' + (r[G_FAMILY - 1] || ''); } };
  if (kind === 'msg') return { kind: kind, rec: M_REC, call: M_CALL, done: M_DONE, sent: M_SENT, width: M_HEADERS.length, direct: true,
    name: function (r) { return 'הודעה ' + fixZero_(r[M_PHONE - 1]); } };
  return { kind: 'reg', rec: COL_REC, call: COL_CALL, done: COL_DONE, sent: COL_SENT, width: HEADERS.length,
    name: function (r) { return rowFullName_(r); } };
}

// כמה חדשים (שלא נשלחו במייל) יש בלשונית, ומסמן אותם כנשלחו
function countNewAndMark_(kind, now) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(kind === 'gemach' ? G_SHEET : M_SHEET);
  if (!sh || sh.getLastRow() < 2) return { fresh: 0, open: 0 };
  var c = tabCfg_(kind), last = sh.getLastRow();
  var vals = sh.getRange(2, 1, last - 1, c.width).getValues(), fresh = 0, open = 0;
  vals.forEach(function (r, i) {
    if (!r[0]) return;
    if (r[c.done - 1] !== true) open++;
    if (!r[c.sent - 1]) { fresh++; if (now) sh.getRange(i + 2, c.sent).setValue(now); }
  });
  return { fresh: fresh, open: open };
}

// ---------------------------------------------------------------- תמלול הודעות עם Gemini (ה-AI של גוגל)
// הגדרה חד פעמית:
//  1. להיכנס ל-aistudio.google.com עם חשבון הגוגל, וללחוץ Get API key -> Create API key, ולהעתיק את המפתח
//  2. בעורך: הגדרות הפרויקט (גלגל השיניים) > מאפייני סקריפט > הוספת מאפיין:  שם: GEMINI_KEY   ערך: המפתח
//  3. להריץ  testGemini  - בודק שהמפתח עובד
//  4. להריץ  transcribeMessages  - מתמלל את ההודעות הקיימות. הודעות חדשות יתומללו לבד כשההקלטה מגיעה לדרייב
var GEMINI_MODELS = ['gemini-3.8-flash', 'gemini-3.5-flash-lite', 'gemini-2.5-flash'];   // לפי הסדר - אם אחד לא זמין, עוברים לבא
var TRANSCRIBE_PROMPT = 'זו הקלטה של הודעה קולית שהשאיר מתקשר בעברית. תמלל אותה במדויק, מילה במילה, בעברית. ' +
  'החזר רק את הטקסט שנאמר, בלי הקדמה ובלי הסברים. מספרי טלפון ומספרי בתים - כתוב בספרות. ' +
  'אם אין בהקלטה דיבור ברור, החזר בדיוק: (לא נשמע דיבור)';
var AUTO_NOTE = 'תומלל אוטומטית';

function geminiKey_() {
  return String(PropertiesService.getScriptProperties().getProperty('GEMINI_KEY') || '').trim();
}

// שולח קובץ שמע ל-Gemini ומחזיר את הטקסט. זורק שגיאה אם לא הצליח
function transcribe_(bytes, mime) {
  var key = geminiKey_();
  if (!key) throw new Error('חסר מפתח GEMINI_KEY במאפייני הסקריפט');
  var prop = String(PropertiesService.getScriptProperties().getProperty('GEMINI_MODEL') || '').trim();
  var models = (prop ? [prop] : []).concat(GEMINI_MODELS);
  var body = JSON.stringify({
    contents: [{ parts: [{ text: TRANSCRIBE_PROMPT }, { inline_data: { mime_type: mime || 'audio/wav', data: Utilities.base64Encode(bytes) } }] }],
    generationConfig: { temperature: 0 }
  });
  var lastErr = '';
  for (var i = 0; i < models.length; i++) {
    var res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + models[i] + ':generateContent', {
      method: 'post', contentType: 'application/json', payload: body, muteHttpExceptions: true,
      headers: { 'x-goog-api-key': key }
    });
    var code = res.getResponseCode(), text = res.getContentText();
    if (code === 200) {
      var j = JSON.parse(text), c = (j.candidates || [])[0];
      var out = c && c.content && c.content.parts ? c.content.parts.map(function (p) { return p.text || ''; }).join('').trim() : '';
      if (out) return out;
      lastErr = 'תשובה ריקה';
      continue;
    }
    lastErr = code + ' ' + text.substring(0, 300);
    if (code === 400 || code === 401 || code === 403) break;   // מפתח שגוי / חסום - אין טעם לנסות מודל אחר
  }
  throw new Error('התמלול נכשל: ' + lastErr);
}

// מתמלל שורה בלשונית "הודעות" (אם אין בה עדיין תוכן). bytes - אם כבר יש את ההקלטה ביד
function transcribeMessageRow_(sheet, row, bytes) {
  if (!geminiKey_()) return '';
  if (String(sheet.getRange(row, M_TEXT).getValue() || '').trim()) return '';
  if (!bytes) {
    var f = sheet.getRange(row, M_REC).getFormula();
    var m = f.match(/\/d\/([-\w]{20,})/) || f.match(/id=([-\w]{20,})/);
    if (!m) return '';
    bytes = DriveApp.getFileById(m[1]).getBlob().getBytes();
  }
  var text = transcribe_(bytes, 'audio/wav');
  sheet.getRange(row, M_TEXT).setValue(text);
  var notes = String(sheet.getRange(row, M_NOTES).getValue() || '');
  if (notes.indexOf(AUTO_NOTE) < 0) sheet.getRange(row, M_NOTES).setValue(notes ? notes + '. ' + AUTO_NOTE : AUTO_NOTE);
  return text;
}

// להרצה מהעורך: בודק שהמפתח עובד
function testGemini() {
  var key = geminiKey_();
  if (!key) { Logger.log('חסר מאפיין GEMINI_KEY (ראו את ההוראות בראש החלק הזה בקובץ Menu)'); return; }
  var prop = String(PropertiesService.getScriptProperties().getProperty('GEMINI_MODEL') || '').trim();
  var models = (prop ? [prop] : []).concat(GEMINI_MODELS);
  for (var i = 0; i < models.length; i++) {
    var res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + models[i] + ':generateContent', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': key },
      payload: JSON.stringify({ contents: [{ parts: [{ text: 'ענה במילה אחת: שלום' }] }] })
    });
    Logger.log(models[i] + ': ' + res.getResponseCode() + (res.getResponseCode() === 200 ? ' - עובד!' : ' - ' + res.getContentText().substring(0, 200)));
    if (res.getResponseCode() === 200) return;
  }
}

// להרצה מהעורך: מתמלל את כל ההודעות שיש להן הקלטה ואין להן עדיין תוכן (עד 20 בכל הרצה)
function transcribeMessages() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(M_SHEET);
  if (!sheet || sheet.getLastRow() < 2) { Logger.log('אין הודעות'); return; }
  var last = sheet.getLastRow(), n = 0, fails = 0;
  var forms = sheet.getRange(2, M_REC, last - 1, 1).getFormulas();
  var texts = sheet.getRange(2, M_TEXT, last - 1, 1).getValues();
  for (var i = 0; i < forms.length && n + fails < 20; i++) {
    if (!forms[i][0] || String(texts[i][0] || '').trim()) continue;
    try { transcribeMessageRow_(sheet, i + 2); n++; }
    catch (e) { fails++; Logger.log('שורה ' + (i + 2) + ': ' + e.message); }
  }
  Logger.log('תומללו ' + n + ' הודעות' + (fails ? ', ' + fails + ' נכשלו' : ''));
}

// ---------------------------------------------------------------- התראות על תקלות
// כשמשהו נכשל - נשלח מייל (לכתובת EMAIL_TO שבראש Code, ואם אין - לבעל החשבון).
// כל סוג תקלה נשלח לכל היותר פעם ב-6 שעות, וכשהתקלה נפתרת נשלח מייל "חזר לעבוד".
// לבדיקה: להריץ  testAlert
var ALERT_EVERY_HOURS = 6;

function alertTo_() {
  if (emailTo_()) return emailTo_();
  var p = String(PropertiesService.getScriptProperties().getProperty('ALERT_EMAIL') || '').trim();
  if (p) return p;
  try { return Session.getEffectiveUser().getEmail(); } catch (e) { return ''; }
}

// שולח התראה. key - סוג התקלה (כדי לא לשלוח את אותה התראה שוב ושוב)
function sendAlert_(key, title, lines, force) {
  var props = PropertiesService.getScriptProperties();
  var lastKey = 'alert_last_' + key, now = Date.now();
  var last = Number(props.getProperty(lastKey) || 0);
  if (!force && now - last < ALERT_EVERY_HOURS * 3600 * 1000) return false;
  if (!force && !emailCfg_().alerts) { Logger.log('התראות כבויות בהגדרות: ' + title); return false; }
  var to = alertTo_();
  if (!to) { Logger.log('התראה (אין כתובת מייל): ' + title); return false; }
  var when = Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'dd/MM/yyyy HH:mm');
  var body = lines.join('\n') + '\n\n' + 'הזמן: ' + when + '\n';
  if (typeof adminUrl_ === 'function') { try { body += 'לוח הניהול: ' + adminUrl_() + '\n'; } catch (e) {} }
  body += 'הגיליון: ' + SpreadsheetApp.getActiveSpreadsheet().getUrl();
  try {
    MailApp.sendEmail({ to: to, subject: '⚠ מערכת העדכונים: ' + title, body: body });
    props.setProperty(lastKey, String(now));
    props.setProperty('alerted_' + key, '1');
    return true;
  } catch (e) { Logger.log('שליחת ההתראה נכשלה: ' + e.message); return false; }
}

// נכשל: סופרים כישלונות רצופים, ומתריעים כשמגיעים לסף
function failFor_(key, err, threshold, title, hint) {
  var props = PropertiesService.getScriptProperties();
  var n = Number(props.getProperty('fail_' + key) || 0) + 1;
  props.setProperty('fail_' + key, String(n));
  if (n >= (threshold || 1)) {
    sendAlert_(key, title, [title + '.', '', 'השגיאה: ' + (err && err.message ? err.message : err),
                            'מספר כישלונות ברצף: ' + n, '', 'מה לעשות: ' + hint]);
  }
}

// הצליח: מאפסים את הספירה, ואם נשלחה התראה - מודיעים שחזר לעבוד
function okFor_(key, title) {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('fail_' + key)) props.deleteProperty('fail_' + key);
  if (props.getProperty('alerted_' + key)) {
    props.deleteProperty('alerted_' + key);
    props.deleteProperty('alert_last_' + key);
    var to = alertTo_();
    if (to && emailCfg_().alerts) {
      try { MailApp.sendEmail({ to: to, subject: '✅ מערכת העדכונים: ' + title + ' - חזר לעבוד',
                                body: title + ' חזר לעבוד כרגיל. אין צורך לעשות דבר.' }); } catch (e) {}
    }
  }
}

// תקלה בזמן שיחה: נשלחת מיד (עם מה שהמתקשר אמר, כדי שלא יאבד)
function callFailed_(err, s, v) {
  var lines = ['שיחה נכשלה באמצע. המתקשר שמע "אירעה תקלה" והשיחה נותקה.', '',
               'השגיאה: ' + (err && err.message ? err.message : err)];
  if (s) {
    lines.push('', 'פרטי השיחה (כדי שלא יאבדו):',
               'מסלול: ' + ({ reg: 'עדכון כתובת', gemach: 'גמ"ח', msg: 'הודעה' }[s.kind] || 'תפריט'),
               'טלפון מזוהה: ' + (s.rawPhone || s.caller || 'לא ידוע'));
    if (s.heard) lines.push('מה שנאמר: ' + s.heard);
    if (s.d && (s.d.first || s.d.last || s.d.street)) lines.push('מה שזוהה: ' + fullName_(s.d) + ' ' + (s.d.street || '') + ' ' + (s.d.house || ''));
    if (s.g && (s.g.family || s.g.gemach)) lines.push('גמ"ח: ' + [s.g.family, s.g.street, s.g.house, s.g.gemach].join(' '));
    if (s.phone) lines.push('טלפון שנמסר: ' + s.phone);
  }
  lines.push('', 'מה לעשות: אם זה חוזר - לשלוח את המייל הזה למי שבנה את המערכת. אם זה קרה פעם אחת, כנראה תקלה רגעית של גוגל.');
  // תקלות שיחה: עד אחת לשעה, כדי לא להציף, אבל כל אחת חשובה
  var props = PropertiesService.getScriptProperties();
  var last = Number(props.getProperty('alert_last_call') || 0);
  if (Date.now() - last < 3600 * 1000) {
    var q = props.getProperty('call_fail_queue') || '';
    props.setProperty('call_fail_queue', (q + '\n----\n' + lines.join('\n')).slice(-8000));
    return;
  }
  var q2 = props.getProperty('call_fail_queue');
  if (q2) { lines.push('', 'תקלות קודמות מהשעה האחרונה:', q2); props.deleteProperty('call_fail_queue'); }
  sendAlert_('call', 'שיחה נכשלה', lines, true);
}

// תקלות שיחה שנאספו בשעה האחרונה ולא נשלחו (כדי לא להציף) - נשלחות כשעוברת שעה, גם אם אין תקלה חדשה
function flushCallFails_() {
  var props = PropertiesService.getScriptProperties();
  var q = props.getProperty('call_fail_queue');
  if (!q || Date.now() - Number(props.getProperty('alert_last_call') || 0) < 3600 * 1000) return;
  props.deleteProperty('call_fail_queue');
  sendAlert_('call', 'שיחות נכשלו', ['תקלות בשיחות מהשעה האחרונה (המתקשרים שמעו "אירעה תקלה"):', q, '',
    'מה לעשות: אם זה חוזר - לשלוח את המייל הזה למי שבנה את המערכת.'], true);
}

// בדיקה יומית (רצה עם הדוח היומי): שההעתקה האוטומטית של ההקלטות עדיין פעילה
function healthCheck_() {
  try { flushCallFails_(); } catch (e) {}
  try { ensureBackupTrigger_(); } catch (e) {}
  var p = PropertiesService.getScriptProperties();
  var hasYemot = p.getProperty('YEMOT_TOKEN') || (p.getProperty('YEMOT_USER') && p.getProperty('YEMOT_PASS'));
  if (!hasYemot) return;
  var on = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'syncRecordings'; });
  if (!on) sendAlert_('trigger', 'ההעתקה האוטומטית של ההקלטות כבויה',
    ['ההעתקה האוטומטית של ההקלטות מימות לדרייב לא פועלת, ולכן הקלטות חדשות לא יופיעו בלוח.', '',
     'מה לעשות: בעורך של Apps Script להריץ פעם אחת את הפונקציה setupRecordings.']);
}

// להרצה מהעורך: שולח מייל התראה לדוגמה
function testAlert() {
  var to = alertTo_();
  if (!to) { Logger.log('אין כתובת מייל: למלא בלוח הניהול, בלשונית הגדרות'); return; }
  sendAlert_('test', 'בדיקת התראות', ['זו הודעת בדיקה. אם הגיעה - ההתראות על תקלות עובדות.'], true);
  PropertiesService.getScriptProperties().deleteProperty('alerted_test');
  Logger.log('נשלחה התראת בדיקה אל ' + to);
}

// ---------------------------------------------------------------- הגדרות מייל (נערכות בלוח הניהול)
// אם לא הוגדר בלוח - משתמשים בערכים שבראש הקובץ Code (EMAIL_TO, EMAIL_HOUR)
function emailCfg_() {
  var e = settings_().email || {};
  return {
    to: e.to != null ? String(e.to).trim() : EMAIL_TO,
    hour: e.hour != null && e.hour !== '' ? Number(e.hour) : EMAIL_HOUR,
    daily: e.daily !== false,
    alerts: e.alerts !== false
  };
}
function emailTo_() { return emailCfg_().to; }

// מסדר את השליחה היומית לפי ההגדרות (מוחק ויוצר מחדש רק אם צריך)
function syncReportTrigger_() {
  var c = emailCfg_();
  var existing = ScriptApp.getProjectTriggers().filter(function (t) { return t.getHandlerFunction() === 'sendReport'; });
  var props = PropertiesService.getScriptProperties();
  var want = c.daily && c.to ? String(c.hour) : '';
  if (existing.length === 1 && props.getProperty('report_hour') === want && want) return;
  existing.forEach(function (t) { ScriptApp.deleteTrigger(t); });
  if (want) {
    ScriptApp.newTrigger('sendReport').timeBased().everyDays(1).atHour(c.hour).inTimezone('Asia/Jerusalem').create();
    props.setProperty('report_hour', want);
  } else props.deleteProperty('report_hour');
}

// השם שהקריין אומר לרחוב (לפי "הגיית רחובות" בהגדרות). אם אין - השם עצמו
var SAY_MAP_ = null;
function sayStreet_(st) {
  if (!st) return '';
  if (!SAY_MAP_) {
    SAY_MAP_ = {};
    String(msg_('streetSay') || '').split(/\r?\n/).forEach(function (l) {
      var i = l.indexOf('=');
      if (i > 0) SAY_MAP_[l.substring(0, i).trim()] = l.substring(i + 1).trim();
    });
  }
  return SAY_MAP_[String(st).trim()] || st;
}


// ---------------------------------------------------------------- בלי זיהוי דיבור: הקלטה רגילה גם בעדכון כתובת ובגמ"ח
// זיהוי דיבור פעיל אם הוא מופעל בהגדרות, ויש מספיק יחידות בימות (אם היתרה ידועה)
var REC_NOTE = 'הוקלט בלי זיהוי דיבור - להאזין להקלטה';
function sttOn_() {
  var st = settings_();
  if (st.stt === false) return false;
  var u = unitsCached_();
  return !(u !== null && u < Number(st.minUnits));
}

function recordAsk_(s, prefix) {
  if (s.phase !== 'rRecord' && s.phase !== 'gRecord') return null;
  s.recFile = s.recFile || ((s.kind === 'gemach' ? 'gemach-' : 'reg-') + (s.start || Math.floor(Date.now() / 1000)) + '-' + (s.rawPhone || '0'));
  return readRecord_(msgs_(prefix, t_(msg_(s.phase === 'gRecord' ? 'gRecAsk' : 'rRecAsk'))), nextParam_(s), s.recFile);
}

function recordAnswer_(s, ans) {
  if (s.phase !== 'rRecord' && s.phase !== 'gRecord') return null;
  if (isEmpty_(ans)) {
    if (++s.empty >= 2) return hangupMsg_(t_(msg_('noAnswer')));
    return ask_(s, t_(msg_('mEmpty')));
  }
  var p = String(ans).trim();
  s.recPath = /\//.test(p) ? p : (s.ext || '') + '/' + (/\.wav$/i.test(p) ? p : s.recFile);
  s.raw = true;
  s.checks = [REC_NOTE];
  if (s.kind === 'gemach') s.g = s.g || {}; else s.d = s.d || {};
  return afterAddress_(s);                         // שאלת הטלפון, ואז שמירה
}

// אחרי שהקלטה כזאת הגיעה לדרייב: Gemini מתמלל, ואם אפשר - ממלא את השדות (הסטטוס נשאר "לבדיקה")
function fillFromRecording_(kind, sheet, row, wav) {
  if (!geminiKey_()) return '';
  var text = transcribe_(wav, 'audio/wav');
  if (!text || /לא נשמע דיבור/.test(text)) return text;
  if (kind === 'gemach') {
    sheet.getRange(row, G_HEARD).setValue(text);
    var g = parseGemach_(text);
    var cur = sheet.getRange(row, G_FAMILY, 1, 4).getValues()[0];
    if (!cur.join('')) sheet.getRange(row, G_FAMILY, 1, 4).setValues([[g.family, g.street, g.house, g.gemach]]);
    addNote_(sheet, row, G_NOTES, 'הפרטים מולאו מהקלטה בעזרת תמלול - לוודא');
  } else {
    sheet.getRange(row, COL_NOTES - 1).setValue(text);
    var d = parseDetails_(text, getStreets_());
    var cur2 = sheet.getRange(row, COL_FIRST, 1, 5).getValues()[0];
    if (d && (!cur2.join('') || cur2[0] === '(לא זוהה)')) {
      sheet.getRange(row, COL_FIRST, 1, 5).setValues([[d.first || '', d.wife || '', d.last || '', d.street || '', d.house || '']]);
    }
    addNote_(sheet, row, COL_NOTES, 'הפרטים מולאו מהקלטה בעזרת תמלול - לוודא');
  }
  return text;
}
function addNote_(sheet, row, col, note) {
  var c = sheet.getRange(row, col), v = String(c.getValue() || '');
  if (v.indexOf(note) < 0) c.setValue(v ? v + '. ' + note : note);
}

// ---------------------------------------------------------------- יחידות בימות
// היתרה נבדקת כל 5 דקות (עם העתקת ההקלטות) ונשמרת בזיכרון, כך שהשיחות לא מחכות לימות
function refreshUnits_(force) {
  var cache = CacheService.getScriptCache();
  if (!force && cache.get('units_ts')) return unitsInfo_();
  var p = PropertiesService.getScriptProperties();
  if (!(p.getProperty('YEMOT_TOKEN') || (p.getProperty('YEMOT_USER') && p.getProperty('YEMOT_PASS')))) return null;
  var j = yemotGet_('GetSession', {}).json || {};
  var u = j.units != null ? Number(j.units) : (j.customerUnits != null ? Number(j.customerUnits) : null);
  cache.put('units_ts', '1', 300);
  if (u === null || isNaN(u)) return unitsInfo_();
  u = Math.round(u * 100) / 100;
  // תאריך התוקף מגיע לפעמים כמספר (אלפיות שנייה) ולפעמים כטקסט
  var ex = j.unitsExpireDate, exp = '';
  if (ex != null && ex !== '') {
    var dt = /^\d{10,}$/.test(String(ex)) ? new Date(Number(ex)) : new Date(String(ex).replace(' ', 'T'));
    exp = isNaN(dt.getTime()) ? String(ex) : Utilities.formatDate(dt, 'Asia/Jerusalem', 'dd/MM/yyyy');
  }
  var info = { units: u, expire: exp, at: Date.now() };
  cache.put('yemot_units', String(u), 21600);
  p.setProperty('units_info', JSON.stringify(info));
  var min = Number(settings_().minUnits);
  if (u < min && typeof sendAlert_ === 'function') {
    sendAlert_('units', 'היחידות בימות כמעט נגמרו',
      ['נשארו ' + u + ' יחידות בימות (הסף בהגדרות: ' + min + ').',
       'עד שיתווספו יחידות, המערכת עברה לבד להקלטה רגילה בלי זיהוי דיבור: המתקשרים עדיין יכולים לעדכן, והעדכונים יישמרו עם ההקלטה לבדיקה.',
       '', 'מה לעשות: לרכוש יחידות בימות. אחרי שיתווספו, זיהוי הדיבור יחזור לבד תוך כמה דקות.']);
  } else if (u >= min && typeof okFor_ === 'function') {
    var pr = PropertiesService.getScriptProperties();
    if (pr.getProperty('alerted_units')) { pr.setProperty('fail_units', '1'); okFor_('units', 'זיהוי הדיבור (יש שוב יחידות)'); }
  }
  return info;
}
function unitsCached_() {
  var v = CacheService.getScriptCache().get('yemot_units');
  return v === null || v === '' || isNaN(Number(v)) ? null : Number(v);
}
function unitsInfo_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('units_info') || 'null'); } catch (e) { return null; }
}

// כמה יחידות ירדו בזמן שיחה: לפי רשימת תנועות היחידות של ימות (בערך - לפי הזמן והטלפון)
var TX_CACHE_ = null;
function callUnits_(start, saved, phone) {
  try {
    if (!TX_CACHE_) {
      var j = yemotGet_('GetTransactions', { limit: 200 }).json || {};
      TX_CACHE_ = (j.transactions || []).map(function (t) {
        var m = String(t.transactionTime || '').match(/(\d{4})-(\d\d)-(\d\d) (\d\d):(\d\d):(\d\d)/);
        var ts = m ? Utilities.parseDate(m[0], 'Asia/Jerusalem', 'yyyy-MM-dd HH:mm:ss').getTime() / 1000 : 0;
        return { ts: ts, amount: Number(t.amount) || 0, who: String(t.who || '').replace(/\D/g, '') };
      });
    }
    var ph = String(phone || '').replace(/\D/g, '').replace(/^972/, '0');
    var sum = 0, found = false;
    TX_CACHE_.forEach(function (t) {
      var who = t.who.replace(/^972/, '0');
      if (t.ts >= start - 5 && t.ts <= saved + 120 && t.amount < 0 && (!ph || !who || who === ph)) { sum += -t.amount; found = true; }
    });
    return found ? Math.round(sum * 100) / 100 : null;
  } catch (e) { return null; }
}

// להרצה מהעורך: מציג את יתרת היחידות ואת 15 התנועות האחרונות (כדי לראות איך ימות רושמת חיובים)
function debugUnits() {
  var j = yemotGet_('GetSession', {}).json || {};
  Logger.log('יתרה: ' + j.units + ' | בתוקף עד: ' + j.unitsExpireDate);
  var t = yemotGet_('GetTransactions', { limit: 15 }).json || {};
  (t.transactions || []).forEach(function (x) { Logger.log(JSON.stringify(x)); });
}

// להרצה מהעורך (פעם אחת): משלים את כמות היחידות לעדכונים קודמים, לפי רשימת התנועות של ימות
// (ימות מחזירה את 1,000 התנועות האחרונות - בערך כמה מאות שיחות אחרונות)
function backfillUnits() {
  TX_CACHE_ = null;
  var j = yemotGet_('GetTransactions', { limit: 1000 }).json || {};
  TX_CACHE_ = (j.transactions || []).map(function (t) {
    var m = String(t.transactionTime || '').match(/\d{4}-\d\d-\d\d \d\d:\d\d:\d\d/);
    var ts = m ? Utilities.parseDate(m[0], 'Asia/Jerusalem', 'yyyy-MM-dd HH:mm:ss').getTime() / 1000 : 0;
    return { ts: ts, amount: Number(t.amount) || 0, who: String(t.who || '').replace(/\D/g, '') };
  });
  var ss = SpreadsheetApp.getActiveSpreadsheet(), n = 0;
  ['reg', 'gemach', 'msg'].forEach(function (kind) {
    var sheet = kind === 'reg' ? ss.getSheets()[0] : ss.getSheetByName(kind === 'gemach' ? G_SHEET : M_SHEET);
    if (!sheet || sheet.getLastRow() < 2) return;
    var cfg = tabCfg_(kind), last = sheet.getLastRow();
    var vals = sheet.getRange(2, 1, last - 1, cfg.width).getValues();
    vals.forEach(function (r, i) {
      var call = String(r[cfg.call - 1] || '').split('|');
      var start = Number(call[0]);
      var saved = r[0] && r[0].getTime ? r[0].getTime() / 1000 : 0;
      if (!start || !saved || call[3]) return;                      // אין נתונים, או שכבר יש
      var u = callUnits_(start, saved, call[1] || '');
      if (u === null) return;
      while (call.length < 3) call.push('');
      sheet.getRange(i + 2, cfg.call).setValue(call.slice(0, 3).join('|') + '|' + u);
      n++;
    });
  });
  Logger.log('הושלמה כמות היחידות ל-' + n + ' עדכונים');
}

// להרצה מהעורך (פעם אחת): קורא מחדש עדכוני כתובת שלא טופלו ושחסר בהם רחוב,
// לפי "מה שזוהה בדיבור" - עם הרחובות והכללים החדשים. מה שהיה לפני התיקון נשמר בהערות
function fixOldRows() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  ensureLayout_(sheet);
  CacheService.getScriptCache().remove('streets_v2');
  var streets = getStreets_(), last = sheet.getLastRow(), fixed = 0;
  if (last < 2) return;
  var vals = sheet.getRange(2, 1, last - 1, HEADERS.length).getValues();
  vals.forEach(function (r, i) {
    if (r[COL_DONE - 1] === true) return;                       // טופל - לא נוגעים
    var heard = String(r[COL_NOTES - 2] || '').trim();
    var badStreet = !r[COL_STREET - 1];
    var badName = /שם לא מוכר|\(לא זוהה\)/.test(String(r[COL_NOTES - 1]) + r[COL_FIRST - 1]);
    if (!heard || (!badStreet && !badName)) return;
    var segs = heard.split(/\s*\|\s*/).filter(String);
    // ניסיונות: כל חלק לבד, וגם השמות מהחלק הראשון + הכתובת מחלק מאוחר יותר
    var cands = segs.slice();
    for (var k = 1; k < segs.length; k++) cands.push(segs[0] + ' ' + segs[k]);
    var best = null;
    cands.forEach(function (t) {
      if (best) return;
      var p = parseDetails_(t, streets);
      if (p && p.street && p.house && p.last) best = p;
    });
    if (!best) return;
    var before = [r[COL_FIRST - 1], r[COL_WIFE - 1], r[COL_LAST - 1], r[COL_STREET - 1], r[COL_HOUSE - 1]];
    var after = [best.first || '', best.wife || '', best.last || '', best.street, best.house];
    if (before.join('|') === after.join('|')) return;
    var row = i + 2;
    sheet.getRange(row, COL_FIRST, 1, 5).setValues([after]);
    var unknown = typeof unknownGivenNames_ === 'function' ? unknownGivenNames_(best) : [];
    var note = 'תוקן אוטומטית מתוך מה שנשמע - לוודא (לפני: ' + before.filter(String).join(' ') + ')';
    sheet.getRange(row, COL_NOTES).setValue(note + (unknown.length ? '. שם לא מוכר: ' + unknown.join(', ') : ''));
    fixed++;
    Logger.log('שורה ' + row + ': ' + before.filter(String).join(' ') + '  ->  ' + after.filter(String).join(' '));
  });
  Logger.log('תוקנו ' + fixed + ' עדכונים. הסטטוס נשאר "לבדיקה" - כדאי לעבור עליהם בלוח ולסמן טופל');
}


// ---------------------------------------------------------------- תושב רשום
// אם המספר המזוהה כבר רשום (עם כתובת) - מקריאים את הכתובת ושואלים אם לעדכן. חוסך יחידות ושיחות מיותרות
// הרשימה נשמרת בזיכרון ל-10 דקות, מחולקת ל-10 חלקים לפי הספרה האחרונה (כדי שגם אלפי תושבים ייכנסו)
function knownIndex_() {
  var idx = {};
  // קודם הרשימה הקיימת (מהקובץ), ואחריה העדכונים שנכנסו במערכת - שגוברים עליה
  if (typeof residentsRows_ === 'function') residentsRows_().forEach(function (r) {
    if (!r[R_STREET - 1] || !r[R_LAST - 1]) return;
    var info = { f: r[R_FIRST - 1], w: r[R_WIFE - 1], l: r[R_LAST - 1], s: r[R_STREET - 1], h: String(r[R_HOUSE - 1] || '') };
    [r[R_PHONE - 1], r[R_PHONE2 - 1]].forEach(function (p) {
      p = fixZero_(p);
      if (p.length >= 9) idx[p] = info;
    });
  });
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0], last = sheet.getLastRow();
  if (last >= 2) {
    sheet.getRange(2, 1, last - 1, HEADERS.length).getValues().forEach(function (r) {
      if (!r[COL_STREET - 1] || !r[COL_LAST - 1] || r[COL_STATUS - 1] === STATUS_BAD) return;
      var info = { f: r[COL_FIRST - 1], w: r[COL_WIFE - 1], l: r[COL_LAST - 1], s: r[COL_STREET - 1], h: String(r[COL_HOUSE - 1] || '') };
      [fixZero_(r[COL_PHONE - 1]), fixZero_(r[COL_PHONE])].forEach(function (p) {   // הטלפון שנמסר, והמספר שהתקשר
        p = String(p || '').replace(/\D/g, '');
        if (p.length >= 9) idx[p] = info;            // השורה האחרונה גוברת
      });
    });
  }
  return idx;
}
function knownLookup_(phone, build) {
  phone = String(phone || '').replace(/\D/g, '');
  if (!phone) return null;
  // 100 חלקים לפי 2 הספרות האחרונות: כל חלק קטן מספיק לזיכרון של גוגל (עד 100KB) גם עם עשרות אלפי תושבים
  var cache = CacheService.getScriptCache(), part = knownPart_(phone);
  try {
    if (cache.get('known_idx_v1')) {
      var got = cache.get(part);
      if (got) return JSON.parse(got)[phone] || null;
    }
  } catch (e) {}
  // אין זיכרון: באמצע שיחה לא בונים את כל הרשימה (זה לוקח שניות, והמתקשר שומע רק מנגינה) -
  // מחפשים רק את הטלפון הזה בגיליון. הזיכרון ייבנה ברקע בדקה הקרובה
  if (!build) { try { return quickKnown_(phone); } catch (e) {} }
  var idx = knownIndex_(), parts = {};
  for (var d = 0; d < 100; d++) parts['known_idx_v1_' + ('0' + d).slice(-2)] = {};
  Object.keys(idx).forEach(function (p) { parts['known_idx_v1_' + ('0' + p.slice(-2)).slice(-2)][p] = idx[p]; });
  var all = {};
  Object.keys(parts).forEach(function (k) { all[k] = JSON.stringify(parts[k]); });
  try { cache.putAll(all, KNOWN_TTL); cache.put('known_idx_v1', '1', KNOWN_TTL); } catch (e) {}   // הסימן נשמר רק אחרי שכל החלקים נשמרו
  return idx[phone] || null;
}
var KNOWN_TTL = 3600;     // שעה. כל שינוי מהמערכת מעדכן את הזיכרון מיד; שינוי ידני בגיליון נקלט תוך שעה לכל היותר
function knownPart_(phone) { return 'known_idx_v1_' + ('0' + phone.slice(-2)).slice(-2); }
// עדכון של טלפון אחד או שניים בזיכרון (אחרי שמירת עדכון), בלי לבנות הכל מחדש
function knownPatch_(phones, info) {
  try { workerPatch_(phones, info); } catch (e) {}                     // גם בשרת הטלפוני
  var cache = CacheService.getScriptCache();
  if (!cache.get('known_idx_v1')) return;                              // אין זיכרון - ייבנה בפעם הבאה
  phones.forEach(function (p) {
    p = String(p || '').replace(/\D/g, '');
    if (p.length < 9) return;
    var k = knownPart_(p), cur = cache.get(k);
    if (cur == null) { cache.remove('known_idx_v1'); return; }
    var o = JSON.parse(cur); o[p] = info;
    cache.put(k, JSON.stringify(o), KNOWN_TTL);
  });
}
// רצה ברקע כל דקה (עם העתקת ההקלטות): בונה מראש את הזיכרון אם הוא חסר - כדי שמתקשר לא יחכה לזה
function warmCaches_() {
  try { workerTick_(); } catch (e) {}
  var cache = CacheService.getScriptCache();
  if (cache.get('warm_backoff')) return;                     // הבנייה נכשלה לאחרונה - לא מנסים כל דקה (חוסך זמן ריצה)
  var t0 = Date.now();
  if (!cache.get('known_idx_v1')) knownLookup_('0000000000', true);
  if (cache.get('rm_v1') === null) rmBuild_();
  // אם גוגל לא שמר את הזיכרון (או שזה לקח יותר מדי) - מחכים חצי שעה לפני הניסיון הבא
  if (!cache.get('known_idx_v1') || cache.get('rm_v1') === null || Date.now() - t0 > 60000) cache.put('warm_backoff', '1', 1800);
}

// חיפוש מהיר של טלפון אחד בגיליון (חיפוש של גוגל, בלי לקרוא את כל השורות)
function quickKnown_(phone) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), best = null;
  var find = function (sh, col, n) {
    if (!sh || sh.getLastRow() < 2) return [];
    return sh.getRange(2, col, sh.getLastRow() - 1, n).createTextFinder(phone).matchEntireCell(true).findAll()
      .map(function (c) { return c.getRow(); });
  };
  // עדכונים שנכנסו במערכת - האחרון גובר
  var reg = ss.getSheets()[0];
  find(reg, COL_PHONE, 2).sort(function (a, b) { return b - a; }).some(function (row) {
    var r = reg.getRange(row, 1, 1, HEADERS.length).getValues()[0];
    if (!r[COL_STREET - 1] || !r[COL_LAST - 1] || r[COL_STATUS - 1] === STATUS_BAD) return false;
    best = { f: r[COL_FIRST - 1], w: r[COL_WIFE - 1], l: r[COL_LAST - 1], s: r[COL_STREET - 1], h: String(r[COL_HOUSE - 1] || '') };
    return true;
  });
  if (best) return best;
  var rs = listSheet_('res', false);
  find(rs, R_PHONE, 2).some(function (row) {
    var r = rs.getRange(row, 1, 1, R_HEADERS.length).getValues()[0];
    if (!r[R_STREET - 1] || !r[R_LAST - 1]) return false;
    best = { f: r[R_FIRST - 1], w: r[R_WIFE - 1], l: r[R_LAST - 1], s: r[R_STREET - 1], h: String(r[R_HOUSE - 1] || '') };
    return true;
  });
  return best;
}

function knownAsk_(s, prefix) {
  s.knownChecked = true;
  if (settings_().known === false || !validPhone_(s.caller)) return null;
  var k = null;
  try { k = knownLookup_(s.caller); } catch (e) { return null; }
  if (!k) return null;
  s.known = k;
  s.knownBack = s.phase;
  s.phase = 'known';
  return knownPrompt_(s, prefix);
}

function knownPrompt_(s, prefix) {
  var k = s.known;
  return readTap_(msgs_(prefix, t_(msg_('knownIntro')),
    t_(fullName_({ first: k.f, wife: k.w, last: k.l })),
    t_(sayStreet_(k.s)), k.h ? n_(k.h) : '',
    t_(msg_('knownKeys3'))), nextParam_(s), 1, 1, '1.2.3.4');
}

// 1 = רק כתובת (השמות נשארים מהרשימה), 2 = רק טלפון (הקשה במקשים), 3 = כל הפרטים מחדש, 4 = אין שינוי
function knownAnswer_(s, ans) {
  if (s.phase !== 'known') return null;
  var k = s.known;
  if (ans === '4') return hangupMsg_(t_(msg_('knownOk')));
  if (ans === '1' && s.knownBack !== 'rRecord') {
    s.knownMode = 'addr'; s.empty = 0; s.streetTries = 1; s.spellQ = [];
    s.d = { first: k.f || '', wife: k.w || '', last: k.l || '', street: '', house: '' };
    s.phase = 'stepStreet';
    return ask_(s, '');
  }
  if (ans === '2') {
    s.knownMode = 'phone'; s.empty = 0;
    s.d = { first: k.f || '', wife: k.w || '', last: k.l || '', street: k.s || '', house: k.h || '' };
    s.phase = 'phone';
    return ask_(s, '');
  }
  if (ans === '1' || ans === '3') { s.knownMode = 'all'; s.phase = s.knownBack || 'details'; s.empty = 0; return ask_(s, ''); }
  if (++s.empty >= MAX_EMPTY) return hangupMsg_(t_(msg_('noAnswer')));
  return knownPrompt_(s, '');
}

// ---------------------------------------------------------------- גיבוי שבועי
// עותק מלא של הגיליון (כולל הקוד) נשמר בתיקייה "גיבויים - מערכת עדכונים" בדרייב. נשמרים 8 העותקים האחרונים
var BACKUP_FOLDER = 'גיבויים - מערכת עדכונים', BACKUP_KEEP = 8;

function backupNow() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var it = DriveApp.getFoldersByName(BACKUP_FOLDER);
  var folder = it.hasNext() ? it.next() : DriveApp.createFolder(BACKUP_FOLDER);
  var name = 'גיבוי ' + ss.getName() + ' ' + Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'yyyy-MM-dd HH-mm');
  var copy = DriveApp.getFileById(ss.getId()).makeCopy(name, folder);
  // מוחקים גיבויים ישנים (לפח - אפשר לשחזר משם 30 יום)
  var files = [], fi = folder.getFiles();
  while (fi.hasNext()) { var f = fi.next(); if (f.getName().indexOf('גיבוי ') === 0) files.push(f); }
  files.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
  files.slice(BACKUP_KEEP).forEach(function (f) { try { f.setTrashed(true); } catch (e) {} });
  var info = { at: Date.now(), name: name, url: copy.getUrl(), folder: folder.getUrl() };
  PropertiesService.getScriptProperties().setProperty('backup_info', JSON.stringify(info));
  Logger.log('נשמר גיבוי: ' + name);
  return info;
}

// מופעל לבד מ-setup ומהבדיקה היומית: מוודא שיש גיבוי שבועי (אם מופעל בהגדרות)
function ensureBackupTrigger_() {
  var on = settings_().backup !== false;
  var ex = ScriptApp.getProjectTriggers().filter(function (t) { return t.getHandlerFunction() === 'weeklyBackup'; });
  if (on && !ex.length) ScriptApp.newTrigger('weeklyBackup').timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(3).inTimezone('Asia/Jerusalem').create();
  if (!on) ex.forEach(function (t) { ScriptApp.deleteTrigger(t); });
}
function weeklyBackup() {
  try { backupNow(); if (typeof okFor_ === 'function') okFor_('backup', 'הגיבוי השבועי'); }
  catch (e) { if (typeof failFor_ === 'function') failFor_('backup', e, 1, 'הגיבוי השבועי נכשל', 'אפשר ללחוץ "גיבוי עכשיו" בלוח (הגדרות > גיבוי). אם זה חוזר - לבדוק שיש מקום פנוי בדרייב.'); }
}
function backupInfo_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('backup_info') || 'null'); } catch (e) { return null; }
}

// ---------------------------------------------------------------- סטטיסטיקה (ללוח הניהול)
function statsData_(days) {
  days = days || 30;
  var ss = SpreadsheetApp.getActiveSpreadsheet(), tz = 'Asia/Jerusalem';
  var since = Date.now() - days * 86400000;
  var byDay = {}, totals = { reg: 0, gemach: 0, msg: 0 }, regOk = 0, regRec = 0, units = 0, unitsMonth = 0, unitCalls = 0;
  var monthKey = Utilities.formatDate(new Date(), tz, 'yyyy-MM');
  for (var d = 0; d < days; d++) byDay[Utilities.formatDate(new Date(Date.now() - d * 86400000), tz, 'yyyy-MM-dd')] = { reg: 0, gemach: 0, msg: 0 };
  ['reg', 'gemach', 'msg'].forEach(function (kind) {
    var sh = kind === 'reg' ? ss.getSheets()[0] : ss.getSheetByName(kind === 'gemach' ? G_SHEET : M_SHEET);
    if (!sh || sh.getLastRow() < 2) return;
    var cfg = tabCfg_(kind);
    sh.getRange(2, 1, sh.getLastRow() - 1, cfg.width).getValues().forEach(function (r) {
      if (!(r[0] && r[0].getTime)) return;
      var t = r[0].getTime();
      var u = Number(String(r[cfg.call - 1] || '').split('|')[3]) || 0;
      if (u && Utilities.formatDate(r[0], tz, 'yyyy-MM') === monthKey) unitsMonth += u;
      if (t < since) return;
      var key = Utilities.formatDate(r[0], tz, 'yyyy-MM-dd');
      if (byDay[key]) byDay[key][kind]++;
      totals[kind]++;
      if (u) { units += u; unitCalls++; }
      if (kind === 'reg') {
        if (r[COL_STATUS - 1] === STATUS_OK || r[COL_STATUS - 1] === STATUS_FIXED) regOk++;
        if (/הוקלט בלי זיהוי דיבור/.test(String(r[COL_NOTES - 1]))) regRec++;
      }
    });
  });
  var list = Object.keys(byDay).sort().map(function (k) { return { day: k, reg: byDay[k].reg, gemach: byDay[k].gemach, msg: byDay[k].msg }; });
  return { days: days, byDay: list, totals: totals, regOk: regOk, regRec: regRec,
           units: Math.round(units * 100) / 100, unitCalls: unitCalls, unitsMonth: Math.round(unitsMonth * 100) / 100,
           unitsInfo: unitsInfo_() };
}

// ---------------------------------------------------------------- טעויות זיהוי (ללוח: סטטיסטיקה)
// אוסף מההערות: רחובות שתוקנו (מה נשמע -> לאיזה רחוב), ושמות שלא נמצאו ברשימות.
// מהלוח אפשר לאשר "כינוי" לרחוב (מעכשיו יזוהה בוודאות) או להוסיף שם לרשימת השמות הנוספים
function mistakesData_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), streets = {}, names = {}, failed = [];
  var aliases = settings_().aliases || {}, idx = typeof namesIndex_ === 'function' ? namesIndex_() : { first: {}, sur: {} };
  var scan = function (sh, notesCol, streetCol, heardCol, statusCol) {
    if (!sh || sh.getLastRow() < 2) return;
    sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(notesCol, streetCol, heardCol)).getValues().forEach(function (r) {
      var notes = String(r[notesCol - 1] || ''), st = String(r[streetCol - 1] || '');
      var m = notes.match(/הרחוב תוקן: נשמע "([^"]+)"/);
      if (m && st && !aliases[aliasKey_(m[1])]) {
        var k = m[1] + '|' + st;
        streets[k] = streets[k] || { heard: m[1], street: st, n: 0 };
        streets[k].n++;
      }
      var u = notes.match(/שם לא מוכר: ([^.]+)/);
      if (u) u[1].split(/,\s*/).forEach(function (w) {
        var sur = /\(שם משפחה\)/.test(w);
        w = w.replace(/\(שם משפחה\)/, '').trim();
        if (!w) return;
        var nk = normSpell_(w);
        if (sur ? idx.sur[nk] : idx.first[nk]) return;               // כבר נוסף
        var key = w + (sur ? '|s' : '|f');
        names[key] = names[key] || { name: w, sur: sur, n: 0 };
        names[key].n++;
      });
      if (!st && /לא זוה/.test(notes) && r[heardCol - 1] && failed.length < 300) failed.push(String(r[heardCol - 1]));
    });
  };
  scan(ss.getSheets()[0], COL_NOTES, COL_STREET, COL_NOTES - 1, COL_STATUS);
  scan(ss.getSheetByName(G_SHEET), G_NOTES, G_STREET, G_HEARD, G_STATUS);
  var top = function (o) { return Object.keys(o).map(function (k) { return o[k]; }).sort(function (a, b) { return b.n - a.n; }).slice(0, 25); };
  var al = Object.keys(aliases).map(function (k) { return { key: k, street: aliases[k] }; });
  return { streets: top(streets), names: top(names), failed: failed.slice(-8).reverse(), aliases: al, streetList: getStreets_() };
}

function addAlias_(heard, street) {
  if (getStreets_().indexOf(street) < 0) throw new Error('הרחוב לא ברשימת הרחובות');
  var key = aliasKey_(heard);
  if (key.length < 2) throw new Error('הכינוי קצר מדי');
  var raw = PropertiesService.getScriptProperties().getProperty('ivr_settings');
  var st = raw ? JSON.parse(raw) : {};
  st.aliases = st.aliases || {};
  if (street) st.aliases[key] = street; else delete st.aliases[key];
  PropertiesService.getScriptProperties().setProperty('ivr_settings', JSON.stringify(st));
  SETTINGS_ = null;
}
function removeAlias_(key) {
  var raw = PropertiesService.getScriptProperties().getProperty('ivr_settings');
  var st = raw ? JSON.parse(raw) : {};
  if (st.aliases) delete st.aliases[key];
  PropertiesService.getScriptProperties().setProperty('ivr_settings', JSON.stringify(st));
  SETTINGS_ = null;
}

// מוסיף שם ללשונית "שמות נוספים" (המערכת קוראת ממנה). שם שהוסף לא "יתוקן" ולא יסומן "שם לא מוכר"
function addExtraName_(name) {
  name = String(name || '').replace(/[^֐-׿\s'"\-]/g, '').trim();
  if (!name || name.length > 40) throw new Error('שם לא תקין');
  if (typeof createNamesTab_ === 'function') createNamesTab_();
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('שמות נוספים');
  var have = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]).trim(); }) : [];
  if (have.indexOf(name) < 0) sh.appendRow([name]);
  CacheService.getScriptCache().remove('extra_names_v1');
  NAMES_IDX_ = null;
  return name;
}

// ---------------------------------------------------------------- בדיקת מערכת (מייל סטטוס מיידי)
// בודק את כל החלקים האוטומטיים ומחזיר רשימה: ok = תקין, warn = כדאי לשים לב, bad = לא עובד
function statusReport_() {
  var out = [], props = PropertiesService.getScriptProperties(), st = settings_(), now = Date.now();
  var add = function (level, title, detail) { out.push({ level: level, title: title, detail: detail || '' }); };
  var trig = {};
  try { ScriptApp.getProjectTriggers().forEach(function (t) { trig[t.getHandlerFunction()] = true; }); } catch (e) {}
  var fmt = function (ms) { return Utilities.formatDate(new Date(ms), 'Asia/Jerusalem', 'dd/MM/yyyy HH:mm'); };
  var ago = function (ms) {
    var m = Math.round((now - ms) / 60000);
    return m < 2 ? 'לפני רגע' : m < 120 ? 'לפני ' + m + ' דקות' : m < 2880 ? 'לפני ' + Math.round(m / 60) + ' שעות' : 'לפני ' + Math.round(m / 1440) + ' ימים';
  };
  var hasYemot = props.getProperty('YEMOT_TOKEN') || (props.getProperty('YEMOT_USER') && props.getProperty('YEMOT_PASS'));

  // 1. חיבור לימות ויחידות
  var info = null;
  if (!hasYemot) add('bad', 'חיבור לימות', 'חסרים YEMOT_USER / YEMOT_PASS במאפייני הסקריפט');
  else {
    try {
      info = refreshUnits_(true);
      add('ok', 'חיבור לימות', 'מחובר');
    } catch (e) { add('bad', 'חיבור לימות', String(e.message || e).substring(0, 200)); info = unitsInfo_(); }
  }
  if (info && info.units != null) {
    var min = Number(st.minUnits);
    add(info.units < min ? 'bad' : info.units < Math.max(min * 3, 20) ? 'warn' : 'ok', 'יחידות בימות',
        info.units + ' יחידות' + (info.expire ? ', בתוקף עד ' + info.expire : '') + ' (בערך ' + Math.floor(info.units / 1.2) + ' עדכונים)');
    var ex = String(info.expire || '').match(/(\d\d)\/(\d\d)\/(\d{4})/);
    if (ex) {
      var days = Math.floor((new Date(+ex[3], +ex[2] - 1, +ex[1]).getTime() - now) / 86400000);
      if (days < 30) add(days < 7 ? 'bad' : 'warn', 'תוקף היחידות', 'היחידות פגות בעוד ' + Math.max(days, 0) + ' ימים');
    }
  }
  // 2. זיהוי דיבור
  if (st.stt === false) add('warn', 'זיהוי דיבור', 'כבוי בהגדרות - העדכונים מוקלטים ונבדקים ידנית');
  else if (!sttOn_()) add('warn', 'זיהוי דיבור', 'כבה לבד כי נשארו מעט יחידות - העדכונים מוקלטים');
  else add('ok', 'זיהוי דיבור', 'פעיל');

  // 3. העתקת ההקלטות (רצה כל דקה)
  if (hasYemot) {
    var last = Number(CacheService.getScriptCache().get('sync_last_ok') || 0);
    if (!trig.syncRecordings) add('bad', 'העתקת ההקלטות', 'כבויה. להריץ פעם אחת setupRecordings בעורך');
    else if (!last) add('warn', 'העתקת ההקלטות', 'פעילה, אבל לא הצליחה ב-6 השעות האחרונות');
    else if (now - last > 15 * 60000) add('bad', 'העתקת ההקלטות', 'ההצלחה האחרונה ' + ago(last));
    else add('ok', 'העתקת ההקלטות', 'רצה כל דקה. הצליחה ' + ago(last));
  }
  // 4. הקלטות שמחכות / שלא נמצאו
  var ss = SpreadsheetApp.getActiveSpreadsheet(), waiting = 0, missing = 0, lastCall = 0, today = 0, week = 0, open = { reg: 0, gemach: 0, msg: 0 };
  var dayKey = Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'yyyy-MM-dd');
  ['reg', 'gemach', 'msg'].forEach(function (kind) {
    var sh = kind === 'reg' ? ss.getSheets()[0] : ss.getSheetByName(kind === 'gemach' ? G_SHEET : M_SHEET);
    if (!sh || sh.getLastRow() < 2) return;
    var cfg = tabCfg_(kind);
    sh.getRange(2, 1, sh.getLastRow() - 1, cfg.width).getValues().forEach(function (r) {
      if (!(r[0] && r[0].getTime)) return;
      var t = r[0].getTime(), rec = String(r[cfg.rec - 1] || '');
      lastCall = Math.max(lastCall, t);
      if (Utilities.formatDate(r[0], 'Asia/Jerusalem', 'yyyy-MM-dd') === dayKey) today++;
      if (now - t < 7 * 86400000) {
        week++;
        if (rec === 'לא נמצאה הקלטה') missing++;
      }
      if (rec.indexOf('בימות:') === 0 && now - t > 30 * 60000) waiting++;
      if (r[cfg.done - 1] !== true) open[kind]++;
    });
  });
  add(waiting ? 'warn' : 'ok', 'הקלטות ממתינות', waiting ? waiting + ' שיחות מחכות להקלטה יותר מחצי שעה' : 'אין הקלטות תקועות');
  if (missing) add('warn', 'הקלטות שלא נמצאו', missing + ' שיחות בשבוע האחרון בלי הקלטה');
  add('ok', 'פעילות', (lastCall ? 'השיחה האחרונה: ' + fmt(lastCall) + ' (' + ago(lastCall) + '). ' : 'עוד לא היו שיחות. ') +
      'היום: ' + today + ', בשבוע האחרון: ' + week + '. ממתינים לטיפול: ' + open.reg + ' כתובות, ' + open.gemach + ' גמ"חים, ' + open.msg + ' הודעות');

  // 5. מייל יומי וגיבוי
  var ec = emailCfg_();
  if (!ec.to) add('bad', 'כתובת מייל', 'לא הוגדרה - לא יגיעו דוחות והתראות');
  else if (ec.daily && !trig.sendReport) add('bad', 'הדוח היומי', 'מופעל בהגדרות אבל לא מתוזמן. לשמור שוב את ההגדרות בלוח');
  else add('ok', 'הדוח היומי', ec.daily ? 'נשלח כל יום ב-' + ec.hour + ':00 אל ' + ec.to : 'כבוי בהגדרות');
  if (!ec.alerts) add('warn', 'התראות על תקלות', 'כבויות בהגדרות');
  var b = backupInfo_();
  if (st.backup === false) add('warn', 'גיבוי שבועי', 'כבוי בהגדרות');
  else if (!trig.weeklyBackup) add('bad', 'גיבוי שבועי', 'לא מתוזמן. להריץ setup פעם אחת');
  else if (!b) add('warn', 'גיבוי שבועי', 'מתוזמן, אבל עוד לא נעשה גיבוי. אפשר ללחוץ "גיבוי עכשיו"');
  else add(now - b.at > 8 * 86400000 ? 'warn' : 'ok', 'גיבוי שבועי', 'הגיבוי האחרון: ' + fmt(b.at) + ' (' + ago(b.at) + ')');

  // 6. תמלול (Gemini)
  if (!geminiKey_()) add('warn', 'תמלול אוטומטי', 'לא הוגדר מפתח GEMINI_KEY - הודעות לא יתומללו');
  else {
    // מנסים את המודלים לפי הסדר - כמו בתמלול עצמו (מודל שהוצא משימוש מחזיר 404 ועוברים לבא)
    var codes = [], good = '';
    GEMINI_MODELS.some(function (m) {
      try {
        var res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + m + ':generateContent', {
          method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': geminiKey_() },
          payload: JSON.stringify({ contents: [{ parts: [{ text: 'ענה במילה אחת: שלום' }] }] })
        });
        var c = res.getResponseCode();
        codes.push(m + ': ' + c);
        if (c === 200) { good = m; return true; }
      } catch (e) { codes.push(m + ': ' + String(e.message || e).substring(0, 60)); }
      return false;
    });
    if (good) add('ok', 'תמלול אוטומטי', 'המפתח עובד (' + good + ')');
    else if (codes.join(' ').indexOf('429') >= 0) add('warn', 'תמלול אוטומטי', 'נגמרה המכסה להיום (יחזור לבד)');
    else add('bad', 'תמלול אוטומטי', 'אף מודל לא ענה: ' + codes.join(', '));
  }
  // 6.4 השרת הטלפוני (Cloudflare)
  if (workerCfg_()) {
    try {
      var wh = workerHealth_();
      if (!wh.synced || !wh.knownAt) add('warn', 'השרת הטלפוני', 'מחובר, אבל עוד לא סונכרן. להריץ workerSetup בעורך');
      else if (wh.outbox && Date.now() - wh.oldestWaiting > 10 * 60000) add('bad', 'השרת הטלפוני', wh.outbox + ' עדכונים מחכים לשמירה בגיליון יותר מ-10 דקות. לבדוק את GAS_URL ו-SYNC_TOKEN בשרת');
      else add('ok', 'השרת הטלפוני', 'מחובר ומסונכרן' + (wh.outbox ? ' (' + wh.outbox + ' עדכונים בדרך לגיליון)' : ''));
    } catch (e) { add('bad', 'השרת הטלפוני', 'אין חיבור: ' + String(e.message || e).substring(0, 120)); }
  }
  // 6.5 המתנות ארוכות בשיחות (המתקשר שמע רק מנגינה)
  var slow = [];
  try { slow = JSON.parse(CacheService.getScriptCache().get('slow_calls') || '[]'); } catch (e) {}
  if (slow.length) {
    var mx = slow.reduce(function (a, b) { return b.ms > a.ms ? b : a; });
    var PH = { menu: 'תפריט', details: 'אמירת הפרטים', known: 'תושב רשום', confirm: 'אישור הפרטים', caller: 'טלפון', phone: 'טלפון',
               phoneConfirm: 'טלפון', stepStreet: 'רחוב', stepNames: 'שמות', house: 'מספר בית', spell: 'איות', gDetails: 'גמ"ח', mRecord: 'הודעה' };
    mx.ph = PH[mx.ph] || mx.ph;
    add(mx.ms > 10000 ? 'bad' : 'warn', 'המתנות ארוכות בשיחות', slow.length + ' פעמים ב-6 השעות האחרונות המתקשר חיכה יותר מ-4 שניות. הכי ארוכה: ' +
        Math.round(mx.ms / 1000) + ' שניות (' + fmt(mx.t) + ', בשלב: ' + mx.ph + ')');
  } else add('ok', 'מהירות תגובה בשיחות', 'אין המתנות ארוכות ב-6 השעות האחרונות');
  // 7. תקלות שנספרו לאחרונה
  var fails = [];
  props.getKeys().forEach(function (k) { if (/^fail_/.test(k) && Number(props.getProperty(k)) > 0) fails.push(k.replace('fail_', '') + ' (' + props.getProperty(k) + ')'); });
  if (props.getProperty('call_fail_queue')) fails.push('שיחות שנכשלו בשעה האחרונה');
  add(fails.length ? 'warn' : 'ok', 'תקלות אחרונות', fails.length ? fails.join(', ') : 'אין');
  var sp = specialNow_();
  if (sp) add('warn', 'הודעה מיוחדת פעילה', (sp.text || '') + (sp.close && Object.keys(sp.close).some(function (k) { return sp.close[k]; }) ? ' (חלק מהאפשרויות סגורות)' : ''));
  return { at: now, items: out, bad: out.filter(function (x) { return x.level === 'bad'; }).length,
           warn: out.filter(function (x) { return x.level === 'warn'; }).length };
}

function statusEmail_(r) {
  var icon = { ok: '✅', warn: '⚠️', bad: '❌' };
  var subj = (r.bad ? '❌ ' : r.warn ? '⚠️ ' : '✅ ') + 'מערכת העדכונים: בדיקת מערכת - ' +
             (r.bad ? r.bad + ' לא עובד' : r.warn ? r.warn + ' לשים לב' : 'הכל תקין');
  var body = 'בדיקת מערכת - ' + Utilities.formatDate(new Date(r.at), 'Asia/Jerusalem', 'dd/MM/yyyy HH:mm') + '\n\n' +
    r.items.map(function (x) { return icon[x.level] + ' ' + x.title + ': ' + x.detail; }).join('\n') + '\n\n';
  if (typeof adminUrl_ === 'function') { try { body += 'לוח הניהול: ' + adminUrl_() + '\n'; } catch (e) {} }
  body += 'הגיליון: ' + SpreadsheetApp.getActiveSpreadsheet().getUrl();
  return { subject: subj, body: body };
}

// להרצה מהעורך: שולח עכשיו מייל סטטוס
function statusNow() {
  var r = statusReport_(), m = statusEmail_(r), to = alertTo_();
  if (to) MailApp.sendEmail({ to: to, subject: m.subject, body: m.body });
  Logger.log(m.body);
}

// ---------------------------------------------------------------- רשימות קיימות: תושבים וגמ"חים
// שתי לשוניות נפרדות: "תושבים קיימים" ו"גמ"חים קיימים". ממלאים אותן מקובץ אקסל, ידנית בלוח,
// ואוטומטית: עדכון שמסומן "טופל" נכנס לרשימה (או מעדכן את מי שכבר בה).
// המערכת משתמשת ברשימת התושבים: מתקשר מטלפון שברשימה שומע את הכתובת הרשומה, ועדכון כפול מסומן לבדיקה
var R_SHEET = 'תושבים קיימים';
var R_HEADERS = ['שם פרטי', 'שם האישה', 'שם משפחה', 'רחוב', 'מספר בית', 'טלפון', 'טלפון נוסף', 'מקור', 'עודכן'];
var R_FIRST = 1, R_WIFE = 2, R_LAST = 3, R_STREET = 4, R_HOUSE = 5, R_PHONE = 6, R_PHONE2 = 7, R_SOURCE = 8, R_UPDATED = 9;
var GL_SHEET = 'גמ"חים קיימים';
var GL_HEADERS = ['שם משפחה', 'רחוב', 'מספר בית', 'סוג הגמ"ח', 'טלפון', 'טלפון נוסף', 'מקור', 'עודכן'];
var LISTS = {
  res:   { sheet: R_SHEET, headers: R_HEADERS, keys: ['first', 'wife', 'last', 'street', 'house', 'phone', 'phone2', 'source', 'updated'],
           phones: [R_PHONE, R_PHONE2], widths: [100, 100, 120, 150, 70, 110, 110, 110, 120] },
  glist: { sheet: GL_SHEET, headers: GL_HEADERS, keys: ['family', 'street', 'house', 'gtype', 'phone', 'phone2', 'source', 'updated'],
           phones: [5, 6], widths: [130, 150, 70, 160, 110, 110, 110, 120] }
};
function listCfg_(kind) { var c = LISTS[kind]; if (!c) throw new Error('רשימה לא מוכרת'); return c; }

function listSheet_(kind, create) {
  var c = listCfg_(kind), ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(c.sheet);
  var head = function (from) {
    sh.getRange(1, from, 1, c.headers.length - from + 1).setValues([c.headers.slice(from - 1)]).setFontWeight('bold')
      .setFontColor('#ffffff').setBackground('#1f4e78').setHorizontalAlignment('center');
  };
  if (!sh && create) {
    sh = ss.insertSheet(c.sheet);
    sh.setRightToLeft(true);
    head(1);
    sh.setFrozenRows(1);
    c.phones.forEach(function (col) { sh.getRange(1, col, sh.getMaxRows(), 1).setNumberFormat('@'); });
    c.widths.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  } else if (sh && sh.getLastColumn() < c.headers.length) head(sh.getLastColumn() + 1);   // לשונית מגרסה קודמת
  return sh;
}
function residentsSheet_(create) { return listSheet_('res', create); }

function listRows_(kind) {
  var sh = listSheet_(kind, false), w = listCfg_(kind).headers.length;
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, w).getValues();
}
function residentsRows_() { return listRows_('res'); }

// מזהה לשורה (לפי התוכן) - כדי לוודא שעורכים/מוחקים את השורה הנכונה גם אם השורות זזו
function listId_(r) { return r.slice(0, 6).map(function (v) { return String(v == null ? '' : v).trim(); }).join('|'); }

function listInfo_(kind) {
  var sh = listSheet_(kind, false), info = null;
  try { info = JSON.parse(PropertiesService.getScriptProperties().getProperty('list_info_' + kind) || 'null'); } catch (e) {}
  return { count: sh ? Math.max(sh.getLastRow() - 1, 0) : 0, last: info,
           sheetUrl: SpreadsheetApp.getActiveSpreadsheet().getUrl() + (sh ? '#gid=' + sh.getSheetId() : '') };
}
function residentsInfo_() { return listInfo_('res'); }

// שם רחוב מהקובץ -> השם שברשימת הרחובות (אם דומה מספיק). אחרת - כמו שהוא
var STREET_CANON_ = null;
function streetCanon_(st) {
  st = String(st || '').trim();
  if (!st) return '';
  STREET_CANON_ = STREET_CANON_ || {};
  if (STREET_CANON_[st] != null) return STREET_CANON_[st];
  var best = null;
  getStreets_().forEach(function (x) { var sc = similarity_(st, x); if (!best || sc > best.sc) best = { st: x, sc: sc }; });
  return (STREET_CANON_[st] = best && best.sc >= STREET_SURE_SCORE ? best.st : st);
}

function listPhone_(x) { var d = fixZero_(String(x || '').replace(/^\+?972/, '0')); return d.length >= 9 ? d : ''; }
function listStamp_() { return Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'dd/MM/yyyy HH:mm'); }

// שורה מקובץ / מטופס -> שורה בלשונית (מערך לפי הכותרות). null = שורה ריקה
function normListRow_(kind, o, source) {
  var s = function (x) { return String(x == null ? '' : x).replace(/\s+/g, ' ').trim(); };
  var street = s(o.street), house = s(o.house);
  if (!street && s(o.addr)) {
    var m = s(o.addr).replace(/,?\s*מודיעין עילית\s*$/, '').match(/^(.*?)[\s,]*(\d+\s*[א-ת]?)$/);
    if (m) { street = m[1]; house = house || m[2].replace(/\s/g, ''); } else street = s(o.addr);
  }
  street = streetCanon_(street.replace(/^(רח'?|רחוב)\s+/, ''));
  var p1 = listPhone_(o.phone), p2 = listPhone_(o.phone2);
  if (!p1 && p2) { p1 = p2; p2 = ''; }
  if (p2 === p1) p2 = '';
  var src = source || s(o.source), when = s(o.updated) || listStamp_();
  if (kind === 'glist') {
    var fam = s(o.family || o.full).replace(/^משפחת\s+/, '');
    if (!fam && !p1 && !s(o.gtype)) return null;
    return [fam, street, house, s(o.gtype), p1, p2, src, when];
  }
  var first = s(o.first), wife = s(o.wife), last = s(o.last);
  if (s(o.full) && !last) {
    var pn = parseNames_(splitWords_(s(o.full)));
    if (pn) { first = first || pn.first; wife = wife || pn.wife; last = pn.last; } else last = s(o.full);
  }
  if (!last && !first && !p1) return null;
  return [first, wife, last, street, house, p1, p2, src, when];
}
function normResident_(o) { var r = normListRow_('res', o, ''); return r ? r.slice(0, 7) : null; }

function listWrite_(kind, sh, start, rows) {
  if (!rows.length) return;
  var c = listCfg_(kind);
  // לשונית חדשה מגיעה עם 1000 שורות בלבד. כתיבה מעבר לסוף נכשלת - לכן מוסיפים שורות לפני
  var need = start + rows.length - 1, max = sh.getMaxRows();
  if (need > max) sh.insertRowsAfter(max, need - max + 500);
  c.phones.forEach(function (col) { sh.getRange(start, col, rows.length, 1).setNumberFormat('@'); });
  sh.getRange(start, 1, rows.length, c.headers.length).setValues(rows);
}
// patched = שורות שהשתנו (תושבים): מעדכנים את הזיכרון של "תושב רשום" רק עבורן, בלי לבנות הכל מחדש
function listChanged_(kind, n, patched) {
  PropertiesService.getScriptProperties().setProperty('list_info_' + kind, JSON.stringify({ at: Date.now(), count: n }));
  if (kind !== 'res') return;
  var cache = CacheService.getScriptCache();
  try {
    if (patched) {
      cache.remove('rm_v1');                                       // אינדקס הכפילויות נבנה מחדש ברקע
      patched.forEach(function (r) {
        if (r[R_STREET - 1] && r[R_LAST - 1])
          knownPatch_([fixZero_(r[R_PHONE - 1]), fixZero_(r[R_PHONE2 - 1])],
                      { f: r[0], w: r[1], l: r[2], s: r[R_STREET - 1], h: String(r[R_HOUSE - 1] || '') });
      });
    } else { cache.removeAll(['known_idx_v1', 'rm_v1']); workerNeedFull_(); }
  } catch (e) {}
}

// ---- אינדקס מהיר לרשימת התושבים (בזיכרון של גוגל), כדי שהשמירה בסוף שיחה לא תקרא עשרות אלפי שורות.
// כל מפתח (טלפון / שם משפחה+כתובת / שלושת השמות) נשמר באחד מ-128 חלקים לפי "גיבוב" של המפתח
var RM_PARTS = 128;
function rmPart_(key) {
  var h = 0;
  for (var i = 0; i < key.length; i++) h = (h * 31 + key.charCodeAt(i)) % 1000003;
  return 'rm_v1_' + (h % RM_PARTS);
}
function rmKeys_(d, phones) {
  var keys = [];
  (phones || []).forEach(function (p) { p = String(p || '').replace(/\D/g, ''); if (p.length >= 9) keys.push('p' + p); });
  var lastK = normSpell_(d.last || ''), stK = norm_(d.street || ''), hK = String(d.house || '').trim();
  if (lastK && stK) keys.push('a' + lastK + '|' + stK + '|' + hK);
  if (d.first && d.wife && d.last) keys.push('n' + [normSpell_(d.first), normSpell_(d.wife), lastK].join('|'));
  return keys;
}
function rmBuild_() {
  var rows = residentsRows_(), parts = {};
  for (var i = 0; i < RM_PARTS; i++) parts['rm_v1_' + i] = {};
  rows.forEach(function (r, i) {
    var info = [i + 2, fullName_({ first: r[0], wife: r[1], last: r[2] }), String(r[R_STREET - 1] || ''), String(r[R_HOUSE - 1] || '')];
    rmKeys_({ first: r[0], wife: r[1], last: r[2], street: r[R_STREET - 1], house: r[R_HOUSE - 1] },
            [fixZero_(r[R_PHONE - 1]), fixZero_(r[R_PHONE2 - 1])]).forEach(function (k) {
      var pt = parts[rmPart_(k)];
      if (!(k in pt)) pt[k] = info;                                     // השורה הראשונה גוברת (כמו קודם)
    });
  });
  var all = {};
  Object.keys(parts).forEach(function (k) { all[k] = JSON.stringify(parts[k]); });
  var cache = CacheService.getScriptCache();
  try { cache.putAll(all, KNOWN_TTL); cache.put('rm_v1', rows.length ? '1' : '0', KNOWN_TTL); } catch (e) { return null; }
  return true;
}
// מחזיר את אותו מבנה כמו residentMatch_, מתוך הזיכרון. null = לא בזיכרון (ואז קוראים מהגיליון)
function rmLookup_(d, phones) {
  var cache = CacheService.getScriptCache(), meta = cache.get('rm_v1');
  if (meta === null) return undefined;                                 // אין זיכרון - קוראים מהגיליון (הזיכרון ייבנה ברקע)
  if (meta === '0') return null;                                       // אין רשימה
  var keys = rmKeys_(d, phones), need = {};
  keys.forEach(function (k) { need[rmPart_(k)] = true; });
  var got = cache.getAll(Object.keys(need)), found = {};
  for (var pk in need) { if (got[pk] == null) return undefined; }
  keys.forEach(function (k) { var pt = JSON.parse(got[rmPart_(k)]); if (pt[k]) found[k] = pt[k]; });
  var stK = norm_(d.street || ''), hK = String(d.house || '').trim();
  var hit = function (info, byName) {
    var o = { row: info[0], name: info[1], street: info[2], house: info[3], sameAddr: !!stK && norm_(info[2]) === stK && info[3].trim() === hK };
    if (byName) o.byName = true;
    return o;
  };
  var byPhone = null;
  keys.forEach(function (k) { if (!byPhone && k[0] === 'p' && found[k]) byPhone = hit(found[k]); });
  if (byPhone && byPhone.sameAddr) return byPhone;
  var ak = keys.filter(function (k) { return k[0] === 'a'; })[0];
  if (ak && found[ak]) return hit(found[ak]);
  if (byPhone) return byPhone;
  var nk = keys.filter(function (k) { return k[0] === 'n'; })[0];
  if (nk && found[nk]) return hit(found[nk], true);
  return null;
}

// העלאה מקובץ: מקבל קבוצת שורות מהלוח (עד 2500 בכל פעם). replace בקבוצה הראשונה - מוחק את הרשימה הקודמת
function importList_(kind, rows, replace, isFirst, isLast) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = listSheet_(kind, true), w = listCfg_(kind).headers.length;
    if (replace && isFirst && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, w).clearContent();
    var out = [], skipped = 0;
    (rows || []).slice(0, 2500).forEach(function (o) { var r = normListRow_(kind, o || {}, 'אקסל'); if (r) out.push(r); else skipped++; });
    listWrite_(kind, sh, Math.max(sh.getLastRow(), 1) + 1, out);
    if (isLast) listChanged_(kind, sh.getLastRow() - 1);
    return { added: out.length, skipped: skipped, total: sh.getLastRow() - 1 };
  } finally { lock.releaseLock(); }
}
function importResidents_(rows, replace, isFirst, isLast) { return importList_('res', rows, replace, isFirst, isLast); }

// כל הרשימה ללוח
// חיפוש גמיש: בכל סדר מילים ("ברגמן מנחם", "מנחם ולאה ברגמן"), בלי תלות בגרשיים, ו"ולאה" מוצא גם "לאה"
function searchNorm_(t) { return ' ' + String(t || '').replace(/["'״׳`]/g, '').replace(/[-–,.()]/g, ' ').replace(/\s+/g, ' ').trim() + ' '; }
function searchWords_(q) {
  return searchNorm_(q).trim().split(' ').filter(function (w) { return w && w !== 'משפחת' && !/^\d+$/.test(w) || /^\d{1,3}$/.test(w); });
}
function wordsMatch_(text, words) {
  return words.every(function (w) {
    if (text.indexOf(w) >= 0) return true;
    return w.length > 2 && w.charAt(0) === 'ו' && text.indexOf(w.slice(1)) >= 0;   // "ולאה" -> "לאה"
  });
}

// דף אחד מהרשימה ללוח: החדשים קודם, עם חיפוש בצד השרת. כך הלוח לא מוריד עשרות אלפי שורות
function listData_(kind, q, offset, limit) {
  var c = listCfg_(kind);
  if (!String(q || '').trim() && limit !== -1) return listWindow_(kind, offset, limit);   // בלי חיפוש: קוראים רק את השורות שצריך
  var rows = listRows_(kind);
  var pi = c.keys.indexOf('phone'), p2 = c.keys.indexOf('phone2');
  q = String(q || '').trim();
  var qd = q.replace(/\D/g, ''), qWords = searchWords_(q);
  offset = Math.max(Number(offset) || 0, 0); limit = limit === -1 ? 1e9 : Math.min(Math.max(Number(limit) || 100, 1), 5000);   // -1 = הכל (לחיפוש מיידי בדפדפן)
  var out = [], matched = 0;
  for (var i = rows.length - 1; i >= 0; i--) {                    // מהסוף: מה שנוסף לאחרונה קודם
    var r = rows[i];
    if (q) {
      var text = searchNorm_(r.slice(0, c.keys.length - 2).join(' '));
      var digits = (fixZero_(r[c.phones[0] - 1]) || '') + ' ' + (fixZero_(r[c.phones[1] - 1]) || '');
      var ok = (qWords.length && wordsMatch_(text, qWords)) || (qd.length >= 4 && digits.indexOf(qd) >= 0);
      if (!ok) continue;
    }
    matched++;
    if (matched <= offset || out.length >= limit) continue;
    var a2 = [i + 2, listId_(r)];
    c.keys.forEach(function (k, j) {
      var v = r[j];
      v = v instanceof Date ? Utilities.formatDate(v, 'Asia/Jerusalem', 'dd/MM/yyyy HH:mm') : String(v == null ? '' : v);
      if (j === pi || j === p2) v = v ? fixZero_(v) : '';
      a2.push(v);
    });
    out.push(a2);
  }
  return { keys: c.keys, rows: out, total: rows.length, matched: matched, offset: offset, q: q,
           info: listInfo_(kind), streets: offset ? null : getStreets_() };
}

// דף בלי חיפוש: החדשים קודם, וקוראים מהגיליון רק את החלון המבוקש (לא את כל עשרות אלפי השורות)
function listWindow_(kind, offset, limit) {
  var c = listCfg_(kind), sh = listSheet_(kind, false), w = c.headers.length;
  offset = Math.max(Number(offset) || 0, 0); limit = Math.min(Math.max(Number(limit) || 100, 1), 5000);
  var total = sh ? Math.max(sh.getLastRow() - 1, 0) : 0, out = [];
  var pi = c.keys.indexOf('phone'), p2 = c.keys.indexOf('phone2');
  var hiIdx = total - 1 - offset, loIdx = Math.max(hiIdx - limit + 1, 0);   // אינדקסים בתוך השורות (0 = שורה 2)
  if (hiIdx >= 0) {
    var vals = sh.getRange(loIdx + 2, 1, hiIdx - loIdx + 1, w).getValues();
    for (var i = vals.length - 1; i >= 0; i--) {
      var r = vals[i], a2 = [loIdx + i + 2, listId_(r)];
      c.keys.forEach(function (k, j) {
        var v = r[j];
        v = v instanceof Date ? Utilities.formatDate(v, 'Asia/Jerusalem', 'dd/MM/yyyy HH:mm') : String(v == null ? '' : v);
        if (j === pi || j === p2) v = v ? fixZero_(v) : '';
        a2.push(v);
      });
      out.push(a2);
    }
  }
  return { keys: c.keys, rows: out, total: total, matched: total, offset: offset, q: '',
           info: listInfo_(kind), streets: offset ? null : getStreets_() };
}

function listFindRow_(kind, sh, row, id) {
  var w = listCfg_(kind).headers.length, last = sh.getLastRow();
  if (row >= 2 && row <= last && listId_(sh.getRange(row, 1, 1, w).getValues()[0]) === id) return row;
  var all = last > 1 ? sh.getRange(2, 1, last - 1, w).getValues() : [];
  for (var i = 0; i < all.length; i++) if (listId_(all[i]) === id) return i + 2;
  throw new Error('השורה לא נמצאה (אולי השתנתה). כדאי לרענן');
}

// הוספה ידנית (row = 0) או עריכה
function listSave_(kind, row, id, f) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = listSheet_(kind, true);
    var r = normListRow_(kind, f || {}, row ? '' : 'ידני');
    if (!r) throw new Error('צריך למלא לפחות שם או טלפון');
    var at;
    if (row) {
      at = listFindRow_(kind, sh, row, id);
      var old = sh.getRange(at, 1, 1, r.length).getValues()[0];
      r[r.length - 2] = String(old[r.length - 2] || 'ידני');              // המקור נשאר
      r[r.length - 1] = listStamp_();
    } else at = Math.max(sh.getLastRow(), 1) + 1;
    listWrite_(kind, sh, at, [r]);
    listChanged_(kind, sh.getLastRow() - 1, [r]);
    var o = { row: at, id: listId_(r) };
    listCfg_(kind).keys.forEach(function (k, j) { o[k] = String(r[j]); });
    return o;
  } finally { lock.releaseLock(); }
}

function listDelete_(kind, items) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = listSheet_(kind, false), rows = [];
    if (!sh) return 0;
    (items || []).slice(0, 2000).forEach(function (it) { try { rows.push(listFindRow_(kind, sh, it.row, it.id)); } catch (e) {} });
    rows.sort(function (a, b) { return b - a; }).forEach(function (r, i, a) { if (a.indexOf(r) === i) sh.deleteRow(r); });
    listChanged_(kind, sh.getLastRow() - 1);
    return rows.length;
  } finally { lock.releaseLock(); }
}

// ---- עדכון שסומן "טופל" עובר לרשימה: מעדכנים את מי שכבר קיים (לפי טלפון / שם), או מוסיפים
// recs: [{first, wife, last, street, house, phone, caller}] לתושבים, [{family, street, house, gtype, phone, caller}] לגמ"חים
function listUpsert_(kind, recs) {
  recs = (recs || []).filter(function (x) { return x && x.street && (kind === 'glist' ? x.family || x.gtype : x.last); });
  if (!recs.length) return { added: 0, updated: 0 };
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = listSheet_(kind, true), c = listCfg_(kind), w = c.headers.length;
    var all = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, w).getValues() : [];
    var P1 = c.phones[0] - 1, P2 = c.phones[1] - 1, added = [], changed = {}, upd = 0;
    var nm = function (x) { return normSpell_(String(x || '')); };
    recs.forEach(function (x) {
      var phones = [x.phone, x.caller].map(listPhone_).filter(String);
      var hit = -1;
      for (var i = 0; i < all.length && hit < 0; i++) {
        var r = all[i], rp = [listPhone_(r[P1]), listPhone_(r[P2])];
        var byPhone = phones.some(function (p) { return rp.indexOf(p) >= 0; });
        if (kind === 'glist') {
          var sameType = nm(r[3]) === nm(x.gtype);
          if ((byPhone && (sameType || !r[3])) || (nm(r[0]) === nm(x.family) && sameType && r[0])) hit = i;
        } else {
          var sameName = nm(r[R_LAST - 1]) === nm(x.last) && (!x.first || !r[0] || nm(r[0]) === nm(x.first));
          // אותו טלפון = אותה משפחה, אלא אם שמות המשפחה שונים לגמרי (הבדלי כתיב כמו טננבוים/טננבאום - לא משנים)
          var closeName = !r[R_LAST - 1] || similarity_(String(r[R_LAST - 1]), String(x.last)) >= 0.6;
          if ((byPhone && closeName) || (sameName && nm(r[R_WIFE - 1]) === nm(x.wife) && r[0] && x.first)) hit = i;
        }
      }
      var fresh = normListRow_(kind, kind === 'glist'
        ? { family: x.family, street: x.street, house: x.house, gtype: x.gtype, phone: phones[0], phone2: phones[1] }
        : { first: x.first, wife: x.wife, last: x.last, street: x.street, house: x.house, phone: phones[0], phone2: phones[1] }, 'עדכון טלפוני');
      if (!fresh) return;
      if (hit < 0) { added.push(fresh); all.push(fresh); x.undo = { a: 'add', after: fresh }; return; }
      var r = all[hit];
      x.undo = { a: 'upd', before: r.map(function (v) { return v instanceof Date ? listStamp_() : v; }), after: r };   // לביטול (החזרה לטיפול)
      fresh.forEach(function (v, j) {
        if (j === P1 || j === P2) return;
        if (j === w - 2) return;                                         // המקור המקורי נשאר
        if (String(v).trim()) r[j] = v;
      });
      var rp = [listPhone_(r[P1]), listPhone_(r[P2])].filter(String);
      if (x.replacePhone && phones[0]) {                                 // "להחליף": המספר הישן (שממנו התקשרו) יוצא
        var old = listPhone_(x.caller);
        rp = rp.filter(function (p) { return p !== old && p !== phones[0]; });
        rp.unshift(phones[0]);
      } else phones.forEach(function (p) { if (rp.indexOf(p) < 0) rp.unshift(p); });
      r[P1] = rp[0] || ''; r[P2] = rp[1] || '';
      r[w - 1] = listStamp_();
      if (hit < all.length - added.length) { changed[hit] = true; upd++; }
    });
    Object.keys(changed).forEach(function (i) { listWrite_(kind, sh, Number(i) + 2, [all[i]]); });
    listWrite_(kind, sh, Math.max(sh.getLastRow(), 1) + 1, added);
    if (added.length || upd) listChanged_(kind, sh.getLastRow() - 1, added.concat(Object.keys(changed).map(function (i) { return all[i]; })));
    return { added: added.length, updated: upd };
  } finally { lock.releaseLock(); }
}

function autoListOn_() { return settings_().autoList !== false; }

// עמודה מוסתרת בגיליון העדכונים / הגמ"חים: מה בדיוק השתנה ברשימה כשסומן "טופל" - כדי שהחזרה לטיפול תבטל את זה
var UNDO_HEADER = 'ביטול ההעברה לרשימה (לא לגעת)';
function undoCol_(kind, sheet) {
  var col = tabCfg_(kind).width + 1;
  if (String(sheet.getRange(1, col).getValue()) !== UNDO_HEADER) {
    sheet.getRange(1, col).setValue(UNDO_HEADER);
    try { sheet.hideColumns(col); } catch (e) {}
  }
  return col;
}
function undoText_(u) {
  var clean = function (r) { return r.map(function (v) { return String(v == null ? '' : v); }); };
  var o = { a: u.a, after: clean(u.after) };
  if (u.before) o.before = clean(u.before);
  return JSON.stringify(o);
}

// "החזרה לטיפול": מבטל את מה שנעשה ברשימה כשסומן טופל (מוחק תושב שנוסף, או מחזיר את הפרטים הקודמים)
function undoFromList_(kind, sheet, rowNums) {
  if (!rowNums || !rowNums.length) return null;
  var lk = kind === 'reg' ? 'res' : 'glist', col = undoCol_(kind, sheet);
  var lo = Math.min.apply(null, rowNums), hi = Math.max.apply(null, rowNums);
  var cells = sheet.getRange(lo, col, hi - lo + 1, 1).getValues(), jobs = [];
  rowNums.forEach(function (n) {
    var t = String(cells[n - lo][0] || '');
    if (!t) return;
    try { jobs.push(JSON.parse(t)); } catch (e) {}
    cells[n - lo][0] = '';
  });
  if (!jobs.length) return null;
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  var removed = 0, restored = 0, missing = 0;
  try {
    var sh = listSheet_(lk, false);
    if (sh && sh.getLastRow() > 1) {
      var w = listCfg_(lk).headers.length;
      var all = sh.getRange(2, 1, sh.getLastRow() - 1, w).getValues(), ids = all.map(listId_), del = [];
      jobs.reverse().forEach(function (u) {
        var i = ids.indexOf(listId_(u.after));
        if (i < 0) { missing++; return; }                                  // השורה נערכה / נמחקה בינתיים - לא נוגעים
        if (u.a === 'add') { del.push(i + 2); ids[i] = '#deleted'; removed++; }
        else if (u.before) { listWrite_(lk, sh, i + 2, [u.before.slice(0, w)]); ids[i] = listId_(u.before); restored++; }
      });
      del.sort(function (a, b) { return b - a; }).forEach(function (r) { sh.deleteRow(r); });
      if (removed || restored) listChanged_(lk, sh.getLastRow() - 1);
    }
  } finally { lock.releaseLock(); }
  sheet.getRange(lo, col, hi - lo + 1, 1).setValues(cells);
  return { removed: removed, restored: restored, missing: missing };
}

// שורות מגיליון העדכונים / הגמ"חים (לפי מספרי שורות) -> לרשימה
function doneToList_(kind, sheet, rowNums) {
  if (!autoListOn_() || !rowNums || !rowNums.length) return null;
  var cfg = tabCfg_(kind), recs = [];
  var lo = Math.min.apply(null, rowNums), hi = Math.max.apply(null, rowNums);
  var block = sheet.getRange(lo, 1, hi - lo + 1, cfg.width).getValues();     // קריאה אחת לכל השורות
  rowNums.forEach(function (n) {
    var r = block[n - lo];
    if (kind === 'reg') {
      if (r[COL_STATUS - 1] === STATUS_BAD) return;
      recs.push({ src: n, replacePhone: /הטלפון החדש מחליף את הקודם/.test(String(r[COL_NOTES - 1])), first: r[COL_FIRST - 1], wife: r[COL_WIFE - 1], last: r[COL_LAST - 1], street: r[COL_STREET - 1],
                  house: r[COL_HOUSE - 1], phone: fixZero_(r[COL_PHONE - 1]), caller: fixZero_(r[COL_PHONE]) });
    } else if (kind === 'gemach') {
      if (r[G_STATUS - 1] === STATUS_BAD) return;
      recs.push({ src: n, family: r[G_FAMILY - 1], street: r[G_STREET - 1], house: r[G_HOUSE - 1], gtype: r[G_TYPE - 1],
                  phone: fixZero_(r[G_PHONE - 1]), caller: fixZero_(r[G_CALLER - 1]) });
    }
  });
  if (!recs.length) return null;
  var res = listUpsert_(kind === 'reg' ? 'res' : 'glist', recs);
  // שומרים בשורה המקורית מה השתנה, לביטול אם יחזירו לטיפול
  var col = undoCol_(kind, sheet), cells = sheet.getRange(lo, col, hi - lo + 1, 1).getValues(), any = false;
  recs.forEach(function (x) { if (x.undo) { cells[x.src - lo][0] = undoText_(x.undo); any = true; } });
  if (any) sheet.getRange(lo, col, hi - lo + 1, 1).setValues(cells);
  return res;
}

// האם העדכון כבר קיים ברשימת התושבים: לפי טלפון, או לפי שם משפחה + כתובת
function residentMatch_(d, phones, rowsCache) {
  if (!rowsCache) { try { var fast = rmLookup_(d, phones); if (fast !== undefined) return fast; } catch (e) {} }
  var rows = rowsCache || residentsRows_();
  if (!rows.length) return null;
  // אינדקס (פעם אחת לכל רשימה): טלפון / שם משפחה+כתובת / שלושת השמות -> מספר שורה. מהיר גם לעשרות אלפי תושבים
  if (!rows._idx) {
    var ix = { ph: {}, addr: {}, nm: {} };
    rows.forEach(function (r, i) {
      [fixZero_(r[R_PHONE - 1]), fixZero_(r[R_PHONE2 - 1])].forEach(function (p) { if (p && !(p in ix.ph)) ix.ph[p] = i; });
      var ak = normSpell_(r[R_LAST - 1]) + '|' + norm_(r[R_STREET - 1]) + '|' + String(r[R_HOUSE - 1]).trim();
      if (r[R_LAST - 1] && r[R_STREET - 1] && !(ak in ix.addr)) ix.addr[ak] = i;
      if (r[0] && r[1] && r[2]) { var nk = [normSpell_(r[0]), normSpell_(r[1]), normSpell_(r[2])].join('|'); if (!(nk in ix.nm)) ix.nm[nk] = i; }
    });
    rows._idx = ix;
  }
  var ix2 = rows._idx;
  phones = (phones || []).map(function (p) { return String(p || '').replace(/\D/g, ''); }).filter(function (p) { return p.length >= 9; });
  var lastK = normSpell_(d.last || ''), stK = norm_(d.street || ''), hK = String(d.house || '').trim();
  var hit = function (i, extra) {
    var r = rows[i];
    var o = { row: i + 2, name: fullName_({ first: r[0], wife: r[1], last: r[2] }), street: r[R_STREET - 1], house: String(r[R_HOUSE - 1] || ''),
              sameAddr: !!stK && norm_(r[R_STREET - 1]) === stK && String(r[R_HOUSE - 1]).trim() === hK };
    if (extra) o.byName = true;
    return o;
  };
  var byPhone = null;
  for (var j = 0; j < phones.length && !byPhone; j++) if (phones[j] in ix2.ph) byPhone = hit(ix2.ph[phones[j]]);
  if (byPhone && byPhone.sameAddr) return byPhone;
  var ak2 = lastK + '|' + stK + '|' + hK;
  if (lastK && stK && ak2 in ix2.addr) return hit(ix2.addr[ak2]);
  if (byPhone) return byPhone;
  var nk2 = d.first && d.wife && d.last ? [normSpell_(d.first), normSpell_(d.wife), lastK].join('|') : '';
  if (nk2 && nk2 in ix2.nm) return hit(ix2.nm[nk2], true);
  return null;
}

// הערה לשורת עדכון לפי הרשימה הקיימת. מחזיר {note, dup}
function residentNote_(m) {
  if (!m) return null;
  if (m.sameAddr) return { dup: true, note: 'כפול? כבר רשום במערכת הקיימת בכתובת הזו (' + m.name + ', שורה ' + m.row + ' בלשונית "' + R_SHEET + '")' };
  if (m.byName) return { dup: false, note: 'ברשימה רשום תושב באותם שמות בכתובת: ' + [m.street, m.house].join(' ').trim() + ' (מטלפון אחר - כנראה עבר דירה)' };
  return { dup: false, note: 'במערכת הקיימת רשום בכתובת: ' + [m.street, m.house].join(' ').trim() + ' (' + m.name + ')' };
}

// גמ"ח חדש שכבר קיים ברשימת הגמ"חים (אותו סוג, ואותה משפחה או אותו טלפון)
function gemachListNote_(g, phones) {
  var rows = listRows_('glist');
  if (!rows.length || !g) return null;
  var nm = function (x) { return normSpell_(String(x || '')); };
  phones = (phones || []).map(listPhone_).filter(String);
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (nm(r[3]) !== nm(g.gemach) || !r[3]) continue;
    var same = (r[0] && nm(r[0]) === nm(g.family)) || phones.some(function (p) { return p === listPhone_(r[4]) || p === listPhone_(r[5]); });
    if (!same) continue;
    var sameAddr = norm_(r[1]) === norm_(g.street || '') && String(r[2]).trim() === String(g.house || '').trim();
    return sameAddr ? 'כפול? הגמ"ח כבר קיים ברשימת הגמ"חים באותה כתובת (שורה ' + (i + 2) + ')'
                    : 'ברשימת הגמ"חים הקיימים רשום בכתובת: ' + [r[1], r[2]].join(' ').trim();
  }
  return null;
}

// בדיקת כפילויות על כל עדכוני הכתובת שלא טופלו (מהלוח)
function checkResidentDups_() {
  var rows = residentsRows_();
  if (!rows.length) throw new Error('עוד לא הועלתה רשימת תושבים');
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0], last = sheet.getLastRow(), same = 0, diff = 0;
  if (last < 2) return { same: 0, diff: 0 };
  var vals = sheet.getRange(2, 1, last - 1, HEADERS.length).getValues();
  var notes = vals.map(function (r) { return [r[COL_NOTES - 1]]; }), stats = vals.map(function (r) { return [r[COL_STATUS - 1]]; });
  vals.forEach(function (r, i) {
    if (r[COL_DONE - 1] === true || /במערכת הקיימת|באותם שמות/.test(String(r[COL_NOTES - 1]))) return;
    var d = { first: r[COL_FIRST - 1], wife: r[COL_WIFE - 1], last: r[COL_LAST - 1], street: r[COL_STREET - 1], house: r[COL_HOUSE - 1] };
    var n = residentNote_(residentMatch_(d, [fixZero_(r[COL_PHONE - 1]), fixZero_(r[COL_PHONE])], rows));
    if (!n) return;
    notes[i][0] = (notes[i][0] ? notes[i][0] + '. ' : '') + n.note;
    if (n.dup) { same++; if (stats[i][0] !== STATUS_BAD) stats[i][0] = STATUS_CHECK; }
    else diff++;
  });
  if (same || diff) {                                        // כתיבה אחת לכל עמודה (ולא שורה-שורה)
    sheet.getRange(2, COL_NOTES, notes.length, 1).setValues(notes);
    sheet.getRange(2, COL_STATUS, stats.length, 1).setValues(stats);
  }
  return { same: same, diff: diff };
}

// ================================================================
//  השרת הטלפוני המהיר (Cloudflare)
//  השיחות עצמן רצות בשרת של Cloudflare (מהיר), והעדכונים נשלחים לכאן ונשמרים בגיליון כרגיל.
//  מאפייני סקריפט: WORKER_URL (הכתובת של השרת), WORKER_TOKEN (סיסמה משותפת - אותה סיסמה כמו SYNC_TOKEN בשרת)
// ================================================================
function workerCfg_() {
  var p = PropertiesService.getScriptProperties();
  var url = String(p.getProperty('WORKER_URL') || '').trim().replace(/\/+$/, '');
  return url && p.getProperty('WORKER_TOKEN') ? { url: url, token: p.getProperty('WORKER_TOKEN') } : null;
}

// מקבל מהשרת עדכונים לשמירה (וגם תקלות שיחה). כל פריט נשמר פעם אחת בלבד, גם אם נשלח שוב
function workerReceive_(e) {
  var cfg = workerCfg_(), body = null;
  try { body = JSON.parse(e.postData.contents); } catch (x) {}
  if (!cfg || !body || body.token !== cfg.token) return JSON.stringify({ ok: false, error: 'forbidden' });
  var cache = CacheService.getScriptCache(), done = [];
  (body.items || []).forEach(function (it) {
    if (!it || !it.id) return;
    if (cache.get('wdone_' + it.id)) { done.push(it.id); return; }          // כבר נשמר
    try {
      if (it.fn === 'saveRow_') saveRow_(it.s);
      else if (it.fn === 'saveGemach_') saveGemach_(it.s);
      else if (it.fn === 'saveMessage_') saveMessage_(it.s);
      else if (it.fn === 'callFailed_') callFailed_(new Error(it.err || 'תקלה בשרת הטלפוני'), it.s, it.v);
      cache.put('wdone_' + it.id, '1', 21600);
      done.push(it.id);
    } catch (err) {
      try { Logger.log('worker item failed: ' + err); } catch (x) {}
    }
  });
  return JSON.stringify({ ok: true, done: done });
}

function workerPush_(obj) {
  var cfg = workerCfg_();
  if (!cfg) return false;
  obj.token = cfg.token;
  var res = UrlFetchApp.fetch(cfg.url + '/sync', { method: 'post', contentType: 'application/json',
                                                   payload: JSON.stringify(obj), muteHttpExceptions: true });
  return res.getResponseCode() === 200;
}

function extraNamesList_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('שמות נוספים');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]); });
}

// הגדרות, רחובות, שמות ויחידות - נשלחים רק מה שהשתנה
function workerSyncSmall_(force) {
  if (!workerCfg_()) return false;
  var p = PropertiesService.getScriptProperties();
  SETTINGS_ = null;
  var u = unitsCached_();
  var kv = { settings: p.getProperty('ivr_settings') || '{}', streets: JSON.stringify(getStreets_()),
             names: JSON.stringify(extraNamesList_()), spell: JSON.stringify(getSpellGroups_()), units: u == null ? '' : String(u) };
  var send = {}, any = false, hashes = {};
  try { hashes = JSON.parse(p.getProperty('worker_hash') || '{}'); } catch (e) {}
  Object.keys(kv).forEach(function (k) {
    var h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, kv[k], Utilities.Charset.UTF_8));
    if (force || hashes[k] !== h) { send[k] = kv[k]; hashes[k] = h; any = true; }
  });
  if (!any) return true;
  var ok = workerPush_({ kv: send });
  if (ok) p.setProperty('worker_hash', JSON.stringify(hashes));
  return ok;
}

// כל רשימת "תושב רשום" (עדכונים + תושבים קיימים) - פעם ביום, ואחרי שינוי גדול (העלאת קובץ / מחיקה)
function workerSyncKnown_() {
  if (!workerCfg_()) return false;
  var ok = workerPush_({ knownAll: knownIndex_() });
  var p = PropertiesService.getScriptProperties();
  if (ok) { p.deleteProperty('worker_full'); p.setProperty('worker_full_at', String(Date.now())); }
  return ok;
}

// עדכון של טלפונים בודדים (אחרי שמירה / עריכה ברשימה) - מיד
function workerPatch_(phones, info) {
  if (!workerCfg_()) return;
  var patch = {}, any = false;
  (phones || []).forEach(function (ph) { ph = String(ph || '').replace(/\D/g, ''); if (ph.length >= 9) { patch[ph] = info; any = true; } });
  if (!any) return;
  try { if (!workerPush_({ knownPatch: patch })) workerNeedFull_(); } catch (e) { workerNeedFull_(); }
}
function workerNeedFull_() { try { PropertiesService.getScriptProperties().setProperty('worker_full', '1'); } catch (e) {} }

// רצה כל דקה (עם העתקת ההקלטות)
function workerTick_() {
  if (!workerCfg_()) return;
  try { workerSyncSmall_(false); } catch (e) {}
  var p = PropertiesService.getScriptProperties();
  var lastFull = Number(p.getProperty('worker_full_at') || 0);
  if (p.getProperty('worker_full') || Date.now() - lastFull > 24 * 3600 * 1000) { try { workerSyncKnown_(); } catch (e) {} }
}

function workerHealth_() {
  var cfg = workerCfg_();
  if (!cfg) return null;
  var res = UrlFetchApp.fetch(cfg.url + '/health', { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('השרת החזיר ' + res.getResponseCode());
  return JSON.parse(res.getContentText());
}

// להרצה פעם אחת מהעורך, אחרי שממלאים את WORKER_URL ו-WORKER_TOKEN במאפייני הסקריפט
function workerSetup() {
  var p = PropertiesService.getScriptProperties();
  if (!p.getProperty('WORKER_TOKEN')) {
    var tok = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').substring(0, 8);
    p.setProperty('WORKER_TOKEN', tok);
    Logger.log('נוצרה סיסמה משותפת. להעתיק אותה לשרת (Cloudflare) בשם SYNC_TOKEN:\n' + tok);
  }
  if (!p.getProperty('WORKER_URL')) { Logger.log('חסר WORKER_URL במאפייני הסקריפט (הכתובת של השרת ב-Cloudflare)'); return; }
  Logger.log('הכתובת של לוח זה (להעתיק לשרת בשם GAS_URL):\n' + ScriptApp.getService().getUrl());
  var h;
  try { h = workerHealth_(); } catch (e) { Logger.log('❌ אין חיבור לשרת: ' + e.message); return; }
  if (!h.token || !h.gas) { Logger.log('❌ בשרת חסרים המשתנים: ' + (!h.token ? 'SYNC_TOKEN ' : '') + (!h.gas ? 'GAS_URL' : '')); return; }
  if (!workerSyncSmall_(true)) { Logger.log('❌ השרת דחה את הסנכרון - כנראה הסיסמה (SYNC_TOKEN) שונה מ-WORKER_TOKEN'); return; }
  workerSyncKnown_();
  h = workerHealth_();
  Logger.log('✅ השרת מחובר ומסונכרן. הגדרות: ' + (h.synced ? 'כן' : 'לא') + ', רשימת תושב רשום: ' +
             (h.knownAt ? 'כן' : 'לא') + ', עדכונים שמחכים לשמירה: ' + h.outbox);
}

// ======== Names.gs
// ================================================================
//  שמות: תיקון כתיב של שמות פרטיים ("תלי" -> "טלי") וסימון שמות לא מוכרים
//  מקור: הלשכה המרכזית לסטטיסטיקה - שמות פרטיים של יהודים (כולל כמה אנשים נושאים כל שם)
//  ו-10,000 שמות המשפחה הנפוצים בקרב יהודים.
//  שמות שחסרים: להוסיף בלשונית "שמות נוספים" בגיליון (שם אחד בכל שורה, בעמודה A).
// ================================================================

// שם:כמה אנשים נושאים אותו
var FIRST_NAMES_DATA = [
  "דוד:100654|יוסף:97849|משה:96117|אברהם:87047|רחל:85666|יעקב:84354|אסתר:80050|שרה:79260|יצחק:76176|מרים:61749|חנה:59006|מיכאל:55958|רבקה:52938|חיים:48997|דניאל:48209|שלמה:47643|יעל:42040|שמואל:41974|מיכל:41234|אליהו:40063|לאה:39050|תמר:38137|מאיר:37327|מרדכי:36902|שמעון:36570|יהודה:35624|ישראל:34913|אורי:34606|אלכסנדר:33497|נועה:32803|שושנה:32490|רות:30065|איתי:29579|שירה:29069|יהודית:27129|עדי:26556|מאיה:24971|רפאל:24814|מלכה:24061|בנימין:23948|גיא:23417|אלה:22999|אריאל:22375|רועי:22075|צבי:22062",
  "חיה:21957|הילה:21519|אנה:20807|יונתן:20718|אלון:20503|שלום:20401|עמית:20221|נועם:20125|יהונתן:19941|אריה:19761|ליאור:19647|דבורה:19615|עידו:18953|יאיר:18771|טליה:18707|שי:18541|יובל:18464|איתן:18110|עומר:18046|בוריס:17852|אהרן:17819|צפורה:17674|אפרת:17460|רוני:17344|נעמי:17235|אסף:17070|תומר:17033|אילנה:16981|רוזה:16762|יפה:16514|מזל:16503|שני:16230|עידן:16094|ענת:15630|נסים:15432|אביגיל:15364|נתנאל:15317|אלי:15299|דינה:15258|איתמר:15190|שולמית:15168|טל:15106|ראובן:14870|אהרון:14858|קרן:14567",
  "הודיה:14530|סופיה:14376|אליעזר:14194|עדן:13977|יואב:13972|עליזה:13700|אילן:13685|נתן:13658|אירינה:13590|ניר:13535|פנינה:13436|דנה:13358|מריה:13199|גבריאל:13130|אור:13121|שיר:13117|הדר:13103|נעמה:12911|רון:12872|טובה:12858|דן:12822|חוה:12800|ילנה:12786|שמחה:12707|נדב:12593|בתיה:12582|אורית:12581|ולדימיר:12394|מנחם:12393|אייל:12382|אמיר:12327|אורלי:12220|שחר:12172|אורן:12103|רונית:11931|אפרים:11927|דליה:11916|אילה:11831|יניב:11790|ברוך:11571|מתן:11479|אשר:11454|הדס:11417|אלעד:11375|ברכה:11369",
  "תהילה:11241|אופיר:11189|שרון:11184|ליאת:11167|יהושע:11113|בלה:11015|זהבה:10825|לאוניד:10740|נטע:10706|חן:10671|נויה:10547|בן:10535|פנחס:10511|זאב:10488|יחזקאל:10463|רינה:10446|גל:10416|ליה:10282|שאול:10281|מעיין:10162|מרינה:10158|קלרה:10113|אולגה:10080|רותם:10012|פרידה:9936|גיל:9935|מאור:9872|מירב:9794|נחמה:9782|מיטל:9773|ציון:9750|אבי:9749|מיה:9738|איריס:9663|נטלי:9607|הדסה:9573|סבטלנה:9449|סימה:9438|גלית:9397|אביב:9368|מורן:9360|רונן:9299|איגור:9199|לימור:9142|ספיר:9097|אלברט:9088|טטיאנה:9001",
  "אדל:8999|הראל:8982|רומי:8872|נורית:8792|ערן:8746|יגאל:8741|אגם:8658|רעות:8626|מוריה:8562|דורון:8543|שרית:8529|עופר:8450|ירון:8404|סיון:8340|ארז:8336|בת שבע:8305|אביבה:8204|אדם:8195|ויקטוריה:8150|חגית:8144|דב:8124|ויקטור:8119|רן:8076|מור:8017|טלי:8012|שקד:7999|תמרה:7836|אליה:7813|מאי:7804|יבגני:7790|דור:7762|ורד:7724|ישי:7709|שירן:7702|אביטל:7688|גריגורי:7670|ליאן:7667|עזרא:7610|נטליה:7591|יורי:7539|נעה:7507|אורטל:7460|גלינה:7437|יוליה:7424|לירון:7416|גילה:7412|איליה:7324|דמיטרי:7292|מרק:7284",
  "נהוראי:7267|דניאלה:7264|ליאל:7262|רחמים:7249|נגה:7092|יואל:7080|רויטל:7059|אידה:7033|יורם:6974|דורית:6923|יחיאל:6906|לינוי:6839|ענבל:6836|שלי:6829|נופר:6767|אלישבע:6754|מיקה:6660|אופק:6621|אורה:6608|תהל:6583|אמה:6580|יוסף חיים:6560|סמיון:6456|דפנה:6448|דרור:6446|נוי:6424|עומרי:6423|צביה:6419|בר:6406|יוכבד:6396|ירדן:6373|מרי:6338|מנשה:6305|ברטה:6304|בן ציון:6284|אהובה:6235|נינה:6231|גלעד:6230|זיו:6228|מרגלית:6223|רגינה:6205|עודד:6202|נחום:6193|ליטל:6164|מעין:6160|אינה:6149|אמנון:6144|אוהד:6120",
  "נעם:6105|לב:6095|אורנה:6091|עילאי:6073|אדוארד:6045|אוריאל:6043|יוסי:5983|אוריה:5979|אבנר:5966|גאיה:5945|איל:5939|יבגניה:5934|לילך:5932|שגיא:5924|ראיסה:5915|לריסה:5901|ענבר:5893|עמנואל:5890|עמוס:5854|רומן:5843|איילת:5744|יונה:5702|שלומית:5647|תמיר:5645|אלירן:5641|פני:5608|דורה:5563|עדנה:5546|לביא:5518|ליאם:5501|יפעת:5498|עינת:5470|נפתלי:5466|סיגל:5406|יהלי:5395|דביר:5383|סוניה:5369|אבישג:5337|איילה:5337|סלומון:5311|גדעון:5289|אביתר:5267|ירין:5265|עלמה:5245|צילה:5202|אוראל:5191|ברק:5157|יפים:5140",
  "אביה:5116|אדיר:5100|סמדר:5097|לירן:5081|שירלי:5065|גילי:5054|אלחנן:5042|סרגיי:5042|נאוה:5014|מינה:5008|אירית:5001|מירה:5001|כפיר:4996|נחמן:4985|יותם:4952|אבישי:4918|ליאורה:4915|ליזה:4889|ארקדי:4865|ניב:4865|אתי:4836|כרמלה:4835|ישראל מאיר:4818|גלי:4794|רינת:4764|אסנת:4757|סימון:4749|דיאנה:4745|שיראל:4743|אולג:4735|סימי:4708|טוהר:4688|שירי:4672|עמרי:4669|אילנית:4644|אלכסנדרה:4604|מוריס:4583|פולינה:4575|רמי:4560|הלל:4557|שלומי:4532|לילי:4523|ניצן:4520|רז:4504|אליס:4477|ליבי:4459|ליהי:4452|ינון:4425",
  "דני:4407|לודמילה:4368|אהוד:4360|תום:4333|אלמוג:4323|אלינור:4320|חגי:4303|שפרה:4287|זיוה:4268|אביאל:4263|אמילי:4255|ריבה:4246|סיגלית:4243|מקסים:4242|מרגריטה:4216|ניסים:4178|עינב:4155|אנטולי:4147|גליה:4144|רנה:4128|יפית:4123|בועז:4086|ריטה:4086|אושר:4034|עמרם:4017|יסמין:4008|בת אל:4007|ליובוב:3994|אוה:3979|עופרי:3965|חנן:3954|נילי:3947|לאון:3918|נאור:3907|ליודמילה:3902|אלונה:3886|יערה:3880|לידיה:3872|גרשון:3807|שילת:3785|אריאלה:3763|חביבה:3748|אלעזר:3744|אלינה:3723|ניקול:3721|הלנה:3706|ישעיהו:3677",
  "גד:3663|מירי:3649|עובדיה:3645|אילת:3642|מסעודה:3642|אודליה:3640|רוברט:3630|פאינה:3626|ינאי:3616|ניתאי:3605|סתיו:3599|סוזן:3580|גולדה:3551|עוז:3548|קארין:3544|עדינה:3534|סילביה:3504|תקוה:3501|אביעד:3486|רותי:3470|ורה:3445|ליאון:3425|לירז:3422|גניה:3403|ולרי:3401|ליליה:3394|קורל:3390|ורדה:3388|פבל:3375|זוהר:3359|רעיה:3356|גאולה:3343|רחלי:3333|מנחם מנדל:3324|אריק:3315|אביחי:3303|שמשון:3303|שלו:3302|נריה:3285|גיטל:3279|ליעד:3233|סהר:3226|הרצל:3221|זינאידה:3221|איטה:3217|סולומון:3194|יעקב ישראל:3180",
  "אלכסיי:3152|עילי:3137|אלין:3134|מנחם מענדל:3134|פרחה:3116|ציונה:3109|ניסן:3105|מנדל:3101|נוגה:3099|מישל:3085|חדוה:3058|ששון:3044|לי:3043|חנניה:3030|מקס:3030|עדה:3024|כוכבה:3017|יהב:3012|בטי:3000|ידידיה:3000|פליקס:2989|ארי:2984|פרלה:2983|גנאדי:2979|פניה:2976|יוחנן:2953|רוית:2945|שבתאי:2933|גפן:2909|איה:2907|אליזבטה:2904|אדוה:2901|רום:2898|שרונה:2896|כרמית:2881|רוזליה:2872|ויטלי:2871|פייגה:2861|אליאב:2860|ברוריה:2855|זלמן:2855|בני:2853|שובל:2848|אלנה:2842|תאיר:2810|לידור:2800|מטילדה:2794|חנוך:2788",
  "בלומה:2781|אמיתי:2775|אושרי:2769|יקיר:2769|נבו:2769|עמליה:2766|זוהרה:2741|אסיה:2738|מלי:2721|הגר:2719|ליהיא:2700|הילי:2687|פורטונה:2672|נלי:2634|ודים:2631|אושרת:2624|כרמל:2622|סמי:2611|רוי:2609|מרסל:2603|עירית:2591|ניצה:2577|אליזבט:2570|זכריה:2569|לבנה:2566|אוסנת:2565|שון:2565|הלן:2557|אודל:2554|הניה:2550|חיה מושקא:2545|יקטרינה:2541|עפרה:2541|רואי:2528|מסעוד:2521|שילה:2520|איסק:2518|יוחאי:2517|הרמן:2514|לוי:2508|רונה:2492|סולטנה:2485|אוריאן:2475|אלימלך:2459|אליאור:2449|ירדנה:2449|אמיל:2446",
  "יחיא:2422|ולנטינה:2418|קרין:2407|שליו:2404|יאנה:2397|מוטי:2394|ליאב:2347|נמרוד:2347|זהר:2342|טוביה:2335|יוסף יצחק:2324|גולן:2323|עקיבא:2309|רוחמה:2295|פסיה:2294|עוזי:2293|עידית:2291|חיה שרה:2282|רימה:2282|בצלאל:2266|סול:2262|רם:2262|סער:2261|דריה:2258|אילון:2245|סגלית:2220|אמיליה:2211|צופיה:2200|יפתח:2199|סטניסלב:2198|לונה:2193|זויה:2187|סעדה:2181|רפי:2164|עמיחי:2163|אדלה:2162|אורין:2159|יוסף שלום:2155|עופרה:2153|מרקו:2140|סטלה:2129|תמי:2116|סופי:2112|עפר:2108|יסכה:2105|אלדד:2104|נירה:2104",
  "מכלוף:2103|מניה:2100|ויאצ'סלב:2096|זהרה:2089|שניאור זלמן:2073|רננה:2070|גיטה:2069|לוי יצחק:2068|ליליאן:2067|דויד:2057|בלהה:2054|פלג:2053|אברהם ישעיהו:2048|יולי:2045|אבשלום:2043|ציפורה:2022|שלמה זלמן:2021|צחי:2016|נעימה:2010|אנט:2006|שי-לי:2005|שרי:2005|אנאל:2004|יוגב:2003|ארבל:1999|ארתור:1999|ולדיסלב:1996|דורין:1989|אלמה:1982|נח:1981|פלורה:1975|בניה:1973|גבריאלה:1972|יאן:1970|אלכס:1966|אנדרי:1958|עזיזה:1955|גיזלה:1954|אלישע:1943|מתתיהו:1928|יהל:1921|אימרי:1919|נחמיה:1916|שירז:1907|אנדריי:1900",
  "מריאנה:1899|אליאס:1893|לינדה:1887|שניר:1875|משה חיים:1867|אושרית:1866|מיכאלה:1863|אירנה:1850|לינה:1845|בארי:1842|אביבית:1836|לזר:1831|עמי:1824|יריב:1823|סימונה:1820|מזל טוב:1819|קובי:1800|דולב:1794|דקלה:1791|לייב:1791|סבינה:1788|הנרי:1783|לובוב:1778|נירית:1763|ברנרד:1755|רחל לאה:1745|דניס:1742|מלאכי:1739|צליל:1738|איציק:1735|אביגדור:1732|אדית:1732|קלמן:1726|פיליפ:1723|אלרואי:1722|ניקולאי:1721|חני:1720|לובה:1716|סעדיה:1716|אליאן:1710|מרב:1706|דלית:1703|אנסטסיה:1697|קונסטנטין:1695|חביב:1694",
  "אברהם יצחק:1691|דיקלה:1688|אבירם:1670|שגית:1668|גיורא:1665|איליי:1661|מאירה:1650|ראם:1650|עטרה:1637|לין:1632|ז'אנה:1615|נווה:1613|איזבלה:1612|ארנון:1609|ימית:1605|עפרי:1603|שולה:1602|הלה:1601|דין:1600|טוני:1589|מיתר:1578|פאולה:1574|שי לי:1571|חנינה:1564|לורן:1563|עדו:1560|קורן:1553|מרטין:1552|צדוק:1551|עמיר:1545|סמואל:1539|שוהם:1529|אדר:1528|טום:1528|מירית:1521|זלדה:1518|חי:1516|יליזבטה:1515|הינדה:1508|יהודה אריה:1504|פרומה:1500|אודיה:1495|אלפרד:1493|דבורה לאה:1487|ולריה:1485|אספיר:1483",
  "שמחה בונים:1482|כרמי:1477|פאול:1476|לירוי:1468|זקלין:1467|אלן:1464|ארנסט:1464|חסיה:1460|פאר:1457|ריקי:1454|וולף:1453|פסח:1449|מילה:1447|ארנה:1445|עדיאל:1443|אמונה:1438|גדי:1436|אילונה:1426|פרץ:1426|דגנית:1423|עזריאל:1422|אלקה:1417|מימון:1417|משי:1417|דנית:1412|שרגא:1405|ורוניקה:1403|אבינועם:1388|יששכר:1384|אילי:1382|ברוניה:1382|גילעד:1379|עינבל:1379|מרטה:1376|נדז'דה:1375|יעלה:1373|תרצה:1369|אבלין:1365|בילה:1364|פיוטר:1361|פאולינה:1359|אדולף:1358|מיכה:1354|קטי:1354|שחף:1349|רחמה:1346|שיינדל:1344",
  "יונית:1334|פייגא:1334|אניטה:1327|יוני:1320|לירי:1317|אטי:1314|מרום:1306|יהושוע:1304|מנור:1303|דותן:1300|פאני:1299|נעים:1298|סוליקה:1294|אוריין:1291|ליאה:1287|שרה רבקה:1287|ינקו:1280|מאורי:1278|אטל:1272|ויויאן:1269|סנדרה:1268|אווה:1267|כנרת:1265|לינור:1262|דקל:1258|אלדר:1255|הללי:1255|פנחס מנחם:1255|לורה:1248|פטר:1247|בת-אל:1245|פירה:1245|אליסה:1240|זינה:1239|סוזנה:1238|לאורה:1231|זהבית:1229|איזידור:1228|אינסה:1228|נאום:1223|רשל:1223|ליאו:1221|הרי:1220|שמרית:1214|ארמנד:1213|אננה:1210|ישראלה:1210",
  "רני:1205|עמירם:1200|אוקסנה:1199|רייזל:1198|בסיה:1196|שגב:1196|דרורה:1195|סלים:1195|אפק:1188|סוזי:1188|גאורגי:1185|לוטם:1183|ויקי:1182|סעידה:1180|קרינה:1177|לולו:1175|הילדה:1174|אופירה:1172|אורנית:1170|יצחק מאיר:1168|אנטון:1165|חסיבה:1162|בינה:1157|שגיב:1157|דוריס:1155|וקטוריה:1154|הרש:1153|חופית:1150|סלי:1149|פזית:1147|יגל:1145|אלאונורה:1144|פרל:1140|גבי:1131|אחיה:1128|אסתר מלכה:1123|קרול:1123|מויסיי:1122|גורגיה:1117|לואיזה:1117|אברהם מרדכי:1112|מילנה:1108|ליבה:1105|כרם:1101|גנדי:1100|אלזה:1099",
  "נוה:1098|שרה לאה:1097|טניה:1094|מרקוס:1094|אריה לייב:1087|חושן:1087|אני:1086|ליאנה:1086|קורין:1084|עמר:1081|אסיף:1077|בעז:1075|פריחה:1075|אברהם חיים:1073|מאשה:1064|נדיה:1058|אן:1055|ג'ני:1054|קים:1054|קרני:1051|אירן:1049|רעיסה:1047|פיגה:1046|ישעיה:1040|מרגרטה:1039|מירון:1038|ארנולד:1037|זק:1033|טופז:1033|פולה:1032|אלגרה:1031|ים:1024|קאי:1024|רענן:1021|אורון:1019|זליג:1019|עדית:1017|ירחמיאל:1014|פרוספר:1014|ליעם:1013|אסי:1011|אלברטו:1009|אדי:1007|ריקה:1007|צור:1006|כדורי:1005|דר:1003|אייר:1002",
  "מוריץ:1002|שרלוטה:1001|רוסלן:1000|איתיאל:999|זמירה:999|חננאל:999|ליז:998|ברוניסלבה:995|סעיד:995|בת חן:990|יום טוב:990|קרולינה:990|נתאי:989|סאן:988|עישה:988|אסתי:987|ברברה:987|ענהאל:980|בתאל:978|יעקוב:978|משה דוד:975|אוסקר:966|עירן:962|פז:962|ארטור:961|שיה:960|גדליה:959|אמירה:956|חלי:954|איבון:953|ביילה:952|מיקי:952|שביט:951|לנה:949|אושרה:947|אמליה:947|רוז:947|לילה:938|רביד:938|מסעודי:937|יהודה לייב:936|שהם:936|ג'רמי:934|אמרי:933|מילי:933|ציפי:932|מרה:931|אלעזר מנחם:929|ליסה:929|פאניה:929",
  "ניקיטה:928|בניהו:927|רתם:927|הילל:921|אריקה:920|גדליהו:918|דילן:918|שנהב:918|שימרית:917|אלירז:912|נוריאל:912|אלקנה:909|אלרועי:906|ברקו:906|אסף יוסף:901|רזיאל:901|אליעד:900|תבור:896|אילאי:895|גיטלה:894|נרי:894|קיריל:894|אליאל:893|בראל:893|ג'ניפר:892|פיבי:890|צוריאל:890|אלנתן:889|תם:889|אמי:888|ליבנת:883|אדמונד:882|מוניקה:882|עלמא:881|סטפן:876|אופל:874|כליל:872|לני:869|גילת:868|חרות:867|פטריסיה:867|ארטיום:865|חיה רחל:862|חממה:859|יצחק זאב:859|מתנאל:853|חמדה:852|בנימין זאב:851|יעיש:848|תפארת:848",
  "אדריאן:847|יעקב יוסף:847|רובי:847|עוזיאל:846|גבע:844|מארק:844|דוד משה:842|לואיס:842|שמעה:842|חיים מאיר:841|ירמיהו:837|בכור:836|יוספה:835|אנטה:833|אפיק:832|מירל:832|אלומה:829|אבא:828|אבירן:828|יניר:827|ינטה:824|פינחס:822|און:821|ורדית:821|יוליוס:820|נסיה:820|רומיה:820|פטריק:819|תהלה:819|אורפז:818|רוזי:818|אראל:817|ג'ולי:817|דוד חי:816|נתן צבי:816|הלני:814|ארייה:812|קטרין:811|זואי:810|איוון:809|איזבל:809|פריידא:808|משה מרדכי:807|עינבר:807|רביב:807|רודולף:807|מיכאיל:806|צורי:805|עליה:804|אודי:799",
  "מתי:799|מני:798|טובי:797|יפת:795|ליבא:795|מייה:793|ג'וליה:791|עתי:791|ליר:790|גור:789|יאר:789|פריידה:789|וידה:787|מוניק:787|פישל:787|מטר:786|אברהם יעקב:784|אירמה:784|אברהם דוד:783|קדם:782|יהודה אריה לייב:781|להב:781|אלאור:777|קסם:777|קסניה:776|מתניה:775|גורג:772|שיינה:769|סלמן:766|פרח:766|שמחה בונם:765|רחלה:764|נליה:763|ציליה:761|תחיה:761|סלימה:760|חנית:758|אחינועם:757|רובין:756|ארין:755|אמור:752|לייה:749|גיטי:747|קרולין:745|אוולין:743|ולנטין:742|נעומי:742|איידל:741|רקפת:741|גרציה:739|אמלי:738",
  "פריאל:737|פרימה:737|יקותיאל:736|שרל:736|חיים יוסף:734|צח:732|סאלם:731|טויבא:729|נינל:729|סלם:729|קשת:729|גרי:728|לורי:727|טומי:724|סברינה:724|בת שבע אסתר:723|אוליביה:721|איילת השחר:721|אייזיק:717|נטלה:717|שבע:717|מנוחה:716|טהר:715|יטי:714|אדווה:713|חנה לאה:713|יועד:712|קטרינה:712|זלטה:710|אברהם משה:708|אוגניה:707|חבצלת:707|נינט:707|אליאנה:706|ארד:706|זיגמונד:706|חנה רחל:706|אראלה:702|לישי:702|סלמה:702|קלאודיה:702|אנז'לה:700|איזק:699|ז'קלין:699|רגב:699|מינדל:698|מישאל:696|קארן:694|דוד חיים:693",
  "נורה:692|אודט:691|שרלי:691|חיה רבקה:689|יקוט:689|עטרת:688|לורנס:686|לוסי:685|הנריק:684|צפריר:683|יצחק אייזיק:682|טלאור:681|מעוז:679|חיה לאה:677|יוסף מאיר:676|עמיאל:676|פפי:676|הרשקו:673|חיים יצחק:673|אחינעם:672|נפתלי צבי:672|אביהו:669|טימור:669|לולה:669|אנג'לה:668|יעקב יצחק:668|דוד יוסף:667|חיים דוד:667|קרל:667|איזה:665|היילי:665|מוריאל:665|עזיז:665|חזי:664|יעקב משה:664|ישראל יעקב:664|מוסיה:664|אהד:661|יצחק אלחנן:658|פערל:658|צוף:658|רוזט:658|חיים צבי:656|עברי:656|אור חיים:654|יוסף דוד:653",
  "סטיבן:652|מלבינה:649|תגל:649|תלמה:648|ליפז:647|אלעזר מנחם מן:646|ז'נה:646|יוסף צבי:646|מימי:646|אירה:645|משה צבי:645|גוני:644|סאלי:643|אינגה:640|מיילי:640|עדיה:640|זיסל:639|מרט:639|גנט:638|ישכר:637|קורט:637|אפי:636|דונה:635|ויליאם:634|ליליאנה:634|מגי:634|רונאל:634|הענא:633|יעקב מאיר:633|יערית:633|משה יוסף:632|אברהם יוסף:631|איתם:628|שנטל:628|משה יהושע:627|נחשון:626|זינובי:625|משה יהודה:624|יעקב חיים:623|מיטב:623|שיפרה:623|אברהם אבי:621|דורי:621|אברהם צבי:620|אליסף:620|מילכה:620|תמו:620|ג'נט:619",
  "גוליה:619|חיה אסתר:619|משולם:619|פייגי:619|קטיה:618|סמואיל:617|איימי:616|נתלי:616|עתליה:615|נדרה:614|יוסף חי:613|דיויד:612|יום:612|פרי:612|שם טוב:612|ליובה:611|יצחק דוד:610|לוטן:610|מרצל:610|אלגריה:608|פול:607|אביאור:606|אליזה:606|זבולון:606|מרסלו:606|מתילדה:606|שמואל דוד:606|ביאטריס:604|חן חנה:604|מריו:604|ריף:603|איזיק:602|שמריהו:602|יולנדה:601|אלינוי:599|גרטה:599|חמוטל:599|מרגרט:599|אבי אברהם:598|מייקל:598|נור:598|שרה רחל:598|אניה:596|בלנקה:596|מרתה:594|עזר:594|פרדי:594|הינדא:593|מייק:592",
  "סלמון:592|טינה:588|ענאל:588|פרחיה:588|אליק:587|יזהר:586|אסתר הדסה:585|פיגא:585|דגן:584|ימימה:584|קלוד:584|סילבי:583|תכלת:583|לופו:582|מילאן:582|ריין:582|בת-שבע:581|רנטה:580|מורי:579|מכאל:579|נגב:579|ברנה:578|סיוון:577|רבקה לאה:577|סטפני:575|סימא:575|צציליה:575|אטלה:574|אלישיב:573|משה אהרן:573|סרפימה:573|שילי:573|אשרת:572|גמילה:572|קמילה:572|אבבה:571|גרמן:570|לידר:569|צביקה:569|אורי דוד:568|מוזס:568|יעקב קובי:567|נועם אלימלך:567|ארמונד:566|טאובה:566|ברי:565|מנוחה רחל:563|שלהבת:563|הוד:560",
  "נונה:560|יוליאנה:559|ניל:558|צירל:558|אטה:557|אבינעם:556|אנדראה:556|ישראל חיים:555|שושנה רייזל:555|שטערנא:555|אל:554|משה יעקב:551|שורה:551|תבל:551|אליענה:550|כמוס:550|לאו:550|צופית:550|שי שלום:550|יעקב דוד:549|מרגוט:548|סשה:548|שלום דובער:548|ג'קלין:547|צחי יצחק:547|דוד צבי:546|צילי:546|שלוה:546|שמעיה:546|גרטרוד:545|יוסף שלמה:545|סלין:545|משה שמואל:544|אטיה:543|אלבינה:543|אינס:541|לאופולד:540|ג'ורג':539|ג'פרי:539|טרזה:539|ישראל משה:539|ראשית:539|פראדל:538|מגדה:537|נורי:537|סיני:537|חתון:536",
  "לורין:536|אלבירה:535|מיסה:535|דניז:534|זנט:534|ירוחם:534|מדלין:534|יער:533|מליסה:533|יקותיאל יהודה:532|זכר:531|שבתי:531|אנטוני:530|עובד:530|משה אריה:527|שלום נח:527|דובה:526|ג'ון:525|רחיל:525|אלעאי:524|קלבדיה:524|הרמינה:523|ימין:523|סביחה:523|סלח:523|פבלו:523|שושי:523|דניאל חיים:522|סרינה:522|אברהם יהודה:521|בטיה:521|ישראל יצחק:521|משה יצחק:521|קריסטינה:521|אלטע:520|יצחק צחי:519|ליב:519|מיי:519|שיינא:519|אסתרה:518|דבי:518|נזימה:518|קירה:518|בת ציון:516|חיים מרדכי:516|משה מאיר:516|מושקא:515",
  "סתו:515|ויולט:514|ז'ק:514|זולטן:514|יעלי:514|אסתר לאה:512|טובה גיטל:510|ניבה:510|הנריך:509|חנה רבקה:509|ראול:509|אדריאנה:508|משיח:508|אבידן:507|רעי:504|שראל:504|רבקה רחל:503|דוראל:502|יחיה:502|ננה:502|שרה חיה:502|חניתה:501|צרנה:500|אלחי:499|אביגייל:498|אלתר:498|הני:498|דוריה:497|ידידה:497|ישראל דוד:497|ענר:497|רייזה:497|דניאל דוד:496|ונסה:496|בנו:495|הנס:495|ז'אן:495|אדיט:494|אנדרה:494|ימנה:494|קרן אור:494|מורד:493|ניקה:491|בריאן:490|דוד ישראל:489|יהונתן חיים:489|מולו:488|זלמה:487|גוסטה:486",
  "דודו:486|מבשר:486|נטי:486|פרנק:486|רחל חיה:486|שרינה:486|בלומא:485|ג'סיקה:485|איב:484|ליאוניד:484|אדוארדו:483|דניאל יוסף:483|נחמה דינה:483|נתנאלה:483|רמה:483|גרש:482|סטיב:482|קרלוס:482|ג'ק:481|יהונתן דוד:480|פלה:480|יעקב צבי:479|יחיאל מיכל:478|איילין:477|בלימה:477|יצחק יעקב:477|נלה:476|ננסי:476|שרה אסתר:476|כלנית:475|מאיר ישראל:475|ניקולס:475|מריאן:474|אליהו חיים:473|אסתר רחל:473|מגדלנה:473|מדלן:473|אורי יוסף:471|טמיר:470|מרגריט:469|נדין:469|שלמה חיים:468|נימרוד:467|שמואל חיים:467|דוד יצחק:466",
  "אריאל דוד:465|קלודין:465|שינדל:465|פליציה:464|דודי:463|מסודי:463|משה אהרון:462|ג'ואל:461|הרברט:461|מיאל:461|רחמין:461|שרה מרים:461|נגיה:460|ולטר:459|לוטי:459|מלאני:459|עיליי:456|רימון:456|שמאי:456|דוב:455|צבי יהודה:455|משה חי:453|חיים משה:452|וילי:449|ברל:448|קלי:448|ארן:445|בל:445|עמיקם:444|אפרים פישל:442|יונת:442|אופרי:441|גוליט:441|לואיז:440|נחה:440|נתי:440|שם:440|אביר:439|אתרי:439|יצחק חיים:439|סמירה:439|ערבה:439|ברנרדו:438|חיים יעקב:438|צבי אריה:438|ישראל מרדכי:437|איסר:436|דוד שלמה:436",
  "דולי:436|מרסדס:436|שולי:436|שרה חנה:435|אסא:434|ג'ואנה:433|דוד מאיר:433|מרדכי דוד:433|עובדיה יוסף:433|אוטו:432|אליעזר שלמה:432|אמתי:432|זמיר:432|עזריה:432|גורגי:431|סבטלאנה:431|דוד יהודה:430|סולי:429|ריצ'רד:429|נועם דוד:426|אליקים:425|הלינה:425|שמיל:425|אשירה:424|גינה:424|יוטא:424|מאור מאיר:424|דניאל משה:423|מידן:423|ריינה:423|לייזר:422|עילם:422|פלורי:422|אליוט:421|אליזבת:421|ג'ודי:421|עטל:421|אילעי:420|פלורנס:420|מאיר שמחה:419|מטביי:419|סטרול:419|אריה יהודה:418|סלחה:418|רווית:418|הירש:417",
  "אידל:416|ג'ונתן:416|לשם:416|רוברטו:416|שמואל יצחק:416|וילהלם:415|ריי:415|תובל:415|ליזי:414|אברהם מאיר:413|גלוריה:413|דייזי:413|לטיפה:413|מרים לאה:413|בן בנימין:412|דומיניק:411|דוריאן:411|הדסה אסתר:411|מרדכי שלמה:411|ארוין:410|רלי:410|ליזט:409|צמח:409|קמה:409|שי שמעון:409|פייבל:408|צבי הירש:408|ריימונד:408|שירה מרים:407|אליסיה:406|ברונו:406|קולט:406|תמה:406|חסידה:405|יאנינה:405|פרומט:405|גונן:404|גרסיה:404|מורין:404|רביטל:404|אסתר חיה:403|אורי משה:402|חיים יהודה:402|לסלי:402|מיכאל דוד:401",
  "ויאולטה:400|חיים שלמה:400|סנדי:400|שיאל:399|יהודה צבי:398|כריסטינה:398|פביאן:397|איבט:395|ג'קי:395|יחזקאל שרגא:395|נרקיס:395|סולימן:395|רונלד:395|ליפא:394|פוליה:394|שירין:394|אברם:393|יאיר משה:393|נתנאל חיים:393|שמואל צבי:393|ארלט:392|עיינה:392|עשהאל:392|אורי חיים:391|דניאל יצחק:391|זיגפריד:391|מטי:391|אורי יצחק:390|דברה:390|הרטה:390|לאל:390|שירה רחל:390|אביב אברהם:389|אריאן:389|בשמת:389|נתיב:389|פלא:389|אנדרו:388|ג'ורדן:388|גיתית:388|מלך:388|מרצדס:388|ביאנקה:387|יצחק צבי:387|יוסף משה:386",
  "לידה:386|ארינה:385|יהלום:385|איתי דוד:384|לי-אור:384|ליגל:384|מירן:384|מרגיט:384|פרידא:384|קובי יעקב:384|אסתר רבקה:383|בוקה:383|חורחה:383|בן-ציון:381|יאיר ישראל:381|ינינה:381|לוסיה:381|אברהם שמואל:380|חנה שרה:380|תימור:380|איזיה:378|אנז'ליקה:378|יוליאן:378|לבנת:378|מוסה:378|רשלה:378|אנאבל:377|אריאנה:377|דון:377|לסלו:377|סנדר:377|ציפה:377|דיאן:376|שריי:376|לייבה:375|שעיה:374|חנה מרים:373|ישראל צבי:373|סרג':373|אדה:372|אריאל יוסף:372|בילא:372|גון:372|צבי אלימלך:372|חיים שאול:371|אתי אסתר:370",
  "ברקת:370|מיכאל משה:370|אורי אברהם:369|אנדי:369|גולדי:368|גקלין:368|חיים ישראל:368|מוטל:368|סלביה:368|סרגי:368|פיטר:368|יוהנה:367|ריקרדו:367|אורי יעקב:366|איתי משה:366|אלוירה:366|אלטר:366|יצחק יוסף:366|לוציה:366|ארנסטנה:365|בקי:365|מרסלה:365|נצחיה:364|רווה:364|ויטה:363|יצחק שלמה:363|גרגורי:362|יוסף דב:362|רפאל חיים:362|ג'וי:361|חפציבה:361|תאי:361|גני:360|ליעוז:360|שטערנא שרה:360|ורוניק:359|ליאת לאה:359|מננה:359|משה אליהו:359|פורת:359|שפרינצה:359|פרידריך:358|פריץ:358|אליסון:357|הוגו:357|מנואל:356",
  "מרדכי מוטי:356|אסתר אתי:355|חייה:355|חנה אסתר:355|רוחלה:355|רימונד:355|שירית:355|שמואל יעקב:355|תמרי:355|ואדים:354|טרז:354|הילאי:353|הילית:353|מאיר חיים:353|שוקי:353|ז'נט:352|אוליבר:351|אלמז:351|מרכוס:351|ציביה:351|דרורית:350|מרסיל:350|חיה מרים:349|סאני:349|סידני:349|גוסטבו:348|דיזי:348|מלוינה:348|סוזאן:348|ללי:347|מור מרדכי:347|מנדי:347|נאגי:347|לודויג:346|סם:346|יונתן דוד:345|מינדי:345|נהורה:345|רוסטיסלב:345|שריה:345|דוד אליהו:343|הבטם:343|משה ישראל:343|נועם יוסף:343|סיימון:343|צלה:343",
  "דוד אברהם:342|דניל:342|סגולה:342|שאנל:342|אסתר חנה:341|סימיון:341|רודי:341|חזקיהו:340|מורדכי:340|ריזל:340|איילון:339|נהוראי מאיר:339|רפאלה:339|שרה מלכה:339|אברהם אבא:338|חנה דבורה:338|נורברט:338|יוסף יהודה:337|יוספינה:337|קדן:337|קוראל:337|רייזי:337|מואיז:336|אדיסו:335|גלילה:335|טאי:335|משה מנחם:335|סוסנה:335|עלי:335|אברהם ישעיה:334|אלישי:334|ברוכה:334|זקי:334|יקירה:334|רועי דוד:334|אלקסנדר:333|אור דוד:332|יששכר דב:332|פמלה:332|אדנה:331|חיה דבורה:331|יוסף אליהו:331|מאיר שלום:331|דניאל יעקב:330",
  "יעקב יהודה:330|קווין:330|שמעון מאיר:330|אברהם שלמה:329|אלחנדרו:329|אלרום:329|אשלי:329|דוד אריה:329|מישה:329|פואד:329|תומס:329|יעל שרה:328|נועם יצחק:328|ענב:328|אליז:327|יעקב חי:327|חיים שלום:326|מרים חיה:326|מרלן:326|נפתלי הרץ:326|פרנץ:326|רנן:326|וורקנש:325|מלכיאל:325|שלמה צבי:325|גנית:324|יהודה מאיר:324|אידית:323|אמנדה:323|אקטרינה:323|בנציון:323|גואל:323|לוטה:323|מלה:323|נגי:323|נופית:323|פיני:322|לוריא:321|אמבט:320|דניאל אברהם:320|מאיר דוד:320|אברהם י:319|אלכסי:319|יוסף אסף:319|ג'אן:318",
  "לאונרדו:318|אודרי:317|ג'סי:317|איגנץ:316|איתן אברהם:316|גמליאל:316|וורקו:316|עלקא:316|שמואל יוסף:316|ויטוריו:315|מלני:315|שמואל מאיר:315|אנג'ליקה:314|אריאל חיים:314|מכס:314|סנדרין:314|אורי מאיר:313|שמעון יהודה:313|אוריאנה:312|חוסה:312|טיבור:312|לאונרד:312|ריו:312|רמי רחמים:312|אליחי:311|גוסטב:311|דוד יעקב:311|מזי:311|רועי משה:311|תאודור:311|תדהר:311|גק:309|מתיו:309|נוהר:309|סלומה:309|שלמה יצחק:309|איתן דוד:308|דור דוד:308|בריינדל:307|יונס:307|גלב:306|טדלה:306|סמיר:306|צלח:306|אברהם אליהו:305",
  "אולסיה:305|יעקב שלמה:305|קלאודיו:305|פרדריק:304|אברהם אליעזר:303|שי-אל:303|יוסף מרדכי:302|אריאל משה:301|ברוך מרדכי:301|נטשה:301|צאלה:301|אברהם ישראל:300|איתי יוסף:300|וסילי:300|מסרט:300|סבסטיאן:300|שמעון חיים:300|מארי:299|קיילה:299|אריאל יעקב:298|אריאל יצחק:298|ברית:298|גאל:298|לביאה:298|אלמירה:297|יהונתן יוסף:297|אילעאי:296|אשל:296|סוף:294|ספי:294|מרדכי צבי:293|בריג'יט:292|ליילה:292|שלמה יהודה:292|אנבל:291|אנשל:291|יאיר חיים:291|שחק:291|שלום שי:291|שנדור:291|אברהם אלברט:290|אברהם יהושע:290",
  "רייצ'ל:290|אליהו דוד:289|דיאגו:289|ניק:289|אנגלינה:288|דוד שמואל:288|ישראל אריה:288|קופל:288|שבות:288|יהונתן משה:287|מרלין:287|קתרין:287|שר:287|ג'וליאן:286|מוני:286|עטיל:286|שושן:286|אור אל:285|סיסאי:285|צהלה:285|איתי אברהם:284|דוד שמעון:284|מריאל:284|אליה דוד:283|יצחק מרדכי:283|יצחק משה:283|שמואל בנימין:283|ג'ושוע:282|יעקב מרדכי:282|נועם משה:282|שניאור:282|איטא:281|חיים זאב:281|חיים שמואל:281|טמסגן:281|ליבר:281|שוש:281|אור יוסף:280|נתן נטע:280|שאלתיאל:280|דמיאן:278|סינטיה:278|אווקה:277|מילן:277",
  "טירן:276|לירם:274|אמבר:273|ג'ייסון:273|לידן:273|תמימה:273|גרסיאלה:272|ריאן:271|הארי:270|דיצה:268|כוכב:268|נטעלי:268|יוהן:267|עמיעד:267|נהר:266|נתניאל:266|דניה:265|אדרת:264|ברנדה:264|טדי:264|נצח:263|ריצרד:263|סבין:262|שנית:262|אליצור:261|הבטמו:261|רנית:261|הלית:260|מרילין:260|אלרוי:258|ברהנו:258|יערי:258|טרי:257|שינא:257|יגור:256|יהורם:256|שימי:256|עירא:254|ג'ואן:253|ידין:253|מיראל:253|ניראל:253|מלקמו:252|שיינדי:252|אביגל:251|גייל:251|מולי:251|נואל:251|בילי:250|מלודי:250|עז:250|אלרן:249|מורל:249",
  "סרגיו:248|קמיל:248|אהבה:247|טוב:247|לטיסיה:247|לטם:247|מונה:246|עטי:246|לאור:245|סינדי:245|רויה:243|חובב:242|טיגיסט:242|מאטיל:242|נס:241|קלייר:241|אמרה:240|סלע:240|שחרי:239|שנאל:239|נינו:238|רוזלין:238|אשד:237|וורקה:237|תומאס:237|לי-ים:236|בנג'מין:235|עטר:235|שריל:235|יענטא:234|פרננדו:234|קיילא:234|בוסנה:233|מידד:233|פרנסין:233|לבונה:232|פסקל:231|צפנת:231|עיטם:230|ראיין:230|אתל:229|הינדל:229|מלכי:229|לרה:228|צוריה:228|קרלה:228|רושל:227|דפני:226|ז'אק:226|טומס:226|ארסן:225|מוראל:225|אילאיל:224",
  "אנדרס:224|למלם:224|נטאלי:224|פנינית:224|מבשרת:222|נוף:222|עזרי:222|שיר אל:222|יואן:220|סורין:220|ססיל:220|ענתי:220|בריגיט:219|לוקה:219|מלסה:219|סיאל:219|שילו:219|תיאו:219|אור-אל:218|מיגל:218|פנטה:218|אולה:217|אחיקם:217|שמוליק:217|אדיב:216|אדלינה:216|אלישמע:216|טאטיאנה:216|רובן:216|מטיאס:215|איאן:214|גטנט:214|הדי:214|קמי:213|שלווה:213|איידי:212|אסמרה:212|דיה:212|ויויאנה:212|קארינה:212|תיאה:212|ג'יימס:211|ג'יל:211|נטע-לי:211|שקמה:211|עדין:210|אמוץ:209|גשאו:209|היאלי:209|מרשה:209|קרנית:209|רמון:209",
  "גארי:208|אדגר:207|אלארי:207|צ'רלס:207|רולנד:207|שונית:207|אלמיטו:206|ג'ולייט:206|מרין:206|סרחיו:206|עילית:206|פולט:206|ראומה:206|ששי:206|ארגמן:205|גידי:205|סימן:205|סלבה:205|ערד:205|אינגריד:204|ביאנה:204|נדיר:204|רהב:204|תומי:204|ידיד:203|מולוקן:203|קלואי:203|טלילה:202|לי-שי:202|עירד:202|שנה:202|תניה:202|גפרי:201|דלילה:201|מולה:201|ניקי:201|רעכל:201|שונטל:201|שיילי:201|מסגנאו:200|נוב:200|פייר:200|שיין:200|יוכי:199|קינן:199|אנטונינה:198|ג'ודית:198|פרנסיס:198|אילור:197|אנדריאה:197|כוכבית:197",
  "ניבי:197|ירום:196|אלירם:195|אלמנש:195|דברת:195|הדרה:195|נוית:195|נצר:195|רימונה:195|אנני:194|סמנטה:194|טקלה:193|יחיעם:193|סלעית:193|ג'וני:192|יהודא:192|ענוה:191|אדיסה:190|מורג:190|רעכיל:190|שרלוט:190|אומרי:189|מרוה:189|אלית:188|אלמו:188|ג'ניה:188|נוח:188|נחלה:188|סמנתה:188|קילא:188|שלם:188|בתשבע:187|ילין:187|יראת:187|כרמן:187|קיילי:187|רוזנה:187|רויזא:187|אברי:186|סרג'יו:186|ריבי:186|אברה:185|אוולינה:185|באר:185|היידי:185|טגסט:185|כתריאל:185|אבלינה:184|אולין:184|דייויד:184|ליבת:184|נחל:184",
  "סווטלנה:184|אשחר:183|מצליח:183|מרגו:183|נבות:183|נירן:183|צורית:183|שלומציון:183|אליונה:182|אנריקה:182|סביון:182|פיודור:182|פעסיל:182|רישרד:182|אמציה:181|בלוריה:181|גולי:181|זיוית:181|חזקיה:181|סקוט:181|גאלדא:180|זאן:180|חווה:180|אורלית:179|ג'יין:179|ג'ינה:179|דנאל:179|פנטנש:179|רפיק:179|איטל:178|גומא:178|ויטל:178|סאם:178|סילבנה:178|עמינדב:178|אורליה:177|יפעה:177|נאורה:177|גתית:176|זרח:176|אדיס:175|אספה:175|אפריל:175|דסה:175|אביחיל:174|אוהב:174|אוראן:174|אנג'ל:174|מירטה:174|צפניה:174|ברוק:173",
  "גי:173|נהרה:173|ניסון:173|פייגל:173|אמית:172|ג'וזף:172|נוייה:172|חואן:171|ליקה:171|רומינה:171|שריאל:171|אנגלה:170|טדסה:170|לאנה:170|פריידי:170|ולדה:169|יה-לי:169|מריוס:169|ססיליה:169|אסטל:168|באטריס:168|גניפר:168|עימנואל:168|עינה:168|תור:168|אידן:167|בוני:167|ג'נה:167|עצמון:167|שירת:167|היא-לי:166|טיירי:166|טיראן:166|לורנה:166|פנטהון:166|פסי:166|שאולי:166|ג'יימי:165|דלפין:165|ויולטה:165|ערגה:165|פדות:165|שטרנא:165|אאידה:164|מגן:164|וויליאם:163|יארוסלב:163|לארה:163|ליונל:163|לימאי:163|מזיה:163",
  "בוגדן:162|ינה:162|ניקולה:162|עלאי:162|אחיעד:161|איינאו:161|מירלה:161|נסלי:161|שבי:161|יהוידע:160|ניקו:160|פולי:160|רוניה:160|איידן:159|אלירון:159|גילית:159|דימה:159|טבע:159|רוזיטה:159|איזי:158|אלודי:158|ירוסלב:158|ישורון:158|מריסה:158|סילויה:158|קייט:158|שובי:158|כינרת:157|כנה:157|רקל:157|שיינדיל:157|אולי:156|גלבוע:156|דריו:156|וונדי:156|יגיל:156|סליה:156|רדמילה:156|שלה:156|גב:155|הילני:155|טים:155|מיקאלה:154|רע:154|אגנס:153|לחן:153|נורמן:152|סיניה:152|עשירה:152|רוקסנה:152|מושית:151|צירה:151",
  "צפרירה:151|קלריס:151|שובה:151|תניא:151|אללה:150|יטל:150|ישעי:150|איירוס:149|ג'ואי:149|גלה:149|זאק:149|טאיסיה:149|ליבנה:149|מלקו:149|רשף:149|אסטלה:148|ויצ'סלב:148|יואלה:148|לורנט:148|סילבן:148|פטריציה:148|שאשא:148|איוב:147|גלדיס:147|עמנואלה:147|רוברטה:147|אלדן:146|אליאורה:146|גלאור:146|דבש:146|חדווה:146|מאוריסיו:146|צמרת:146|רנאל:146|שיילה:146|ויצמן:145|עמירה:145|קימברלי:145|אלווירה:144|אלסה:144|יהונדב:144|לירום:144|מומי:144|מנטגבוש:144|אופאל:143|ג'יזל:143|ג'סטין:143|טנא:143|סבי:143|קורינה:143",
  "קטלין:143|איזולדה:142|אליאונורה:142|ברוס:142|ואלרי:142|זורב:142|זכרי:142|חוליו:142|חפצי:142|מגלי:142|מריון:142|פליאה:142|איירין:141|ארסני:141|בטינה:141|מולוגטה:141|מריק:141|קולין:141|שיר-אל:141|אודאל:140|אלכסנדרו:140|ביתיה:140|בלטה:140|גטו:140|הרן:140|טובית:140|ירוס:140|נסי:140|סטנלי:140|עקיבה:140|פעריל:140|רוג'ר:140|ג'ויס:139|גילברט:139|דרינה:139|ישועה:139|ליביה:139|מליה:139|עלמנש:139|רזי:139|זאור:138|ברט:137|זמנה:137|חגאי:137|טמילה:137|יאלי:137|מליא:137|מתיאס:137|לילית:136|מדי:136|סרג:136",
  "פועה:136|רודיקה:136|שמיר:136|אייבי:135|בריינא:135|גאן:135|הווארד:135|הרולד:135|טילא:135|לור:135|מתנה:135|פריבה:135|רייזא:135|תמנע:135|אבן:134|גסטון:134|יוראי:134|ללה:134|ג'וסלין:133|דייגו:133|נורמה:133|רומה:133|אהוביה:132|העניא:132|טגיסט:132|לארי:132|שריתה:132|ג'יי:131|גטהון:131|הינדי:131|ירמיה:131|לי שי:131|מהרי:131|מלכות:131|מרסיה:131|פדריקו:131|פקדו:131|איבן:130|דקר:130|ניצנה:130|פלורין:130|קנט:130|אביעזר:129|איילי:129|אירוס:129|לוקאס:129|שלמי:129|אנדריה:128|הלליה:128|הקטור:128|סילביו:128",
  "אלבי:127|לי-אל:127|לינס:127|מולונש:127|מיא:127|מייקי:127|רדה:127|אחווה:126|אשגרה:126|יתיר:126|ליאונל:126|מקדס:126|מרו:126|עונג:126|קלקידן:126|קרי:126|רמין:126|שיקמה:126|אדמון:125|אומה:125|ארנסטו:125|ג'והנה:125|ג'ימי:125|דידיה:125|הענדל:125|יונדב:125|לי אל:125|מתיתיהו:125|פרד:125|צרלס:125|ריילי:125|תרזה:125|אודם:124|אלטא:124|ג'אק:124|הנדל:124|זכאי:124|נירי:124|סולנג':124|עטקא:124|קלר:124|אורייה:123|ג'ורג'ט:123|ג'ייקוב:123|הרצליה:123|חביאר:123|סטייסי:123|עדאל:123|קוין:123|קורי:123|רבי:123|שוטה:123",
  "אליין:122|אלכסה:122|אתגר:122|דובער:122|הילרי:122|גדיאל:121|גורגט:121|יולנד:121|לוסיאן:121|לירית:121|מרל:121|נני:121|גררד:120|זן:120|חמדת:120|לוליטה:120|מרגנית:120|עליסה:120|שרח:120|אור-יה:119|איתנה:119|ארץ:119|גיזל:119|טויבע:119|יקי:119|לוריאן:119|מריאנו:119|סופה:119|סתוית:119|ריעות:119|תמוז:119|ירמי:118|מתת:118|פעשא:118|רמית:118|בנאל:117|ג'ו:117|דיינה:117|היא:117|חניאל:117|טימופיי:117|טרייסי:117|יעלת חן:117|מוגס:117|פערי:117|ציפא:117|רויאל:117|רוסלנה:117|אשרי:116|דורינה:116|ז'נטה:116|טספהון:116",
  "מיטשל:116|עטיא:116|פביו:116|שרין:116|אבגני:115|אבישלום:115|ג'ררד:115|דובי:115|דידי:115|יאירה:115|נעמן:115|פביאנה:115|ריצ'ארד:115|תיקי:115|אבבאו:114|בליינש:114|ג'רום:114|גיה:114|גרייס:114|דבורית:114|דסטה:114|זהרי:114|זרינה:114|חנוכה:114|מקונן:114|סינורה:114|קרוליין:114|גודי:113|דסלין:113|ליהן:113|תלם:113|יוטה:112|נל:112|סאשה:112|צ'רלי:112|רוזלי:112|אדיק:111|אלני:111|ארנונה:111|מריאלה:111|מריל:111|צוק:111|בלן:110|בן-אל:110|בנצי:110|גינת:110|לואן:110|צרויה:110|צרי:110|איווט:109|אסרס:109|ג'רי:109",
  "דייב:109|יונינה:109|לואי:109|מיליה:109|קמליה:109|בברלי:108|ג'וש:108|גולנרה:108|גילדה:108|דסטאו:108|דרורי:108|ויאצסלב:108|זרי:108|טאיה:108|ילי:108|לאיה:108|מאטל:108|מאלי:108|מלינה:108|מרון:108|נוריה:108|פדרו:108|פיי:108|אנא:107|אתיה:107|מיריי:107|סבטה:107|פעסל:107|צ'קולה:107|רודיון:107|רוזית:107|רפאיל:107|אברו:106|אדליה:106|ייטב:106|לרי:106|עוזר:106|פיליס:106|קאיה:106|אבבו:105|אטרי:105|אידו:105|אנקה:105|ברטוקן:105|דוברת:105|וודה:105|ליחי:105|נזי:105|רייצא:105|אביי:104|אור-לי:104|אנג'לינה:104",
  "דרבה:104|הולואגר:104|ויטאלי:104|יעד:104|לאלי:104|ליחן:104|סטערנא:104|פאבל:104|פבריס:104|פסיקה:104|תו:104|אבידור:103|בריהון:103|דוויט:103|וורן:103|חשן:103|טיטי:103|לי-יה:103|סילבינה:103|פלגוש:103|פלורנסיה:103|ריקל:103|רנדי:103|שמי:103|אלידור:102|אליעז:102|מהרט:102|מסרשה:102|מצדה:102|סטיוארט:102|רלף:102|אילין:101|אספאו:101|בדרי:101|גיליה:101|זילפה:101|ליא:101|עתניאל:101|רוסטם:101|אורעד:100|איסאק:100|ארזה:100|ארמון:100|ג'ין:100|ג'נין:100|ז'ואל:100|מינו:100|עמירן:100|פלורינה:100|אגרנש:99|אדינה:99",
  "אסמרו:99|גורי:99|גסיקה:99|זהורית:99|יוסף-חיים:99|ליהוא:99|מתתיה:99|נדיב:99|אוליאנה:98|אלקס:98|אנזור:98|זיסי:98|זנה:98|לוסיאנה:98|מורגן:98|מייטל:98|מירוסלב:98|קלריסה:98|באביי:97|בלינדה:97|ג'יליאן:97|דינור:97|צהיינש:97|אודיל:96|איטן:96|אליהב:96|אקסל:96|הלי:96|יצהר:96|כחל:96|לאנדרו:96|מקסין:96|פרנסואז:96|רונלי:96|אבגניה:95|אמין:95|היווט:95|ויקטורי:95|טויבה:95|סולנג:95|פלור:95|צביאל:95|שובאל:95|תיאודור:95|באשע:94|בט:94|ביאטה:94|גרמאו:94|דניאיל:94|וסבולוד:94|לו:94|לוריין:94|מקוננט:94|נאווה:94|רעם:94",
  "אורנלה:93|אלדור:93|בתי:93|גיאורגי:93|גילאור:93|צפרה:93|קאמי:93|רוסה:93|אלדה:92|בהירה:92|ולדיסלבה:92|זאודיטו:92|מולט:92|מורדי:92|נופיה:92|סילבה:92|סיריל:92|סמן:92|פלטיאל:92|שפי:92|תאיה:92|אורגד:91|אוריון:91|אנגואץ':91|אשטו:91|בברט:91|דמקה:91|ויוי:91|וצ'סלב:91|זעלדא:91|טספה:91|ליו:91|מאל:91|מבורך:91|מטל:91|מתאו:91|מתוקה:91|מתיא:91|עמיהוד:91|רוויטל:91|שנון:91|אספו:90|ברדלי:90|ג'ניס:90|דלי:90|וולטר:90|ולדלן:90|טלהון:90|יהלומה:90|מיטרה:90|נאדין:90|ניבר:90|סטבן:90|סי:90|שרלין:90|אלרם:89|ארלין:89",
  "ארמן:89|בריז'יט:89|ברקאי:89|דרסו:89|היליי:89|מוקט:89|סיסי:89|עמיצור:89|קוטי:89|קרן-אור:89|אלק:88|אמן:88|אנגודאי:88|אנייש:88|ג'אנה:88|גבור:88|זוהרית:88|זושא:88|כלב:88|מינדה:88|מרבי:88|נגוסה:88|ראות:88|רמונה:88|אלבטינה:87|אלבר:87|אלחנדרה:87|אשכר:87|הרנן:87|זלפה:87|מדינה:87|ניה:87|נסטור:87|סוריה:87|סנדו:87|פריידל:87|אהליאב:86|אורלין:86|אשכול:86|בת-ציון:86|ג'ייד:86|גרמי:86|דגו:86|דדי:86|הענטשא:86|זמר:86|חיותה:86|חנינא:86|מיאה:86|תמירה:86|ברוניסלב:85|גן:85|גנטו:85|ז'קי:85|זמטו:85|טלמור:85|כוכי:85",
  "מרסי:85|נטף:85|סטס:85|עתר:85|רוגר:85|אביגאל:84|אדירה:84|אוניל:84|אורייאן:84|אליאסף:84|אסממאו:84|ארם:84|אשרה:84|ברנו:84|ג'ן:84|ג'רלד:84|גיל-עד:84|הולי:84|חוני:84|טלאל:84|לאונורה:84|מאמיי:84|מי:84|ניגון:84|סוזאנה:84|סטוארט:84|סלינה:84|עמרן:84|פנטאנש:84|קטמה:84|קסהון:84|ראדה:84|רג'ין:84|שימחה:84|תירצה:84|אולנה:83|איליין:83|בריינדי:83|ג'וליאנה:83|גבריל:83|דרג'ה:83|זאבי:83|חוי:83|מנואלה:83|מקסימיליאן:83|משכית:83|פרימט:83|קלמנט:83|שוני:83|אביקם:82|אליאם:82|גואן:82|גלן:82|דוריאל:82|זכי:82|טרה:82",
  "יואש:82|סלביק:82|קיארה:82|קריסטין:82|שבח:82|שהלה:82|אלפונסו:81|דיין:81|דעאל:81|ליים:81|קליה:81|קרייג:81|רונדה:81|רועה:81|שהנז:81|שירל:81|איראידה:80|אלסיה:80|אנאיס:80|אננו:80|ג'וליט:80|טלמן:80|ילון:80|לאורנס:80|ליביו:80|מיאור:80|מילאנה:80|מל:80|סטפניה:80|עלית:80|פיה:80|צבר:80|קנאו:80|שאנה:80|אדוורד:79|אסמירה:79|גירמאו:79|ויולה:79|טורי:79|לדה:79|לוקס:79|לליב:79|מחלוף:79|סקאי:79|פראדי:79|פראדיל:79|קלודיה:79|רבין:79|רג'ינה:79|ריאל:79|תרין:79|אוון:78|איננה:78|בינת:78|ברהן:78|גאלה:78|דוידה:78",
  "דסאלין:78|טריק:78|יהלה:78|ירונה:78|מדונה:78|מולועלם:78|נורברטו:78|ניסל:78|סאמי:78|סטוטאו:78|סיטוטאו:78|סינתיה:78|עלם:78|צחית:78|ראי:78|רחמיאל:78|אבינדב:77|אהרונה:77|איידה:77|אלרון:77|אנוש:77|אנרי:77|בוורלי:77|גאשאו:77|טאדלה:77|יאשיהו:77|יהוסף:77|יורה:77|יורן:77|מדלנה:77|מישלין:77|סביאטוסלב:77|סברין:77|סערל:77|פניאל:77|צהיי:77|שהין:77|שי-יה:77|אורלב:76|אימבר:76|אלראי:76|הדרי:76|וורקיה:76|ולד:76|זנבו:76|חמי:76|טיבריו:76|לבן:76|סני:76|עינן:76|פליפה:76|פרננדה:76|שיאון:76|אבייה:75|איוט:75|אמרץ':75",
  "בר אל:75|בר-אל:75|ג'קוב:75|הרשל:75|יקרת:75|מברט:75|מגל:75|מלקאמו:75|נקדם:75|קנדיס:75|אברש:74|אופליה:74|אלאן:74|אלישר:74|אלפרדו:74|אנליה:74|אסנקו:74|ברנדון:74|גרישה:74|דנייל:74|הניא:74|טל-אור:74|כריסטיאן:74|מרטינה:74|מרלה:74|צופנת:74|קמרן:74|ראדא:74|שטרנה:74|שיזף:74|תמנה:74|אורחן:73|אימי:73|אלינורה:73|בלאיינש:73|דאנה:73|וובט:73|טיגסט:73|מודי:73|נתניה:73|סלה:73|ציאלה:73|רייזיל:73|שימעון:73|שלדון:73|שמעונה:73|שרלס:73|תנחום:73|בושמת:72|ג'רלדין:72|גביאנש:72|הרווה:72|ויטו:72|טרפה:72|לירוז:72|מאורו:72",
  "מוסיא:72|מיכלי:72|נאטלי:72|נואה:72|סאסי:72|פארי:72|פיאנה:72|פימה:72|פעסי:72|צדיק:72|רוסנה:72|שחם:72|אלאורי:71|אללין:71|ג'ולייטה:71|ג'ורדנה:71|דונלד:71|הלין:71|העני:71|וורטאו:71|ונדה:71|חוף:71|חסד:71|יודפת:71|סוני:71|סילביאן:71|סנאית:71|עזי:71|פתחיה:71|שמש:71|אגת:70|אוצר:70|אלבה:70|אניס:70|אשרית:70|בירן:70|גברה:70|גולייט:70|הנה:70|חיימה:70|כלילה:70|מברטו:70|מלקם:70|ניקולאס:70|נלסון:70|ננולי:70|פטרו:70|רוזמרי:70|רזיה:70|רנט:70|שחרית:70|שמחוני:70|איון:69|אסטבן:69|אספירה:69|ארנית:69|דדה:69|האבטאם:69",
  "וירג'יני:69|ונדי:69|טירנה:69|יואנה:69|יון:69|ישיוורק:69|מיקול:69|מלחז:69|נאירה:69|נועמי:69|פאולו:69|קסאו:69|רייצל:69|שמר:69|תאה:69|אור חן:68|אמנה:68|אמנואל:68|אנטוניו:68|ארזו:68|באשא:68|בונים:68|ביילי:68|בריינה:68|גליל:68|דובב:68|הושע:68|מאילי:68|מארה:68|מארו:68|מנגיסטו:68|מריטו:68|נעכא:68|פאולין:68|פגי:68|פרדה:68|צ'ארלס:68|קנו:68|רוס:68|שארל:68|גביינש:67|גוטא:67|גוליאן:67|גקי:67|גת:67|הוורד:67|היוט:67|טויבי:67|טרויה:67|יוג'ין:67|ישר:67|לואיסה:67|לורט:67|ליענה:67|ממיט:67|נובה:67|נצנת:67|פוריה:67",
  "פייגע:67|פיקדו:67|קליר:67|שדה:67|תאו:67|תואם:67|אבגיל:66|איבי:66|איוונה:66|אירקלי:66|איתיה:66|אלמס:66|גלנה:66|גרשום:66|וורקנך:66|טנה:66|יהלומית:66|לי-און:66|מושיק:66|נטאליה:66|עתיר:66|פיונה:66|קנת:66|קסה:66|רוניאל:66|ריסה:66|שונמית:66|אדיטה:65|ברניס:65|ג'ייק:65|ווביט:65|זהבי:65|טשארנא:65|לוקא:65|מירנה:65|נגסט:65|סבח:65|סלאם:65|פרנסואה:65|רינתיה:65|רנת:65|שינה:65|אימבט:64|אסנקה:64|אסרסה:64|אשגרו:64|ג'ויה:64|גטה:64|דגיטו:64|ורברה:64|טטינה:64|יראל:64|ירושה:64|ישארג:64|ישמבל:64|כליפה:64|מאריטו:64",
  "מהנז:64|מלנה:64|סמסון:64|עומרית:64|פלביה:64|ריצארד:64|אושריאל:63|אלכסיס:63|אלמנך:63|בוריסלב:63|בלימי:63|ג'ונס:63|זאודו:63|חוליאן:63|טאדילה:63|טיילור:63|יבגניי:63|יוהאן:63|יוהד:63|ירושלים:63|לויס:63|ליאונה:63|מפל:63|סטפאני:63|סיליה:63|סימו:63|קלודט:63|קרלי:63|ראשל:63|רוחה:63|אומר:62|אוראלי:62|אזמרה:62|איבגני:62|איוה:62|אלטה:62|אליעם:62|אניק:62|אריא:62|בלטו:62|בללה:62|גורן:62|וירה:62|זולי:62|טיימורז:62|לאונל:62|לינט:62|מישי:62|נהיד:62|נואית:62|סבלי:62|פטרישיה:62|פלקה:62|פרידי:62|צפי:62|קיטי:62",
  "קייטי:62|רבקי:62|רודריגו:62|רולן:62|שיא:62|אגנטה:61|אליעוז:61|אמינה:61|אנתוני:61|אסטר:61|אסנקאו:61|אסתל:61|ארווין:61|ארון:61|ג'יסון:61|גטצ'או:61|גידו:61|גפנית:61|טירו:61|יובב:61|יוטל:61|לאונור:61|מאוריציו:61|מרית:61|רוזין:61|רייאן:61|תדלה:61|אגנסה:60|אדנו:60|אושיק:60|אינדי:60|אנאנה:60|ארול:60|אתאל:60|בבר:60|ג'רר:60|גדית:60|גוסלין:60|דורן:60|דסש:60|הרווי:60|ונרה:60|חתונה:60|טגבו:60|טשומה:60|יאשה:60|לוני:60|לוק:60|מאירי:60|מושיקו:60|מטויי:60|מיילו:60|נאל:60|ניסו:60|נתליה:60|עמיה:60|פלינה:60",
  "פרנוס:60|צהלי:60|צלילה:60|רלה:60|רמונד:60|רצון:60|אדגרדו:59|אדוניה:59|אור-חיים:59|אחי:59|אטואל:59|אלדנה:59|אלנרה:59|אלקן:59|אנגליקה:59|אנדריו:59|ארטם:59|בהרם:59|בילהה:59|גביאו:59|דניאלי:59|ולדי:59|ולדמיר:59|זוסלין:59|זמנאי:59|טוד:59|טרו:59|יאסו:59|יולה:59|להבה:59|ליאונרד:59|מויסס:59|מירבי:59|מלקאם:59|ניאו:59|ניתן:59|פטריס:59|פירחה:59|רוקסן:59|רחמן:59|שהרם:59|שיריי:59|אבישר:58|אל-חי:58|אליקה:58|אלנית:58|אמל:58|ג'אנט:58|דרסה:58|זמנו:58|חוזה:58|יטאייש:58|מבל:58|מרקיאל:58|מתיה:58|סנטיאגו:58|עוגן:58",
  "צרלי:58|רוזלינד:58|שיי:58|אדלין:57|אירדה:57|בלימא:57|ברכיה:57|בת אור:57|דורותי:57|ז'אנטה:57|טעמא:57|כורש:57|כנען:57|מייטא:57|מיכלא:57|נסה:57|פורים:57|פיקאדו:57|פלאי:57|קלואה:57|רוויה:57|אביאלה:56|אדווין:56|אטקלט:56|אלנור:56|אמראל:56|ארנו:56|ארנן:56|גיולנרה:56|האבטאמו:56|ז'ולי:56|זאנה:56|חבייר:56|טדלו:56|טומש:56|טיפני:56|יבה:56|מזור:56|מיקל:56|מלאקו:56|מקסימיליאנו:56|נאוית:56|נצנט:56|עציון:56|פטל:56|פטרה:56|קאטי:56|קפאלה:56|ראוף:56|שמרי:56|אושן:55|אלוני:55|אלכסיה:55|אלסנדרה:55|אלקסיס:55|אנג'י:55",
  "אנג'לו:55|אנריקו:55|בירהנו:55|ג'ילברט:55|גרציאלה:55|הבטה:55|וורה:55|וסיליסה:55|זוריק:55|טאקלה:55|טוביאס:55|יטה:55|ינקל:55|כתר:55|לידי:55|למרה:55|מירוסלבה:55|מרדושי:55|נהרי:55|סועד:55|סלבי:55|פלד:55|פריד:55|קסנש:55|רודא:55|רימונדה:55|רנטו:55|שלהב:55|אבל:54|אזקיאל:54|אטרסאו:54|איקה:54|אלידע:54|אתיאל:54|בלאי:54|בריאל:54|הודאל:54|ויקה:54|זונדל:54|טאריק:54|טגואדה:54|טיה:54|טילה:54|יינון:54|ליאוני:54|מהבאו:54|מולאט:54|מזלי:54|מי-טל:54|נטיה:54|ניצנית:54|סולל:54|עוזיה:54|פולין:54|צפיה:54|קוה:54|ראל:54",
  "שפע:54|שרוני:54|אגרה:53|אדן:53|אווי:53|אוליבייה:53|אורם:53|אזמראו:53|אליו:53|אליונורה:53|אלעי:53|אלקיים:53|אנגל:53|אנייס:53|בונם:53|הדיה:53|וובה:53|ז'אנט:53|חיננית:53|יוחי:53|יוסיף:53|לאיו:53|לי-אם:53|מורית:53|מקואננט:53|נשמה:53|סקיי:53|פארן:53|פיליפה:53|פלורית:53|פרדריך:53|קלונימוס:53|ראיה:53|אבוסנט:52|אלצ'ין:52|אסתריה:52|ארגיטו:52|בירקה:52|ברנט:52|גביה:52|גטאצ'או:52|גניס:52|דינרה:52|ז'וסלין:52|זזה:52|חיי:52|טני:52|טספאי:52|טשגר:52|יוסוף:52|ישרג:52|לויזה:52|לורל:52|מאינה:52|מטיו:52|מישר:52",
  "ממו:52|מריקה:52|סט:52|סיטאר:52|סמרה:52|עמיטל:52|פרלי:52|רודה:52|רמז:52|שולם:52|שמריה:52|אומיד:51|אייזק:51|אלמוגית:51|אנדלאו:51|אנהאל:51|אסייה:51|בהרוז:51|גוד:51|גורדון:51|דמוז:51|הילור:51|הנריאטה:51|ולאד:51|ז'ניה:51|טאדסה:51|יה:51|לאריסה:51|לויה:51|מארינה:51|מייגן:51|מנדפרו:51|סוזט:51|סטיין:51|סינה:51|סמאי:51|סנדה:51|עדילי:51|פאולט:51|קארה:51|קטלינה:51|רגין:51|שיינע:51|שילב:51|שריג:51|אבג'ה:50|אביהוא:50|אבריימי:50|אברמל:50|אדולפו:50|אהרל:50|אחימעץ:50|אחישר:50|אחיתופל:50|אטנש:50|איבגניה:50",
  "איבונה:50|איצ'ה:50|איצי:50|אירין:50|אלדעה:50|אליאתה:50|אליפלט:50|אלישבה:50|אלישפט:50|אלם:50|אלעזרה:50|אלפסי:50|אמיליו:50|אניקה:50|אנר:50|אסתרל:50|אסתרקה:50|בטסי:50|בנאיה:50|בענדיט:50|ברטי:50|בת:50|גאליה:50|גדל:50|גוטמן:50|גומל:50|גיננדל:50|גנענדי:50|דבורהלה:50|דוביד:50|דוידל:50|הוברט:50|הירץ:50|הנרייט:50|וועלוול:50|זבדיאל:50|זבדיה:50|זושי:50|זימרי:50|זכריהו:50|זלמי:50|זלמנקה:50|זמרי:50|זנוויל:50|חאים:50|חבר:50|חומי:50|חושיאל:50|חזקיאל:50|חטיטה:50|חייקע:50|חסדיאל:50|חצרון:50|טבאל:50|טג'ה:50",
  "טובא:50|טודרוס:50|טוהרה:50|טייבה:50|טללית:50|טמר:50|טשרנא:50|יאנקי:50|יבנאל:50|יהויכין:50|יהוצדק:50|יוזבד:50|יוסל:50|יוסלה:50|יוצדק:50|יוקל:50|יחזיאל:50|יעבץ:50|יעזר:50|ירובעל:50|ישבב:50|כלה:50|לאהלה:50|לאני:50|לי-היא:50|ליאורי:50|מאשא:50|מון:50|מושקי:50|מושקע:50|מינאלו:50|מלכהלה:50|מלכיצדק:50|מנשיר:50|מענדל:50|נאמה:50|נבון:50|נחמיהו:50|נחמנקה:50|נרייה:50|סונה:50|סלוא:50|סרוג:50|עליז:50|פייבוש:50|פייבי:50|פייגעלה:50|פייוויש:50|פייש:50|פעסיה:50|פערלא:50|פרומא:50|צדקיה:50|צפורי:50|קאפל:50|קדושה:50",
  "קדמיאל:50|קורח:50|קסיה:50|ראסי:50|ראשי:50|רבקהלה:50|רובל:50|רוסודן:50|רמיה:50|רקיע:50|שאלם:50|שאשה:50|שבנא:50|שגאו:50|שלוימה:50|שלוימי:50|שלמיאל:50|שמולי:50|שמיה:50|שמעלקה:50|שמעלקי:50|שמערל:50|שפרי:50|תות:50|תלתן:50|תקווה:50|אב:49|אודה:49|אזנאו:49|איבטה:49|אילינה:49|אמארה:49|אמסלו:49|ארמיאס:49|בקלה:49|בת-עמי:49|ג'ונה:49|ג'ורג'יה:49|ג'רד:49|גילרמו:49|גנה:49|גרלד:49|דאלי:49|ווסיהון:49|וינסנט:49|ז'ן:49|טיילר:49|ינית:49|כינר:49|לריאן:49|מורשה:49|מילטון:49|סיביל:49|עבריה:49|עטיה:49|עיברי:49",
  "פאסיקה:49|פרג'י:49|קריינדל:49|קתי:49|רודיאון:49|רוזינה:49|שפר:49|תאנה:49|תמילה:49|אברום:48|אגניהו:48|אדרה:48|אוסי:48|אלחן:48|בורליאנט:48|ג'וזיאן:48|ג'מס:48|גויס:48|גוצ'ה:48|גרג:48|דרה:48|הד:48|וולדימיר:48|טילי:48|טמז:48|יהוא:48|לאוני:48|לבב:48|ליל:48|מיקאל:48|מירברי:48|מלניה:48|נעמית:48|סיביה:48|עדייה:48|עטליה:48|עמישב:48|עמיתי:48|פריסילה:48|קייל:48|קייסי:48|רוזא:48|שפרינצא:48|אבאי:47|אליהוא:47|ביוש:47|ג'וזפין:47|ג'וליאט:47|ג'וסף:47|ג'ורג:47|גנין:47|גננדל:47|דאבא:47|דוגלס:47|זלקה:47|טנגיז:47",
  "טרונש:47|יוטי:47|יורדנוס:47|כוכבא:47|כריסטופר:47|ליהוד:47|מיסגנאו:47|מריאטה:47|ניאל:47|נסרין:47|סרקעלם:47|עמל:47|ענוג:47|קאסאו:47|קול:47|רובינה:47|רוזן:47|רופינה:47|ריזא:47|שיראז:47|אלדו:46|אלינועם:46|אלישה:46|אנאנו:46|אשטה:46|באוקט:46|באיוש:46|ברהנה:46|גאות:46|גיליאן:46|גריק:46|דנילה:46|דרן:46|האנה:46|הוארד:46|היילה:46|הילטון:46|הראלה:46|וידל:46|ויטליה:46|טאו:46|טאודור:46|טרנגו:46|יאלנה:46|יסמינה:46|ישעלם:46|לאקץ':46|לוטוס:46|מהין:46|מריז:46|משגב:46|נהור:46|נוחה:46|נילה:46|סביטלנה:46|סדריק:46",
  "סוהילה:46|סנה:46|עודי:46|פליסיה:46|צדף:46|צפרא:46|רפאלי:46|שייקה:46|שנל:46|תרז:46|אבבץ':45|אבה:45|אבו:45|אבייתר:45|אלרז:45|אמיי:45|אנוק:45|אניעם:45|אסטריד:45|ארמנדו:45|אשבל:45|בראשית:45|ברינה:45|ג'מילה:45|גידעון:45|גיתי:45|גנריאטה:45|דארן:45|דג'ן:45|דוינה:45|דורלי:45|דמיר:45|הבטו:45|היימנוט:45|וילמה:45|זיוון:45|חוליה:45|חיבה:45|טאבא:45|טדילה:45|טסה:45|יוהנס:45|יזבעלם:45|יכט:45|יננש:45|לאונה:45|לילו:45|מוחמד:45|מחלה:45|מילקה:45|מלוין:45|מלקה:45|מריטה:45|נגבה:45|סדי:45|סו:45|סורינה:45|פיגי:45",
  "פירנוס:45|פלגו:45|פליסה:45|רין:45|רעואל:45|שרונית:45|אביגאיל:44|אברהם-אבי:44|איטי:44|איסיי:44|אמבת:44|אנדועלם:44|ארגאו:44|ברינדל:44|ג'מי:44|גטנך:44|דסי:44|דריוש:44|הבטאם:44|הנוק:44|וולרי:44|זאבה:44|זאקרי:44|חוליאטה:44|טגניה:44|טד:44|יכין:44|יקרה:44|לורטה:44|נאדיה:44|נגיסט:44|נדג'דה:44|נזר:44|סייפן:44|סיפרו:44|סנז'נה:44|סת:44|עד:44|פינה:44|רדיון:44|ריה:44|רמיל:44|שוביה:44|אבטה:43|אבריל:43|אודריי:43|אלימור:43|אנזו:43|אקה:43|בניאל:43|בריין:43|בתלחם:43|ג'ימס:43|גואנה:43|גורם:43|גרא:43|דראל:43",
  "הנרייטה:43|ורדינה:43|זואל:43|טדרוס:43|טופיק:43|יווה:43|ין:43|ינגוסה:43|מאודי:43|מורלי:43|מלינדה:43|מלקולם:43|מסטוואל:43|נאנה:43|נביעה:43|נהורי:43|נרגיזה:43|סבדה:43|סטיפן:43|עטא:43|עלמיטו:43|עצמונה:43|פרננד:43|קארי:43|קלאוד:43|שלהבתיה:43|תאל:43|אוליה:42|אוריאלה:42|איאיו:42|אליאנורה:42|אנדה:42|אניקו:42|בזזאו:42|בירהאנו:42|בסנדה:42|בקאלו:42|בראין:42|גאורג:42|גיאה:42|גיטא:42|גנריך:42|דמיטרו:42|דרי:42|וורקט:42|זאודה:42|זומה:42|זמפירה:42|זנין:42|טוניה:42|טיאגו:42|טראני:42|יומי:42|יונו:42|יעלמוורק:42",
  "ירגה:42|ישימבט:42|לוז:42|לוסיין:42|ליבע:42|מאנטגבוש:42|מטילד:42|מיקו:42|ממוקה:42|מרצלו:42|מתן-אל:42|נגטו:42|נחמי:42|נטליו:42|סיגי:42|סיומה:42|סימור:42|ספורה:42|פסיל:42|פרדל:42|פרהד:42|פרידל:42|קרולה:42|רותה:42|ריאנה:42|שבה:42|שיר-לי:42|אור-טל:41|אורינה:41|אורל:41|אורנת:41|איווה:41|איילנש:41|אנבלה:41|אנגודאיי:41|אנת:41|בירטוקן:41|בנימינה:41|בריגיטה:41|ברקה:41|גרנט:41|דבורי:41|הנריאט:41|הנריקה:41|וגיף:41|ולדלנה:41|ונינה:41|זיטה:41|חייא:41|חנניא:41|טובאל:41|טמרה:41|יצחק-צחי:41|כרמלית:41|לאול:41",
  "לזלי:41|ליאונרדו:41|לניר:41|מאטי:41|מגד:41|מטאדל:41|מיילס:41|מינא:41|מרווין:41|נוגזר:41|נודר:41|נרגיז:41|סולמז:41|סטרנה:41|סיינה:41|ענג:41|ענה:41|פיגל:41|קסנדרה:41|ראני:41|רונה-לי:41|רניאל:41|רעכי:41|שינדי:41|שכנא:41|אורסולה:40|איגנסיו:40|איין:40|אלינתן:40|אסלן:40|אפים:40|ארלן:40|בריזיט:40|דוידי:40|דינו:40|הורסיו:40|היימנות:40|וצ'יסלב:40|ורדי:40|זמרת:40|חברון:40|טולי:40|טיהון:40|טירונש:40|יועז:40|ישאמבל:40|לוסיאנו:40|ליזו:40|מיריאל:40|מספין:40|נדר:40|נריאל:40|סאסא:40|סוסן:40|סטפאן:40|פיטפיטה:40",
  "פלביו:40|פנטאהון:40|קדסט:40|קורנליה:40|קלאודין:40|קליפורד:40|קמיליה:40|קציעה:40|שייני:40|שמואלה:40|אגטה:39|איזט:39|איליאס:39|איסבל:39|אלפה:39|אמירן:39|אנדשאו:39|אסמו:39|אסרסו:39|ביינה:39|ביררה:39|בלאינש:39|בריליאנט:39|ג'ף:39|גאק:39|גלנדה:39|דנור:39|דריל:39|וובנש:39|ויאולט:39|זלאטא:39|טאבה:39|טומאס:39|טיגבו:39|טיגרן:39|טיפאני:39|יודית:39|יום-טוב:39|יפרח:39|מאמי:39|מירו:39|מלדה:39|מרוין:39|סבה:39|סינטאיהו:39|סניה:39|עתאי:39|פארה:39|פרנסס:39|צדקיהו:39|ציונית:39|ראלף:39|רדיסלב:39|רוזטה:39|שלומה:39",
  "אדוין:38|אדריאל:38|אורני:38|אטאלה:38|אייטגב:38|איירה:38|אינגודאי:38|אלאונור:38|אלינוער:38|אליקום:38|אלמר:38|אלסנדרו:38|אסצ'ילה:38|אקסנה:38|אשי:38|בכל:38|גיורגי:38|גינענדל:38|דזי:38|דידייה:38|האלי:38|ולאדימיר:38|ז'נין:38|זלדא:38|חנום:38|חנניאל:38|טאיסה:38|טארה:38|יאני:38|יהושפט:38|יחיאלה:38|יענקל:38|ישה:38|כריס:38|לאנא:38|לודה:38|לוציאן:38|לי-את:38|לי-רון:38|לינת:38|מאגי:38|מהרן:38|מזל-טוב:38|מזלה:38|מירנדה:38|מלק:38|נוראל:38|נמיק:38|ספירה:38|ספר:38|סרנה:38|עליס:38|פקאדו:38|פשה:38|צהייה:38",
  "קייטלין:38|ראסל:38|רבז:38|רבינו:38|ריגינה:38|שאיין:38|שבא:38|שורי:38|שפריר:38|אג'בוש:37|אדורם:37|אדיסיה:37|אדרג'או:37|אור-ים:37|אטירסאו:37|איירי:37|אלבל:37|אלמן:37|אמרו:37|אנדרש:37|אנייה:37|אנפה:37|אתר:37|בובה:37|בר-יוחאי:37|ברקן:37|גיי:37|דזירה:37|דמקו:37|האוורד:37|היילו:37|הללויה:37|הרייט:37|וונדה:37|וירג'יניה:37|זורי:37|זרחיה:37|חנני:37|חננית:37|טיגאבו:37|טפרה:37|טפת:37|טצ'ילו:37|טרסה:37|יאנוש:37|יאניק:37|יבסיי:37|ימה:37|ינטל:37|יעקב-קובי:37|יפי:37|יקבה:37|לירונה:37|מושה:37|מזית:37|מעינה:37",
  "מרג'ורי:37|נאילה:37|נדיבה:37|נצן:37|סיבל:37|סימין:37|סרג'ו:37|עוזיהו:37|עלא:37|פלוריאן:37|פרומי:37|פרנקלין:37|קלייב:37|קלרית:37|שיבה:37|שפיר:37|תניר:37|אגנש:36|אדור:36|אדיי:36|אודין:36|אונית:36|אזנו:36|אייהו:36|אייסו:36|איסנה:36|אלאיה:36|אליי:36|אלירוי:36|אמנר:36|אסיא:36|באנצ'עלם:36|ביה:36|בירטוקאן:36|בניטה:36|גבייה:36|גובזה:36|גוליאט:36|גורג':36|גין:36|גרהם:36|דינקה:36|האדל:36|הדריה:36|ויצ'יסלב:36|חואנה:36|טהון:36|טטאינה:36|טספאהון:36|כלפו:36|לי-עד:36|ליטן:36|ליפשא:36|מהרטו:36|מילו:36|מינור:36",
  "מנגשה:36|מסרת:36|מקה:36|מרדושה:36|מרינט:36|נאורי:36|נביו:36|נודרי:36|סולה:36|סולונג':36|סורן:36|סנדרו:36|ססי:36|עופרית:36|עלמו:36|עלקה:36|פיטפיט:36|פירוזה:36|פנטיה:36|פרנצ'סקה:36|צהל:36|קאסה:36|קהת:36|קורה:36|קילה:36|רודולפו:36|רמזי:36|שאנן:36|אבטנדיל:35|אבירז:35|אבנט:35|אגוסטינה:35|אורו:35|אטטגב:35|איו:35|אלול:35|אליטל:35|אמיטה:35|אנזלה:35|אסתלה:35|ארגה:35|בעריש:35|ג'וד:35|ג'וזה:35|ג'יה:35|ג'יני:35|ג'מה:35|גבייאנש:35|גייסון:35|גימי:35|גרמאי:35|דודיק:35|דמיטריי:35|דפי:35|הרוי:35|ז'ולייט:35",
  "זוליט:35|זקרי:35|חייקה:35|חררדו:35|טילהון:35|טירויה:35|טרס:35|יודא:35|ימנגיסט:35|לינדזי:35|ללא:35|מונט:35|מורדו:35|מטאו:35|מטדל:35|מקסוול:35|נאמן:35|נועד:35|נופך:35|נרמינה:35|סאי:35|סנבטו:35|עינם:35|עתרת:35|פיורלה:35|פינקל:35|פלי:35|פליכס:35|פרג:35|פרנקו:35|צהאי:35|קיברט:35|קידן:35|קסייה:35|קפלה:35|קרלו:35|ראקל:35|רומית:35|ריכרד:35|שם-טוב:35|תורן:35|תמזי:35|אבבץ:34|אבידע:34|אביעזרי:34|אבריאל:34|אגוסטין:34|אהובית:34|איזו:34|איליאנה:34|אינדשאו:34|איתיי:34|אלקסי:34|אנטנך:34|אפרם:34|אריאלי:34",
  "אשגר:34|באנצ'י:34|בייה:34|בנימן:34|ברונה:34|ג'יידן:34|ג'סון:34|גטאו:34|דאסאש:34|דאסש:34|האני:34|הוגט:34|הושעיה:34|התר:34|וודיה:34|ויצסלב:34|זעליג:34|חניה:34|טיארי:34|יאניס:34|יואכים:34|יולנטה:34|יזנה:34|יטבת:34|ינוש:34|ירגדו:34|לאדה:34|להט:34|לורית:34|ליויה:34|מאלה:34|מירום:34|מלאק:34|מלסאו:34|מרוסיה:34|מריס:34|מתיאו:34|נדים:34|ניסי:34|נענא:34|סטאר:34|סטניסלבה:34|סינדו:34|סריטה:34|עמק:34|פארלי:34|פקר:34|פרגי:34|צחי-יצחק:34|צינה:34|קמרון:34|קני:34|רדו:34|רוז'ה:34|רמיאל:34|שורק:34|שושנית:34",
  "שירילי:34|תפילה:34|אדו:33|אדיל:33|אודהליה:33|אוריי:33|אטלו:33|איאסו:33|אליען:33|אנדבט:33|אנחל:33|אנטונלה:33|אנטנש:33|אסצ'לאו:33|ברהני:33|גברי:33|גירמה:33|דבירה:33|דמבולו:33|דרין:33|הנדה:33|ויק:33|זאקי:33|זוזיאן:33|זיווה:33|חמד:33|טג'יטו:33|טימותי:33|טס:33|טספיה:33|טספנש:33|יהשוע:33|יונל:33|כמי:33|לוראן:33|ליאתי:33|ליזבט:33|לינדי:33|מזמור:33|מיכלה:33|מקואנינט:33|מרלנה:33|נדי:33|נצחונה:33|נרדית:33|סגיב:33|סוטלנה:33|סורנה:33|סיום:33|סימנטוב:33|עלינה:33|עלמקן:33|עמלי:33|פביין:33|פרן:33|צ'רנה:33",
  "צדקה:33|קירא:33|רוזלינה:33|שהנאז:33|שיריה:33|שמירה:33|שנינה:33|אבי-אברהם:32|אביטה:32|אברראו:32|אידי:32|איזובלה:32|אינאו:32|אל-ים:32|אלידה:32|אלסי:32|אנאניי:32|אנווה:32|אסובאלו:32|אסובלאו:32|אסקיאל:32|אראלי:32|ארמין:32|בסיק:32|בריאנה:32|ג'ארד:32|ג'וליאטה:32|גוי:32|גזית:32|גטאהון:32|גישרמו:32|גמס:32|דאריה:32|דוד-חי:32|הדה:32|ווסה:32|זולפו:32|זורה:32|זנבה:32|חורש:32|טיבלט:32|טימוטי:32|טיראנה:32|טרונגו:32|יארין:32|יזבנש:32|יחיאב:32|ישגב:32|לאורן:32|לולי:32|לוסט:32|לוריס:32|לי חן:32|לרין:32|מאי-לי:32",
  "מראט:32|מרצלה:32|משאת:32|מתוקו:32|נאזי:32|נולה:32|נופת:32|נטאשה:32|ניני:32|סביל:32|סיאנה:32|סנונית:32|ספרטק:32|עורי:32|פזי:32|פרג':32|פרזנה:32|צ'לה:32|צהאיינש:32|קטבן:32|קידר:32|קיט:32|קיי:32|רובשן:32|ריבל:32|רסים:32|רסל:32|שונה:32|שינדיל:32|אביגד:31|אדמו:31|אודרה:31|איינאדיס:31|אילגר:31|איליאן:31|איליושה:31|אילני:31|אירי:31|אל-עד:31|אלפי:31|אנא-אל:31|אסתאר:31|אפסנה:31|ארטמי:31|ארצי:31|אשאגרה:31|אשריאל:31|ג'אד:31|גו:31|גויה:31|גילן:31|דגה:31|דיתי:31|דנוטה:31|הענע:31|הריאט:31|ולדימר:31|ז'רמי:31",
  "זלאטה:31|זלטא:31|זרה:31|חיליק:31|חנוכו:31|טאה:31|טאיס:31|טיילו:31|טפלגה:31|יגזאו:31|ידעיה:31|יחי:31|יניק:31|ישלם:31|לוס:31|לוסיל:31|לוראל:31|ליקנש:31|מאורה:31|מארט:31|מארין:31|מורנו:31|מנו:31|נאני:31|נויאל:31|נטרו:31|נלו:31|נריק:31|סגל:31|סוראיה:31|סיונה:31|סלבדור:31|סרח:31|עפרית:31|פאסיל:31|פטרישה:31|פלטון:31|פרשטה:31|קדוס:31|קוני:31|קוסטה:31|קרייסל:31|קריסטיאן:31|קריסטל:31|רדיאון:31|רוג'ה:31|רודני:31|רומיאל:31|שורנה:31|של:31|שלומיק:31|שלתיאל:31|תושיה:31|אבימלך:30|אגומאס:30|אדאנה:30|אדמית:30",
  "אורורה:30|אזב:30|אטקה:30|אינט:30|אלהיה:30|אלונית:30|אלמצהיי:30|אמיה:30|אנגואץ:30|אניל:30|אסובאלאו:30|אסמאמאו:30|אסניקה:30|אצדה:30|ארית:30|באבי:30|באנצ'יעלם:30|בריינדיל:30|ג'סמין:30|גוון:30|גטאצ'ו:30|גיין:30|דוני:30|הידי:30|ז'ואנה:30|ז'וזיאן:30|ז'ני:30|זוזנה:30|זוליאט:30|חואקין:30|חיה-מושקא:30|חן-חנה:30|טגה:30|טגסת:30|טילאהון:30|טקבה:30|טרבור:30|יארה:30|יובלי:30|יוחנה:30|יוטבת:30|ימי:30|ימקר:30|ינעם:30|ישאלם:30|ישראל-מאיר:30|ליאונור:30|מגאן:30|מהרדד:30|מוריאן:30|מיסגאנאו:30|מיקלה:30|מנטינה:30",
  "מסטואל:30|מסלה:30|מריאור:30|מרקל:30|נבט:30|נגוסו:30|נואי:30|נוני:30|ניקולי:30|נצוך:30|נרית:30|סאול:30|סטה:30|סיניורה:30|עידה:30|ערי:30|פאבלו:30|פדיה:30|פיינה:30|פלוריה:30|פקונדו:30|קאלקידאן:30|קאסאנש:30|קברט:30|קוקה:30|קלמי:30|ראכיל:30|רופט:30|רזאל:30|רמבם:30|רניה:30|שחל:30|אבראהים:29|אגומס:29|אגתה:29|אדיתה:29|אופז:29|אורדן:29|אורחי:29|אזר:29|איסאי:29|אלהם:29|אלטער:29|אסטוול:29|אסף-יוסף:29|ארגש:29|אריאב:29|באשי:29|בלי:29|גושה:29|גטנש:29|גטצ'ו:29|גיתאי:29|גרום:29|דאבע:29|דוניה:29|דייל:29|דסיה:29",
  "הבטאמו:29|וודו:29|וויזרו:29|זולייט:29|זנפירה:29|טאונה:29|טאניה:29|טזרה:29|טלנש:29|טשאגר:29|יקים:29|ירוסלבה:29|ירקונה:29|לגסה:29|ליבגו:29|ליון:29|מהרטה:29|מולאו:29|מורט:29|מורנה:29|מושי:29|מכבי:29|ממית:29|מנחם-מנדל:29|מתוק:29|נאהב:29|נונו:29|נייל:29|ניקדם:29|ניריה:29|סימן-טוב:29|סמדי:29|ספנסר:29|עודדה:29|פליס:29|פריה:29|פרנס:29|צ'לסי:29|צגה:29|קסאי:29|רולי:29|רזיאלה:29|שי-שלום:29|שמחון:29|שר-שלום:29|אבטליון:28|אביצור:28|אדיסעלם:28|אדלו:28|אורלן:28|אילאיי:28|אלווין:28|אלוין:28|אליקו:28|אלישב:28",
  "אסקדר:28|אפשין:28|ארקאדי:28|אשיר:28|באזזאו:28|ג'יסל:28|גאלי:28|גודאי:28|גילאי:28|גמא:28|גסי:28|דיטה:28|דיני:28|דרס:28|וורקיט:28|ויאצ'יסלב:28|זאקלין:28|זארה:28|זוהי:28|זיסה:28|חונה:28|חופי:28|חיילא:28|טירי:28|טל-אל:28|טל-יה:28|טלחום:28|יארוסלבה:28|יזי:28|יראה:28|יתרו:28|לואנה:28|ליהב:28|לנואל:28|מאסרשה:28|מברטה:28|מזלית:28|מטין:28|מיירה:28|מילקו:28|מנוח:28|מנסור:28|מעתוק:28|מרסיו:28|מרשל:28|נואליה:28|נטעיה:28|נסטיה:28|נעשא:28|נרדה:28|סטאס:28|סיגלי:28|סיסאיי:28|סירוס:28|סרז':28|עבודי:28|עדיאלה:28",
  "עירון:28|עלוה:28|עשאל:28|פיאר:28|פרנסיסקו:28|צ'ינגיז:28|צגאי:28|צליה:28|קאסהון:28|קבבוש:28|קלרי:28|קנוביש:28|רובים:28|רודד:28|רזינה:28|ריזי:28|רייני:28|רינטה:28|רמו:28|רמיז:28|שומט:28|שלג:28|אטיטגב:27|איגנט:27|איילן:27|איסי:27|אלפר:27|אלקסנדרה:27|אמיליאנו:27|אמרצ':27|אקי:27|ארסניי:27|בבי:27|בן-בנימין:27|בנייה:27|ברטין:27|ברנדט:27|ג'ג'או:27|ג'ד:27|גווין:27|גוזף:27|גורשום:27|גרניט:27|גרנית:27|דג'יטנו:27|דוויד:27|דיתה:27|דנאור:27|הנדי:27|וויניטו:27|ווסן:27|וניאמין:27|זבדר:27|זיוי:27|זך:27|חזקי:27",
  "חינה:27|חנון:27|טאודרוס:27|טגנה:27|טירוייה:27|טלייה:27|יטא:27|לוין:27|לי-חן:27|לי-נוי:27|ליאלי:27|ליי:27|לירואי:27|ללו:27|מאסטוואל:27|מדיה:27|מדליין:27|מולויה:27|מולטו:27|מטיל:27|מינקה:27|מליקה:27|ממוש:27|מנהלוש:27|מסלו:27|מרלון:27|מרני:27|נדה:27|ניקולט:27|ננו:27|נצבת:27|נתאלי:27|סווטה:27|סויטלנה:27|סופית:27|סניר:27|סרגו:27|עיוש:27|עילאיי:27|פטפטה:27|פלומה:27|פלורט:27|צהר:27|ציפרה:27|קאסנש:27|קיאן:27|ראן:27|רדי:27|רוחי:27|רויזה:27|רויזי:27|רחביה:27|ריינא:27|ריכרדו:27|רננית:27|שבולת:27|שליה:27",
  "שמעון-שי:27|תהלי:27|אבזו:26|אביאם:26|אביינש:26|אזיטה:26|איווטה:26|איוי:26|איידין:26|אייה:26|אייצ'או:26|איננו:26|אלכנדרו:26|אלמנאו:26|אלקסיי:26|אמרץ:26|אנגדאו:26|אנגידאו:26|אנטוניה:26|אקים:26|ארנלדו:26|אתמר:26|באטה:26|בוסיה:26|ביאטריז:26|בייש:26|בלאיי:26|בליינך:26|בלנש:26|בריטני:26|ג'ודה:26|ג'מבר:26|ג'רמן:26|גונתן:26|גיני:26|דורל:26|דייאנה:26|דרק:26|הומה:26|הייזל:26|וידאל:26|וניה:26|ז'אנין:26|זוזו:26|זיין:26|זמרה:26|זני:26|חיל:26|חנא:26|טירוורק:26|טקלו:26|יהאל:26|יואלי:26|יודן:26|יזינה:26",
  "ימיקיר:26|יסאק:26|לאב:26|לאורי:26|ליוי:26|לייני:26|לינדסי:26|מגוס:26|מוז'גן:26|מויז:26|מויסי:26|מוניה:26|מטיקו:26|מילוא:26|מסדה:26|מסטוול:26|מסי:26|מרגרית:26|נאדז'דה:26|נגסה:26|נדזדה:26|נילופר:26|נימה:26|נסיאל:26|נצאנט:26|סלויה:26|סנפורד:26|עזיאל:26|ענן:26|פיילא:26|פעסיא:26|פרוין:26|פרומית:26|פרידון:26|צ'רנט:26|קאלי:26|קובה:26|קורטני:26|קלב:26|ראכל:26|רומא:26|רומאו:26|רוסיטה:26|רחבעם:26|שאנון:26|שיילו:26|שרלן:26|תיירי:26|אביהוד:25|אבניל:25|אדלי:25|אוטר:25|אורור:25|אחיאל:25|אחיעזר:25|איבלין:25",
  "איגי:25|איידיל:25|אלואיז:25|אליניב:25|אמארץ':25|אמת:25|אניט:25|אניתה:25|אנלי:25|אסצ'לה:25|אסקדאר:25|אפינה:25|ארגו:25|באטריז:25|בבה:25|בחמל:25|ביטה:25|בנצ'י:25|בסטי:25|בסי:25|ברקט:25|ג'יסלן:25|גודדאו:25|גודית:25|גושן:25|גילבר:25|גנדיי:25|געלא:25|גשם:25|דז'ולייטה:25|דימונה:25|דמוזה:25|דתיה:25|הבטמנש:25|ואנסה:25|ווגה:25|ווילי:25|ז'יל:25|זבאדר:25|זיזל:25|זנב:25|חולייטה:25|חלפון:25|טובל:25|טונה:25|טזזו:25|טמזי:25|טמרו:25|טרוורק:25|טריאל:25|טרפו:25|יחזקיהו:25|ילזבטה:25|כריסטין:25|לביה:25|לבנון:25",
  "לוריה:25|לטיציה:25|ליבו:25|מאיי:25|מולוקאן:25|מוסא:25|מנאלה:25|מענית:25|מרדכי-מוטי:25|משב:25|משה-חי:25|נאיליה:25|נאניי:25|נולן:25|ניברט:25|ניקולא:25|נריו:25|נתלה:25|סגית:25|סנייט:25|סעריל:25|עבדיה:25|עמרית:25|עתירה:25|פייגיל:25|פיפין:25|פליפ:25|פריסיליה:25|פרנסוא:25|פרשד:25|צ'קליט:25|צוקית:25|צינא:25|צפירה:25|קאסאיה:25|קובי-יעקב:25|קנדי:25|קרמן:25|ראלי:25|רולנדה:25|שאולה:25|שבו:25|שיפי:25|שמאיל:25|תגיל:25|אבינתן:24|אדינו:24|אהובי:24|אוסבלדו:24|אופרה:24|אושי:24|אידור:24|איינש:24|אייסל:24|אליטה:24",
  "אלפו:24|אלקסה:24|אמייה:24|אנאטנש:24|אניו:24|אנניה:24|אסקנאו:24|אקלה:24|אריאדנה:24|אריף:24|בורוך:24|בירנית:24|בלטץ':24|בראיין:24|ברטו:24|ברני:24|ג'יקוב:24|ג'ס:24|גאיל:24|גביהו:24|גוהן:24|געש:24|דאוויט:24|דורוטה:24|דייוויד:24|דינורה:24|דסאליין:24|האורד:24|וואגה:24|וורקיטו:24|ולי:24|ז'אקלין:24|ז'יזל:24|זוודיטו:24|זומרוד:24|זורזט:24|זיזי:24|חיילה:24|חימנה:24|חמוס:24|חצב:24|חקובו:24|טיימור:24|טלה:24|טמור:24|טרנס:24|יאל:24|יבדוקיה:24|יבלטאל:24|יונון:24|יונתי:24|יוסף-יצחק:24|יוריי:24|ייטל:24|יענטי:24",
  "ישמעאל:24|ישרון:24|לבון:24|לי-אב:24|מויס:24|מונל:24|מוראד:24|מזלטו:24|מטקו:24|מיוריאל:24|מיטיקו:24|מנאלו:24|מנגסטו:24|מנטמר:24|מסיה:24|מסקרם:24|מרלי:24|נגא:24|סאשא:24|סגדו:24|סולמה:24|סיסיליה:24|סליאור:24|סלמוויט:24|סמיין:24|סעד:24|עגור:24|פאי:24|פבלינה:24|פרייה:24|פרסיליה:24|צלינה:24|קלודי:24|קלמנס:24|ריבר:24|רינט:24|רינתי:24|רשי:24|רשיד:24|שאנטל:24|שומי:24|שיבולת:24|שליקו:24|שמרון:24|שפרירה:24|שרן:24|אבינט:23|אודה-יה:23|אוסטין:23|אטלאי:23|איבנה:23|אייב:23|איילת-חן:23|אילהי:23|אינייש:23",
  "אישטו:23|אלגנש:23|אלפונס:23|אמירם:23|אנג'ליק:23|אנדראס:23|אסממו:23|אסצ'אלאו:23|אסרסאץ':23|אסתר-אתי:23|ארגויה:23|באבו:23|בהזד:23|בוניטה:23|בניק:23|ברגיט:23|ברה:23|ג'אקי:23|ג'ילה:23|גבין:23|גוזיאן:23|גוטה:23|גורדן:23|גיימס:23|גינדי:23|גל-אור:23|גרגוריו:23|גררדו:23|גתי:23|דיאמנטה:23|דסליי:23|הושנג:23|היכל:23|הנדא:23|הרוה:23|ווטט:23|ויאולה:23|ורוורה:23|זאנט:23|זימרה:23|זיסא:23|זלעלם:23|זרטיהון:23|חורכה:23|חלפו:23|חסדאי:23|טאקילה:23|טטיינה:23|טיאנה:23|טקילה:23|טריקו:23|טרסי:23|יאגו:23|יבין:23",
  "יגרדו:23|יהודיתה:23|יוליו:23|יולן:23|יטאיש:23|ייטאייש:23|ילאו:23|ימר:23|יסמאו:23|יענטע:23|ירח:23|ישינאט:23|כמילה:23|להיה:23|לודוביק:23|לי-אן:23|ליאת-לאה:23|ליגד:23|ליהם:23|לנס:23|לקאו:23|מאוריצי:23|מאייה:23|מאמיט:23|מדאה:23|מדיסון:23|מהיטבאל:23|מיגואל:23|מיילין:23|מכאלה:23|מנורה:23|מנלו:23|מסגאנאו:23|מקסי:23|מריסול:23|נגסו:23|נורין:23|נחליאל:23|ניקולטה:23|סהרה:23|סולאל:23|סורל:23|סיידי:23|סימנדו:23|סינטיהו:23|עזריאלה:23|עידוא:23|עכסה:23|פאיה:23|פוול:23|פיודר:23|פעסא:23|פרחד:23|צ'ארלי:23|צופי:23",
  "צירי:23|קארול:23|קארל:23|קאתי:23|קורלי:23|קלים:23|קמביז:23|קרינדל:23|רוזיקה:23|רון-אל:23|רוסיו:23|רחים:23|רחמיל:23|ריסא:23|ריק:23|רמבום:23|רנאטה:23|רשא:23|שיאן:23|שלגית:23|שלימה:23|שמרת:23|שר-אל:23|שריד:23|תואר:23|תומא:23|תורי:23|תותי:23|תלמי:23|תמז:23|אאליטה:22|אגניה:22|אגניו:22|אהל:22|אודטה:22|אודיאל:22|אוריטל:22|אזאנאו:22|אטיהון:22|אטנאו:22|איבו:22|איברהים:22|איילור:22|אילדה:22|אילייה:22|אימה:22|איתאי:22|אל-רואי:22|אלהיין:22|אלטש:22|אלינעם:22|אמווה:22|אנריק:22|אסטרלה:22|ארמונה:22|בורלי:22",
  "ביסט:22|בלינה:22|ג'ול:22|ג'ינט:22|גאקלין:22|גיבי:22|גינט:22|גיסלה:22|גנאל:22|גרולד:22|דאינה:22|דלה:22|דמי:22|דסליין:22|ואלריה:22|ויקו:22|זוסיאן:22|זימרו:22|זרובבל:22|חיית:22|חן-לי:22|חסיא:22|חרמונה:22|טאיו:22|טהונה:22|טהרה:22|טוודה:22|טיטה:22|טפטה:22|יטיב:22|ימנגסט:22|יציק:22|ישוורק:22|כוכבי:22|כרמיאל:22|לבינה:22|לדיסלב:22|לוסילה:22|לייבי:22|לילאנה:22|מאזה:22|מואיס:22|מוישי:22|מייזי:22|מנה:22|מנצור:22|מעיינה:22|מפרט:22|מרדית:22|מרחביה:22|נגס:22|נזים:22|נחם:22|נטה:22|נרדי:22|נתן-אל:22|סובר:22",
  "סולונג:22|סולנז':22|סזר:22|סטאניסלב:22|סימוני:22|סנז'אנה:22|סניורה:22|סתונית:22|עדוא:22|עלמנך:22|עמיאור:22|ערה:22|עשור:22|פנטייה:22|פרביז:22|פרהנז:22|פרויז:22|קינדו:22|קראל:22|רביבה:22|רדיק:22|רוול:22|רוממה:22|רוסל:22|רוסלאן:22|ריטל:22|ריקו:22|רנו:22|שאן:22|שואל:22|שימחו:22|שימרי:22|תדמור:22|תמרת:22|תרי:22|אבים:21|אבינר:21|אדיבה:21|אוילין:21|אונה:21|אור-חי:21|אוריתי:21|אחיהוד:21|אחיטוב:21|אינדה:21|אישטה:21|אלאין:21|אלברו:21|אלמוורק:21|אלשן:21|אמבאו:21|אמיליאן:21|אממה:21|אמנש:21|אמר:21|אנאט:21",
  "אנאיה:21|אנדריאן:21|אנו:21|אנטול:21|אסטריה:21|אסקר:21|אסתרלה:21|ארל:21|ארקדיי:21|ארתיום:21|אשנפי:21|באני:21|בוסה:21|בידה:21|בירהן:21|בלין:21|ברג'יט:21|בריס:21|ברצ'יקו:21|בשא:21|בת':21|בת-אור:21|ג'אקלין:21|ג'ורג'ינה:21|ג'י:21|גביר:21|גבעון:21|גבריה:21|גטאנך:21|גליתי:21|גנענדיל:21|דניסה:21|הדריאל:21|הודליה:21|הוריה:21|היות:21|הענדיל:21|ואלי:21|וודים:21|ויטלינה:21|זאביק:21|זבו:21|זופיה:21|זופן:21|זילבר:21|זמנאיי:21|זפירה:21|זריהון:21|חוסרו:21|חופש:21|חיו:21|חפץ:21|טוביאו:21|טיליה:21|טמי:21|טסמה:21",
  "טרקיין:21|יאודה:21|יהאלי:21|יהון:21|יהושבע:21|יוריק:21|ינסאו:21|ישיטו:21|לאורנט:21|לוזית:21|לי-דור:21|לי-טל:21|לייבל:21|ליין:21|לילאן:21|מהנאז:21|מוד:21|מולדת:21|מזול:21|מחול:21|מיליסה:21|מינאלה:21|מליזה:21|ממי:21|מקלוף:21|משואה:21|משוש:21|נברו:21|נגוס:21|נומי:21|נינאל:21|סבלה:21|סולנז:21|סיאמק:21|סיהרא:21|סיסיל:21|סיפן:21|סיראנש:21|סלו:21|סנם:21|סקיילר:21|עדות:21|עירי:21|פטימה:21|פטריסיו:21|פירחיה:21|פרדריקה:21|פרזד:21|פרי-אל:21|צ'אלצ'או:21|צדק:21|קורנית:21|קטורה:21|קינדה:21|קלמנטין:21|קמל:21",
  "קנת':21|ראובנה:21|רומיק:21|רחיליה:21|ריחן:21|רישא:21|רלו:21|שארלי:21|שומרון:21|שושה:21|שירון:21|שריתי:21|תני:21|אבאינש:20|אבוהאי:20|אבזה:20|אביחן:20|אגי:20|אור-חן:20|אטילה:20|איינה:20|אילחם:20|אינאדיס:20|אינגדאו:20|אינדלאו:20|אינייה:20|אל-אור:20|אלאנורה:20|אלהין:20|אלכסנדרינה:20|אלקו:20|אמלמל:20|אמלקה:20|אנבר:20|אנז'לינה:20|אסול:20|אסמרלדה:20|אקיף:20|ארנולדו:20|ארני:20|בובי:20|בוסתן:20|בחטיאר:20|בית:20|בלור:20|בן-אור:20|בן-עמי:20|בריה:20|ברכי:20|ג'ורג'י:20|ג'ם:20|גאלדה:20|גוזפין:20|גיאורג:20",
  "גרלדין:20|גרמה:20|דנטה:20|דסלאי:20|דשה:20|הודל:20|הולואגרש:20|הופ:20|הת'ר:20|וובעלם:20|וודיטו:20|וויויאן:20|ווינשט:20|ווללה:20|ויקטורין:20|וירוניקה:20|וליה:20|ז'וליאן:20|ז'וליה:20|ז'ורז'ט:20|זוהרי:20|זולאי:20|זימרת:20|זנאש:20|חיה-שרה:20|חסיד:20|טאטינה:20|טהור:20|טרוסאו:20|יאבסרה:20|יאלאו:20|יזאנו:20|ייבגני:20|ילינה:20|יני:20|יסניה:20|יקו:20|ישיוואס:20|לאונטי:20|לוי-יצחק:20|לוצ'יה:20|לזרו:20|ליבל:20|ליונאל:20|ליס:20|ליפה:20|לליה:20|לליטה:20|למלמו:20|לנוי:20|לנור:20|לסטר:20|מהבש:20|מהללאל:20",
  "מוזל:20|מוליה:20|מחריבן:20|מייאל:20|מיירון:20|מים:20|מירבל:20|מירצה:20|מישלי:20|מליק:20|מנפרד:20|מקוריה:20|מקסימה:20|מרטי:20|מת'יו:20|נאית:20|נאנסי:20|נב:20|ניזמי:20|ניצבת:20|נמי:20|נר:20|סאומהון:20|סוויטלנה:20|סוסו:20|סטלינה:20|סיוזנה:20|סלווין:20|סקרלט:20|סרל:20|עבד:20|עיישה:20|עינר:20|עלמצהאי:20|עתידה:20|עתיי:20|פטלוורק:20|פיימן:20|פלילה:20|פנינת:20|פרמרז:20|צ'ילוט:20|צ'לצ'או:20|צ'מרה:20|צהאיי:20|צליק:20|קלימו:20|קריס:20|רואה:20|רואל:20|רוזאן:20|רוסלין:20|רחלית:20|ריס:20|ריצ'ל:20|שדמית:20",
  "שוהרה:20|שי-שמעון:20|שלבי:20|שלום-שי:20|שמילה:20|שנדי:20|שנטאל:20|שפראו:20|תאם:20|תידהר:20|תיה:20|תירזה:20|תפחה:20|אבי-חי:19|אביוט:19|אבילין:19|אביעוז:19|אבניאל:19|אגרון:19|אגריה:19|אדורד:19|אודית:19|אוטיליה:19|אוני:19|אופלי:19|אורייתא:19|אטאקילט:19|אטיל:19|אטליה:19|איאנאו:19|איילאו:19|איינו:19|אייריס:19|אילדיקו:19|אילריון:19|אינרה:19|אירווין:19|אישטבן:19|אלאמר:19|אלטון:19|אליאת:19|אלידן:19|אליוסף:19|אלינא:19|אללי:19|אלמקן:19|אלנורה:19|אלפא:19|אלרעי:19|אמזר:19|אמנדין:19|אמסאלו:19|אנגלו:19",
  "אסצ'אלו:19|אסצ'לו:19|אסרבב:19|אצ'נפה:19|אריס:19|ארתורו:19|באטריסה:19|באנצ'יאמלק:19|בהזאד:19|בהמן:19|בזואיהו:19|בזונש:19|ביזואיהו:19|ביניאם:19|בכורה:19|בקה:19|בקלו:19|בריל:19|ברנדי:19|ברתוקן:19|ג'אנין:19|ג'ויסי:19|ג'וליו:19|ג'ונאס:19|ג'נינה:19|גונזלו:19|גורית:19|גזלה:19|גיאן:19|גיל-לי:19|גילאת:19|גימס:19|גליקא:19|דאוד:19|דולורס:19|דמלאש:19|דניו:19|דנילו:19|דסלה:19|הגוס:19|הדסי:19|המיה:19|הרבה:19|הריס:19|הריסון:19|וובו:19|וידי:19|ויוריקה:19|ויטוריה:19|ולאדיסלב:19|ונטורה:19|וסוולוד:19|ז'ואן:19",
  "ז'ניפר:19|זוליה:19|זיגי:19|זר:19|זרבאיל:19|זרפה:19|חיזגיל:19|חניטל:19|חפצי-בה:19|טגב:19|טומה:19|טיאה:19|טילדה:19|טירינגו:19|טללו:19|טמסגין:19|טנגוט:19|טסרו:19|טרין:19|טרנה:19|יאייש:19|יבלטל:19|יוזפינה:19|יונונה:19|יוסף-חי:19|יוקי:19|יחזקיאל:19|ילק:19|יעלת-חן:19|ירד:19|ירינה:19|ישיאמבט:19|ישמח:19|כדן:19|כרמיה:19|לאלה:19|לוגן:19|לון:19|לטיף:19|ליאורית:19|ליזר:19|ליזת:19|לילין:19|ליסיה:19|ליפמן:19|לנון:19|לסיה:19|מאווה:19|מאמו:19|מבראטו:19|מגולי:19|מדנקיה:19|מוטי-מרדכי:19|מיגן:19|מייסון:19|מייקה:19",
  "מילא:19|מיצ'ל:19|מליס:19|מלכיה:19|מלקמה:19|ממויה:19|מנהלו:19|מנחם-מענדל:19|מספן:19|מרגורי:19|נושין:19|ניגינה:19|נסאל:19|סטי:19|סטין:19|סטן:19|סטצ'ין:19|סטרנא:19|סיאן:19|סידי:19|סלימן:19|סמאין:19|סן:19|סרקאלם:19|עלוית:19|ענה-אל:19|פנטאי:19|צ'יקו:19|צגנש:19|צוראל:19|צורישדי:19|ציפיה:19|קבה:19|קורוש:19|קורנל:19|קיאנו:19|קלארה:19|קלרין:19|קרביש:19|ראין:19|ראמין:19|רואן:19|רועית:19|רטה:19|ריני:19|רינתה:19|רלוקה:19|רמינה:19|רקאל:19|שאני:19|שהר:19|שימרון:19|שנדל:19|שניאור-זלמן:19|שניאל:19|תדי:19",
  "תדסה:19|תלי:19|אדמה:18|אהרון-רוני:18|אוג'ני:18|אומי:18|אזאנו:18|איווי:18|אייאיו:18|איינדיס:18|איינור:18|אילית:18|איסבלה:18|איתאל:18|אלי-יה:18|אלקסיה:18|אמאיה:18|אנאטולי:18|אנאי:18|אנהבל:18|אנית:18|אפרתי:18|ארמו:18|בולסלב:18|בטהה:18|ביבי:18|בירקו:18|בלאיינך:18|בערל:18|ברנהרד:18|ג'ראר:18|ג'רארד:18|גאנה:18|גוליאנה:18|גזאצ'או:18|גיז'רמו:18|גיצא:18|גלאל:18|גרארד:18|דבורה-לאה:18|דומיניקה:18|דוניס:18|דונרה:18|דסלי:18|דריאן:18|וובטו:18|וורוניק:18|וחטנג:18|ויוט:18|וילסון:18|ולאדה:18|ז'וליט:18|זאזה:18",
  "זאירה:18|זולפיה:18|זוסיא:18|זינוביי:18|זלינה:18|זמי:18|זנש:18|זקיר:18|חסן:18|חרמון:18|טאבי:18|טאדילו:18|טבלט:18|טהיר:18|טויה:18|טלמון:18|טפטו:18|טרקין:18|טשלה:18|יבגן:18|יגן:18|יודיטה:18|יולין:18|יוסיפה:18|יושבה:18|ילאק:18|ימרוט:18|יעקב-ישראל:18|יקאבה:18|ירושלמית:18|ישראלי:18|כבי:18|כסיף:18|לאקה:18|לדיסלאו:18|לידיסיה:18|ליהו:18|ליילי:18|לירין:18|לפיד:18|מאמיה:18|מוירה:18|מוניר:18|מוסי:18|מוקי:18|מטבי:18|מיטלי:18|מיכאילו:18|מילכו:18|מימה:18|מירם:18|מליך:18|מלישו:18|מלכית:18|ממוס:18|מסימו:18",
  "מקבלה:18|מרדוש:18|מריי:18|מרצ'לו:18|נביד:18|נועז:18|נזילה:18|נזיקו:18|ניגר:18|נייתן:18|ניסה:18|נלידה:18|ננט:18|נסטסיה:18|נרדוס:18|נתנה:18|סביה:18|סוהם:18|סוליקו:18|סופיקה:18|סחלב:18|סטאי:18|סטפי:18|סיבו:18|סנאיט:18|סנדקו:18|סנטיהו:18|סעדי:18|סערי:18|סרין:18|עטה:18|עלייה:18|פזיה:18|פטנה:18|פיבל:18|פיטיגה:18|פירחית:18|פסיא:18|פרבנה:18|פרטונה:18|פרנקה:18|צבייה:18|קאטרין:18|קית:18|קן:18|קסאיה:18|קרון:18|קריג:18|רונלדו:18|רייסה:18|רישר:18|רנתה:18|שדמה:18|שימשון:18|שמחי:18|שרה-שרית:18|שרהלה:18|שרול:18",
  "תימורה:18|תיקוה:18|תירוש:18|תמסגן:18|אבי-עד:17|אביסף:17|אבקילש:17|אדנץ':17|אוגן:17|אוד:17|אוטרי:17|אולביה:17|אוקה:17|אוקטאי:17|אורייט:17|אוריל:17|אושריה:17|אינון:17|איסתיר:17|איקו:17|אירוינג:17|אלא:17|אליאיר:17|אלמראו:17|אלקי:17|אלשד:17|אמון:17|אמזרי:17|אמריה:17|אנדאלאו:17|אנדרגה:17|אנטואנט:17|אנטל:17|אקלו:17|אריך:17|אשוט:17|אתיופיה:17|באנצ'אמלק:17|באשה:17|בווקט:17|בוז'נה:17|בז:17|בחור:17|ביטאו:17|בילגו:17|בימראו:17|בליין:17|ברוש:17|בריג'ט:17|ג'וזי:17|ג'משיד:17|ג'נטה:17|ג'קסון:17|גאון:17",
  "גאלינה:17|גבטה:17|גואדה:17|גוהר:17|גורגיט:17|גוריון:17|גורמי:17|גיבטה:17|גנרייטה:17|גרר:17|דוי:17|דויט:17|דוריטה:17|דללין:17|דרגה:17|הלגה:17|הנריטה:17|הרבי:17|הרון:17|הרשי:17|ווללאו:17|וסיל:17|זוייה:17|זוסיה:17|זיגו:17|זמרתיה:17|זריפה:17|חגילו:17|חיביט:17|חנאל:17|חנה-חן:17|חסי:17|טאדלו:17|טגט:17|טגנש:17|טורו:17|טורן:17|טזה:17|טחיר:17|טיבי:17|טימי:17|טפליגה:17|טקה:17|טרוור:17|טרוייה:17|יודיתה:17|יוהניס:17|יוהנתן:17|יוסף-אסף:17|ייטי:17|יישי:17|ימינה:17|ימקיר:17|ינטא:17|ינטי:17|ינטפו:17|יפטוסרה:17",
  "יפעתי:17|ישראלית:17|כדיה:17|כיסוף:17|להלי:17|לויד:17|לורינה:17|לטי:17|לי-יו:17|ליבית:17|ליוסיה:17|ליזטה:17|ליני:17|לן:17|מוטקה:17|מויזס:17|מונטי:17|מטווי:17|מיכאי:17|מיקיילה:17|מירונה:17|מיריאן:17|מישלה:17|מנן:17|מסרשאו:17|מקוריאו:17|מקטה:17|מרייה:17|מתן-חיים:17|נאונילה:17|נאוראי:17|נילית:17|נפך:17|סאלין:17|סביר:17|סואלי:17|סוליאנה:17|סוליימן:17|סורייה:17|סלאבה:17|סלבו:17|סלמאוויט:17|ספירית:17|עזרה:17|עימרי:17|עלמיתו:17|עתיה:17|פדהצור:17|פטי:17|פסה:17|פרחית:17|פרידריק:17|פרנקי:17|צ'קול:17",
  "צעירה:17|קווה:17|קידיסט:17|קלודיו:17|קניה:17|קתרינה:17|רוביק:17|רוטשילד:17|רויי:17|רונל:17|רוסי:17|ריזה:17|רייכל:17|רמאל:17|רנדל:17|שוטא:17|שטו:17|שיפראו:17|שלמית:17|שמטוב:17|שקדיה:17|שריטה:17|ששה:17|ששיטו:17|שת:17|תומה:17|תקלה:17|אביאסף:16|אבידר:16|אביעם:16|אברהם-חיים:16|אברון:16|אגון:16|אגינצ'ה:16|אדגרד:16|אוגוסט:16|אוגט:16|אווילין:16|אורי-אל:16|אורי-משה:16|אזה:16|אזנג:16|אחיעם:16|אטינקוט:16|איזאק:16|איזרו:16|אייאסו:16|אייבן:16|אילאנה:16|אינדיה:16|אינזה:16|איסו:16|אלבין:16|אליאנור:16|אליסבט:16",
  "אלמאז:16|אלמוש:16|אמוויש:16|אמיאל:16|אמיתיי:16|אנינה:16|אסגד:16|אסמרץ:16|אסרסץ':16|ארטורו:16|ארנסטינה:16|ארש:16|אשגריה:16|באוקטו:16|באיה:16|בבו:16|בוכור:16|בונא:16|בונה:16|בנט:16|בסריון:16|בראדלי:16|בראנה:16|ברטינה:16|ברנדל:16|ברנדן:16|ג'והן:16|ג'וייס:16|ג'וסטין:16|ג'וספין:16|ג'יסלה:16|גבינש:16|גולנורה:16|גולני:16|גיום:16|גילס:16|גנעשא:16|דאבה:16|דבריטו:16|דולפין:16|דוריאנה:16|דמקץ':16|דניזה:16|הומא:16|הילת:16|וובסרה:16|ווגר:16|ויאלטה:16|ויטא:16|וילנה:16|וירגיניה:16|ולאדי:16|ולה:16|ונוס:16",
  "ז'רום:16|זהירה:16|זהרית:16|זייס:16|זיסו:16|זלאלם:16|זליק:16|זמן:16|חואטו:16|טדפה:16|טורל:16|טינטין:16|טירנית:16|טל-שחר:16|טמורי:16|טקקל:16|טרודי:16|טרונך:16|טרלן:16|יאווה:16|יהעלם:16|יודי:16|יול:16|יונאס:16|יורית:16|יזבלה:16|יסעור:16|יעקבה:16|יקתרינה:16|ירושלם:16|כלאפו:16|לאה-ליאת:16|לאוטה:16|לאקו:16|לוסין:16|ליטף:16|לרון:16|מדלינה:16|מהלט:16|מור-מרדכי:16|מורני:16|מטוקו:16|מטיקה:16|מילגרוס:16|מיקלוש:16|מיראי:16|מישו:16|מלווינה:16|ממאי:16|מספינט:16|מרטון:16|מרילנה:16|משאל:16|מתילד:16|נאדר:16",
  "נברט:16|נגש:16|נדביה:16|נווית:16|נטעאל:16|ניגיסט:16|ניוה:16|ניטה:16|נצ'ו:16|נרין:16|נתיבה:16|סורי:16|סידוניה:16|סילוי:16|סילין:16|סילס:16|סנטיה:16|עלמוורק:16|עלמצהיי:16|עלקי:16|עמיליה:16|פדור:16|פורטון:16|פיסהה:16|פרבין:16|פרהנאז:16|פריבורז:16|צ'קלה:16|צאלח:16|צחלה:16|ציצינו:16|ציקי:16|קאנאו:16|קאסייה:16|קוסטנטין:16|קלרט:16|קסאיי:16|קריסטופר:16|ראודור:16|ראינה:16|רובנס:16|רובר:16|רוד:16|רולנדו:16|רונאלד:16|רז'ין:16|רחילה:16|רחל-לאה:16|ריוה:16|ריסי:16|רכס:16|רפול:16|שאי:16|שאשיטו:16|שבת:16|שגה:16",
  "שגי:16|שולום:16|שי-שלמה:16|שייה:16|שימון:16|שיקו:16|שלבה:16|שמחו:16|שמעוני:16|שפיק:16|תגסת:16|אבוחי:15|אביבי:15|אבנית:15|אד:15|אדגה:15|אוביט:15|אולינה:15|אורגל:15|אורסיו:15|אזיז:15|אטנקוט:15|אטקילט:15|איינהו:15|אייתן:15|אילושה:15|אלגה:15|אלדמע:15|אלה-לי:15|אליושה:15|אליציה:15|אלמור:15|אלענה:15|אלרי:15|אמלקו:15|אנדראו:15|אנדריאס:15|אנזליקה:15|אנחלה:15|אנטואן:15|אניאלה:15|אסובלו:15|אסתר-מלכה:15|אציק:15|ארסטה:15|בטחה:15|ביזן:15|בינם:15|בירגיט:15|בלאינך:15|בנדיקט:15|ברוכי:15|ברייני:15|ברצ'קו:15",
  "בשן:15|ג'ולין:15|ג'ים:15|ג'נבייב:15|ג'קומו:15|גאשו:15|גברו:15|גוסטאבו:15|גוסיאן:15|גיאנה:15|גיוליה:15|גילאון:15|גינאדי:15|גינענדיל:15|גיסון:15|גלעדי:15|גמרה:15|גרדה:15|גרה:15|דאני:15|דבינה:15|דבלט:15|דוניז:15|דילבר:15|דמטרי:15|דמיד:15|דמלש:15|דסלן:15|דרלין:15|הונניאו:15|הזל:15|היידן:15|הליה:15|הרדוף:15|וונדים:15|וונדמו:15|וז'ה:15|ויין:15|וילן:15|ולידה:15|זוזט:15|זוכרה:15|זיינב:15|זימבול:15|זינט:15|זינש:15|זיק:15|זמד:15|זנטה:15|חבקוק:15|חוגי:15|חוטר:15|חופני:15|חזקאל:15|חיות:15|טגאו:15|טל-חיים:15",
  "טרקו:15|יאסמין:15|יהושע-שי:15|יוהאניס:15|יוזה:15|יוכבת:15|יזבלם:15|יחזקל:15|יטייש:15|יטנברש:15|יסף:15|יעוז:15|יראון:15|ירבבו:15|כורם:15|לארין:15|לדיסיה:15|לוזה:15|לורון:15|לי-מור:15|לנדה:15|מאדי:15|מאיו:15|מאלא:15|מאסטוול:15|מהראן:15|מוגוס:15|מונירה:15|מורז:15|מזגבו:15|מיר:15|מלפיה:15|מנדר:15|מסוד:15|מערבי:15|מקונט:15|מריאמי:15|משל:15|מתן-משה:15|נאהיד:15|נאיר:15|נגיסטה:15|נובל:15|נזלי:15|ניגיאר:15|נייג'ל:15|נילס:15|ניס:15|ניצוך:15|ניצחיה:15|נס-לי:15|נפאל:15|נץ:15|נקדימון:15|סאנה:15|סבינג':15",
  "סבליי:15|סופייה:15|סורלה:15|סטיוון:15|סילבאן:15|סיתונית:15|סלאווא:15|סלבטור:15|סלמלק:15|סלמנש:15|סנדקה:15|ססר:15|סרקלם:15|עדינו:15|עדריאל:15|עופרת:15|עזריקם:15|עין:15|עיניה:15|עלינא:15|עלמצהאיי:15|עמישדי:15|עציונה:15|פייט:15|פיליף:15|פיקרה:15|פלורידה:15|פלר:15|פנטאיה:15|פסל:15|פריהוט:15|פריסה:15|פרנז:15|פרנציסקה:15|פרשיד:15|צח-יצחק:15|ציורי:15|קוקו:15|קחבר:15|קלבה:15|קנדלה:15|רבית:15|רואנה:15|רודשל:15|רוזיט:15|רומיאו:15|רונילי:15|רוסליה:15|רחמים-רמי:15|ריאה:15|ריממה:15|רינאל:15|רישה:15|ריתה:15",
  "רניי:15|רשביל:15|שאשע:15|שבבאו:15|שהראם:15|שהריאר:15|שולים:15|שי-שמואל:15|שיבת:15|שימא:15|שיריאל:15|שלביה:15|שלינה:15|שלף:15|שמגר:15|שמעי:15|שמעיהו:15|תמור:15|תפארה:15|אביו:14|אביץ':14|אברך:14|אבשג:14|אגזאו:14|אגמית:14|אגר:14|אגרו:14|אדברד:14|אדיסלם:14|אדמס:14|אדראג'ו:14|אהרוני:14|אובל:14|אוגני:14|אור-דוד:14|אור-יוסף:14|אוראליה:14|אורגיל:14|אורפל:14|אושיר:14|אזאוונט:14|אחיאב:14|אחמד:14|אחסו:14|אטהון:14|אידר:14|איהו:14|אייאנאו:14|אינג'י:14|אינדיס:14|אינז:14|איקי:14|אירוין:14|אירסיל:14|אישי:14",
  "איתהאל:14|אלאי:14|אלהן:14|אלוינה:14|אליאט:14|אליזבתה:14|אלייאן:14|אלייז'ה:14|אלפטינה:14|אמבצ'או:14|אמלמאל:14|אנאאל:14|אנגאו:14|אנדלו:14|אנדריאנה:14|אניבל:14|אסטילה:14|אסנאקו:14|אסתרינה:14|אפרתה:14|ארבין:14|ארטמיי:14|ארסלן:14|ארקיהון:14|אש:14|אתי-אסתר:14|באייש:14|באנצ'יגזה:14|בוריסלבה:14|בז'נה:14|בזואייהו:14|ביאדגלין:14|ביאטריסה:14|ביזונש:14|ביל:14|בליהון:14|בנין:14|בראד:14|בריטו:14|ג'וג'ו:14|ג'וליטה:14|ג'ילבר:14|ג'מרה:14|ג'רמיה:14|גאנט:14|גבייאו:14|גבייהו:14|גדם:14|גדפאו:14|גוטע:14|גולה:14",
  "גונל:14|גוסטין:14|גטנת:14|גיונאי:14|גייא:14|גיליל:14|גנענדל:14|דארה:14|דארין:14|דדו:14|דורו:14|דורוטי:14|דורותה:14|דיוה:14|דיליארה:14|דמלאו:14|דנבולו:14|דנסה:14|דסאלן:14|דסאש:14|דרו:14|דריאל:14|האבטו:14|האימאנוט:14|היוות:14|הליין:14|הנא:14|וויאן:14|וולדה:14|וייצ'סלב:14|וייצמן:14|ז'וזה:14|ז'ולייטה:14|ז'ראר:14|זבלו:14|זינאש:14|זלי:14|זמינה:14|זממו:14|זרמה:14|חיאל:14|חים:14|חלידה:14|חליל:14|טאבע:14|טאטיינה:14|טג'ו:14|טגן:14|טגנייה:14|טוודרוס:14|טיבבו:14|טיגאב:14|טליא:14|טלמה:14|טמרט:14|טרוי:14",
  "טרם:14|יאבגני:14|יאור:14|יאלו:14|יאלמוורק:14|יבלו:14|יוחים:14|יוספי:14|יזאק:14|יטברק:14|ייגור:14|ירדאו:14|ישמבט:14|כרמלי:14|לבה:14|לואל:14|לורדנה:14|לוריאל:14|לי-נס:14|ליאד:14|ליאונורה:14|ליויו:14|ליטב:14|לייאן:14|ליידי:14|לייזה:14|ליעז:14|לקץ':14|מאייר:14|מאשי:14|מגנניה:14|מהדר:14|מוללין:14|מושאיל:14|מושקה:14|מזלטוב:14|מיחאי:14|מיטא:14|מילאי:14|מילדה:14|מינצא:14|מיק:14|מירצ'ה:14|מלאת:14|מלווין:14|מנדריה:14|מנון:14|מסגנו:14|מרבין:14|מרגה:14|מריים:14|נגט:14|נדינה:14|נוחם:14|ניגוסה:14|ניחה:14",
  "נינת:14|נירו:14|נמיר:14|נרלי:14|סאלח:14|סבירה:14|סולו:14|סולומיה:14|סוסאנה:14|סורה:14|סטיי:14|סיה:14|סיימור:14|סיירה:14|סילוה:14|סילויאן:14|סלנה:14|סמאיין:14|סמו:14|סמניש:14|סנאייט:14|ססילי:14|ספידה:14|ספניה:14|עדל:14|עדלי:14|עותניאל:14|עזה:14|עיבל:14|עלמנאו:14|עמיאלה:14|פבריציו:14|פדי:14|פטפט:14|פייביש:14|פלורן:14|פנואל:14|פקרו:14|פרומיט:14|פרלין:14|פרת:14|צ'אד:14|צ'אלאצ'או:14|צ'ומה:14|צגאנש:14|צגרדה:14|צחור:14|ציבי:14|ציסנה:14|קאמילה:14|קאסיה:14|קהלת:14|קוסטיה:14|קטלה:14|קלימנטי:14|קלמו:14",
  "קלריטה:14|קרה:14|קרלין:14|ראדו:14|ראובת:14|ראימונד:14|ראשון:14|רבבה:14|רבו:14|רדאי:14|רוזאנה:14|רוקי:14|רייחן:14|רייצה:14|רים:14|רישאר:14|רשלין:14|שארי:14|שומרי:14|שוריק:14|שחלה:14|שטערנה:14|שייאל:14|שיראן:14|שרת:14|תאיו:14|תינה:14|תרה:14|אבבש:13|אבטמו:13|אבילינה:13|אביק:13|אגור:13|אגט:13|אדאי:13|אדגו:13|אדואר:13|אדום:13|אדמסו:13|אודי-יהודה:13|אודת:13|אוטה:13|אוי:13|אור-רן:13|אורטלי:13|אוריאט:13|אורים:13|אחישי:13|אטאלו:13|אטללה:13|איבור:13|אייצ'ש:13|איליזיר:13|אינדירה:13|אל-נתן:13|אלאה:13",
  "אלבצ'או:13|אלזבט:13|אלמיהו:13|אלמנו:13|אלף:13|אמיד:13|אמירית:13|אמריק:13|אמרש:13|אנאניה:13|אנדלמאו:13|אניאו:13|אניאט:13|אנצ'ינאלו:13|אצילה:13|אקאלו:13|ארלי:13|ארנת:13|ארצ'יל:13|אשגריי:13|אשטיה:13|באזזו:13|באמנט:13|בבק:13|בגוסאו:13|בהנז:13|בוב:13|בוקי:13|ביזואייהו:13|בילו:13|בירקיה:13|בלומי:13|בלטץ:13|בן-דוד:13|בן-ישי:13|בנטיהון:13|בסמת:13|בראנדל:13|בריאה:13|ברינא:13|ברנארד:13|ברנר:13|ג'וזפינה:13|ג'וליין:13|ג'וסי:13|ג'ושע:13|ג'ילדה:13|ג'פרסון:13|ג'ררדו:13|גאבור:13|גאייה:13|גאלדי:13|גדיי:13",
  "גור-אריה:13|גיורג:13|גילון:13|גיסל:13|גלילי:13|גסטין:13|גרסי:13|גרשם:13|דאגלס:13|דבאס:13|דגניה:13|דגסאו:13|דומניק:13|דוריין:13|דייוי:13|דילאן:13|דילרה:13|דינקו:13|דינר:13|דנאי:13|דנקה:13|דעואל:13|דרבבאו:13|הדורם:13|הטר:13|היידה:13|הירוט:13|הירות:13|הערשי:13|הרלי:13|וואדים:13|וובאלם:13|ווין:13|וולנטינה:13|וולריה:13|ויואן:13|ויוויאן:13|ויטליי:13|וסילינה:13|ז'אקי:13|ז'וז'נה:13|ז'ורז':13|זאודיה:13|זאיס:13|זארי:13|זישא:13|זנאו:13|זניה:13|חבה:13|חולדה:13|חותם:13|חיימי:13|חלי-רחל:13|חסא:13|חפציה:13",
  "טבריו:13|טבת:13|טדילו:13|טווצ'או:13|טזבאו:13|טיגב:13|טייה:13|טייצ'או:13|טלאנש:13|טמירה:13|טריסטן:13|יאניקה:13|יאקי:13|יגב:13|יהואש:13|יהודי:13|יומטוב:13|יורדאנוס:13|יזב:13|יחאל:13|יטאיו:13|יירוס:13|ילגנש:13|ילטה:13|יליסיי:13|יענטל:13|יצחק-חי:13|יצחק-צח:13|יקר:13|ירומנש:13|כהן:13|כמיל:13|לבני:13|לוצ'יאן:13|לורונס:13|לייל:13|ליירה:13|ליסט:13|ליתאי:13|לקנש:13|לשה:13|מאבל:13|מאוריס:13|מאקה:13|מולואלם:13|מולונך:13|מוראן:13|מורדך:13|מטה:13|מטע:13|מי-יה:13|מייסי:13|מיירם:13|מיכאלי:13|מיניליק:13",
  "מיקיאס:13|מירז:13|מיריה:13|מירלא:13|מכאיל:13|מלורי:13|מליכה:13|מלשאו:13|מנדרה:13|מנש:13|מריאוס:13|מרכיאל:13|נבונה:13|נגינה:13|נגסטה:13|נוגזרי:13|נוויל:13|נוע:13|נטלייה:13|ניגאטו:13|ניו:13|ניחא:13|ניסיאל:13|ניתי:13|נמרד:13|נסיבה:13|נסיר:13|נרמין:13|סבאח:13|סברה:13|סגי:13|סודי:13|סוהיל:13|סווה:13|סונדרין:13|סידניי:13|סיוונה:13|סילווה:13|סילונה:13|סילנאט:13|סלבינה:13|סלמאן:13|סלסו:13|סמרוויט:13|סנז:13|ססקיה:13|סראנש:13|עבדיאל:13|עזית:13|עינאדיס:13|עינתי:13|פאטריק:13|פאיק:13|פאמלה:13|פטגה:13",
  "פרוויז:13|פרומעט:13|פריידון:13|צחר:13|צירלה:13|צלחה:13|צלי:13|צפורת:13|קאלקידן:13|קאסי:13|קדיסט:13|קידנו:13|קרסטינה:13|קתלין:13|רגים:13|רוגה:13|רוזיתה:13|רומאן:13|רון-אהרון:13|רוניתה:13|רועי-משה:13|רורי:13|רייצי:13|ריקי-רבקה:13|רמירו:13|רעננה:13|שאר:13|שבית:13|שבלת:13|שובלי:13|שיבא:13|שלב:13|שרית-שרה:13|תאודורה:13|תגית:13|תימנה:13|אבקלש:12|אבראש:12|אגנצ'ה:12|אדבה:12|אהוליאב:12|אהונים:12|אהלי:12|אוברי:12|אודלייה:12|אולכסנדר:12|אוראי:12|אורחיים:12|אוריט:12|אוריינה:12|אורנן:12|אזיק:12|אזנה:12",
  "אחיהו:12|אחימאיר:12|אטנפו:12|איבס:12|איגל:12|אידין:12|איטגב:12|אייאו:12|אייוי:12|אייטולין:12|איילת-השחר:12|איינורה:12|אייצ'ו:12|אילתה:12|אימרה:12|אימרן:12|אירון:12|אירמיה:12|איתנאל:12|אלאדה:12|אלאנה:12|אלהאם:12|אלווינה:12|אליאונור:12|אליחן:12|אליינה:12|אליני:12|אלינער:12|אליפז:12|אליקי:12|אלמיר:12|אלפרידה:12|אנאיט:12|אנגודיי:12|אנגליק:12|אניסה:12|אנל:12|אסראט:12|אקו:12|אקלילו:12|ארגאש:12|ארדן:12|ארי-אל:12|אשרף:12|אתלה:12|בהנם:12|בוסמת:12|ביורן:12|בירהנה:12|בירצ'יקו:12|בלייק:12|בנטה:12|בניל:12",
  "בריוחאי:12|בריט:12|ברייאן:12|ברנקה:12|ברקיה:12|ברתה:12|בת-יה:12|ג'ובאני:12|ג'וסיאן:12|ג'ופרי:12|ג'יזלה:12|ג'ינו:12|ג'קס:12|גאורגה:12|גדמו:12|גוזה:12|גוליו:12|גטנה:12|גיונל:12|גיטיל:12|גים:12|גינדה:12|גיסלן:12|גיצה:12|גירמאי:12|גיתה:12|גמי:12|גמיל:12|גרייסי:12|דאניו:12|דגם:12|דוד-חיים:12|דווד:12|דורם:12|דיאמנט:12|דיגו:12|דידה:12|דידייר:12|דייבי:12|דניאו:12|דניאל-חי:12|דסמונד:12|דרבאו:12|דרגן:12|דרית:12|הודה:12|הודי:12|היוואן:12|הילא:12|הילינה:12|הינס:12|הללה:12|הראלי:12|וואסיהון:12|וובלם:12",
  "ווגנש:12|וויין:12|וונסה:12|וורקית:12|ויוה:12|ויטליק:12|וירגיני:12|ולריו:12|ולריי:12|וסנה:12|ז'וז'ו:12|ז'ילה:12|זאכרי:12|זאנין:12|זואה:12|זוודה:12|זוודו:12|זולייחה:12|זורבי:12|זורן:12|זילפו:12|זכארי:12|זלאטע:12|זמדה:12|זקארי:12|חבטאמו:12|חבטם:12|חבטמו:12|חויאר:12|חומה:12|חיבו:12|חיבית:12|חיזקיהו:12|טאזבאו:12|טאקלו:12|טבבו:12|טג'טו:12|טגוודה:12|טהורה:12|טוליק:12|טזזאו:12|טיבה:12|טיילה:12|טילאנש:12|טירונך:12|טירוסאו:12|טסי:12|טספאנש:12|טעמה:12|טקואדה:12|טריינא:12|יאלטה:12|ידג:12|ידדיה:12|יוזף:12",
  "יוכית:12|יולית:12|יוסה:12|יזולדה:12|ילמוורק:12|ילתא:12|ימיקר:12|ימנו:12|יען:12|יעקב-חי:12|יעקובה:12|יקטירינה:12|ירוסאלם:12|ישומה:12|ישינט:12|ישיעהו:12|כלפון:12|לאוטרו:12|לב-ארי:12|לבלי:12|לדיה:12|לווטה:12|לוית:12|לוראנס:12|לוריטה:12|לי-רן:12|ליאלה:12|ליודמיל:12|ליזון:12|ליטה:12|לילא:12|ליריי:12|לקיה:12|לריאון:12|מאיס:12|מאלדה:12|מאמה:12|מאמוש:12|מאנדפרו:12|מאראט:12|מאריו:12|מאריק:12|מגדלינה:12|מדבר:12|מהדי:12|מוז'גאן:12|מולטה:12|מוצ'יט:12|מורטון:12|מורטז:12|מורייה:12|מוריסיו:12|מזל-מלי:12",
  "מזנטו:12|מידר:12|מייב:12|מינדלה:12|מיניבל:12|מינלה:12|מיקולה:12|מכסים:12|מלין:12|מלכה-מלי:12|מלסץ':12|מנליק:12|מעלה:12|מריזה:12|מרילן:12|מרנה:12|מרנינה:12|מרקס:12|נביא:12|נביאל:12|נהוראי-מאיר:12|נואמי:12|נורבר:12|נחמה-דינה:12|נינא:12|ניקולוז:12|נללי:12|נס-יה:12|נתיה:12|סאל:12|סאסיא:12|סבטוסלב:12|סגדה:12|סדיק:12|סוומהון:12|סיביו:12|סינטייהו:12|סינידו:12|סירנש:12|סלאמלק:12|סלסטה:12|סמאצ'או:12|סנטאיהו:12|סת':12|עדלה:12|עוזית:12|עיינאדיס:12|עירין:12|עמבר:12|עמדי:12|עפרת:12|פאביו:12|פהימה:12|פטה:12",
  "פיאונה:12|פינא:12|פלורנטינה:12|פלקץ':12|פניני:12|פקדה:12|פקרטה:12|פרדס:12|פרוזה:12|פרימי:12|פרימעט:12|פרלט:12|פרשתה:12|צ'אלה:12|צ'לאצ'או:12|צארלס:12|צגיה:12|צדיקה:12|צופן:12|ציירדה:12|ציציליה:12|צקולה:12|קאסאהון:12|קבין:12|קוליה:12|קורש:12|קימי:12|קלוטילד:12|קליף:12|קמחית:12|קמר:12|קמראן:12|קנובש:12|קניאל:12|קריסטינ:12|ראיי:12|רביל:12|רבשי:12|רוחל:12|רוסיקו:12|רוסלה:12|רזין:12|רחל-חיה:12|רחל-חלי:12|רחמון:12|רטמיר:12|ריבקי:12|רייל:12|רסטיסלב:12|רקלה:12|רשמי:12|שאנאל:12|שארה:12|שוניה:12|שחנז:12",
  "שייבה:12|שיקה:12|שיר-ציון:12|שירטל:12|שלגיה:12|שלי-רחל:12|שלמה-חיים:12|שלמו:12|שמואל-שי:12|שנדה:12|שרלה:12|שרלו:12|תלחום:12|תלמן:12|אבוהיי:11|אביאלי:11|אביב-אברהם:11|אביים:11|אביש:11|אבית:11|אברהם-יצחק:11|אגנניו:11|אדבבאי:11|אדיה:11|אדיסאלם:11|אדלוויט:11|אדנקו:11|אהב:11|אהוב:11|אובנש:11|אודייה:11|אווקץ':11|אוז'ני:11|אוזי:11|אוליב:11|אוליביי:11|אומברטו:11|אור-ישראל:11|אוראם:11|אורי-דוד:11|אוריליה:11|אזבלה:11|איאלנש:11|איבטור:11|אידמית:11|איונה:11|איזדור:11|איזדורה:11|איזל:11|איטו:11|איירוסלם:11",
  "איסידורו:11|איראדה:11|אירם:11|איתה:11|אלאנור:11|אלבאצ'או:11|אלביס:11|אלונורה:11|אליהו-חי:11|אליזבת':11|אלייזה:11|אליצפן:11|אלסבט:11|אלצפן:11|אמאוואייש:11|אמארץ:11|אמנועל:11|אמריקה:11|אנאבלה:11|אנדואלם:11|אנהל:11|אניש:11|אנשיל:11|אסל:11|אסמארה:11|אפרי:11|ארזית:11|ארסטו:11|ארקה:11|אשאגריה:11|אשתה:11|אתנה:11|באייה:11|בדריה:11|בוגדנה:11|בומה:11|בוניה:11|בזה:11|בזטו:11|ביוך:11|ביירון:11|בינים:11|בירהאן:11|בירוק:11|בלאן:11|בן-חור:11|בן-חיים:11|בנאור:11|בנחמין:11|בנצ'יאמלק:11|בנצ'מלק:11|בער:11|ברד:11",
  "ברטוקאן:11|ברטרנד:11|ברכיהו:11|ברכת:11|ברניקה:11|בשה:11|בתחן:11|ג'גנאו:11|ג'ובנה:11|ג'וזט:11|ג'רולד:11|גאורגיי:11|גאנין:11|גבריאלי:11|גוזט:11|גוזל:11|גורג'ט:11|גיגי:11|גיולנז:11|גיזי:11|גילעם:11|גמלט:11|גנת:11|גריי:11|גרסילה:11|דאור:11|דאן:11|דאניאל:11|דגמר:11|דוברה:11|דודאית:11|דוריתה:11|דוריתי:11|דייאן:11|דיליה:11|דימיטר:11|דירס:11|דנקאו:11|דפנית:11|דרייזל:11|הבתם:11|הובר:11|היימן:11|הימנות:11|הלרי:11|הענה:11|הענטשע:11|הערשל:11|הרב:11|הרדי:11|ווארן:11|וולדיסלב:11|וונדם:11|וורוניקה:11|ויה:11",
  "ויטור:11|ויני:11|וירוניק:11|ולריאן:11|ולריק:11|ורדין:11|ז'וזף:11|זאורי:11|זולייחו:11|זולפה:11|זחר:11|זיזט:11|זילברט:11|זישה:11|חוליאנה:11|חור:11|חיא:11|חיבת:11|חיזקיה:11|חינית:11|חכם:11|חליפה:11|חמיד:11|טאריקו:11|טבי:11|טגיטו:11|טגנייץ:11|טודור:11|טוואצ'או:11|טורונז':11|טיזאזו:11|טייקו:11|טינו:11|טירונגו:11|טמרטה:11|טמש:11|טקטאי:11|טרואלם:11|טרועלם:11|טשה:11|יאב:11|יאנקל:11|יאשיה:11|יבדו:11|יהונה:11|יהנאו:11|יואבי:11|יואח:11|יולינה:11|יוקרת:11|יזאבנש:11|יזק:11|יזרעאלה:11|יחיעד:11|ילגה:11|יליה:11",
  "ימסרץ':11|יסאי:11|יענה:11|יענטה:11|יעקובי:11|יצחק-חיים:11|יקוטיאל:11|ירוסלם:11|ירזי:11|ישיב:11|לאקאו:11|לויסה:11|לומיניצה:11|לוסיו:11|לי-חי:11|לי-רז:11|ליוואי:11|ליטלי:11|לינויה:11|ליסנדרו:11|לישן:11|לקסי:11|מאורין:11|מאיסה:11|מאליה:11|מאנאסיב:11|מגיב:11|מולאלין:11|מולאן:11|מולת:11|מוקטה:11|מושון:11|מזלוט:11|מטיס:11|מיגאל:11|מייפל:11|מיכאלו:11|מיכול:11|מיצי:11|מיקא:11|מכבית:11|מלאיה:11|מלחזי:11|מליסאו:11|מלישאו:11|מנאסב:11|מנגאו:11|מנוצ'ר:11|מנטגבו:11|מנטה:11|מסאפינט:11|מענדי:11|מקסימו:11|מקר:11",
  "מרג'י:11|מרגאריטה:11|מרחב:11|מריאון:11|מריאם:11|מריאשה:11|מרן:11|מרנין:11|מרקי:11|משה-חיים:11|מתיס:11|נאידה:11|נאיל:11|נביל:11|נגוסיה:11|נהיר:11|נזחנום:11|נזירה:11|ניאה:11|ניגוס:11|נערן:11|נצחון:11|נרינה:11|נשגב:11|סאבה:11|סאבי:11|סאונט:11|סבינדז':11|סגד:11|סדה:11|סוואנה:11|סוליי:11|סיגלה:11|סיגליה:11|סיטי:11|סינקה:11|סלומי:11|סמבל:11|סמיה:11|סמינה:11|סמני:11|סמצ'או:11|סנורה:11|ססיה:11|סריל:11|עדיטל:11|עיינת:11|עימדי:11|עלה:11|עלווה:11|עמי-חי:11|עמישי:11|ענבה:11|ערנית:11|פג'מן:11|פולג:11|פיא:11",
  "פיאם:11|פיטפטה:11|פייערל:11|פיניקס:11|פלגיה:11|פלישה:11|פניר:11|פסהה:11|פסחה:11|פעשה:11|פעשי:11|פרהאד:11|פרווין:11|פרוונה:11|פרוך:11|פרונסין:11|פרט:11|פרס:11|צ'קלו:11|ציריל:11|צפית:11|צפרית:11|קאיו:11|קאילה:11|קדמה:11|קונרד:11|קידסט:11|קימם:11|קינגה:11|קלאוס:11|קמין:11|קנדו:11|קסאומר:11|קריינה:11|קרייסיל:11|רבקה-ריקי:11|רבשן:11|רג'יס:11|רוגל:11|רודיק:11|רולף:11|רומם:11|רון-לי:11|רוניתי:11|רופת:11|רחומה:11|ריאו:11|ריווה:11|ריילה:11|ריקארדו:11|רישארד:11|רמי-רחמים:11|רנאט:11|רנדה:11|רעלא:11|שאדי:11",
  "שארלוט:11|שביב:11|שהב:11|שוע:11|שי-משה:11|שימה:11|שנטי:11|שפיקה:11|שפרית:11|שקדי:11|שרה-רבקה:11|תהלליה:11|תר:11|תשגר:11|אאורל:10|אאורליה:10|אבאינך:10|אבבצ':10|אבג'ו:10|אבטם:10|אביינך:10|אבני:10|אברהם-חי:10|אבריאלה:10|אבררו:10|אגמון:10|אגרי:10|אדונה:10|אדיאל:10|אדילה:10|אדלאידה:10|אדראג'או:10|אהרון-רון:10|אוגו:10|אוגניוש:10|אודה-ליה:10|אוזיאס:10|אויטה:10|אולריקה:10|אוסיפ:10|אור-יצחק:10|אור-מאיר:10|אור-ציון:10|אוראלה:10|אורילי:10|אוריעד:10|אורת:10|אזאונט:10|אחדות:10|אחירם:10|אטלי:10|איגט:10",
  "איגנציו:10|אייברי:10|אייגון:10|אייהוש:10|אייו:10|אייל-אליהו:10|אייק:10|אילת-השחר:10|אינייאו:10|איניס:10|אינת:10|איסיאס:10|איצק:10|איתל:10|אל-רועי:10|אלג:10|אלהודי:10|אלירן-אליהו:10|אלנדב:10|אלסיו:10|אלעד-יעקב:10|אלפ:10|אלשנדרה:10|אמלין:10|אמרם:10|אנהי:10|אנוצה:10|אנייאו:10|אניסים:10|אסמירלדה:10|אסנאקאו:10|אסקיבה:10|אסרט:10|אסתר-הדסה:10|אסתרי:10|אקמן:10|אקקי:10|ארווה:10|אריאל-דוד:10|אריעד:10|ארנלה:10|אתליה:10|בבני:10|בבת:10|בהיה:10|בהנאז:10|בונצי:10|ביביאנה:10|ביטריס:10|בינו:10|בלו:10|בנדטה:10",
  "בנים:10|בנימין-בן:10|בנלי:10|בנצ'אמלק:10|בר-חיים:10|ברורית:10|ברינדי:10|ברנד:10|בשורה:10|בתואל:10|ג'אני:10|ג'ואקים:10|ג'ליאן:10|ג'סלין:10|גאווין:10|גאריק:10|גדיף:10|גואדו:10|גוג'אם:10|גודאדאו:10|גוסה:10|גורג'י:10|גושו:10|גזצ'או:10|גיזאו:10|גיזאט:10|גמשיד:10|גנטה:10|גרט:10|גרטי:10|גריס:10|גרצן:10|דאון:10|דאליה:10|דגלס:10|דוד-מאיר:10|דוד-משה:10|דולית:10|דור-דוד:10|דורונה:10|דוריקה:10|דטו:10|דלפינה:10|דנדן:10|דניאל-חיים:10|דניקה:10|דרלי:10|הבטיה:10|הבל:10|הדראל:10|הוואן:10|הומן:10|היולי:10",
  "היינריך:10|הינון:10|היצל:10|הל:10|הנדיל:10|הנריט:10|הערש:10|ואל:10|וואסה:10|ווביטו:10|וודג':10|וויטלי:10|וונדימו:10|וורקעלם:10|וינדי:10|ויסריון:10|ויקטריה:10|וירג'ני:10|וירנה:10|ולדיסלאב:10|ונימין:10|ורנה:10|ז'והנה:10|ז'ילברט:10|זוודיה:10|זוולו:10|זולייכה:10|זיגמונט:10|זיון:10|זיזה:10|זכות:10|זלטי:10|זמם:10|זמתו:10|זקלינה:10|חביבית:10|חגיא:10|חוויאר:10|חוחית:10|חטירה:10|חיווט:10|חיים-חי:10|חיים-יצחק:10|חילה:10|חיסיבו:10|חירם:10|חן-חיים:10|חנוק:10|חני-חנה:10|חסדיה:10|חשמונאי:10|טאיר:10|טגנטה:10",
  "טוראן:10|טיזאלו:10|טיזזו:10|טיירון:10|טימופי:10|טירועלם:10|טמה:10|טספאיה:10|טספייה:10|טפחה:10|טרינגו:10|יאקטרינה:10|יארד:10|יארי:10|יבגנייה:10|יגאלה:10|יגנה:10|ידעאל:10|יהבי:10|יהוד:10|יהודה-אודי:10|יהויקים:10|יוחנס:10|יוטב:10|יולונד:10|יולנה:10|יוקרה:10|יוראל:10|יושי:10|יטאיאו:10|ייטאיש:10|יימר:10|יישיוורק:10|ימסראץ':10|ינקה:10|יעל-שרה:10|יעקבי:10|יעקו:10|יפרם:10|יקויה:10|ירנין:10|ישאמבת:10|ישראל-חי:10|כמונה:10|לודוביקה:10|לודוויג:10|לודיבין:10|לויאל:10|לוניה:10|לי-פז:10|ליזית:10|לייאם:10",
  "לייביש:10|לילינה:10|ליסי:10|לליאן:10|לנרד:10|לקצ'או:10|מאור-מאיר:10|מאט:10|מאיר-ישראל:10|מאסטואל:10|מאקס:10|מאריאל:10|מדן:10|מהשיד:10|מוישה:10|מולוורק:10|מופת:10|מורה:10|מוריציו:10|מחמד:10|מטיה:10|מיגיר:10|מיו:10|מיטר:10|מיימון:10|מילינה:10|מינדיל:10|מירי-מרים:10|מירתה:10|מלבין:10|מלי-מזל:10|מלי-מלכה:10|מליטה:10|מלכו:10|מלס:10|ממיי:10|מנחים:10|מנטאמר:10|מניסן:10|מסנבט:10|מסנש:10|מפרת:10|מקוולה:10|מראב:10|מריאו:10|מריאט:10|מרילי:10|מרים-מירי:10|מריצה:10|מרצ'ל:10|מרת:10|מתקה:10|מתקו:10|נאג'י:10",
  "נאטליה:10|נאלה:10|נאנו:10|נברטו:10|נג'י:10|נהל:10|נחי:10|ניגל:10|ניוסיה:10|נייה:10|נילאי:10|נימי:10|נימרה:10|נירון:10|נצ'יט:10|נראל:10|נתנאלי:10|נתניהו:10|סאמואל:10|סאמראוויט:10|סביונית:10|סבינץ':10|סברי:10|סולומן:10|סולמון:10|סולן:10|סונדרה:10|סוסון:10|סוראפל:10|סוריקה:10|סטימיו:10|סטסי:10|סטסיה:10|סילאן:10|סילבין:10|סילוויה:10|סימיין:10|סלוין:10|סליאל:10|סלמווית:10|סמאן:10|סמה:10|סמויל:10|סמיך:10|סנדרינה:10|ספינאו:10|ספרה:10|סרי:10|סריה:10|סרנש:10|עאדל:10|עאישה:10|עזריהו:10|עליון:10|עליתה:10",
  "עמיעז:10|ענהיה:10|עניה:10|ענת-חנה:10|פארידה:10|פדריקה:10|פוליא:10|פופי:10|פורן:10|פיטפט:10|פיקו:10|פלוריאנה:10|פליסיטי:10|פנלופה:10|פרדזי:10|פרזי:10|פרידריקה:10|פרנגיס:10|צ'רו:10|צ'רני:10|צאלון:10|צגאיה:10|צהאינש:10|צופייה:10|צפיר:10|קדיה:10|קודי:10|קונור:10|קטורת:10|קליב:10|קלריה:10|קלרינה:10|קמונה:10|קמם:10|קסאייה:10|קרניאל:10|ראה:10|רב:10|רדאט:10|רובידה:10|רוחמי:10|רוטה:10|רולנדי:10|רוקו:10|ריבא:10|ריזיל:10|ריילא:10|רייסי:10|רילי:10|רינו:10|רישל:10|רצי:10|שאיה:10|שבנם:10|שהרוק:10|שומין:10",
  "שטפן:10|שייע:10|שיע:10|שירו:10|שלוו:10|שלמון:10|שקופה:10|שרולי:10|שרוליק:10|שרלט:10|שרמיין:10|ששונה:10|תגסט:10|תימרה:10|תליה:10|תמורז:10|תספאי:10|תקומה:10|תשומה:10|אבאו:9|אבאיינך:9|אבוהי:9|אבי-אל:9|אביביה:9|אביגיא:9|אבין:9|אבקיילש:9|אבר:9|אברהט:9|אברהם-יעקב:9|אבשי:9|אגנהו:9|אדויג:9|אדמונדו:9|אדריאנו:9|אדריה:9|אהרן-רוני:9|אואן:9|אוגוסטו:9|אודהיה:9|אווטש:9|אויגן:9|אוליסיה:9|אוסאן:9|אור-משה:9|אור-פז:9|אורי-יעקב:9|אורנתן:9|אורציון:9|אזד:9|אזיזה:9|אזמרלדה:9|אזנש:9|אחאי:9|אחז:9|איבה:9|איזיאסלב:9",
  "אייטנאו:9|איימרו:9|אילובו:9|אילזה:9|איליהו:9|אילקה:9|אימן:9|אינו:9|אינוקנטי:9|איסטם:9|איסקו:9|איפרוד:9|איריסי:9|אל-ארי:9|אלברטה:9|אלגרין:9|אלהי:9|אלהיי:9|אלזביטה:9|אלייסף:9|אלינוע:9|אליעזרה:9|אליקיר:9|אמאוואיש:9|אמאי:9|אמדאו:9|אמה-לי:9|אמורי:9|אמיטל:9|אמיר-מאיר:9|אמרן:9|אנדור:9|אנדז'לה:9|אנדיהנאו:9|אנולה:9|אנושקה:9|אנזורי:9|אנטיה:9|אניוטה:9|אנייאט:9|אנסטסייה:9|אנפיסה:9|אנצ'ינלו:9|אנתנש:9|אסגוזה:9|אסטה:9|אסלף:9|אסנה:9|אסנקצ':9|אספרנס:9|אסקל:9|אסתר-חנה:9|אראגאו:9|ארוס:9|ארמייס:9|ארמינה:9|אשגרי:9",
  "אשדת:9|באיו:9|באמנת:9|בבאי:9|בהנאם:9|בו:9|בוגלה:9|בולור:9|בורכו:9|בטוש:9|ביג'אן:9|ביזאן:9|ביילין:9|ביקה:9|בכטיאר:9|בלייר:9|במבי:9|בן-יוסף:9|בן-ראובן:9|בנג'י:9|בנדטו:9|בניים:9|בנימינו:9|בנסון:9|בנצ'אלם:9|בראון:9|ברזיט:9|בריגט:9|בריטה:9|ברין:9|בריש:9|ברכתיה:9|ג'אורג':9|ג'אז:9|ג'אנל:9|ג'והאנה:9|ג'וליאנו:9|ג'מיל:9|ג'ראלד:9|ג'שוע:9|גאורגינה:9|גאניס:9|גבירה:9|גולייטה:9|גומג'ו:9|גזאט:9|גיולי:9|גיולרה:9|גיזאצ'ו:9|גיזה:9|גיימי:9|גילאל:9|גילו:9|גיפרי:9|גלעדה:9|גנרי:9|גרזינה:9|גריגור:9|גריגוריי:9|דאשה:9",
  "דבקה:9|דבריה:9|דגסו:9|דואן:9|דוברו:9|דודה:9|דווי:9|דורותיה:9|דורטה:9|דז'ולטה:9|דז'וליאטה:9|דז'ורה:9|דידו:9|דינאי:9|דניאל-דוד:9|דנקו:9|דסטין:9|דרון:9|האבטה:9|הגרה:9|הטי:9|היוון:9|הינדע:9|הנוך:9|הנריקו:9|הענדי:9|הר:9|הריאל:9|הרמוני:9|הרמלה:9|ואז'ה:9|ודאט:9|וובית:9|וובנך:9|וובסירה:9|וודנש:9|וולה:9|ווניו:9|ווסיה:9|וורקאי:9|ויטולד:9|ויטי:9|וילים:9|וינרה:9|ויציסלב:9|ויקטור-חיים:9|וירחיניה:9|ולארי:9|ולדימור:9|ולדיק:9|ונציה:9|ורטן:9|ז'ולט:9|ז'וליאט:9|ז'וליאנה:9|ז'יסלן:9|ז'רר:9|זאכי:9|זולה:9|זוליכה:9",
  "זוסמן:9|זורינה:9|זורית:9|זנאנש:9|זנבץ':9|זנבש:9|זעירה:9|זקוי:9|זרטהון:9|חבטאם:9|חבי:9|חווי:9|חוסני:9|חורגה:9|חזנה:9|חי-חיים:9|חיינה:9|חילי:9|חינקה:9|חלום:9|חלן:9|חמה:9|חנה-אנט:9|חנלי:9|חרמיאס:9|טאלצא:9|טביין:9|טגנייץ':9|טדפלץ':9|טוביהו:9|טולה:9|טופיג:9|טזאנו:9|טטקו:9|טיהונה:9|טימורז:9|טירואיינט:9|טירוסו:9|טירסו:9|טלאהון:9|טלין:9|טלינה:9|טנגיס:9|טניא:9|טרן:9|טשאלה:9|יאושיהו:9|יאלטו:9|ידאל:9|יהונתן-דוד:9|יוגין:9|יודיף:9|יודל:9|יוסופ:9|יוסף-דוד:9|יועזר:9|יורב:9|יזבאלם:9|יינית:9|ילקאל:9|ימנוש:9",
  "ינאטפנטה:9|ינאית:9|יניב-משה:9|ינסו:9|יסראש:9|יצחק-מאיר:9|ירבעלם:9|ישהרג:9|ישוע:9|ישמו:9|ישע:9|יתברק:9|כאלב:9|כלי:9|כלילת:9|כליף:9|כתריאלה:9|לאוזה:9|לאונאל:9|לאוקדיה:9|לאילה:9|לאקאצ'ו:9|לבבית:9|לדן:9|לודביק:9|לונדה:9|לוצינה:9|לורנץ:9|לורנצו:9|ליאנדרו:9|ליזיאן:9|לייו:9|לייף:9|לינו:9|לינל:9|למאי:9|לנינה:9|מאירם:9|מארטה:9|מאריאנה:9|מאשע:9|מגדולנה:9|מדיקו:9|מואב:9|מולגטה:9|מולוסאו:9|מונדי:9|מונטנה:9|מוסטפא:9|מורייל:9|מחבובה:9|מי-אל:9|מייטה:9|מיציסלב:9|מירב-מרים:9|מירייל:9|מיריל:9|מישאלה:9|מלאך:9",
  "מלאניה:9|מלדו:9|מלכיאלה:9|מלקום:9|מנוחה-רחל:9|מנטגווש:9|מנטסנוט:9|מניליק:9|מניני:9|מענדיל:9|מקסמיליאן:9|מרגליטה:9|מריבל:9|מרילה:9|מרינלה:9|משא:9|משה-מוריס:9|מתאוס:9|מתיקו:9|מתיתיה:9|מתן-דוד:9|נאטאלי:9|נבית:9|נגין:9|נוקד:9|נזיליה:9|ניבית:9|ניגאר:9|ניסיי:9|ניסנה:9|נללה:9|נמיג:9|נקטר:9|נתנלי:9|סבינז':9|סולטן:9|סולימאן:9|סולין:9|סורפל:9|סחף:9|סטו:9|סטותאו:9|סטיון:9|סטפנו:9|סיבה:9|סיונית:9|סיילום:9|סילבר:9|סימאצ'ו:9|סימה-שמחה:9|סימנש:9|סימצ'או:9|סלבנה:9|סמנאו:9|סמנת'ה:9|סמראוויט:9|סנטאייהו:9|סנטו:9",
  "סנטייהו:9|ספורו:9|סרדר:9|סרז:9|סרקה:9|עבר:9|עדיי:9|עדני:9|עזיתה:9|עינאל:9|עירם:9|עלין:9|עליסיה:9|עמית-דוד:9|ערפה:9|עתיד:9|עתרה:9|פאיג:9|פאר-לי:9|פאשה:9|פבי:9|פוליט:9|פטפטיה:9|פידן:9|פיטגה:9|פיית:9|פימן:9|פיניה:9|פיפי:9|פיקר:9|פיקראדיס:9|פירוז:9|פלוריקה:9|פנית:9|פנתהון:9|פראמרז:9|פראן:9|פרדג'י:9|פרה:9|פרוים:9|פרונה:9|פרזאד:9|פרנגיז:9|פרנציסק:9|פרנצסקה:9|פרסיאדה:9|צ'רה:9|צ'רי:9|צביאלה:9|צגאו:9|צדי:9|צהיינך:9|ציגרדה:9|ציוני:9|ציפור:9|קברת:9|קונסטנס:9|קיה:9|קיילב:9|קיים:9|קיין:9|קילי:9|קיליאן:9",
  "קימחית:9|קירובל:9|קמוס:9|קמלה:9|קמע:9|קנן:9|קסאהון:9|קסאנש:9|קסי:9|ראמי:9|ראנה:9|ראנו:9|ראשה:9|רג'י:9|רוגו:9|רוזיה:9|רוזל:9|רועי-יעקב:9|רועי-יצחק:9|רוקסאן:9|רזיטה:9|רחל-לי:9|ריחנה:9|רירי:9|רם-רחמים:9|רמילה:9|רנא:9|רפאל-חי:9|רפאל-רפי:9|רשבי:9|שאול-שי:9|שבותיה:9|שואנש:9|שוויה:9|שוחרט:9|שחלו:9|שטה:9|שי-יהושע:9|שי-ישראל:9|שיבבאו:9|שילהב:9|שלוית:9|שלים:9|שמאור:9|שמבל:9|שמים:9|שרליז:9|ששיה:9|תורה:9|תינוק:9|תיפארת:9|תשורה:9|תשרי:9|אאורה:8|אבי-רם:8|אבידב:8|אביעד-אברהם:8|אביעז:8|אבישב:8|אבנרי:8",
  "אברהם-מרדכי:8|אבשה:8|אגנייהו:8|אגריטו:8|אגריי:8|אגרנך:8|אדבין:8|אדסה:8|אדרגאו:8|אהליבה:8|אובידיו:8|אודלה:8|אוהלה:8|אויה:8|אולימפיה:8|אולק:8|אונרי:8|אופר:8|אורידה:8|אוריתה:8|אורן-אברהם:8|אורן-אהרון:8|אזוונט:8|אזזאו:8|אזי:8|אזלו:8|אזליה:8|אחייה:8|אחיעז:8|איברי:8|איוש:8|איזנה:8|אייטן:8|איינוו:8|איינעלם:8|איישה:8|אילדר:8|איליס:8|אילניה:8|אילת-חן:8|אימבת:8|אינאט:8|אינדאלאו:8|איסטיר:8|איסקנדר:8|איסתם:8|אירג:8|אירוסלם:8|איריק:8|אירס:8|איתי-חיים:8|אלאצ'או:8|אלזי:8|אלי-אור:8|אליאנא:8|אליהו-אלי:8|אליים:8",
  "אליישיב:8|אלינדב:8|אליקס:8|אלכסנדה:8|אלכסנדריה:8|אלפיה:8|אלפץ':8|אלצ'או:8|אלקסנדרו:8|אלריי:8|אלת:8|אמאווה:8|אמביט:8|אמבל:8|אמוודיש:8|אמי-לי:8|אמיחי:8|אמירי:8|אן-מרי:8|אנאיד:8|אנאסטסיה:8|אנגו:8|אנגוואץ':8|אנדזי:8|אנטהון:8|אנטוליי:8|אניאס:8|אניד:8|אנמאו:8|אנמוט:8|אנמרי:8|אננא:8|אנסה:8|אנקואיה:8|אסאיל:8|אסה:8|אסטפניה:8|אסטרה:8|אסמרץ':8|אסנקץ':8|אסנתי:8|אסף-חיים:8|אסצ'ילו:8|אסרסץ:8|אסרסש:8|אסתה:8|אצ'נף:8|ארגוייה:8|ארדון:8|ארדשיר:8|ארושה:8|ארזי:8|ארטבו:8|ארטום:8|ארי-דוד:8|אריה-יהודה:8|אריסטה:8|אשתר:8",
  "אתטגב:8|אתן:8|באבק:8|באנצ'אלם:8|באנצ'גיזה:8|בבט:8|בגין:8|בטריס:8|ביז'ן:8|ביטי:8|ביילע:8|בינא:8|ביקל:8|בכמל:8|בלטש:8|בלפור:8|בן-שלום:8|בנואה:8|בניטו:8|בנעד:8|בס:8|בסיקי:8|בערי:8|בר-יוסף:8|בראנא:8|ברבי:8|ברהם:8|ברון:8|ברוניקה:8|ברזילי:8|ברכני:8|ברלב:8|ברם:8|ברנע:8|ברנש:8|ברצקו:8|בת-שחר:8|בתלהם:8|ג'וליוס:8|ג'ורג'ה:8|ג'ורג'ו:8|ג'ייס:8|ג'לברט:8|ג'מיליה:8|ג'נפר:8|ג'ראד:8|ג'רוד:8|גאיאנה:8|גארט:8|גדמנש:8|גדעונה:8|גואי:8|גודאיי:8|גוהנה:8|גוהרה:8|גוידו:8|גוייס:8|גולט:8|גולנז:8|גולנר:8|גולצ'חרה:8|גונדריט:8",
  "גוסף:8|גורדנה:8|גזאו:8|גטסאו:8|גיינה:8|גינו:8|גירום:8|גלדה:8|גלין:8|גננדיל:8|גסון:8|גפני:8|גרהרד:8|גרטרודה:8|גרמין:8|דאיה:8|דבס:8|דג'טנו:8|דז'מילה:8|די:8|דיב:8|דיבון:8|דיון:8|דייה:8|דניאל-יוסף:8|דניזי:8|דסאלי:8|דסאליי:8|דריוס:8|דריק:8|דרל:8|דרעזל:8|דרפון:8|האילו:8|הדרית:8|הודיא:8|הולואגריש:8|הוננאו:8|הורציו:8|הילה-רחל:8|היליה:8|הילנה:8|המיד:8|הניק:8|הנית:8|הענטשי:8|הרלד:8|וואניו:8|וובאלו:8|ווביה:8|וובלו:8|ווגאי:8|וויקטור:8|וורקי:8|וחיד:8|ויאוריקה:8|ויאציסלב:8|ולדילן:8|וסינה:8|ורג'יני:8|ורן:8",
  "ז'וזט:8|ז'ול:8|ז'ילבר:8|ז'לה:8|ז'רמן:8|זאודי:8|זאודיתו:8|זאזא:8|זבלון:8|זואיה:8|זואלו:8|זוהרת:8|זוואלו:8|זוזף:8|זוזפין:8|זוחרה:8|זולייכו:8|זולמה:8|זופאן:8|זוראב:8|זיויה:8|זיידא:8|זכריני:8|זלה:8|זמירית:8|זנאידה:8|זפרי:8|זרפיה:8|חביר:8|חבסי:8|חגיתי:8|חגלה:8|חואתו:8|חומור:8|חונא:8|חונן:8|חטונה:8|חיים-מאיר:8|חיענא:8|חנה-לאה:8|חנו:8|חשא:8|טאנגוט:8|טגאי:8|טגניו:8|טגנץ':8|טובע:8|טטי:8|טיאן:8|טיגט:8|טיגראן:8|טילנש:8|טיקיקיל:8|טירואינט:8|טלל:8|טלשוורק:8|טספאו:8|טסרה:8|טרקיי:8|טשארנע:8|יאנטה:8|יבדה:8",
  "יבנה:8|יהאלם:8|יהודה-אריה:8|יובל-יוסף:8|יובל-יעקב:8|יודה:8|יוה:8|יונאל:8|יוניס:8|יוסיאל:8|יוסף-יוסי:8|יוספין:8|יופי:8|יוקה:8|יוקו:8|יורגה:8|יז'י:8|יזנו:8|יחל:8|יטובה:8|יטלא:8|יין:8|ילם:8|ילפין:8|ינוורק:8|ינון-אליה:8|יניטה:8|ינקי:8|יעל-חיה:8|יעלם:8|יענקיל:8|יעקב-יניב:8|יעקב-מאיר:8|יצהל:8|ירוני:8|ירחמאל:8|ירי:8|ירמה:8|ירן:8|ישינך:8|ישיעה:8|ישראל-יעקב:8|כורוש:8|כמיסה:8|כמליה:8|כרים:8|לאי:8|לארן:8|לבאן:8|לביאל:8|לבית:8|לג'אלם:8|לדי:8|לה:8|לואיק:8|לואר:8|לוינה:8|לוסינה:8|לוצי:8|לורליי:8|לי-בר:8",
  "ליאונאל:8|ליאני:8|ליהא:8|לייקה:8|לימורי:8|לינאי:8|ליסבט:8|ליצ'י:8|ללין:8|למואל:8|למי:8|לנורה:8|מאבה:8|מאורציו:8|מאיר-מאור:8|מאירית:8|מאלאני:8|מאריי:8|מגב:8|מהרדאד:8|מוזלי:8|מורטזה:8|מושיח:8|מחמוד:8|מטקה:8|מייטי:8|מיכל-אסתר:8|מיכל-רחל:8|מילדרד:8|מילת:8|מינטאמיר:8|מינטסנוט:8|מיני:8|מירחי:8|מירקו:8|מירקוז:8|מכיר:8|מלכז:8|מלכזי:8|מלכים:8|מלסו:8|ממרי:8|מנבר:8|מנגיסטה:8|מנוצ'הר:8|מנזול:8|מנטסנות:8|מניז'ה:8|מנלה:8|מנתמר:8|מסגנוו:8|מסטיסלב:8|מסקר:8|מעיין-חיים:8|מערא:8|מקוואננט:8|מקי:8|מרג'רי:8|מרגול:8",
  "מרגי:8|מרגליא:8|מרטו:8|מרי-אן:8|מריאנלה:8|מרייטה:8|מרצ'י:8|מרתין:8|משה-דוד:8|משה-שי:8|משומר:8|נאוריי:8|נאות:8|נאטאליה:8|נאינה:8|נאלי:8|נארה:8|נבוא:8|נבי:8|נג'יה:8|נגמה:8|נדירה:8|נהירה:8|נולאן:8|נוסון:8|נועה-לי:8|נועם-דוד:8|נוריתי:8|נורנה:8|נטו:8|ניברטו:8|ניגוסו:8|ניומה:8|נייט:8|נילוס:8|ניצחונה:8|ניצי:8|ניקודם:8|ניר-דוד:8|ניר-יוסף:8|ננדור:8|נסיכה:8|נפרת:8|נפת:8|נצנה:8|נקיטה:8|נרד:8|נרה:8|נשר:8|נתיק:8|נתנאור:8|סאווה:8|סאידה:8|סאליאל:8|סבא:8|סבריה:8|סהלו:8|סוהרב:8|סופיו:8|סופר:8|סיאלו:8|סיאם:8",
  "סיד:8|סיטורה:8|סיילו:8|סילה:8|סימחה:8|סיפראש:8|סלאווי:8|סלאמאוויט:8|סלב:8|סלביו:8|סלנט:8|סלסט:8|סמון:8|סנדור:8|ספירו:8|ספראש:8|סרול:8|סרחן:8|סרפים:8|סתר:8|עזיזי:8|עזראל:8|עידו-משה:8|עידן-דוד:8|עילא:8|עילאיה:8|עים:8|עיני:8|עלמוש:8|עלמיה:8|עלמקאן:8|עמנואיל:8|עפרון:8|עקביה:8|ערטל:8|עשה:8|פאטה:8|פאריה:8|פדרם:8|פטרוס:8|פילחז:8|פיסח:8|פלומבה:8|פלישיה:8|פלקו:8|פנטאייה:8|פנלופי:8|פערלה:8|פרולה:8|פרז':8|פריידע:8|פרנאז:8|פרנוש:8|פרנסיסקה:8|פרשאד:8|צ'זרה:8|צ'ימן:8|צ'יני:8|צ'לאצ'ו:8|צארטל:8|צברה:8|צגאיי:8",
  "צהייטו:8|צחיאל:8|ציגה:8|ציפרא:8|קאמיל:8|קולן:8|קונסטנסה:8|קורנליו:8|קטה:8|קטליה:8|קיומרס:8|קירן:8|קירסטן:8|קלה:8|קלו:8|קלוודיה:8|קלין:8|קלמנטה:8|קמואל:8|קמיאר:8|קמילו:8|קנדל:8|קסטה:8|קפיאלאו:8|קריינא:8|קריסטוף:8|קרלינה:8|קרן-אסתר:8|ראשא:8|ראשונה:8|רבה:8|רדיאט:8|רובנה:8|רוז'נה:8|רוזלה:8|רוחמא:8|רוטל:8|רויטלי:8|רולין:8|רומאל:8|רונת:8|רוסאנה:8|רחליה:8|רייף:8|רילה:8|רינלדו:8|ריצל:8|רלין:8|רפית:8|רשה:8|שאשי:8|שהרוך:8|שהרזאד:8|שהרזד:8|שוקרולה:8|שותה:8|שחנוזה:8|שיטה:8|שים:8|שין:8|שינטל:8|שיפרו:8",
  "שיר-שירה:8|שירה-חיה:8|שירלין:8|שירתיה:8|שכניה:8|שלאמצא:8|שלמה-זלמן:8|שמואלי:8|שמרה:8|שנהר:8|שפור:8|שריף:8|שרנה:8|שררה:8|תאיס:8|תהל-אור:8|תודיה:8|תומר-אברהם:8|תומר-דוד:8|תומר-חיים:8|תומש:8|תופיק:8|תירן:8|אאוגניה:7|אאורורה:7|אאוריקה:7|אבב:7|אבבהו:7|אבגר:7|אבוו:7|אבזיה:7|אביאת:7|אביטא:7|אבינו:7|אביצח:7|אבירה:7|אבירם-אברהם:7|אבנת:7|אבצן:7|אבראו:7|אגדה:7|אדאל:7|אדהם:7|אדווינה:7|אדיסיי:7|אדלאוויט:7|אדניה:7|אדראו:7|אהטנש:7|אהלה:7|אובה:7|אובלם:7|אודיט:7|אודלי:7|אוזני:7|אולוגבק:7|אוליביר:7|אומידה:7",
  "אונדין:7|אוסוולד:7|אוסיף:7|אופיר-אפרים:7|אופיר-משה:7|אופרת:7|אור-החיים:7|אור-לב:7|אורדית:7|אורהלי:7|אורי-אברהם:7|אורי-חיים:7|אוריקה:7|אורלה:7|אורליאן:7|אורלנדו:7|אורנע:7|אושירה:7|אזבל:7|אחאב:7|אטאלאי:7|אטאלאיי:7|אטאקלט:7|אטד:7|אטו:7|איגר:7|איואל:7|איוו:7|איוואן:7|איזגיה:7|איזולד:7|אייטו:7|איליסה:7|אילריה:7|אימיליה:7|אימר:7|אינדז'י:7|אינדלו:7|אינקה:7|איסידור:7|איסמאיל:7|איסקי:7|אירג':7|אישטוון:7|איתי-דוד:7|איתן-משה:7|אל-יה:7|אלאב:7|אלאני:7|אלגר:7|אלומית:7|אלון-דוד:7|אלון-יעקב:7|אלוף:7|אלור:7",
  "אלי-אליהו:7|אלי-שי:7|אליאונו:7|אליאני:7|אליות:7|אלייג'ה:7|אלייני:7|אלים:7|אליסו:7|אלישיה:7|אלמאיהו:7|אלמורק:7|אלמנה:7|אלנא:7|אלנז:7|אלעד-אליהו:7|אלעדה:7|אלעז:7|אלקא:7|אמארו:7|אמוואיש:7|אמיטו:7|אמילין:7|אמלק:7|אנאידה:7|אנאלי:7|אנאר:7|אנבאל:7|אנגוץ':7|אנדאלק:7|אנדאלקאצ'או:7|אנדיהו:7|אנדרגצ'או:7|אנדריס:7|אנטואנטה:7|אנטי:7|אניי:7|אנילה:7|אנקואהונה:7|אנקויה:7|אסטאר:7|אסטרייה:7|אסמה:7|אסמראו:7|אספרנסה:7|אספש:7|אסרסאץ:7|אסתריקה:7|אפוורק:7|אפראים:7|אצ'אש:7|אצ'ש:7|אקסיניה:7|ארונה:7|ארי-יה:7|אריי:7",
  "ארנקה:7|אשור:7|אתנת:7|באנצ'גזיה:7|באנצ'יגיזה:7|באנצ'יעמלק:7|בארית:7|בבל:7|בויאן:7|בוריה:7|בזו:7|בזזו:7|בזיל:7|בזנש:7|בטה:7|בטושבה:7|בטיר:7|בי:7|ביאליק:7|בייך:7|בימר:7|ביקי:7|בירהאנה:7|ביריטו:7|בירצ'קו:7|בירקנש:7|בישי:7|בן-חי:7|בן-יהודה:7|בן-ישראל:7|בנבנידה:7|בניגו:7|בנסירו:7|בנצ'עלם:7|ברוניסל:7|ברינדיל:7|ברניסלבה:7|ג'ובני:7|ג'ונו:7|ג'ונסון:7|ג'יאקומו:7|ג'יג'י:7|ג'ייל:7|ג'ילברטו:7|ג'נביב:7|גאולית:7|גדאם:7|גדלי:7|גודדה:7|גוודו:7|גויטום:7|גוין:7|גול:7|גוליאטה:7|גולמה:7|גולנזי:7|גולשן:7|גופרי:7",
  "גורג'יה:7|גושוע:7|גזאצ'ו:7|גטיה:7|גיא-יעקב:7|גיא-משה:7|גיגה:7|גיולסורך:7|גיזאצ'או:7|גיזוורק:7|גיטנה:7|גייקוב:7|גילברטו:7|גילנה:7|גילרמה:7|גיסיה:7|גיסלין:7|גיסמה:7|גירש:7|גל-משה:7|גלורי:7|גלרון:7|גרד:7|גריב:7|גריגוריו:7|גרסיילה:7|גרצילה:7|גשו:7|דאריל:7|דגנש:7|דובלט:7|דובן:7|דוד-ישראל:7|דולה:7|דונטלה:7|דוסיה:7|דורוטיה:7|דזידר:7|דיבה:7|דיור:7|דייסי:7|דימבולו:7|דלינה:7|דלל:7|דמקץ:7|דנל:7|דנקיה:7|דסיא:7|דסיסלבה:7|דסלאו:7|דעה:7|דפנא:7|דרג'או:7|דרומה:7|דרייזי:7|האבטמו:7|הארווי:7|הארייט:7|הביסטה:7",
  "הדס-אסתר:7|הדרת:7|הוברד:7|הוויה:7|הומיון:7|הוני:7|הורן:7|הושמנד:7|הידה:7|היזל:7|הייקה:7|הילארי:7|הילן:7|הימנוט:7|הליו:7|העניה:7|העשי:7|הריק:7|הרץ:7|ואנדה:7|ודיע:7|ודת:7|וובאלץ':7|ווזרו:7|ווטטו:7|ווילאם:7|וולודיה:7|וולנטין:7|וונדאלה:7|וונדיפראו:7|וונדמגן:7|וונדמנך:7|ווסל:7|וועלוועל:7|ויאל:7|ויבקה:7|ויטאל:7|ויקטורה:7|וירז'יני:7|ולנטינו:7|וציסלב:7|ורונה:7|ורורה:7|ז'ונס:7|ז'ורה:7|ז'סיקה:7|ז'קלינה:7|זביאד:7|זגיה:7|זגייה:7|זוי:7|זול:7|זולאיחו:7|זון:7|זורז:7|זוריאן:7|זושה:7|זיבה:7|זיונית:7|זינאו:7",
  "זינדל:7|זכיה:7|זכריאס:7|זלמון:7|זמה:7|זמורה:7|זמט:7|זנבץ:7|זנון:7|זניפר:7|זקיה:7|חאשע:7|חואטי:7|חזון:7|חי-אל:7|חייט:7|חיים-צבי:7|חיימנוט:7|חינן:7|חמודה:7|חן-רחל:7|חנה-אנה:7|חשה:7|טאודג':7|טאודורה:7|טאזה:7|טאייץ':7|טאילו:7|טאלי:7|טאמירו:7|טאמרו:7|טאפרה:7|טבג'ה:7|טגאב:7|טגבנש:7|טגניץ':7|טדגה:7|טהל:7|טוב-רואי:7|טוביאל:7|טוודג':7|טוחיר:7|טורס:7|טיזלו:7|טייבי:7|טיציאנה:7|טירנגו:7|טל-יוסף:7|טל-ישראל:7|טל-לי:7|טליה-חנה:7|טמירלן:7|טמרלן:7|טפו:7|טצ'לו:7|טרזיה:7|טרינה:7|טרקן:7|יאבגניה:7|יאנגיל:7|יאנט:7",
  "יאפים:7|יבדית:7|יבניאל:7|ידו:7|ידנק:7|ידרסל:7|יהודה-לייב:7|יהויריב:7|יהוניי:7|יהונס:7|יהנו:7|יואננה:7|יואקים:7|יוגניה:7|יווגנש:7|יוחן:7|יוחניס:7|יולייה:7|יוליס:7|יונוס:7|יוניאל:7|יוסטינה:7|יוסלין:7|יוסקה:7|יופיאל:7|יופיה:7|יופית:7|יורדן:7|יזבה:7|יזרעאל:7|יחיאלי:7|יטב:7|יטנורה:7|יירגה:7|ימאיה:7|ימיסראץ':7|ימסרץ:7|ינור:7|ינטע:7|יננה:7|יננך:7|יסיף:7|יעיר:7|יעל-אסתר:7|יעל-חנה:7|יעלית:7|יפטוסירה:7|יצחקי:7|יקוטה:7|יקיטה:7|ירה:7|ישאל:7|ישאמוש:7|ישום:7|ישיווס:7|ישרואל:7|יתר:7|כדיר:7|כותל:7|כנר:7|כספית:7",
  "לאומה:7|לאורל:7|לאנס:7|לאקץ:7|לברון:7|להאור:7|להד:7|לואיג'י:7|לודביג:7|לודוויק:7|לויז:7|לונא:7|לורו:7|לוריאנה:7|לורנזו:7|לטיטיה:7|לי-אורה:7|ליאור-משה:7|ליאושר:7|ליבנית:7|ליבקו:7|ליודביג:7|ליווי:7|ליימה:7|לילייה:7|לינאל:7|לירה:7|לירוני:7|ליש:7|ליתן:7|למיה:7|לנקה:7|לקו:7|לריון:7|מאור-חיים:7|מאוריסי:7|מאיר-חי:7|מאלדו:7|מאני:7|מאסימו:7|מאריוס:7|מארשה:7|מגיד:7|מדהניט:7|מהיר:7|מהריטו:7|מוטיה:7|מולוגוג'אם:7|מולוהבט:7|מולוקו:7|מולנש:7|מוצ'ה:7|מוקאט:7|מורדוך:7|מוריסט:7|מורמן:7|מוש:7|מושגן:7|מושיאל:7",
  "מושקט:7|מזה:7|מחמן:7|מט:7|מטט:7|מטעלם:7|מיאן:7|מיה-לי:7|מיהל:7|מיהרט:7|מיטצ'ל:7|מיטקו:7|מיידן:7|מייטב:7|מילייה:7|מיליך:7|מילניה:7|מילס:7|מילר:7|מיניסן:7|מינלו:7|מינתאמיר:7|מיראן:7|מירבלה:7|מירזה:7|מירטל:7|מיריאנה:7|מירללה:7|מירסה:7|מישאיל:7|מישואל:7|מכלה:7|מלאש:7|ממיטה:7|מנברו:7|מנדנה:7|מנטוואב:7|מנטווב:7|מספנט:7|מסרק:7|מעון:7|מקיילה:7|מראל:7|מרג'אן:7|מריא:7|מרילו:7|מריסל:7|מריתו:7|מרסייה:7|מרצ'לה:7|משה-יצחק:7|משה-ישראל:7|משה-מאיר:7|מתיהו:7|מתניהו:7|מתנת:7|נאה:7|נאיה:7|נאניה:7|נביאת:7|נגילה:7",
  "נהורין:7|נהרא:7|נובך:7|נובר:7|נוגן:7|נוסיה:7|נוריל:7|נזנין:7|נחלי:7|נחמיאל:7|נחשול:7|ניארה:7|ניטל:7|ניטסו:7|ניכול:7|נילדה:7|נינטה:7|ניקולאה:7|ניקסון:7|ניר-מאיר:7|ניר-ניסים:7|נירעם:7|נעכה:7|נעכע:7|נען:7|נערה:7|נצה:7|נצחית:7|נרגיס:7|נרגס:7|נרימן:7|נתבן:7|נתניל:7|סאבינה:7|סאלו:7|סאנדרה:7|סאסיל:7|סאשע:7|סבילה:7|סבינדג':7|סוהיילה:7|סוונט:7|סולדד:7|סוניטה:7|סורית:7|סטטאו:7|סטללה:7|סטרה:7|סיטטאו:7|סיילס:7|סילי:7|סילקא:7|סילשי:7|סימניו:7|סימניש:7|סינטאייהו:7|סיסאיינש:7|סלאוה:7|סלאח:7|סלאמוויט:7|סלוה:7",
  "סלווה:7|סלנאט:7|סמאו:7|סמד:7|סמונש:7|סמיואל:7|סמנש:7|סמר:7|סניז'נה:7|סניית:7|סנפיר:7|ספירונס:7|ספרש:7|סרבר:7|סרגה:7|סרה:7|עבדולה:7|עדי-שרה:7|עוגניה:7|עודד-דוד:7|עומיד:7|עומר-יעקב:7|עוצמה:7|עושרה:7|עזו:7|עזיה:7|עטקה:7|עידו-דוד:7|עידו-עובדיה:7|עידן-משה:7|עילום:7|עלמאדיס:7|עלמאז:7|עמוס-עמי:7|עמוסי:7|עמידן:7|ענית:7|ערן-משה:7|פאולוס:7|פאל:7|פאלומה:7|פאנה:7|פארל:7|פוליאנה:7|פורטונטה:7|פוריאל:7|פורקט:7|פז'מן:7|פטגו:7|פטריך:7|פייא:7|פייג':7|פלאיה:7|פלורטה:7|פלתיאל:7|פנתה:7|פעשע:7|פקראדיס:7|פראדא:7",
  "פרדוס:7|פרדז':7|פרדיננד:7|פרהיווט:7|פרול:7|פרז'י:7|פרחי:7|פריאלה:7|פריבא:7|פריהיווט:7|פריידיל:7|פריל:7|פרנסט:7|פרסי:7|פרסילה:7|פשא:7|צ'אלאצ'ו:7|צ'לוט:7|צ'לצ'ו:7|צבח:7|צבי-אריה:7|צביקי:7|צהיה:7|צוקי:7|ציבה:7|צלצאו:7|צערל:7|צפורית:7|צפרירית:7|קאדן:7|קאיי:7|קאילי:7|קאל:7|קאלה:7|קאמיי:7|קאסו:7|קארלוס:7|קארלי:7|קדיש:7|קדסת:7|קולמן:7|קונג'ו:7|קוקי:7|קחה:7|קיילין:7|קיקי:7|קישינה:7|קלאו:7|קלאריס:7|קליאו:7|קלימה:7|קלינה:7|קלינטון:7|קלכידן:7|קלמונס:7|קנדה:7|קסא:7|קראסל:7|קרביך:7|קרבך:7|קרולי:7|קריה:7",
  "קריסטופ:7|קרסטין:7|קשישטוף:7|ראכי:7|ראמה:7|ראצי:7|רביבית:7|רבינא:7|רביקה:7|רדז':7|רוג'ריו:7|רוזיטל:7|רוזת:7|רון-דוד:7|רוני-לי:7|רוני-ציון:7|רוננה:7|רוסלי:7|רוסלינה:7|רוסתם:7|רועי-שמואל:7|רוקסנדרה:7|רז-רזיאל:7|רזבן:7|רזו:7|ריאד:7|ריאם:7|רייה:7|ריצ'י:7|רליה:7|רמש:7|רנאטו:7|רנטיק:7|רסטו:7|רסיא:7|רען:7|רפאל-חיים:7|רפיאל:7|רצ'יק:7|רקרדו:7|רשאל:7|רשד:7|שבט:7|שגא:7|שדרה:7|שומל:7|שומרת:7|שטרענא:7|שי-לה:7|שי-שאול:7|שיאונה:7|שייאן:7|שיילין:7|שירני:7|שישי:7|שלום-חי:7|שלום-שלו:7|שלומיה:7|שלמה-מאיר:7",
  "שלמה-שי:7|שלמה-שלומי:7|שמואל-חיים:7|שמית:7|שפטיה:7|שראי:7|שרה-אסתר:7|שרה-חיה:7|שרה-לאה:7|שריס:7|תאודורו:7|תגואדה:7|תהיר:7|תהליה:7|תילתן:7|תמנת:7|תמרט:7|תנאל:7|תניב:7|תספהון:7|תפרח:7|תשבי:7|תשובה:7|תשועה:7|אאוחניה:6|אבאיינש:6|אבגאיל:6|אבוט:6|אבון:6|אבוש:6|אבי-שי:6|אבי-שלום:6|אביאב:6|אביאל-אברהם:6|אביחיים:6|אביטן:6|אבירמה:6|אבנון:6|אבניר:6|אבסלט:6|אג'או:6|אגזה:6|אגליה:6|אגמי:6|אדין:6|אדיסון:6|אדיראל:6|אדירם:6|אדלברט:6|אדליין:6|אדמאסו:6|אדנץ:6|אדנש:6|אדרג'ו:6|אדרי:6|אהבת:6|אהוביאל:6|אהרונית:6",
  "אהרלה:6|אואנה:6|אובלו:6|אוהביה:6|אוואן:6|אוויטה:6|אוליבייר:6|אוליסס:6|אולס:6|אומץ:6|אוסוולדו:6|אופיר-חיים:6|אוקטביאן:6|אור-איתן:6|אור-אלי:6|אור-יעקב:6|אור-שמואל:6|אורי-חי:6|אורנא:6|אורניה:6|אורקנש:6|אזאלץ':6|אחיאם:6|אחלמה:6|אטאנאו:6|אטגן:6|אטיבר:6|אטיין:6|אטר:6|איברגים:6|אידיה:6|אידיל:6|איוטה:6|איזאבל:6|איזאורה:6|איזידורו:6|איזקו:6|איטקה:6|אייאן:6|אייאצ'או:6|איידלא:6|איילו:6|אייפראם:6|אייפרם:6|אייקי:6|אייששים:6|אייששם:6|אילמירה:6|אילתי:6|אימבייט:6|אימוויש:6|אימונה:6|אימלי:6|אימניל:6|אינאידה:6",
  "אינאנה:6|אינאנו:6|אינווה:6|אינטנש:6|איניה:6|איסה:6|איסובאלאו:6|איסובלאו:6|איסקיה:6|איסתר:6|איראן:6|איש:6|איתי-שלמה:6|איתמר-דוד:6|אלאון:6|אלאיו:6|אלויר:6|אלון-חיים:6|אלחיים:6|אלטלנה:6|אלי-חי:6|אליאש:6|אליה-יוסף:6|אליהו-חיים:6|אליזר:6|אלייקים:6|אליסבת:6|אלכסנדרוס:6|אלמאו:6|אלמג:6|אלמגור:6|אלמיו:6|אלמייהו:6|אלמיתו:6|אלמנאט:6|אלעדי:6|אלרד:6|אם:6|אמא:6|אמאל:6|אמבצ'ו:6|אמוהאי:6|אמייטו:6|אמילה:6|אמיר-משה:6|אמלאקיה:6|אמנו:6|אמרל:6|אמרלד:6|אמשה:6|אנג'לי:6|אנגווץ':6|אנגריד:6|אנדאלמאו:6|אנדארגאצ'או:6",
  "אנדינאו:6|אנדנט:6|אנה-בל:6|אנהלי:6|אנוך:6|אנז'ליק:6|אניב:6|אניטל:6|אנייט:6|אנימאו:6|אננדה:6|אננית:6|אנצ'נלו:6|אנקוי:6|אנקוייה:6|אנריאט:6|אנריאטה:6|אסאיה:6|אסגדצ':6|אסטי:6|אסטרליה:6|אסיי:6|אסייהן:6|אסין:6|אסלי:6|אסמיר:6|אסף-דוד:6|אסצילה:6|אסקבה:6|אסרסי:6|אסרסצ':6|אפג:6|אפט:6|אצ'דה:6|אצ'ם:6|אצ'נאפי:6|אצ'נפי:6|אקל:6|אקלנש:6|ארה:6|ארט:6|אריאל-חיים:6|אריחי:6|אריין:6|ארלטה:6|אשגרץ':6|אשקן:6|אשתו:6|אתקלט:6|באבאק:6|באביט:6|באביץ':6|באייץ':6|בארנו:6|בדילו:6|בהראם:6|בהרו:6|בונינה:6|בוריק:6|בזזוו:6",
  "בחטיור:6|ביאטריקס:6|ביט:6|ביטוודד:6|בייצ'ש:6|בילגה:6|בינקה:6|בירגיטה:6|ביתלחם:6|בלאיהון:6|בן-ימין:6|בן-צבי:6|בניאם:6|בניימין:6|בנימין-זאב:6|בנציאמלק:6|בפקדו:6|בצאלאל:6|בקאלה:6|בר-ברכה:6|בר-שמעון:6|בראני:6|ברדפורד:6|ברהניה:6|ברונווין:6|ברטולד:6|ברטרן:6|בריטל:6|ברך:6|ברנסלבה:6|ברנקו:6|ברקוט:6|בררה:6|בתאור:6|בתשי:6|ג'ארוד:6|ג'גאו:6|ג'גנה:6|ג'וניור:6|ג'וסה:6|ג'ורגט:6|ג'ורדי:6|ג'ורה:6|ג'יזלי:6|ג'יירן:6|ג'פי:6|ג'קובו:6|גאינה:6|גאנדי:6|גבאיינש:6|גדאי:6|גדיל:6|גובזו:6|גוגו:6|גוליטה:6|גולצ'רה:6|גונאי:6",
  "גוראם:6|גורגינה:6|גורגן:6|גורה:6|גטצאו:6|גיא-דוד:6|גיא-חיים:6|גיא-יוסף:6|גיורה:6|גיזט:6|גיטצ'או:6|גיל-יוסף:6|גילבוע:6|גילרמי:6|גימול:6|גיננדיל:6|גישה:6|גל-יוסף:6|גל-ים:6|גלאדיס:6|גלאו:6|גלאון:6|גלו:6|גליב:6|גניט:6|גננאו:6|גנסיה:6|גסיגה:6|געלי:6|גצל:6|גרגור:6|גרגיה:6|גריג:6|גריטה:6|גריסלדה:6|גרמא:6|גרס:6|גתנך:6|דאגם:6|דאה:6|דאל:6|דאנאו:6|דאפי:6|דאריו:6|דארינה:6|דארל:6|דבוניא:6|דביר-דוד:6|דברו:6|דברי:6|דג'נה:6|דגארגה:6|דגיסאו:6|דהיינש:6|דוגלאס:6|דוד-יצחק:6|דוין:6|דור-אל:6|דורט:6|דורייה:6|דז'באיל:6",
  "דיאון:6|דיאור:6|דיאנא:6|דידיי:6|דיוד:6|דיווה:6|דייאגו:6|דילה:6|דילון:6|דילשוד:6|דימון:6|דלאל:6|דלין:6|דליק:6|דלפי:6|דמורי:6|דמק:6|דנה-דינה:6|דנה-רבקה:6|דניאל-צבי:6|דניטה:6|דנקנש:6|דסאלון:6|דסלו:6|דע-אל:6|דרויש:6|דרול:6|דרייה:6|דרנגוט:6|דרעזי:6|דתן:6|הבה:6|הבטנש:6|הביסט:6|הודיאל:6|הולגר:6|הילאור:6|הילדגרד:6|הינוק:6|הירו:6|הלל-שרה:6|הלמה:6|המור:6|הסט:6|הרמבם:6|השל:6|ואלנטינה:6|ואצ'יסלב:6|ודט:6|וואלה:6|וובטה:6|וובי:6|וובלה:6|וובשט:6|ווגאיה:6|וודאג':6|ווטה:6|וויולט:6|ווילמה:6|וויקטוריה:6|וולד:6",
  "וונדווסן:6|ווסלי:6|וורט:6|וורקינש:6|וורקנה:6|וטה:6|ויוין:6|ויל:6|וילאם:6|וילמוש:6|ויקטוריו:6|ונזיה:6|וסיף:6|וסלי:6|וצ'יסלאב:6|ורג'יניה:6|ורגיניה:6|ורנון:6|ורנר:6|ז'אלה:6|ז'וז'ה:6|ז'וליין:6|ז'ינט:6|ז'סמין:6|ז'ררד:6|זאביש:6|זאבית:6|זאין:6|זהורה:6|זוהיא:6|זוהריה:6|זוזה:6|זומנש:6|זוניה:6|זיאמה:6|זיידל:6|זינא:6|זינבול:6|זיסמן:6|זלאטי:6|זללם:6|זמילה:6|זמניי:6|זניט:6|זננש:6|זרכיה:6|זרמן:6|חגיי:6|חדי:6|חורב:6|חיאת:6|חיוט:6|חיזגיה:6|חיים-ויקטור:6|חילא:6|חיפה:6|חלימה:6|חלינה:6|חלקיה:6|חמיסה:6|חמית:6",
  "חן-חיה:6|חן-חנניה:6|חנה-חני:6|חנה-רבקה:6|חנה-רחל:6|חנינו:6|חנלר:6|חנצה:6|חסית:6|חסמין:6|חריסטו:6|טאד:6|טאדפה:6|טאדרוס:6|טאזבו:6|טאיאצ'ו:6|טאל:6|טאנצ'יוודיה:6|טארין:6|טארקן:6|טבוס:6|טבקאו:6|טגאבו:6|טגבה:6|טגודה:6|טגוואדה:6|טגת:6|טדאוש:6|טוורס:6|טולין:6|טונינה:6|טורונש:6|טורניקה:6|טזלו:6|טיטו:6|טיינה:6|טימאה:6|טירסה:6|טל-טליה:6|טל-יצחק:6|טלית:6|טלך:6|טללה:6|טמו:6|טמנה:6|טספא:6|טפרי:6|טקלין:6|טרו-וורק:6|טרפון:6|טרפץ':6|טשאמוש:6|טשרנה:6|יאורית:6|יאטביאנש:6|יאיר-מאיר:6|יאיש:6|יאלגה:6|יאלה:6|יאלין:6",
  "יאנו:6|יאניסלב:6|יאשר:6|יביין:6|יבל:6|יגארדו:6|יגל-יעקב:6|ידביגה:6|ידויגה:6|ידון:6|יהואב:6|יהוחי:6|יהוחנן:6|יהונתן-יצחק:6|יהלם:6|יהנתן:6|יובדו:6|יובי:6|יוליק:6|יומטו:6|יוני-יונתן:6|יוסיק:6|יוסף-מאיר:6|יוסף-שלום:6|יוענה:6|יועץ:6|יורדנה:6|יוריאל:6|יושע:6|יותן:6|יחזקאל-חזי:6|יטכא:6|ייבגניה:6|ייבה:6|ייהעלם:6|ייטא:6|יימנגיסט:6|יימקיר:6|יירגדו:6|יישארג:6|יישעלם:6|ילדיז:6|ימואל:6|ינאל:6|ינגוסיה:6|יניב-חיים:6|יניי:6|ינינש:6|יסאסו:6|יענקי:6|יענקלה:6|יעקב-דוד:6|יצחק-איציק:6|יציב:6|יקותאל:6|יקטיה:6",
  "יקיר-יעקב:6|יקיראל:6|יראבלט:6|ירגא:6|ירדנוס:6|ירצ'ו:6|ירשו:6|ישואס:6|ישומנש:6|ישטו:6|ישמאל:6|יתאיש:6|כדית:6|כלאב:6|כמיליה:6|כרמון:6|כרמיתי:6|כרסטינה:6|כתון:6|לאורט:6|לאזר:6|לאטיסיה:6|לאלו:6|לאשה:6|לבארי:6|להבית:6|לואה:6|לואיזט:6|לובא:6|לוגאן:6|לויתן:6|לונדון:6|לוסינדה:6|לוצ'יאנה:6|לוציאנו:6|לורדס:6|לוריסה:6|לי-גל:6|לי-עם:6|ליאב-יוסף:6|ליאופולד:6|ליאור-דוד:6|ליאור-חיים:6|ליאור-יעקב:6|ליאי:6|ליאת-רחל:6|ליגיה:6|לידייה:6|ליז-עליזה:6|ליטמן:6|לייבוש:6|לילב:6|לימז:6|לינא:6|ליסן:6|ליצח:6|ליצי:6|ליקו:6",
  "ליראז:6|למור:6|לקש:6|לרוי:6|לרום:6|מאילן:6|מאירון:6|מאלני:6|מאלק:6|מאמאי:6|מאניה:6|מאריקה:6|מארל:6|מארלי:6|מארקוס:6|מבראט:6|מדהנית:6|מדיאה:6|מהווש:6|מוהר:6|מוזה:6|מוטביינור:6|מוי:6|מוייז:6|מויסה:6|מולאטו:6|מולקן:6|מומו:6|מונס:6|מופז:6|מור-לי:6|מור-מרים:6|מורוד:6|מורן-מרים:6|מזל-פורטונה:6|מזנאו:6|מטיב:6|מטקיה:6|מיבר:6|מיזאן:6|מיטיב:6|מיי-טל:6|מיילה:6|מייקול:6|מיירן:6|מיכאל-משה:6|מיכל-חיה:6|מילאני:6|מילאת:6|מילני:6|מימו:6|מיניצ'יל:6|מיעד:6|מירב-רחל:6|מירקה:6|מישון:6|מישקה:6|מיתן:6|מלו:6|מלוא:6",
  "מליהה:6|מליסואו:6|מלכת:6|מלקיה:6|מלקיטו:6|ממד:6|ממוייה:6|מנבילו:6|מנגיסט:6|מנדו:6|מנטאמיר:6|מנטגביש:6|מנטס:6|מני-מנחם:6|מניזה:6|מנס:6|מנסיב:6|מנצה:6|מסודה:6|מקדה:6|מקוייט:6|מקנזי:6|מראד:6|מרד:6|מרחי:6|מריט:6|מרייל:6|מרים-חיה:6|מרלינה:6|מרס:6|מרסלין:6|מרציה:6|מרתא:6|מתני:6|נאדרי:6|נאואל:6|נאטה:6|נאטנאל:6|נאמי:6|נאסר:6|נבבו:6|נביאו:6|נג'טולה:6|נגאט:6|נגאטו:6|נגאש:6|נגוסי:6|נגטה:6|נדיזדה:6|נדייה:6|נדן:6|נהורית:6|נהידה:6|נוגוס:6|נוילי:6|נועה-חיה:6|נועם-יוסף:6|נורינה:6|נורלן:6|נזאר:6|נזיה:6|נחוניה:6",
  "נטהלי:6|נטיק:6|נטרה:6|ניב-ניסים:6|ניגורה:6|נידיה:6|נידר:6|ניליה:6|ניסאי:6|ניסאל:6|ניסיה:6|ניקוליי:6|ניקולינה:6|ניר-חיים:6|ניר-משה:6|נמה:6|נמט:6|נמר:6|נמרה:6|נסהאל:6|נסריה:6|נעכי:6|נעמת:6|נענע:6|נפקוט:6|נפתולי:6|נצחי:6|נרולי:6|נשה:6|נשיאל:6|נשמת:6|נתליו:6|נתנאל-דוד:6|נתנאל-משה:6|סאליאור:6|סאסיה:6|סביונה:6|סבלוורק:6|סדני:6|סואד:6|סוונה:6|סולאנג:6|סולונז':6|סולנה:6|סוניא:6|סוסי:6|סוסיה:6|סופיאן:6|סופיקו:6|סורור:6|סוריאה:6|סורפאל:6|סושה:6|סטויאן:6|סטיבי:6|סטיפני:6|סיאבש:6|סיבי:6|סידונה:6|סיזר:6",
  "סיטה:6|סיטוטאי:6|סייר:6|סיל:6|סילואן:6|סימאצ'או:6|סימונטה:6|סינייה:6|סיס:6|סיסאינש:6|סיפורה:6|סיציליה:6|סלאווה:6|סלובה:6|סלומיה:6|סלימאן:6|סמדרי:6|סמונה:6|סמין:6|סמניו:6|סנאי:6|סנן:6|סעדת:6|ספיה:6|ספינש:6|ספירי:6|סרדור:6|סרפינה:6|עבדו:6|עדי-אסתר:6|עדי-חן:6|עדי-יהודה:6|עדי-עובדיה:6|עוזאל:6|עולם:6|עוצם:6|עזגד:6|עזורי:6|עזת:6|עטיר:6|עיידה:6|עילה:6|עימנואלה:6|עינית:6|עלומית:6|עלמנו:6|עלמסרה:6|עמיעוז:6|עמירב:6|עמשא:6|ענברי:6|ענגי:6|ענני:6|עריף:6|ערמון:6|ערן-דוד:6|עתאל:6|פאלינה:6|פביולה:6|פבלה:6",
  "פבריסיו:6|פגה:6|פדה:6|פדורה:6|פולד:6|פולדי:6|פופה:6|פורטונטו:6|פטמה:6|פטריסה:6|פטריצה:6|פטרסיה:6|פיאה:6|פיגע:6|פידל:6|פיזולי:6|פילאר:6|פיליפו:6|פיליקס:6|פינקו:6|פיקי:6|פלורונס:6|פלורינדה:6|פליה:6|פנטיי:6|פנינו:6|פסיקאו:6|פעסלא:6|פפו:6|פקרה:6|פרדיל:6|פרדין:6|פרואנה:6|פרז:6|פרזין:6|פרחוד:6|פריבש:6|פריז:6|פריס:6|פרנסון:6|פרנציס:6|פרעל:6|צ'אנה:6|צ'אקליט:6|צ'ימנז:6|צבטנה:6|צגאייה:6|צדפית:6|צהלון:6|צהלית:6|צופר:6|צורטל:6|צזר:6|ציאורי:6|צייטא:6|צילינה:6|צילית:6|צימל:6|ציסאנה:6|קאמרן:6|קאנו:6|קאתרין:6",
  "קבנש:6|קדוש:6|קולה:6|קונסטאנטין:6|קונסטנט:6|קורנליס:6|קיבה:6|קיואן:6|קימה:6|קירי:6|קית':6|קל:6|קלאיר:6|קלאר:6|קלמנטי:6|קלערל:6|קלקידאן:6|קלרטה:6|קמרה:6|קסנה:6|קסנייה:6|קרטיס:6|קרים:6|קריסטי:6|ראדי:6|ראדיל:6|ראדל:6|ראלה:6|ראצא:6|ראצה:6|רבא:6|רבקה-לאה:6|רדומיר:6|רואיה:6|רואין:6|רוזלינדה:6|רוזמארי:6|רוזני:6|רוזר:6|רויטל-רבקה:6|רומיאנה:6|רונט:6|רוסן:6|רועי-אברהם:6|רוקסי:6|רושנה:6|רז'ינה:6|רטי:6|ריבטה:6|ריווא:6|ריחנית:6|רייבן:6|רייגן:6|רייזע:6|ריימון:6|רינת-יה:6|ריספו:6|ריפ:6|ריפט:6|רישרדה:6|רלית:6",
  "רמי-אברהם:6|רנדולף:6|רנני:6|רנתיה:6|רעכא:6|רקיק:6|רקסנה:6|שאטו:6|שאל:6|שאנז:6|שאשיה:6|שבל:6|שהלא:6|שובהאל:6|שומיה:6|שומשון:6|שונאל:6|שועא:6|שושון:6|שושנה-שני:6|שותא:6|שזר:6|שי-דוד:6|שי-חיים:6|שיידה:6|שיל״ת:6|שיעה:6|שיראלה:6|שירה-חנה:6|שירי-שרה:6|שכינה:6|שלומו:6|שלומיאל:6|שליח:6|שלמה-חי:6|שמחה-סימה:6|שמיים:6|שמסי:6|שני-שושנה:6|שניה:6|שנין:6|שנתל:6|שפיגה:6|שקיר:6|שרבין:6|שרגאי:6|שרולטה:6|שרזוד:6|שריר:6|שרמן:6|תאמר:6|תגא:6|תגה:6|תהאל:6|תודיאל:6|תומר-משה:6|תיאודורה:6|תיתי:6|תמר-שרה:6|תקבה:6|תקה:6",
  "תרון:6|אאוגן:5|אבאל:5|אבבי:5|אבביהו:5|אבגדור:5|אבגה:5|אבגוסטה:5|אבוהאיי:5|אבולי:5|אבטץ':5|אבי-רן:5|אביטוב:5|אביטלי:5|אבימור:5|אביתי:5|אבראראו:5|אברהיט:5|אברהם-אלברט:5|אברהם-צבי:5|אברהם-רמי:5|אברהת:5|אברמי:5|אברמינו:5|אבררוו:5|אג'ה:5|אגאי:5|אגדס:5|אגניהוש:5|אדאורדו:5|אדאמו:5|אדגארדו:5|אדוויג':5|אדוינה:5|אדוניהו:5|אדורדו:5|אדורה:5|אדייטו:5|אדיניה:5|אדלאו:5|אדנק:5|אדנקוש:5|אדסיה:5|אהבתיה:5|אהוד-יהודה:5|אהונם:5|אהרן-רון:5|אהרנה:5|אובו:5|אובי:5|אובסיי:5|אוגול:5|אוגניו:5|אודו:5|אוהד-יהודה:5|אוהדי:5",
  "אוהליה:5|אוויה:5|אוונגלינה:5|אוחניה:5|אולגה-רחל:5|אוליאן:5|אוליויה:5|אולך:5|אולכסנדרה:5|אולקר:5|אום:5|אונור:5|אוסנט:5|אור-נתן:5|אור-עד:5|אור-שלום:5|אור-שלמה:5|אורד:5|אורי-יוסף:5|אורי-יצחק:5|אורי-מאיר:5|אורי-מרדכי:5|אורי-שמואל:5|אורית-חנה:5|אורלינה:5|אורן-דוד:5|אורסלה:5|אורשולה:5|אושיה:5|אושעיא:5|אושרי-אשר:5|אותרי:5|אזדה:5|אזזו:5|אזלץ':5|אזנגו:5|אזני:5|אזניה:5|אזריה:5|אחישלום:5|אטאללה:5|אטדה:5|אטדל:5|אטייה:5|אטיליו:5|אטינה:5|אטלין:5|אטלקה:5|אטנאט:5|אטקליט:5|איאו:5|אידוב:5|אידיליה:5|אידיס:5",
  "אידלה:5|אידליה:5|איוונקה:5|איזבאל:5|איזיו:5|איזיל:5|איטולין:5|איטנש:5|אייבור:5|אייבט:5|אייגול:5|איילנך:5|איילקבט:5|איירינה:5|איירן:5|אילאו:5|אילחה:5|אילמה:5|אילעיי:5|אילר:5|אימאן:5|אימילי:5|אימלדה:5|אימרם:5|אינבל:5|אינגודאיי:5|אינדלמאו:5|אינוו:5|אינור:5|אינורה:5|אינז'י:5|אינטה:5|איסאייס:5|איסאיס:5|איסטחר:5|איסטט:5|איסיה:5|איסייה:5|איסן:5|אירד:5|אירודה:5|אירווינג:5|אישה:5|איששים:5|אישתו:5|איתי-אל:5|איתי-יוסף:5|איתי-שלום:5|איתיו:5|איתן-יעקב:5|אל-רם:5|אלאמראו:5|אלאסף:5|אלביר:5|אלברוס:5|אלגוג'ה:5",
  "אלגום:5|אלגית:5|אלהה:5|אלוויר:5|אלון-אברהם:5|אלון-אליהו:5|אלורה:5|אלושה:5|אלחו:5|אלטי:5|אליאה:5|אליאו:5|אליביה:5|אליג'ה:5|אליהו-אלירן:5|אליהועיני:5|אליונור:5|אלייט:5|אלינועה:5|אליסבטה:5|אליצ'ה:5|אלליין:5|אללן:5|אלמבנצ'י:5|אלמוגה:5|אלמטה:5|אלמיה:5|אלמצהי:5|אלמרו:5|אלנוי:5|אלסבת:5|אלסירה:5|אלעד-יוסף:5|אלעזרי:5|אלפרדה:5|אלקון:5|אלשבע:5|אלשדי:5|אלשי:5|אלתה:5|אם-לי:5|אמאוויש:5|אמאנש:5|אמבאיה:5|אמבאצ'או:5|אמבאצ'ו:5|אמדה:5|אמוו:5|אמוואי:5|אמוודאו:5|אמווייש:5|אמטבאל:5|אמיליאנה:5|אמילייה:5|אמיץ:5",
  "אמיר-חיים:5|אמיתה:5|אמנט:5|אמניר:5|אמסאל:5|אמתלאי:5|אנאהל:5|אנאו:5|אנאית:5|אנאליה:5|אנאנא:5|אנאני:5|אנאניט:5|אנאנייה:5|אנגואצ':5|אנגווץ:5|אנגילינה:5|אנדאגר:5|אנדאלאמאו:5|אנדאלו:5|אנדראי:5|אנדרייה:5|אנדרסון:5|אנדשאש:5|אנואל:5|אנוה:5|אנווא:5|אנור:5|אנורה:5|אנטונט:5|אנילי:5|אניצה:5|אנישוארה:5|אננט:5|אנסטאסיה:5|אנצ'נאלו:5|אנצו:5|אנקואיהוש:5|אנריך:5|אסאסו:5|אסמארו:5|אסמי:5|אסנאקץ':5|אסף-יצחק:5|אסף-משה:5|אסקנדר:5|אסתיר:5|אפסאנה:5|אפקה:5|אפראי:5|אפריי:5|אפרים-אפי:5|אצנפה:5|אקוש:5|אקרם:5|אראן:5|אראש:5",
  "ארגנש:5|ארזול:5|ארטשס:5|אריה-לייב:5|ארייא:5|אריסטו:5|ארליט:5|ארמידה:5|ארמל:5|ארמנק:5|ארנסטין:5|ארסט:5|ארסטיה:5|ארפד:5|ארצ'י:5|ארצה:5|אשגרץ:5|אשה:5|אשלה:5|אתאי:5|אתלי:5|באזטו:5|באיוך:5|באייך:5|באיך:5|באנצ'אמלאק:5|באנצ'יאיהו:5|באנצי:5|באנציעלם:5|באפי:5|בביי:5|בגשאו:5|בדמאו:5|בהט:5|בוגיד:5|בוגלץ':5|בוזנה:5|בונדי:5|בורטון:5|בורטוקן:5|בזאוויט:5|בחלה:5|בחרוז:5|בחרי:5|בחשי:5|ביאה:5|ביגאן:5|ביגן:5|ביווטה:5|ביז'אן:5|ביזואיו:5|ביטדג:5|ביטיה:5|ביטניה:5|ביינש:5|בינאם:5|ביני:5|בכטיור:5|בכר:5|בלא:5|בלום:5",
  "בלוסום:5|בלטצ':5|בלידה:5|בליינה:5|בלנה:5|בלתה:5|בן-בן:5|בן-ברוך:5|בן-יעקב:5|בן-לי:5|בן-משה:5|בנגמין:5|בנז'מין:5|בנימין-בני:5|בניסיו:5|בנצ'יעלם:5|בנצ'לם:5|בסו:5|בסנדיל:5|בסניל:5|בקזוד:5|בר-יעקב:5|בר-לב:5|בר-מזל:5|ברבו:5|ברהה:5|ברהון:5|ברודי:5|ברוז:5|ברוך-בר:5|ברונית:5|ברז'יט:5|ברטל:5|ברידג'ט:5|ברייס:5|ברכה-רבקה:5|ברכיאל:5|ברלה:5|ברנרדה:5|ברציקו:5|ברקון:5|ברקיי:5|ברקנש:5|בשי:5|בשיר:5|בתיה-בטי:5|ג'איס:5|ג'אלה:5|ג'אן-מרק:5|ג'ואלה:5|ג'ודיט:5|ג'וזלין:5|ג'ולס:5|ג'ורג'יו:5|ג'ורג'יט:5|ג'ורי:5|ג'זון:5",
  "ג'יאני:5|ג'מאל:5|ג'מל:5|ג'נאביב:5|ג'קו:5|ג'קולין:5|ג'קי-יעקב:5|ג'רט:5|ג'רמין:5|גאוין:5|גאורג':5|גאקי:5|גבורק:5|גביש:5|גברוש:5|גבריי:5|גברייל:5|גובה:5|גובז:5|גוגה:5|גודדו:5|גוזלין:5|גולמירה:5|גולסורך:5|גולסרה:5|גולצ'כרה:5|גולר:5|גונדר:5|גונדרית:5|גונטר:5|גוסיין:5|גוצה:5|גוראל:5|גורגה:5|גורגס:5|גיא-גרשון:5|גיורשום:5|גיזרמו:5|גיים:5|גייסין:5|גיליירמו:5|גיסטמן:5|גיסלאן:5|גישא:5|גל-אל:5|גל-חי:5|גלברט:5|גלדס:5|גליקה:5|גלנש:5|גן-יה:5|גנאדיי:5|גנאנאו:5|גנזב:5|גנטי:5|גננדי:5|גסן:5|גפנה:5|גפריי:5|גראלד:5",
  "גרהאם:5|גרז'ינה:5|גרטל:5|גריסל:5|גרסים:5|גרצל:5|גשוו:5|גתנת:5|גתצ'או:5|דאיינה:5|דאריוש:5|דבור:5|דבריתו:5|דגי:5|דגיטנו:5|דגמוויט:5|דוביק:5|דובלה:5|דובר:5|דוגן:5|דוד-אריה:5|דוד-דב:5|דוד-יהודה:5|דוד-שמעון:5|דודאל:5|דווין:5|דוויס:5|דווית:5|דויס:5|דולסה:5|דומיטרו:5|דונט:5|דונטה:5|דוניאל:5|דור-אברהם:5|דור-רפאל:5|דוראן:5|דז'וליטה:5|דז'מיליה:5|דיאה:5|דיואן:5|דיווי:5|דיורה:5|דיימון:5|דילטה:5|דילמטה:5|דימור:5|דינה-דנה:5|דינקיה:5|דינת:5|דל:5|דלידה:5|דלר:5|דמאס:5|דמיין:5|דמילה:5|דמסה:5|דן-דוד:5|דן-דניאל:5",
  "דנאו:5|דניאל-שלום:5|דניאר:5|דנינט:5|דנקיטו:5|דסטאי:5|דסלאן:5|דרוין:5|דרומית:5|דרור-חיים:5|דריאנה:5|דרסין:5|דרקו:5|האדיא:5|האל:5|האריס:5|הארלי:5|הבטאמנש:5|הבטמה:5|הודיה-חיה:5|הודיה-רחל:5|הווט:5|הויה:5|הולו:5|הוליה:5|הון:5|הושיע:5|היאוט:5|הילאיי:5|הילאל:5|הילו:5|הימן:5|הנגמה:5|הנדריק:5|הנטשי:5|הנטשע:5|הנייה:5|הנלי:5|הנני:5|הסי:5|העניך:5|הפטמו:5|הרגואה:5|הריאטה:5|הריט:5|הרייטה:5|הרמין:5|ואגיף:5|ואלנטין:5|ואסילי:5|וגה:5|וואבי:5|וואגאנש:5|וודג'ה:5|וודיי:5|ווטת:5|וויטא:5|וויטני:5|וויכנא:5|ווינדי:5",
  "וויצמן:5|וויקי:5|וולדמיר:5|וולודימיר:5|וולוול:5|ווללין:5|וולקו:5|וונאו:5|וונדפראו:5|ווסנה:5|וורד:5|וורקאו:5|וורקאלם:5|וורקיי:5|וורקלם:5|וטלי:5|ויאורל:5|ויאנה:5|ויארה:5|ויגדור:5|ויויין:5|וילדן:5|ויליאמס:5|וכטנג:5|ולדילנה:5|ולול:5|וניס:5|וניסה:5|וסיליי:5|וסלין:5|וצסלב:5|ורדן:5|ז'אד:5|ז'אן-לוק:5|ז'וזפינה:5|ז'וליאטה:5|ז'וליטה:5|ז'ון:5|ז'ינה:5|ז'רלדין:5|זאנטה:5|זאני:5|זאפו:5|זהב:5|זואוב:5|זואן:5|זוודיתו:5|זוזלין:5|זוליחו:5|זומא:5|זומאנש:5|זורז'ט:5|זורזיט:5|זורזת:5|זוריסלב:5|זזו:5|זיגין:5|זיו-חי:5",
  "זיומה:5|זיל:5|זילה:5|זימל:5|זימרית:5|זינאדה:5|זינב:5|זינת:5|זיסלה:5|זיסליה:5|זיסע:5|זיסקינד:5|זית:5|זכה:5|זכית:5|זלוטה:5|זלטן:5|זמדי:5|זמירנדה:5|זנו:5|זננה:5|זסיקה:5|זסלין:5|זסמין:5|זעלדה:5|זקס:5|זריאנה:5|זרין:5|חבב:5|חבתם:5|חגילה:5|חדוי:5|חואניטה:5|חוגלה:5|חוה-לאה:5|חורחלינה:5|חטיה:5|חיה-מושקה:5|חיהלה:5|חייטי:5|חיים-דוד:5|חיים-חן:5|חיים-משה:5|חייקל:5|חימנות:5|חיקה:5|חיריה:5|חלוה:5|חלקיהו:5|חנה-יהודית:5|חנהלה:5|חנומה:5|חניטה:5|חנים:5|חניניה:5|חנצי:5|חנציא:5|חסדא:5|חסיבו:5|חסינטה:5|חסקל:5|חפני:5",
  "טאזאש:5|טאיאצ'או:5|טאירה:5|טאמנה:5|טאנה:5|טאקטו:5|טארקיין:5|טביה:5|טביקאו:5|טבעונה:5|טגסטו:5|טהייה:5|טוטו:5|טוטי:5|טולצא:5|טומר:5|טונזלה:5|טוסיה:5|טורינה:5|טזאלו:5|טזטה:5|טזנו:5|טזתה:5|טחמינה:5|טיארה:5|טיגסת:5|טיזזאו:5|טיי:5|טייצ'ו:5|טייק:5|טיירה:5|טירהס:5|טל-משה:5|טל-נפתלי:5|טליק:5|טמונה:5|טנז:5|טספיי:5|טפץ':5|טראנא:5|טרואיינט:5|טרומד:5|טרועינת:5|טריה:5|טריסי:5|טרקאי:5|יאגוט:5|יאגוטיל:5|יאדלאו:5|יאהב:5|יאיר-חי:5|יאיר-חיים:5|יאיר-יצחק:5|יאכט:5|יאלמסרה:5|יאמזה:5|יאנג:5|יאניטה:5|יאנק:5|יאנקו:5",
  "יאסון:5|יאצק:5|יאקוט:5|יבחר:5|יבסי:5|ידידאל:5|יהאב:5|יהבית:5|יהולה:5|יהוניס:5|יהונתן-שלום:5|יהועדן:5|יהושע-שוקי:5|יהשע:5|יו:5|יובל-חנה:5|יוג'ן:5|יוגי:5|יוגן:5|יוהאנה:5|יוהונתן:5|יוהכים:5|יוזיק:5|יולדוז:5|יוליי:5|יוניק:5|יונתן-משה:5|יוסב:5|יוסי-חי:5|יוסיאן:5|יוספטל:5|יורק:5|יושוע:5|יזאב:5|יזבל:5|יחד:5|יחייא:5|יטבארק:5|יטיש:5|יידג:5|יידל:5|ייהון:5|ייהנאו:5|ייווה:5|ייטאיאו:5|יימקר:5|ייני:5|ייננש:5|יירצ'ו:5|ייש:5|יישוורק:5|ילטו:5|ילמה:5|ילקל:5|ימאטה:5|ימבל:5|ימרות:5|ינגה:5|ינגוסנש:5|ינהון:5",
  "יניב-יצחק:5|ינין:5|יניקה:5|ינסה:5|יעל-טובה:5|יעל-מרים:5|יעקב-יקיר:5|יעקובו:5|יפאת:5|יפיע:5|יקאנו:5|יקוייה:5|יקות:5|יקטה:5|ירבב:5|ירנה:5|ישאמבט:5|ישוואס:5|ישחק:5|ישטלה:5|ישי-דוד:5|ישיעלם:5|ישכה:5|ישעייה:5|ישפה:5|ישראיל:5|ישראל-חיים:5|ישרה:5|יתברך:5|כוכביה:5|כוכבת:5|כינור:5|כלוד:5|כליפא:5|כריסטוף:5|כרכום:5|כרלה:5|כרלוס:5|לאה-לילי:5|לאויס:5|לאולסגד:5|לאוניה:5|לאקאצ'או:5|לארס:5|לב-אריה:5|לביניה:5|לוון:5|לוטר:5|לויאור:5|לויבה:5|לוליה:5|לומי:5|לוקי:5|לותם:5|לזיר:5|לי-בת:5|לי-עוז:5|ליאור-יוסף:5|ליבוב:5",
  "ליג'עלם:5|ליהל:5|ליודה:5|ליונה:5|ליזבטה:5|ליזבת:5|ליזיקה:5|ליזל:5|ליחיה:5|ליטיסיה:5|לייאל:5|לילוש:5|לילי-לאה:5|לים:5|לימה:5|לינאה:5|לינזי:5|ליסול:5|ליפמאן:5|ליפשה:5|ליקי:5|ליקיה:5|ליריה:5|ליריק:5|לירל:5|לירן-משה:5|לישר:5|למה:5|למזירה:5|לנא:5|לנרט:5|לעזיז:5|לעילא:5|לקאצ'או:5|לקיטו:5|לקצ':5|לריס:5|לשק:5|מאור-משה:5|מאזי:5|מאיא:5|מאיה-לי:5|מאיה-מזל:5|מאיה-מרים:5|מאיירה:5|מאיקה:5|מאיר-אור:5|מאיר-דוד:5|מאיר-יאיר:5|מאיר-מישל:5|מאיר-שלום:5|מאיראל:5|מאליא:5|מאלפיה:5|מאמא:5|מאנבילו:5|מאנצ'י:5|מאסרשאו:5",
  "מאריא:5|מאריאן:5|מארן:5|מג:5|מגאלי:5|מגברו:5|מגית:5|מגנאניה:5|מגנוס:5|מדאיה:5|מדה:5|מדו:5|מואיסס:5|מוזגאן:5|מוזגן:5|מוטבינור:5|מוטה:5|מולוגביה:5|מולוגוג'ם:5|מולוייה:5|מוללי:5|מולש:5|מוניש:5|מונן:5|מוקטו:5|מוראט:5|מוראיה:5|מורוטו:5|מורום:5|מוריי:5|מזאלה:5|מזיאר:5|מזלות:5|מחה:5|מחיר:5|מטאלם:5|מטלה:5|מטס:5|מיאלי:5|מיחי:5|מיטבאל:5|מיטביה:5|מיטין:5|מיינה:5|מיירי:5|מיכאל-חי:5|מיכאל-יוסף:5|מילוש:5|מיליאן:5|מינט:5|מינטמיר:5|מיניה:5|מיסאנש:5|מיסרק:5|מיצל:5|מיקיטה:5|מיראלה:5|מיריין:5|מירינה:5|מירסלבה:5",
  "מירצא:5|מכל:5|מלא:5|מלאט:5|מלבה:5|מלגוזטה:5|מלודיה:5|מלחט:5|מלכיאור:5|מלכם:5|מלן:5|מלסץ:5|מלשיאו:5|מנאסבוש:5|מנובך:5|מנוצהר:5|מנוצר:5|מנושר:5|מנחם-חיים:5|מנטואב:5|מני-מנשה:5|מניג'ה:5|מנסב:5|מנסבוש:5|מעגן:5|מעוזיה:5|מעייני:5|מקדאס:5|מקואנט:5|מקטאו:5|מקליט:5|מראו:5|מרגית:5|מרגרידה:5|מרדכי-מור:5|מרטנש:5|מריולה:5|מריוש:5|מרים-חנה:5|מרים-מירב:5|מרים-מירה:5|מרים-מירית:5|מרינו:5|מרישה:5|מרליין:5|מרליס:5|מרסייל:5|משית:5|משכן:5|משלה:5|משלין:5|מתדל:5|מתווי:5|מתושלח:5|מתניאל:5|נא-אל:5|נאאל:5|נאו:5|נאומי:5",
  "נאטלה:5|נאי:5|נאייה:5|נביאה:5|נגסי:5|נגסת:5|נגר:5|נדא:5|נדב-משה:5|נהראי:5|נואלה:5|נוחים:5|נוי-יה:5|נויאת:5|נויד:5|נוסים:5|נוסרת:5|נוקי:5|נוקרי:5|נוראי:5|נורולה:5|נורייה:5|נורן:5|נזמית:5|נזקט:5|נחים:5|נטיעה:5|נטרץ':5|ניגטו:5|ניהוראי:5|ניוטון:5|ניזם:5|ניילי:5|נילטון:5|נימאי:5|נינלי:5|ניסנית:5|ניצוח:5|ניצחית:5|ניקיתה:5|ניקלס:5|ניקנור:5|ניר-יצחק:5|נירם:5|נלדה:5|נליני:5|נמו:5|ננד:5|נסר:5|נעומית:5|נעמו:5|נעמי-חיה:5|נפטלי:5|נפקו:5|נפר:5|נצוח:5|נקדאם:5|נרגיזי:5|נתנאל-חיים:5|נתנאל-יוסף:5|נתנאל-ישראל:5",
  "סאבלי:5|סאולה:5|סאיה:5|סאלאמלק:5|סאליליש:5|סאמר:5|סאנאז:5|סאנשיין:5|סאסו:5|סבאש:5|סביו:5|סבסטיין:5|סוהלה:5|סוולי:5|סוחר:5|סויה:5|סויטה:5|סוילה:5|סולמן:5|סוסיא:5|סוסלן:5|סוריא:5|סוריל:5|סחלום:5|סטאניסלאב:5|סטאסי:5|סטאפני:5|סטון:5|סטיבאן:5|סטיה:5|סטיסי:5|סטני:5|סטריה:5|סיאה:5|סיאון:5|סיארה:5|סידל:5|סיטל:5|סיטרה:5|סייג':5|סייה:5|סייל:5|סילוון:5|סילויו:5|סילון:5|סילנה:5|סילקה:5|סינאי:5|סינטאיו:5|סינטו:5|סיסר:5|סירו:5|סירלה:5|סירנוש:5|סירפה:5|סיתוונית:5|סל:5|סלאמנש:5|סלוינה:5|סלמאווית:5|סלשי:5",
  "סמאיה:5|סמילה:5|סעודה:5|סעידו:5|ספיאגר:5|ספיעלם:5|סראוורק:5|סרוורק:5|סתווית:5|עד-אל:5|עדהאל:5|עדי-אל:5|עדי-חנה:5|עדי-יהודית:5|עדי-רחל:5|עדיאור:5|עדיניה:5|עדלינה:5|עדן-אור:5|עובי:5|עוזיאלה:5|עוזרי:5|עולמית:5|עופר-משה:5|עזרא-עוז:5|עידו-אברהם:5|עידו-חיים:5|עיידן:5|עיילה:5|עייני:5|עימבר:5|עימיאל:5|עין-בר:5|עיש:5|עיתי:5|עלזה:5|עליזה-אליס:5|עלמיא:5|עלמנאט:5|עמידרור:5|עמישר:5|עמיתה:5|עמרי-משה:5|ענבל-רחל:5|ענבלי:5|עניתה:5|עפיה:5|עצמאות:5|עקביא:5|ערן-אהרון:5|עשורה:5|פאוול:5|פאוזיה:5|פאריד:5|פביאולה:5",
  "פזיל:5|פטיגה:5|פטיה:5|פטנו:5|פיוט:5|פיטיגו:5|פייבן:5|פילקס:5|פינו:5|פיני-פנחס:5|פיקדה:5|פל:5|פלאית:5|פלבי:5|פלגה:5|פלוריט:5|פלורנץ:5|פלייר:5|פלין:5|פליצ'יה:5|פליק:5|פלמירה:5|פלקס:5|פמי:5|פן:5|פנה:5|פנחס-פיני:5|פנטאביל:5|פנטאה:5|פנטאו:5|פנטביל:5|פנלה:5|פנלופ:5|פסקו:5|פצום:5|פקרתה:5|פר:5|פראג'י:5|פרג'ולה:5|פרדו:5|פרדריקו:5|פרהם:5|פרוק:5|פרזאנה:5|פרחנאז:5|פרידמן:5|פריווא:5|פרימן:5|פרין:5|פרינס:5|פרני:5|פרנסי:5|פרנציסקו:5|פשי:5|פתר:5|צ'אק:5|צ'ד:5|צ'ינציה:5|צ'סלב:5|צאלי:5|צבטלינה:5|צביחה:5|צגייה:5",
  "צהאיה:5|ציון-חי:5|ציטא:5|ציניה:5|צעריל:5|צפונה:5|צפור:5|צריל:5|צרל:5|קאסאייה:5|קארוליין:5|קארולין:5|קארלה:5|קברטו:5|קודש:5|קוללץ':5|קומה:5|קומלאצ'או:5|קונסואלה:5|קונסואלו:5|קוסטיאנטין:5|קוסטין:5|קוקיט:5|קורווין:5|קטו:5|קטינה:5|קידאנו:5|קיוון:5|קיידן:5|קיסר:5|קירינה:5|קירק:5|קלאדיו:5|קלוא:5|קלודיט:5|קלודת:5|קלוין:5|קלימנט:5|קלם:5|קלמוורק:5|קמיי:5|קמיע:5|קסאיא:5|קסו:5|קפיאלו:5|קראיג:5|קריינדי:5|קרימה:5|קריסטה:5|קריסטן:5|קרליין:5|קשינה:5|קשירו:5|ראבן:5|ראבקה:5|ראג':5|ראואל:5|ראובין:5|ראובל:5",
  "ראובן-בן:5|ראובן-רובי:5|ראיאן:5|ראיס:5|ראמון:5|ראציל:5|רבזי:5|רבנה:5|רגי:5|רהים:5|רהם:5|רואית:5|רודין:5|רוזאליה:5|רוזמרין:5|רוטם:5|רויא:5|רולאן:5|רומנה:5|רונלה:5|רוסטי:5|רוספו:5|רועי-דוד:5|רועי-יהודה:5|רועיאל:5|רוקסולנה:5|רושאל:5|רושן:5|רזיל:5|רחום:5|רחי:5|רחימה:5|רחל-רלי:5|רחמי:5|רחנה:5|רי:5|ריאלה:5|ריבין:5|ריהאנה:5|ריוי:5|ריילין:5|ריימונדה:5|ריינלדו:5|רינת-רגינה:5|ריסטה:5|ריסיא:5|ריסן:5|ריספה:5|ריפת:5|ריצה:5|רכל:5|רלי-רחל:5|רליצה:5|רמאון:5|רמיר:5|רמל:5|רן-רחמים:5|רנין:5|רנלד:5|רעייה:5|רקה:5",
  "רשלי:5|רשפיל:5|שאבי:5|שאילה:5|שאלי:5|שאמבל:5|שאמיל:5|שאנטי:5|שאשטו:5|שבקט:5|שבתאי-שבי:5|שגאיה:5|שגאנש:5|שהאב:5|שולא:5|שוליקה:5|שומרית:5|שוקרי:5|שושיה:5|שחר-יוסף:5|שחרם:5|שטערנא-שרה:5|שטרנע:5|שי-אברהם:5|שי-שבתאי:5|שיבון:5|שידה:5|שיוה:5|שילגית:5|שימטו:5|שימרת:5|שיסל:5|שיפרא:5|שיפרית:5|שיר-שרה:5|שיראלי:5|שירי-לי:5|שירציון:5|שירתאל:5|שלהבית:5|שלויה:5|שלומון:5|שלומי-שלמה:5|שלומצא:5|שלין:5|שלמור:5|שמואל-דוד:5|שמואל-חי:5|שמואל-סמי:5|שמחת:5|שמעון-חי:5|שמעון-מאיר:5|שמעון-משה:5|שמריאל:5|שנאן:5|שנהאל:5",
  "שפדיה:5|שפית:5|שפרינצי:5|שרה-שרי:5|שרון-שמעון:5|שרי-שרה:5|שרילין:5|שריקה:5|שרשלום:5|ש״י:5|תדרוס:5|תהלל:5|תורכיה:5|תיא:5|תים:5|תיקווה:5|תירי:5|תמורי:5|תמרין:5|תספה:5|תריק:5"
].join('|');



var NAME_FIX_RATIO = 20;     // שם נדיר מתוקן לשם שנשמע אותו דבר רק אם השני נפוץ פי 20 לפחות
var NAME_RARE_MAX = 200;     // ...ורק אם השם הנדיר נושאים פחות מ-200 איש
var NAME_PICK_RATIO = 3;     // שם שלא ברשימה מתוקן לשם הנפוץ שנשמע כמוהו, רק אם הוא נפוץ פי 3 מהבא אחריו
var NAME_ALT_SHARE = 0.2;    // "יש איות נוסף": שם שנשמע אותו דבר ונושאים אותו לפחות 20% מהשם שנבחר

// מפתח "שמיעתי": אותיות שנשמעות אותו דבר מקבלות אותו סימן
// ת=ט, ק=כ, ח=כ, ע=א, ש=ס, אותיות סופיות, וו=ו, יי=י, ה בסוף=א
function phoneticKey_(w) {
  var x = String(w || '').replace(/["'״׳\s\-]/g, '')
    .replace(/ך/g, 'כ').replace(/ם/g, 'מ').replace(/ן/g, 'נ').replace(/ף/g, 'פ').replace(/ץ/g, 'צ')
    .replace(/ת/g, 'ט').replace(/ק/g, 'כ').replace(/ח/g, 'כ').replace(/ע/g, 'א').replace(/ש/g, 'ס')
    .replace(/וו+/g, 'ו').replace(/יי+/g, 'י');
  if (x.length > 2 && /ה$/.test(x)) x = x.slice(0, -1) + 'א';
  return x;
}

var NAMES_IDX_ = null;   // נבנה פעם אחת בכל הרצה

function namesIndex_() {
  if (NAMES_IDX_) return NAMES_IDX_;
  var idx = { first: {}, firstKey: {}, sur: {} };
  FIRST_NAMES_DATA.split('|').forEach(function (p) {
    var i = p.lastIndexOf(':'), name = p.slice(0, i), cnt = Number(p.slice(i + 1));
    var n = normSpell_(name);
    if (!idx.first[n] || idx.first[n].c < cnt) idx.first[n] = { name: name, c: cnt };
    var k = phoneticKey_(name);
    (idx.firstKey[k] = idx.firstKey[k] || []).push({ name: name, c: cnt });
  });
  if (typeof SURNAMES_DATA !== 'undefined') SURNAMES_DATA.split('|').forEach(function (p) {
    var i = p.lastIndexOf(':');
    idx.sur[normSpell_(p.slice(0, i))] = true;
  });
  // תוספות מהגיליון (נשמרות בזיכרון ל-10 דקות, כדי שכל שלב בשיחה לא יחכה לגיליון)
  var extra = null, cache = CacheService.getScriptCache();
  try { extra = JSON.parse(cache.get('extra_names_v1') || 'null'); } catch (e) {}
  if (!extra) {
    extra = [];
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('שמות נוספים');
    if (sh && sh.getLastRow() > 1) extra = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]); });
    try { cache.put('extra_names_v1', JSON.stringify(extra), 600); } catch (e) {}
  }
  if (extra.length) {
    extra.map(function (x) { return [x]; }).forEach(function (r) {
      String(r[0]).trim().split(/\s+/).forEach(function (w) {
        if (!w) return;
        var n = normSpell_(w);
        if (!idx.first[n]) idx.first[n] = { name: w, c: 1000000 };      // שם שהוספת ידנית לא "יתוקן"
        idx.sur[n] = true;
      });
    });
  }
  Object.keys(idx.firstKey).forEach(function (k) { idx.firstKey[k].sort(function (a, b) { return b.c - a.c; }); });
  NAMES_IDX_ = idx;
  return idx;
}

// מחזיר את השם בכתיב הנכון, או null אם אין שם מוכר שנשמע כמוהו
function knownName_(word, idx) {
  var hit = idx.first[normSpell_(word)];
  var group = idx.firstKey[phoneticKey_(word)] || [];
  var top = group[0];
  if (hit) {
    // שם קיים אבל נדיר מאוד, ויש שם שנשמע אותו דבר ונפוץ הרבה יותר ("תלי" -> "טלי")
    if (top && top.name !== hit.name && hit.c < NAME_RARE_MAX && top.c >= hit.c * NAME_FIX_RATIO) return top.name;
    return hit.name;
  }
  if (!top) return null;
  if (group.length === 1 || top.c >= group[1].c * NAME_PICK_RATIO) return top.name;
  return null;   // כמה שמות נפוצים נשמעים אותו דבר - לא מנחשים
}

// שם אחר שנשמע אותו דבר ונפוץ מספיק כדי שיהיה ספק (למשל אהרן / אהרון)
function altSpelling_(name, idx) {
  var me = idx.first[normSpell_(name)];
  if (!me) return null;
  var group = idx.firstKey[phoneticKey_(name)] || [];
  for (var i = 0; i < group.length; i++) {
    var g = group[i];
    if (normSpell_(g.name) !== normSpell_(name) && g.c >= me.c * NAME_ALT_SHARE) return g.name;
  }
  return null;
}

// מתקן את הכתיב של השם הפרטי ושל שם האישה.
// מחזיר הערות על כל שם שתוקן, או שיש לו איות נוסף נפוץ (אז נבחר הנפוץ, והרישום יסומן "שם תוקן")
function fixGivenNames_(d) {
  var notes = [];
  if (!d) return notes;
  var idx = namesIndex_();
  ['first', 'wife'].forEach(function (f) {
    if (!d[f]) return;
    d[f] = d[f].split(' ').map(function (w) {
      var fixed = knownName_(w, idx);
      if (!fixed) return w;
      if (normSpell_(fixed) !== normSpell_(w)) {
        notes.push('נשמע "' + w + '", נכתב "' + fixed + '"');
      } else {
        var alt = altSpelling_(fixed, idx);
        if (alt) notes.push('"' + fixed + '" - יש גם איות "' + alt + '"');
      }
      return fixed;
    }).join(' ');
  });
  return notes;
}

// שמות שלא נמצאו ברשימות: שמות פרטיים, ושם משפחה
function unknownGivenNames_(d) {
  if (!d) return [];
  var idx = namesIndex_(), out = [];
  ['first', 'wife'].forEach(function (f) {
    (d[f] || '').split(' ').forEach(function (w) {
      if (w && !idx.first[normSpell_(w)]) out.push(w);
    });
  });
  var last = (d.last || '').trim();
  var haveSur = typeof SURNAMES_DATA !== 'undefined';
  if (haveSur && last && !idx.sur[normSpell_(last)]) {
    var parts = last.split(' ');
    var ok = parts.length > 1 && parts.every(function (w) {
      return idx.sur[normSpell_(w)] || /^(בן|בר|אבן|די|דה|אל|בית|ה)$/.test(w);
    });
    if (!ok) out.push(last + ' (שם משפחה)');
  }
  return out;
}

function createNamesTab_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSheetByName('שמות נוספים')) return;
  var sh = ss.insertSheet('שמות נוספים');
  sh.setRightToLeft(true);
  sh.getRange(1, 1).setValue('שמות שחסרים ברשימה (שם פרטי או שם משפחה, אחד בכל שורה)').setFontWeight('bold');
  sh.setColumnWidth(1, 320);
}

// ======== Surnames.gs
// ================================================================
//  10,000 שמות המשפחה הנפוצים בקרב יהודים (מקור: הלשכה המרכזית לסטטיסטיקה)
//  שם:כמה אנשים נושאים אותו. הקובץ משמש את Names.gs לסימון שם משפחה לא מוכר.
// ================================================================
var SURNAMES_DATA = [
  "כהן:226582|לוי:132530|מזרחי:40237|פרץ:36033|ביטון:33977|פרידמן:26752|אברהם:25563|דהן:25210|כץ:23570|אזולאי:22037|מלכה:21561|דוד:19790|חדד:18587|עמר:18524|אוחיון:18429|גבאי:18329|יוסף:17583|קליין:17454|לוין:16182|שפירא:16132|בן דוד:15956|סגל:15858|אדרי:15629|אשכנזי:15518|משה:14701|חזן:14328|שורץ:14076|טל:13810|רוזנברג:13738|חן:13684|אוחנה:13499|יצחק:13363|יעקב:13188|שטרן:13030|גרינברג:12590|בר:12463|שלום:12448|גולן:12403|בכר:12372|אליהו:12149|אלבז:12073|דיין:11962|שמש:11935|סויסה:11895",
  "גולדשטיין:11738|מאיר:11666|מור:11665|נחום:11576|אטיאס:11446|שרעבי:11264|לביא:11235|וייס:11218|ששון:11184|פלדמן:11117|ברוך:10797|בן חמו:10768|ממן:10766|עובדיה:10706|מימון:10687|גולדברג:10581|אסולין:10472|אלון:10459|וקנין:10456|שחר:10260|רובין:10073|רבינוביץ:9852|אמסלם:9712|שוורץ:9646|עזרא:9527|הרשקוביץ:9505|חיים:9460|ברקוביץ:9418|סבג:9302|קדוש:9133|יפרח:9077|ישראל:8809|מילר:8608|גרוס:8503|סופר:8452|הראל:8434|סולומון:8403|לב:8381|קפלן:8357|קורן:8263|צור:8201|אברמוב:8079|יצחקי:7995|שרון:7978",
  "יחזקאל:7965|דניאל:7954|דדון:7939|רחמים:7931|גוטמן:7880|ישראלי:7872|רז:7817|רוזן:7778|פישר:7679|אהרוני:7674|שושן:7614|הרוש:7612|בנימין:7558|ברגר:7475|שמואל:7437|אדלר:7430|פרנקל:7421|צרפתי:7350|חיון:7317|דוידוב:7290|שכטר:7282|נגר:7249|ליבוביץ:7218|מלול:7111|רוזנפלד:7107|אורן:7079|יהודה:7001|ליפשיץ:6923|בן שושן:6912|פוקס:6898|אסרף:6884|גל:6877|גולדמן:6844|ברק:6830|אהרן:6829|רוט:6654|פולק:6623|ליברמן:6599|שטרית:6581|פלד:6543|אברמוביץ:6518|מויאל:6491|סלע:6442|מרקוביץ:6396|אלפסי:6380|שטיין:6288",
  "זוהר:6255|ראובן:6228|נסים:6150|שלו:6094|אהרון:6068|זיו:6004|צדוק:5984|חסון:5983|ויצמן:5975|תורגמן:5933|דרעי:5928|סלומון:5915|אביטן:5903|שוקרון:5860|רוזנטל:5853|הלוי:5843|גואטה:5826|קאופמן:5807|לוגסי:5795|מנחם:5770|פלג:5737|זילברמן:5723|מיכאלי:5723|גולדנברג:5677|בן חיים:5640|שמעוני:5628|הררי:5571|יעקובוב:5569|מנשה:5561|מלמד:5502|מועלם:5480|פריד:5480|גוטליב:5475|הירש:5471|ברכה:5461|מרדכי:5453|אוזן:5433|וולף:5433|שאול:5415|דגן:5398|הורוביץ:5355|דויטש:5321|אביטבול:5289|שמואלי:5284|נעים:5283",
  "אברהמי:5275|ברנשטיין:5266|נוימן:5177|פנחס:5173|סבן:5158|עטיה:5146|שניידר:5145|קוגן:5109|הופמן:5104|אילוז:5100|קרן:5088|בוזגלו:5081|שקד:5067|זינגר:5058|צברי:5048|יונה:5042|גרוסמן:5040|רובינשטיין:5004|תורג'מן:4995|בן סימון:4988|אשר:4984|שיטרית:4983|חמו:4968|טויטו:4959|בראון:4913|כחלון:4889|פרי:4887|שלמה:4883|ארביב:4865|ברמן:4845|שגב:4780|שדה:4775|בוסקילה:4774|אלימלך:4772|פינטו:4771|בן משה:4765|דנינו:4763|נתן:4754|דרור:4748|אליאס:4747|יוסופוב:4746|יעקבי:4745|בן עמי:4727|לרנר:4720|אביטל:4704",
  "שור:4704|אלקיים:4696|רביבו:4688|שבתאי:4676|זהבי:4673|גרין:4666|ברדה:4645|נחמני:4625|חיימוב:4624|שני:4613|שם טוב:4610|ספיר:4587|פורת:4576|בלום:4545|כהנא:4540|מוסקוביץ:4539|ויס:4514|שמיר:4500|פז:4460|הלל:4459|פישמן:4443|אלקובי:4437|וינברג:4437|אפשטיין:4428|דביר:4379|משיח:4371|עמרם:4365|מושקוביץ:4364|נחמיאס:4329|קרמר:4297|רון:4297|סרוסי:4248|אביב:4247|לנדאו:4235|שמעון:4227|אנגל:4222|עוזרי:4218|גליק:4212|מנדל:4212|אלמלח:4210|חביב:4209|שפר:4192|דמרי:4180|משולם:4155|ווקנין:4147|וינר:4138|שריקי:4135",
  "גורן:4133|רוטנברג:4130|זמיר:4128|ארז:4121|גמליאל:4093|בן הרוש:4084|אבוטבול:4059|רגב:4040|יעקובוביץ:4038|בוחבוט:4028|רוטמן:4017|מדר:4014|בן עזרא:4009|הדר:4007|זגורי:4006|שטיינברג:3994|פאר:3981|צמח:3972|יעקובי:3940|קמחי:3889|מוזס:3884|אבני:3883|זכריה:3861|רונן:3860|ניר:3856|טולדנו:3848|ברזילי:3846|בן יוסף:3815|שרביט:3814|חי:3812|יפה:3806|פוגל:3798|הורביץ:3796|מאור:3772|כספי:3767|גור:3742|פחימה:3717|להב:3713|פרקש:3710|אמיר:3704|מרציאנו:3697|חלפון:3692|כרמי:3678|מכלוף:3672|בקר:3670|איפרגן:3639",
  "ויסמן:3638|מרגלית:3629|שגיא:3614|אלוני:3613|בצלאל:3599|בן לולו:3591|יפת:3588|פדידה:3564|פינקלשטיין:3562|סבח:3560|ארליך:3557|דהאן:3542|גרינפלד:3531|ווייס:3509|פרל:3487|דקל:3478|מזור:3457|שי:3453|מסיקה:3445|חורי:3436|אופיר:3435|דורון:3435|גורדון:3423|אברגל:3416|שרף:3413|שלזינגר:3407|דרורי:3402|עובד:3401|צוקרמן:3388|שולמן:3381|טייב:3378|רזניק:3375|עזר:3369|איבגי:3364|דוידוביץ:3363|מרום:3362|ניסן:3349|פרחי:3348|סימון:3347|מנצור:3318|איצקוביץ:3312|הרמן:3311|נאור:3311|סלם:3311|עזרן:3308|קינן:3305",
  "אלוש:3300|שביט:3299|רפאל:3296|ויזל:3287|הלר:3274|הלפרין:3244|גרשון:3238|אמר:3234|לזר:3226|עוז:3194|אלמוג:3191|נבון:3188|סימן טוב:3180|לייבוביץ:3153|סעדה:3137|בן זקן:3136|ירושלמי:3131|ברגמן:3130|סעדון:3128|ברנס:3127|וסרמן:3122|סיני:3116|דהרי:3096|פורמן:3092|תמיר:3071|גולד:3069|ימין:3066|בן שבת:3059|גלעד:3054|מן:3048|פרנק:3047|קרני:3045|רוזנבלום:3033|שרמן:3033|שוחט:3023|גיל:3017|רפאלי:3012|פרנקו:3010|רייך:3009|פרטוש:3008|איסקוב:2992|בלוך:2988|חסן:2978|אלטמן:2966|איתן:2961|עיני:2961|מזוז:2960",
  "אור:2954|נהרי:2950|שרייבר:2941|גנון:2939|בן שמעון:2928|עטר:2915|גינזבורג:2913|שפיר:2912|זהר:2910|גבע:2909|גבריאל:2901|נפתלי:2883|ורדי:2867|קראוס:2858|נאמן:2847|גורביץ:2845|עמית:2844|בן אבו:2842|ואקנין:2842|חסיד:2842|בן יעקב:2840|אמזלג:2823|זריהן:2820|לסרי:2818|טרבלסי:2808|ראובני:2808|בוקובזה:2796|שבת:2793|גלזר:2790|כוכבי:2766|אפרתי:2765|איטח:2764|גז:2761|וקסלר:2759|סרור:2758|בן ישי:2755|שושני:2753|חגבי:2750|גלעדי:2736|קצב:2732|נקש:2729|סיבוני:2729|גלבוע:2726|רביב:2724|מרקוס:2722|גוזלן:2721",
  "ארבל:2718|גולדשטין:2718|חייט:2718|יהושע:2713|לנקרי:2698|ברנר:2697|רוזנבלט:2692|עזריה:2690|פרלמן:2687|וייסמן:2686|עמיר:2686|בוטבול:2678|אסייג:2670|גרבי:2666|מנור:2665|עמוס:2660|זנו:2656|ארד:2652|חכמון:2651|אמויאל:2650|חיימוביץ:2644|בורוכוב:2642|שמחי:2634|רוזנבאום:2630|שמאי:2621|בן יהודה:2619|אליה:2598|גלר:2597|ברון:2596|ינאי:2595|ויינר:2591|שחם:2590|פיטוסי:2589|גפן:2587|בראל:2580|זילברשטיין:2577|מיכאל:2573|איזנברג:2571|צימרמן:2569|לאופר:2564|אקרמן:2541|מגן:2539|בן שטרית:2535|לבקוביץ:2533",
  "טובול:2532|אריאל:2531|כרמלי:2531|זילברברג:2528|כרמל:2519|אלמליח:2518|שפיגל:2515|מור יוסף:2511|רוזנר:2509|בוחניק:2500|דן:2489|בן צבי:2487|לוזון:2486|אמיתי:2481|רפפורט:2478|בן ברוך:2472|גונן:2469|אבו:2463|אמינוב:2456|בן ארי:2450|זלצמן:2450|בן שימול:2448|ברבי:2442|לוריא:2440|ביתן:2438|בורשטיין:2434|אפללו:2432|שטיינר:2430|יעיש:2424|ארזי:2422|נוי:2422|חפץ:2420|כלפון:2416|שטרנברג:2416|ענבר:2413|אריה:2390|טובי:2373|אפרים:2371|הרשקו:2365|זכאי:2364|בן נון:2359|קטן:2357|טלקר:2356|אונגר:2355|יצחקוב:2353",
  "דניאלי:2348|אריאלי:2347|שוסטר:2342|עוזיאל:2327|אהרונוב:2325|טבול:2317|רבי:2316|יחיא:2313|שר:2313|ימיני:2297|צוקר:2297|אבקסיס:2292|פיין:2292|עמרני:2287|ברנד:2279|קדם:2277|אלישע:2276|זילבר:2274|מקונן:2270|שלם:2260|חכם:2258|מדמון:2256|קניג:2252|ברונשטיין:2251|זרביב:2238|שוורצמן:2238|רייכמן:2221|מורד:2218|רותם:2215|שפיצר:2214|ויזמן:2209|ספקטור:2209|וויס:2204|רחמני:2204|אברג'ל:2202|מאירי:2202|ציון:2202|בורנשטיין:2200|קופמן:2200|דותן:2186|שיף:2186|אילון:2185|מנדלסון:2177|זאבי:2176|גיגי:2172|נדב:2162",
  "היימן:2159|ויינשטיין:2156|קופרמן:2153|רם:2152|סלמן:2150|אלחרר:2148|ניימן:2147|זקס:2146|רווח:2143|פרבר:2135|שובל:2134|גזית:2130|רייס:2130|כדורי:2128|גויטע:2122|ירון:2118|רצון:2113|בק:2111|רויטמן:2111|שפירו:2111|עטייה:2108|בר און:2107|חממי:2100|סלמה:2094|רוקח:2094|זקן:2093|אשל:2087|ישי:2087|בנימיני:2083|מדינה:2075|נוה:2074|וינברגר:2070|חדאד:2070|מרקו:2068|קידר:2068|אלגרבלי:2067|דיאמנט:2066|קציר:2063|מעלם:2062|בסון:2047|מעוז:2044|רומנו:2044|סייג:2040|סער:2036|דוידי:2034|אדר:2033|קקון:2026",
  "ועקנין:2025|עקיבא:2025|מאירוביץ:2021|ביבי:2014|דבוש:2013|סבאג:2004|צבי:2004|סמואל:2002|נחמן:1996|גרבר:1993|צוברי:1983|יהב:1982|ולדמן:1976|חזיזה:1970|לויט:1969|ארונוב:1967|אלקלעי:1966|גלמן:1966|בן שלום:1965|ברקאי:1954|קליימן:1954|גורביץ':1952|קויפמן:1951|יניב:1946|אייזנברג:1944|בן נעים:1942|אבידן:1939|אלמקייס:1939|קושניר:1929|רוטשילד:1928|דור:1925|חכים:1924|גרינולד:1920|גפני:1919|סיטבון:1918|מירון:1914|שבו:1912|שטראוס:1907|ברדוגו:1901|זפרני:1900|טאוב:1898|מושייב:1887|קסלר:1883|אילן:1873|נזרי:1872",
  "אביבי:1867|בלוי:1867|אפל:1862|זלצר:1859|פדלון:1858|שהרבני:1857|קלמן:1855|חג'ג':1854|חגג:1853|ברמי:1851|גנץ:1850|מליחי:1849|בניטה:1848|אוליאל:1847|אורבך:1845|גלילי:1845|קלר:1845|אפריאט:1842|ונונו:1838|שלי:1838|סנדלר:1837|בן ציון:1836|רובינוב:1829|בן גיגי:1828|מעודה:1828|מימוני:1820|עשור:1819|בלומנפלד:1817|עמיאל:1817|בובליל:1814|בניסטי:1812|טסלר:1808|יוגב:1807|מלאכי:1805|בוארון:1804|וידר:1804|קאהן:1801|דורי:1798|פנחסוב:1794|ניסנוב:1789|קגן:1787|גולדשמידט:1785|אטיה:1779|בוהדנה:1777|שיין:1777",
  "טננבאום:1774|סהר:1774|נבו:1772|שוקר:1768|ליבנה:1767|מנדלוביץ:1767|סעדיה:1763|פלח:1763|אייזנבך:1762|יערי:1761|רום:1759|אלמו:1758|פורטנוי:1758|מישייב:1757|הולצמן:1755|מינץ:1755|רפופורט:1753|בכור:1750|אלעזר:1748|אסף:1746|הבר:1741|מלכי:1741|בטיטו:1740|בוגנים:1737|דייטש:1733|הכט:1728|זוארץ:1728|מרק:1728|מלר:1727|רביד:1726|גורליק:1725|נחשון:1725|רשף:1721|זגדון:1718|בן אברהם:1717|דבש:1715|אוסטרובסקי:1713|פנקר:1712|הרץ:1710|ברזני:1709|אבירם:1704|מצליח:1704|עסיס:1703|קנטור:1703|לשם:1695|יאיר:1694",
  "יופה:1690|לרר:1689|מלסה:1687|תשובה:1685|דסה:1683|מרסיאנו:1682|נח:1682|עבודי:1682|אבישר:1681|גרינשטיין:1681|אלמלך:1680|חורש:1678|בשארי:1675|צדיק:1669|קלדרון:1668|ברוק:1666|ליכטנשטיין:1657|סולטן:1655|קנפו:1655|תנעמי:1652|שער:1648|טביב:1646|קמינסקי:1645|דנון:1644|שלומי:1643|ליבשיץ:1640|ללוש:1638|נדלר:1638|ינקו:1635|רבינוביץ':1635|בנישו:1632|דמתי:1627|וינשטיין:1627|גולדפרב:1626|הס:1626|באום:1623|בוכריס:1623|יום טוב:1623|ציוני:1622|קובי:1622|רוטשטיין:1622|אורנשטיין:1621|סיון:1621|מורגנשטרן:1619",
  "הוכמן:1618|לוינגר:1618|רוסו:1615|סיטון:1611|שקולניק:1611|דגני:1606|פלס:1604|סלמון:1602|פדר:1600|נעמן:1596|גרינבאום:1595|יוספי:1594|בירן:1592|פרלמוטר:1591|שהם:1591|מתתיהו:1590|פנחסי:1590|שליט:1588|שילה:1587|אדלשטיין:1586|גליקמן:1586|רוזנצויג:1586|לופו:1585|ניצן:1584|יזדי:1582|זוסמן:1580|בן שיטרית:1578|פיש:1576|קרישבסקי:1575|ברקו:1571|מיארה:1571|בן יאיר:1570|רפאילוב:1568|הלפרן:1566|בארי:1565|בלאו:1563|דנילוב:1562|אליאב:1557|דרי:1554|בן עטר:1551|גברילוב:1551|ונטורה:1550|כפיר:1550|סאסי:1550",
  "דאבוש:1549|פריימן:1547|מלצר:1546|בן פורת:1543|אטדגי:1539|חנוכייב:1539|שמילוביץ:1538|חסין:1533|ברזלי:1532|בריל:1531|הכהן:1531|עדני:1531|מילשטיין:1530|מרגוליס:1528|דנן:1527|שמחון:1527|אבייב:1526|דסטה:1524|פסח:1524|גיאת:1523|דואק:1523|אלמקיס:1522|יעקובסון:1520|קורץ:1518|בן שמחון:1508|עופר:1506|בר לב:1503|וינשטוק:1502|לוינסון:1502|לרמן:1496|ובר:1494|ארצי:1490|ניב:1490|עוזר:1490|שמר:1488|קנר:1486|מולה:1484|שרגא:1484|בן ארוש:1483|חנוכה:1483|ברנע:1482|חזות:1478|הולנדר:1476|תמם:1476|ספיבק:1475",
  "אקשטיין:1474|בנימינוב:1473|סיסו:1469|עידן:1467|גולדין:1465|סיגל:1464|גרינבוים:1463|נתנאל:1463|אייל:1462|פינחסוב:1462|פינקל:1462|הרפז:1461|אשורוב:1455|ברנט:1455|זיסמן:1452|שטינברג:1448|לזרוביץ:1445|מלכא:1444|שאולוב:1441|אלדר:1440|אסא:1440|בירנבאום:1440|בראונשטיין:1440|קופר:1440|טננבוים:1431|ארנון:1430|ברקן:1430|אהרונוביץ:1429|גניש:1429|פרג:1429|מדמוני:1428|אלי:1427|קריאף:1427|אזרד:1422|גדסי:1421|נחמיה:1420|חנן:1419|אסור:1418|נצר:1417|שוב:1416|שרוני:1412|ישעיהו:1407|שלוש:1406|אולמן:1403|גרובר:1402",
  "לדרמן:1402|בורשטין:1399|סומך:1399|בן יצחק:1398|וגנר:1398|וינגרטן:1398|אלול:1396|ברלין:1396|יחיאל:1395|מיכאילוב:1395|מנגיסטו:1395|גבריאלי:1392|קרויטורו:1391|שאלתיאל:1391|עזריאל:1390|ירקוני:1388|לקס:1386|שניר:1385|זק:1380|דורפמן:1379|זר:1379|אללוף:1376|ברודסקי:1376|סודרי:1374|אבן:1373|חבר:1373|סמט:1372|צדקה:1369|רבין:1364|וולפסון:1362|גולדברגר:1360|דולב:1357|וקסמן:1355|שקורי:1354|גרינבלט:1352|אליעזר:1350|משעלי:1348|סופיר:1348|נודלמן:1347|ישר:1346|רוזין:1346|אופק:1344|בלולו:1344|הורן:1341",
  "בלומנטל:1335|בינדר:1329|ביסמוט:1329|גרנות:1329|טפר:1329|אלתר:1326|שחף:1324|הוד:1323|קוטלר:1323|אדרעי:1322|ורד:1322|פסטרנק:1322|פורטל:1320|עמנואל:1319|דר:1317|טסמה:1317|ניאזוב:1314|גוילי:1313|שחורי:1313|מחלוף:1311|סעד:1310|קריספין:1309|ברונר:1306|דואני:1306|רובינשטין:1305|גיא:1303|פרדה:1302|פרידלנדר:1302|אלחדד:1301|גרימברג:1301|דינר:1301|תם:1301|טמיר:1300|גת:1295|גרינוולד:1291|שבח:1291|ביטן:1290|עצמון:1290|אפרת:1289|דנציגר:1289|בלס:1286|עבו:1285|צפריר:1285|קרואני:1285|רוזנבוים:1285|ויסברג:1284",
  "בן צור:1283|שנקר:1281|דנה:1279|דמארי:1278|מחלב:1274|עדרי:1274|פרס:1273|והב:1272|חגי:1272|יגר:1272|בן-דוד:1271|מגידש:1271|בן שלמה:1270|בלאי:1268|פרוינד:1267|מנשרוב:1266|סולימן:1262|קורקוס:1262|נוריאל:1260|שיפמן:1260|ויינברג:1259|סולימני:1257|דדוש:1254|רוח:1254|חגאג:1248|לוסטיג:1247|דבורה:1245|ממו:1242|אגרונוב:1241|גרמן:1241|פיליפ:1241|סעיד:1239|עמרן:1239|סלוצקי:1237|פיינשטיין:1235|בלנק:1231|חשין:1231|מרדכייב:1231|אטלן:1230|ליטבק:1228|המר:1227|אליאסי:1224|פינק:1224|אלטר:1222|מרגולין:1221",
  "סירוטה:1221|מרכוס:1217|גביש:1216|בן בסט:1214|ניניו:1214|לבנון:1209|פרוכטר:1203|בנאי:1201|משען:1201|ישראילוב:1200|רוזנשטיין:1199|אזרזר:1198|זיתוני:1198|מורי:1198|גוטסמן:1196|הרטמן:1193|ענתבי:1193|אוקנין:1191|ברוש:1191|דרוקר:1191|בשן:1190|שץ:1190|בבייב:1188|בידרמן:1188|בן שלוש:1184|אבגי:1183|יהודאי:1179|סוסן:1179|בן חיון:1177|גבריאלוב:1177|זומר:1174|יגודייב:1174|אביסרור:1171|מוסרי:1168|אלמקיאס:1166|פליישמן:1166|צרור:1166|לחיאני:1165|מילמן:1163|כליף:1162|זיידמן:1161|חנניה:1161|גרשוני:1160",
  "אלקבץ:1159|בן דור:1159|מיטלמן:1158|מטלון:1157|ידיד:1156|קרול:1152|מעטוף:1151|רוזמן:1150|ברהום:1149|נידם:1148|קול:1147|שרם:1146|סילבר:1145|רוימי:1144|סוויסה:1143|שריג:1143|מורנו:1142|רוס:1142|גלאם:1141|צורף:1141|סוקולובסקי:1140|שוהם:1134|וקס:1131|עדן:1131|אגסי:1130|שגיב:1128|למברגר:1127|סיאני:1127|בן אריה:1126|שניאור:1126|עבדי:1124|ערוסי:1124|שמעיה:1124|וינטר:1123|אחרק:1121|גלבר:1121|אלבוים:1120|טולידנו:1119|אדמוני:1118|דבי:1118|פרדו:1118|קשת:1117|ריבקין:1117|חבה:1116|קדמי:1116|בדש:1114|הלמן:1114",
  "רקח:1112|לנג:1111|אגמון:1110|נוסבאום:1110|שירי:1109|שמאילוב:1109|ריבלין:1108|ארדיטי:1107|עמירה:1104|פרימן:1104|שלומוביץ:1104|דבח:1103|מוסאי:1100|פומרנץ:1099|ארגמן:1098|מחפוד:1098|בן שמואל:1096|שלומוב:1096|וייצמן:1095|שמידט:1095|קופל:1094|קליינר:1094|וינשטין:1091|קרביץ:1091|קורנפלד:1090|ליטמן:1089|נמני:1089|שינפלד:1089|כפרי:1088|פטל:1086|שיש:1084|קליינמן:1083|חייקין:1082|לבל:1082|אייזן:1081|סידי:1081|רוז:1080|שיר:1080|טאובר:1078|אבבה:1076|זסלבסקי:1076|לנגר:1075|קריגר:1075|גלוזמן:1074|כליפה:1074",
  "טקלה:1073|חזוט:1071|קרויזר:1070|אלבו:1068|גרון:1068|ליבר:1066|סרי:1066|גודמן:1065|ארזואן:1064|פרנס:1064|ורשבסקי:1063|טולדו:1063|אנקרי:1062|לניאדו:1062|פפר:1062|קהלני:1060|צ'קול:1059|ויספיש:1058|לבני:1057|אלמגור:1055|חיות:1055|לוסקי:1055|ברוכים:1054|אשד:1053|דלאל:1052|וינקלר:1052|טורגמן:1052|מנשירוב:1052|פריינד:1052|ורסנו:1051|ינקוביץ:1051|שניצר:1048|טלר:1047|סבו:1047|עבאדי:1044|קריכלי:1044|רביע:1044|זנזורי:1043|דלל:1042|ברש:1040|לוק:1040|עדי:1039|ליאון:1038|ניסני:1037|חסאן:1036|קבדה:1036",
  "לפידות:1035|אטינגר:1034|ברנשטין:1032|בירנבוים:1031|עוקשי:1031|צרויה:1030|טואיטו:1029|דריי:1028|הללי:1028|חבושה:1028|מסורי:1028|שניידרמן:1028|גטהון:1027|ברקת:1026|זילברשטין:1026|נוסבוים:1023|סאלם:1021|חדידה:1019|תמרי:1019|בלאיש:1018|זבולון:1018|אקסלרוד:1017|חלילי:1016|שמשון:1016|איל:1015|ליבמן:1015|לנדסמן:1014|אטל:1013|בן דיין:1013|טויזר:1011|ואנונו:1010|אוחנונה:1007|יהוד:1007|דסקל:1006|בר דוד:1005|הנדלר:1005|מורדוך:1005|קרפ:1005|עמאר:1004|אביגדור:1003|יוחנן:1003|ניסימוב:1002|נתנזון:1002",
  "בקרמן:1001|דובינסקי:1000|אברבוך:999|אייזנשטיין:999|גפנר:999|פנטה:999|בלטה:998|בירמן:996|טלמור:996|שורצמן:996|גורפינקל:995|גרינשפן:995|זיתון:995|מלמוד:994|נתיב:994|קאפח:994|רופא:993|גאון:992|ברעם:991|פרייס:991|אלייב:990|ברג:990|גנדלמן:990|הריס:990|פיק:989|יוחננוב:988|נוביק:985|פילוסוף:985|מהרט:983|גלפרין:982|מסיכה:982|סגרון:982|שטרק:982|צאיג:981|אבוחצירה:980|בן מוחה:980|אורון:979|דרמון:979|ריכטר:979|גוטרמן:978|אלמלם:976|בן מאיר:976|זדה:976|שמלה:976|ירדני:975|דגמי:974|חיו:974|פליישר:974|רענן:972",
  "מולכו:970|משרקי:970|פינקלשטין:970|נשיא:967|בש:966|פקר:966|דידי:965|מורן:965|שכטמן:965|אדלמן:964|מליק:964|אלקסלסי:963|בהר:963|לפיד:963|אגמי:962|חברוני:961|הרצוג:960|קסה:960|אשטמקר:959|גופמן:959|וורקו:956|ניסים:956|סטרול:956|קלימי:956|רבייב:955|בדיחי:954|וילנסקי:954|יששכר:954|עייש:954|בס:953|שעיה:953|אשרף:949|איזק:948|נמירובסקי:948|נקר:948|פלר:948|סדן:947|גלס:943|טגניה:943|ליזרוביץ:943|חתוכה:941|לחמי:940|קונפורטי:940|בן זאב:939|אפלבאום:938|שעשוע:938|בר-און:935|ליאני:935|חובב:932|רדה:931|הדרי:929",
  "קפלון:928|גרינברגר:927|הגר:927|וינוקור:927|כרמון:926|רסקין:926|טפירו:925|קורמן:925|קיסר:925|אלאלוף:923|יעקבסון:923|מרקס:923|שריד:923|אידלמן:920|בלו:920|בנדיקט:919|שפיץ:918|גורי:917|לוטן:917|נדל:916|נקי:914|קוט:914|לגזיאל:913|עומר:913|הדס:911|טוקר:911|רייזמן:911|לייב:910|מלחי:910|אלברט:909|אמור:908|בן אור:906|יונגר:906|ברזל:905|ורון:905|חג'בי:905|אוסקר:904|פלוטקין:903|פריש:903|אברגיל:902|כגן:902|בן דב:901|מרון:901|נווה:901|גינדי:900|קורנבליט:900|בללי:899|ארמה:898|אלטשולר:897|חזי:895|אביעד:891",
  "רווה:891|טבק:890|נגוסה:890|רוזיליו:890|קארו:889|הניג:888|חרמון:888|שנהב:888|בן טוב:887|גולדשמיד:886|קון:886|אלפנדרי:885|ברסקי:885|קדר:885|אייזיק:884|חוגי:884|פלוס:884|שפרן:884|חלבי:883|טויל:883|מורלי:883|אדם:882|גול:881|גרטנר:881|סילברמן:881|אברה:880|בן סעדון:880|בושרי:879|הירשמן:879|טיבי:879|וולך:878|מינצברג:878|חזקיה:877|בקשי:875|מימרן:875|תירוש:875|אינהורן:874|מנסור:874|רוזנצוייג:874|והבה:873|דודי:870|יקותיאל:869|ורנר:868|סמו:868|בלחסן:867|ואזנה:867|וייל:867|וילנר:867|בן אהרן:866|פלק:866",
  "בוקריס:865|בראשי:865|איינהורן:864|אנג'ל:864|שיינברגר:863|אוזנה:862|כלב:860|מושיאשוילי:860|דודוביץ:859|הימן:859|פורר:859|אזרן:858|תייר:858|זלמן:857|קחלון:856|ליס:855|ריינר:855|מטטוב:854|פרוש:853|איילין:852|ג'אן:852|ריבק:852|טברסקי:851|לנדמן:851|שאולי:851|שפי:850|דרשן:849|יהלום:849|שינדלר:849|פישל:848|בן אליהו:847|אקוקה:846|אברמסון:843|איסחקוב:842|גור אריה:842|שושנה:842|שפילמן:842|לאור:841|מוגרבי:841|אברהמוב:839|גבעון:839|שטרנפלד:839|רזניקוב:838|בן אהרון:837|כצנלסון:837|חרזי:835|לואיס:835",
  "וולמן:833|נויפלד:833|ניומן:833|גטניו:832|יקיר:832|מלניק:832|שיינפלד:832|פינסקי:831|גרינשפון:830|רטנר:829|רימון:829|אלעד:828|בר יוסף:828|מלייב:828|נהון:827|זלמנוביץ:826|פיינברג:826|שוסטרמן:826|מונק:825|שאבי:825|בר אל:824|יובל:824|צוק:824|דנגור:823|חנין:823|רוטר:823|שטינמץ:823|ברוקס:822|גרידי:821|עברי:821|אבשלומוב:820|חלימי:820|בנעים:819|חנוך:818|זלוטניק:817|שימונוב:815|גטה:814|סינואני:814|שורק:814|אשרי:813|קאשי:813|שיינר:813|שמע:813|אורי:812|דבורקין:812|קריחלי:812|דרויש:811|מרגליות:811|אפשטין:810",
  "ישראלוב:810|רוטנר:810|מידן:809|גרמה:808|ליאור:808|תבור:808|בורנשטין:807|יוסקוביץ:806|גוטפריד:803|אלביליה:802|פייגין:802|צנעני:802|גולוב:801|יאמין:801|לייפר:801|שנידר:801|בן חור:800|סובול:800|פולונסקי:800|שאשא:800|ויינברגר:799|פרז:799|פרטוק:799|שמי:799|האס:798|נגה:798|אילייב:797|אליצור:797|זליג:797|קוק:797|שמול:797|קנדל:795|שיפר:795|טנא:794|איפראימוב:793|לין:793|בוסי:792|בן אבי:791|דימנט:791|אהרונסון:789|סנדרוסי:788|ושדי:787|חניה:787|רחימי:787|אילת:786|גלברט:785|פוזן:784|הרשלר:783|אלדד:781",
  "חולי:780|פרגון:780|אושרי:779|חליוה:779|פתאל:779|קמינר:779|רייטר:779|שלג:779|קליגר:778|קשי:777|רן:777|גורודצקי:776|מלאך:776|לייבה:774|קירשנבוים:774|רצאבי:774|גושן:773|כנפו:772|מהרי:772|אסרס:771|המאירי:770|ולס:770|בן-ישי:768|מרגי:768|שולץ:767|קירשנר:766|גינת:765|וינטראוב:765|תומר:765|נשר:763|קסטרו:763|רמון:763|בוכמן:762|לוינזון:762|שילר:762|אומנסקי:761|הירשפלד:761|ישורון:761|נובק:761|בר אור:760|ברסלר:760|זיסו:760|פבזנר:760|אלכסנדר:758|בן נתן:758|דוידסון:758|קלמנוביץ:758|רטה:758|ענבי:757",
  "טטרואשוילי:756|מורג:756|סלוק:755|ג'רבי:753|אופנהיים:752|בוקרה:752|גרויסמן:752|פור:752|אבלס:751|הקר:751|בן שחר:750|ברין:750|חיט:750|שבתי:750|שריר:750|זלינגר:749|ילין:749|מיטרני:749|אבנר:748|אגם:748|דראי:747|לובל:746|סוקולוב:746|הנדל:745|נתנוב:745|שמולביץ:745|בן דהן:742|רמתי:742|ארלנגר:741|חורב:741|שטיינמץ:741|דוויק:740|הינדי:740|זקרי:740|טורג'מן:739|נקאש:738|פינס:738|אדטו:736|בנבנישתי:736|לינדר:736|סנדר:736|סעדי:736|חוברה:735|כלפה:735|מנדלבאום:735|קטנוב:735|ירימי:733|ברודי:732|מילוא:731",
  "ליכטמן:730|רזון:730|ביבס:729|בן ארצי:729|דרוק:729|מגיד:729|בן ישראל:728|סנקר:728|שמחה:728|איציק:727|גולני:727|ברט:726|קיי:726|אלפי:725|מגל:725|פרלשטיין:725|סהלו:724|קוזנצוב:724|ירמיהו:723|אבידור:722|בונן:722|בן ארויה:722|ברלינר:722|רוזנצוויג:722|בנין:721|עזרי:721|בטאט:720|קוסקס:720|בריזל:719|סטפנסקי:719|רחום:719|נסימוב:718|אגוזי:717|צח:717|קלנר:717|ריין:717|אסיאג:716|טסה:715|סטולר:715|קבסה:715|אלגריסי:714|בהט:714|הוניג:714|אלזם:712|פוני:712|שרפי:712|אבן חיים:711|כצמן:711|ביניאשוילי:710|חמדי:710",
  "יחיאלי:710|בני:709|עזורי:709|ארוך:708|זרגרי:708|קסוס:708|רביץ:708|ברשישת:707|קלרמן:707|קפון:707|ווייל:706|עטרי:706|קובלסקי:706|שאער:706|שועה:706|אנקונינה:705|פהימה:704|טהר:703|נסימי:703|קוזלובסקי:703|רחמן:703|ברויאר:702|חטב:702|ילוז:702|לויתן:702|בנון:701|לאון:701|סרויה:701|עציון:701|אבוחצירא:700|בראנץ:700|ידגר:700|סנדרוביץ:699|חסידים:698|סטמקר:698|פרידלנד:698|פרישמן:698|קרסיק:698|כלף:697|מוכתר:697|מולר:697|פילו:697|בוקשפן:696|גורגי:696|בנחמו:695|קסל:695|מבורך:694|סירי:694|אזנקוט:693|בזק:693",
  "חנימוב:693|קלין:693|אלהרר:692|גולדבלט:692|לב ארי:692|מוריס:692|וידל:691|למפרט:691|פוליאקוב:691|שחור:691|בן ששון:690|סטון:690|סממה:690|קניגסברג:690|רינגל:690|שירזי:690|אטלי:689|אפלבוים:689|בן דרור:689|יחזקאלי:689|פייביש:689|קסלמן:689|אנשין:688|בר שלום:688|מאירוב:688|שיק:688|בלכר:687|זית:686|ליכט:686|רומי:686|חימוביץ:685|קסלסי:685|אברם:684|בן עמרם:684|אייזנר:683|טישלר:683|פיינגולד:683|בלומברג:682|בר נתן:682|ברזובסקי:682|מלקו:682|וטורי:681|ברומברג:680|ירחי:680|מוריוסף:680|סדון:680|בן חורין:679",
  "זיני:679|אבוקסיס:678|בוכניק:678|הרצברג:678|יואל:678|נגאר:678|קופרברג:678|ברי:677|גרופי:677|מלק:676|גלפנד:675|המבורגר:675|צפניה:675|אבנעים:674|אליס:674|מיוחס:674|פישלר:674|רואש:674|טלבי:673|מאיה:673|סברדלוב:673|אילני:672|קמר:672|ראש:672|אינגבר:671|פרג':671|סננס:670|עגמי:670|צייטלין:670|בלקין:669|חצרוני:669|נבט:669|טדסה:668|קלינגר:667|רנד:667|בוקר:666|מצרי:666|קוזוקרו:666|צבר:665|אושר:664|עשוש:664|מעין:663|אוטמזגין:662|אמון:662|הוכברג:662|לייזר:662|ליפמן:662|מלכין:662|נפתלייב:662|קרסנטי:662",
  "רימר:662|בר-אל:661|ספוז'ניקוב:661|משעל:660|רחמימוב:660|אחדות:658|אלחיאני:658|בן טובים:658|גרשמן:658|זכרוב:658|טפליצקי:658|לידר:658|מובשוביץ:658|רויזמן:658|שמחוני:658|בוגוסלבסקי:657|ביינה:657|לסקר:657|מרשה:657|נגאוקר:656|אלישיב:654|מתנה:654|תדמור:654|גנוט:653|דעבול:653|ידעי:653|ספיאשוילי:653|שוימר:653|גליקסמן:652|חכימי:652|שבי:652|בל:651|כוכב:651|מינס:651|שומר:651|תורן:651|ארנפלד:650|מנטל:650|אשור:649|מוגילבסקי:649|נורי:649|פרגר:649|קלפהולץ:649|ליברטי:648|אבוקרט:647|סמרה:647|צ'רניאק:647",
  "בן מנחם:646|דונט:646|זינו:646|מונסונגו:646|צין:646|גדליה:645|יוסיפוב:645|כברה:645|גד:644|חבשוש:644|פסחוב:644|פריי:644|בסן:643|גרפי:643|זאדה:643|אמרה:642|טפרה:642|צעירי:642|אמבאו:641|בביוף:641|גלנטי:641|דיקמן:641|עלמו:641|קורדובה:640|דומב:639|פישביין:639|זנה:638|עטון:638|קיפניס:638|רוה:638|זכות:637|לויאן:637|מני:637|פינקו:637|פרג'ון:637|טוביה:636|טוויל:636|פפו:636|אשרוב:635|חלה:635|יונס:635|קאסה:635|קונפינו:635|אמסילי:634|בכרך:634|פייג:634|רובינסקי:634|חנון:633|ינקלביץ:633|צפורי:633|ברששת:632",
  "גלנץ:632|קרקו:632|ויטמן:631|מעודד:631|נאה:631|סודאי:631|איברגימוב:630|עמבר:630|פוזנר:630|פלץ:630|רייף:630|סמדג'ה:629|אטון:628|מרחבי:628|שלמייב:628|אלחזוב:627|בטש:627|גביזון:627|דנוך:627|דרזי:627|וינוגרד:627|בוני:626|גנור:626|יחיה:626|עודד:626|חג'אג':625|עוזירי:625|אשואל:624|הרש:624|פנקס:624|דוקרקר:623|מנו:623|סלח:623|פסקל:623|ברוכי:622|מעתוק:622|ארונוביץ:621|טליאס:621|יוסוב:621|נזרוב:621|פוזיילוב:621|זעפרני:620|אבישי:619|אבנרי:619|כראדי:618|מרמור:618|ספר:618|עבדו:618|רוזנמן:618|שיפרין:618",
  "שמעונוב:618|דודיאן:617|חרוש:616|מוצפי:616|יעקוביאן:615|ישעיה:615|כהן צדק:615|אמתי:614|בוטראשוילי:614|הולצר:614|אבשלום:613|אפרגן:613|ישועה:613|גרליץ:612|וענונו:612|מרמלשטיין:612|גולדנר:611|ידידיה:611|שיינין:611|ברבר:610|גברא:610|דרוקמן:610|סבאן:610|פנירי:610|קוגל:610|שדמי:610|בן יקר:609|בן מויאל:609|בנגייב:609|ברוורמן:609|ג'מבר:609|לובטון:609|סינגר:609|עינב:609|פקדו:609|תירם:609|לנדה:608|עמיחי:608|פיכמן:608|קלי:608|דחבש:607|מלמן:607|סאיג:607|סביון:607|סמיונוב:607|עמדי:607|קולמן:607|פלמן:606",
  "אזואלוס:605|חמד:605|עברון:605|מאירסון:604|מלך:604|עמור:604|אקוע:603|בן אלי:603|ברגיג:603|צלח:603|תמר:603|הובר:602|לוינשטיין:602|קרויס:602|קריסטל:602|רוב:602|רוזנגרטן:602|רוטשטין:602|קליש:601|איפרח:600|הפנר:600|זולדן:600|בלנקי:599|גנות:599|גרומן:599|לבון:599|לבנה:598|מרזוק:598|רצבי:598|שליו:598|אראל:597|זרצקי:597|נוביקוב:597|צריקר:597|רחמנוב:597|שחרור:597|שקרון:597|אביכזר:596|אגאי:596|בוים:596|בורג:596|רפאלוב:596|עוקבי:595|אביר:594|גרף:594|חקק:594|לוז:594|פוטרמן:594|ציטרון:594|קנטי:594|אדיב:593",
  "קדושים:593|גורמן:592|פימה:592|שעיו:592|עבד:591|קוריאט:591|קריטי:591|ללום:590|עזיז:590|צוריאל:590|שיבר:590|גריינימן:589|כתב:589|לוייב:589|מייזל:589|מצגר:589|נטף:589|שרר:589|אדיר:588|וינטרוב:588|חדש:588|מאייר:588|שינה:588|ברורמן:587|ברים:586|וולקוב:586|זלוף:586|ינובסקי:586|ירדן:586|יריב:586|צורי:586|ארליכמן:585|דוכן:585|טוב:585|נחמד:585|אברבנאל:584|דאודי:584|סדיקוב:584|פלאח:584|שקדי:584|אוהב ציון:583|לוריה:583|ציפרוט:583|חבני:582|טויב:582|לודמיר:582|שפרלינג:582|גילת:581|מיכאלוב:581|דורני:580",
  "לוינסקי:580|באבאי:579|חייק:579|טחן:579|עגיב:579|שטיימן:579|בינשטוק:578|בר אילן:578|חזקיהו:577|יעקבזון:577|ארגוב:576|זנדני:576|חלמיש:576|קוטליאר:576|וולדמן:575|זילכה:575|יזראילוב:575|ליפקין:574|נודל:574|פיירמן:574|שישא:574|אביקזר:573|שמילה:573|אדמון:572|בלט:572|יוחאי:572|פריאנטה:572|גיבלי:571|עשת:571|אבן צור:570|אלפר:570|בלמס:570|במברגר:570|אנגלנדר:569|בוכובזה:569|גדמו:569|הלפרט:569|זאב:569|מקמל:569|ברייר:568|בריקמן:568|גויכמן:568|דושינסקי:568|טרכטנברג:568|יולזרי:568|לנדא:568|מילנר:568",
  "אבודרהם:567|בורד:567|דודזון:567|סולומונוב:567|פודולסקי:567|קלינמן:567|רייז:567|שפריר:567|אפק:566|גרטי:566|קימל:566|כנען:565|פארן:565|אבטה:564|גלם:564|ארן:563|גולדשמיט:563|גרונר:563|סמסון:563|אטלס:562|גנאח:562|חמיאס:561|דרמר:560|מאמו:560|קטלן:560|קצבורג:560|איוונוב:559|אלקין:559|ג'ורנו:559|ויזר:559|טוויג:559|טייכמן:559|קולר:559|און:558|איינאו:558|אלגלי:558|זלכה:558|בן-ארי:557|גרופר:557|הרבסט:557|קוזלוב:557|אבידר:556|וייסברג:556|טייטלבאום:556|נרקיס:556|קייקוב:556|זליקוביץ:555|רייזנר:555",
  "גמליאלי:554|האוקיפ:554|קריב:554|בסטקר:553|קרלינסקי:553|קרנר:553|טופז:552|קדרון:552|אלפרוביץ:551|זלקה:551|קלו:551|ריימונד:551|גבעוני:550|הרשטיק:550|חתן:550|רייכר:550|אורמן:549|ולנסי:549|ליכטר:549|סיגלר:549|ראם:549|יקר:548|להט:547|לזמי:547|איידלמן:546|גדליהו:546|זעירא:546|באר:545|ביטרן:545|פרייליך:545|שחק:545|ברכר:544|גדעוני:544|סוויד:544|שטיגליץ:544|גבירץ:543|גובני:543|גיטלמן:543|מהצרי:543|קופלר:543|שפיגלר:543|בבלי:542|בחבוט:542|יתח:542|לובין:542|בצון:541|שילוני:541|בורק:540|ביטאו:540|קעטבי:540",
  "ריזל:540|שמוקלר:540|ברקוביץ':539|גולומב:539|כהן צמח:539|לונדון:539|סקורי:539|פוקסמן:539|שבירו:539|בנט:538|הברמן:538|סלימן:538|פיינר:538|אקער:537|ווסה:537|זיסקינד:537|קובץ:537|שפיגלמן:537|איילה:536|גדות:536|אוסטר:535|ארמן:535|שורצברג:535|שמשי:535|אוירבך:534|בן-עמי:534|בניזרי:534|ברן:534|ולד:534|חזון:534|טירי:534|לויטין:534|עודי:534|פנסו:534|אביקסיס:533|אדוט:533|אפוטה:533|בועז:533|בורובסקי:533|יקוטי:533|שמח:533|בן אליעזר:532|זיגלמן:532|יעקובזון:532|אשורי:531|זערור:531|טוביאס:531|טובים:531",
  "צארום:531|ארוש:530|בקמן:530|חיימי:530|לוצקי:530|מגידיש:530|אורגד:529|עטיאס:529|גלייזר:528|מכבי:528|רוזנבליט:528|זלצברג:527|קלפה:527|שמיס:527|בונה:526|גוטפרב:526|סמירנוב:526|עמרמי:526|קסטל:526|רהב:526|גופר:525|טוביאנה:525|ארוסי:524|וובר:524|טבת:524|סורקין:524|עופרי:524|פרדמן:524|אנסבכר:523|גברה:523|יהלומי:523|מאיו:523|נמר:523|סובל:523|פיירשטיין:523|רבני:523|רובל:523|תגר:523|אלישקוב:522|הוברמן:522|הירשברג:522|קוך:522|ראטה:522|שמסיאן:522|בנדרסקי:521|הורנשטיין:521|קבלו:521|גדג':520|גולדרינג:520",
  "טייטלבוים:520|טיירי:520|נאוי:519|פירסט:519|קהתי:519|שנק:519|ארנטל:518|ברוס:518|טהרני:518|שיוביץ:518|גולדוסר:517|זלץ:517|סרנגה:517|אברמוביץ':516|אליקים:516|אקשטין:516|טקה:516|יזרעאלי:516|ירוחם:516|שמילוב:516|תעיזי:516|בונדר:515|מתוק:515|שמרלר:515|שרים:515|ערב:514|פרדקין:514|אלגזי:513|ביילין:513|בן:513|זיידל:513|יעל:513|כתר:513|לויצקי:513|מטרי:513|ערבה:513|פסו:513|אבל:512|גוברמן:512|מגר:512|סביר:512|ספרא:512|קוממי:512|בלוקה:511|בלכמן:511|מטייב:511|עידה:511|קולטון:511|קסטיאל:511|ריס:511|אוסיפוב:510",
  "אשתר:510|קטורזה:510|הרצל:509|יגן:509|עזוז:509|באזוב:508|טורק:508|סלונים:508|בן אפרים:507|בן אשר:507|גבעתי:507|גני:507|ויניצקי:507|יונייב:507|נגרין:507|אלמוזנינו:506|מנדלזון:506|סלהוב:506|אלישייב:505|בלויא:505|ברזאני:505|ברטוב:505|פופר:505|שורקי:505|גנקין:504|לחמני:504|פרינץ:504|קלימן:504|בנדר:503|שפרינגר:503|אסוס:502|דיעי:502|טורצין:502|מירילאשוילי:502|עבדה:502|עפרוני:502|פוטש:502|שטינר:502|זורנו:501|עזיזי:501|קייזר:501|קירשנבאום:501|אסיג:500|דלויה:500|נועם:500|עשרי:500|רוכמן:500|שטיינברגר:500",
  "אריכא:499|ברנדס:499|פרידברג:499|אורלוב:498|ברו:498|קזז:498|קוצר:497|אלוף:496|אלקים:496|ארבוב:496|באומן:496|בר חיים:496|גרשטיין:496|זלזניק:496|נס:496|סוליימנוב:496|עבוד:496|פרסמן:496|קמרי:496|קרוק:496|שלמון:496|ביבר:495|בן הראש:495|דדיה:495|מוטולה:495|סוקול:495|רכטמן:495|אלמן:494|אמרוסי:494|מנדלבוים:494|צפדיה:494|קופלוביץ:494|רחמין:494|שמריהו:494|יבדייב:493|יצחקיאן:493|לויטן:493|מושאילוב:493|איזנר:492|רוזנשטין:492|שרייר:492|אדנה:491|אנגלמן:491|סדובסקי:491|קרבץ:491|מטבייב:490|נחמה:490|פרקל:490",
  "קורין:490|גנזל:489|ויסנשטרן:489|מלדה:489|מנטין:489|מרטין:489|שקלים:489|בקל:488|דסקלו:488|לבוביץ:488|לבן:488|רזיאל:488|טדלה:487|יעבץ:487|כמיסה:487|רשתי:487|בבאי:486|ברוידא:486|גוט:486|גרוסברד:486|ברטלר:485|לנצמן:485|נגרי:485|צעידי:485|חננייב:484|דיסקין:483|וייזר:483|זמל:483|מקלר:483|עדיקה:483|פריאל:483|קרופניק:483|בלילטי:482|ברודר:482|דרבקין:482|ורצברגר:482|חימי:482|יאסו:482|שיליאן:482|בן עזרי:481|ויניק:481|ונה:481|יאגודייב:481|לדר:481|לנדו:481|מעברי:481|מצרפי:481|נמדר:481|עפר:481|פופוב:481",
  "אינדיג:480|דאר:480|מקסימוב:480|ניסנבוים:480|קומימי:480|חליבה:479|בסקין:478|מסילתי:478|סרף:477|בן-נון:476|מרקמן:476|אפטר:475|וונונו:475|קזס:475|גבר:474|וולק:474|לדרר:474|מתתיה:474|פיליפס:474|אייזנבאך:473|גלברג:473|הומינר:473|מדהלה:473|רוזנברגר:473|אמיגה:472|בלעיש:472|סחייק:472|פרומן:472|רגואן:472|חרמוני:471|שופן:471|שלוסברג:470|איילון:469|גינסברג:469|עפרי:469|אליאסיאן:468|אלסטר:467|פדרמן:467|שימשילשוילי:467|אוקון:466|איזיק:466|אלפרט:466|בוק:466|ויינטראוב:466|קוזי:466|אקריש:465|בנישתי:465|גרנט:465",
  "חפר:465|סלבין:465|פנט:465|אופנהיימר:464|פיצחדזה:464|שוכמן:464|שפורקר:464|ביכלר:463|בלישה:463|גרידיש:463|זיכרמן:463|לנדסברג:463|עמראני:463|פרינטה:463|קרסו:463|תלמי:463|איזן:462|בירגר:462|בן-חמו:462|רודה:462|שלף:462|אלה:461|גליס:461|מייזלס:461|מירזייב:461|קופרשטיין:461|שובלי:461|שריקר:461|איזנבך:460|בן נחום:460|בראונר:460|ממון:460|ממיסטבלוב:460|פירר:460|גרשי:459|דנין:459|מסרי:459|שנער:459|אוריאל:458|אזוגי:458|בן שאול:458|בסין:458|גאן:458|גורין:458|כהנוביץ:458|גמיל:457|דעדוש:457|דרייפוס:457|כשר:457",
  "מנצר:457|גמזו:456|זוזוט:456|חביבי:456|לוטטי:456|קרת:456|אואקנין:455|גוז:455|פריזנד:455|קמיל:455|אלשיך:454|בסל:454|להמן:454|מולקנדוב:454|קרייף:454|בוכבינדר:453|הנדי:453|ליכטנשטין:453|פטרוב:453|פפיסמדוב:453|קנבסקי:453|רובינסון:453|רודיטי:453|שובקס:453|ארפי:452|בידני:452|בנשימול:452|גולוד:452|דגו:452|דוידזון:452|וולינסקי:452|טולצ'ינסקי:452|נחשונוב:452|גלינסקי:451|וזנה:451|ויסוצקי:451|טויסיג:451|אגייב:450|וולוך:450|יטח:450|רוזנקרנץ:450|איטקין:449|הוך:449|וילהלם:449|עמוסי:449|פוליאק:449|רכניצר:449",
  "רמות:449|אלקריף:448|בגדדי:448|כנעני:448|עציוני:448|רומנוב:448|אלוק:447|גרינר:447|צאלח:447|ציצואשוילי:447|בויום:446|גרנובסקי:446|וינמן:446|סבירסקי:446|זרח:445|דפנה:444|הוס:444|זנטי:444|עידו:444|רוטנשטיין:444|בדלוב:443|גולצמן:443|חשאי:443|נחושתן:443|עדס:443|קוגמן:443|קרסנר:443|ברונפמן:442|ססי:442|פרומר:442|קרמן:442|רחמינוב:442|אבטן:441|זיידה:441|טמנו:441|ידין:441|קופלמן:441|קניאס:441|קריף:441|קרספין:441|אבוחסירה:440|אסלן:440|בוהארון:440|בנו:440|בנלולו:440|לנדוי:440|אש:439|ברהנו:439|הרשברג:439",
  "זבולוני:439|זך:439|חקמון:439|חריר:439|לייזרוביץ:439|מינצר:439|מסס:439|שינברג:439|ארבלי:438|בדר:438|יודלביץ:438|קמנצקי:438|בלינדר:437|כהני:437|סניור:437|שמחייב:437|אייכלר:436|בן זקרי:436|גיאן:436|גרסון:436|זייד:436|זרחי:436|שטאובר:436|איסייב:435|בריגה:435|גרשקוביץ:435|ולטר:435|טיטלבוים:435|מסלטי:435|בושארי:434|טאקלה:434|מרלי:434|שישפורטיש:434|דוד פור:433|וסקר:433|ורטהימר:433|חודרה:433|לבי:433|מושל:433|מצא:433|סמאי:433|קרפל:433|הרוני:432|לבנת:432|מערבי:432|אייש:431|בוטון:431|בריק:431|וגשל:431",
  "ויטנברג:431|חנונה:431|מורוזוב:431|ברנוב:430|הרמתי:430|משלי:430|ציגלר:430|צפירה:430|שיינברג:430|דולינסקי:429|תובל:429|גילקרוב:428|ליבה:428|פינצי:428|רוזובסקי:428|אוביץ:427|וולנר:427|סמיט:427|שטרסברג:427|אוסדון:426|אנטמן:426|דובדבני:426|וול:426|ברנדסדורפר:425|יורוביץ:425|מילגרום:425|ממדוב:425|ערד:425|שירן:425|גוטקין:424|גינזברג:424|דוידוף:424|וינוקורוב:424|זייצב:424|חמרה:424|למברג:424|מלין:424|שילון:424|תמים:424|ורטהיימר:423|מירקין:423|מלץ:423|שטיינפלד:423|אלוז:422|זרבאילוב:422|זרו:422|כהן זדה:422",
  "מורדו:422|מרואני:422|נוף:422|נעימי:422|סימקין:422|קטרי:422|קירש:422|רוזנצווייג:422|תמאם:422|גץ:421|וונדה:421|טימסיט:421|בלושטיין:420|בן-חיים:420|ברויטמן:420|הברפלד:420|מזר:420|מלכיאל:420|קלוגר:420|שמואלביץ:420|תדהר:420|אברזל:419|אווקה:419|אמבר:419|בנדל:419|ולך:419|ולר:419|צייגר:419|קובו:419|בצרי:418|ברזילאי:418|דשבסקי:418|זרקה:418|מורדוב:418|נויבירט:418|עזאני:418|בן אדיבה:417|ברד:417|גרוזמן:417|הילמן:417|מילס:417|סטולרו:417|פוליטי:417|שרגאי:417|אסדו:416|ינון:416|סבהט:416|סיטרוק:416|ברקמן:415",
  "גריידי:415|יונג:415|יונתנוב:415|שמרלינג:415|גלברד:414|גרפינקל:414|מרטון:414|רודניצקי:414|אדמה:413|זקין:413|מויסייב:413|בודנר:412|בר-לב:412|טטרו:412|טרפה:412|מארק:412|תבורי:412|אבן חן:411|אהרנפלד:411|אסיף:411|בר עם:411|יצהרי:411|לם:411|קוסובסקי:411|ברדיצ'בסקי:410|גולדנשטיין:410|האוזר:410|נגב:410|סורוקין:410|קינד:410|אליעז:409|אקנין:409|גדז':409|זבלונוב:409|מורציאנו:409|מץ:409|צגאי:409|רודין:409|בן כליפה:408|בסה:408|עומיסי:408|פטיטו:408|פייר:408|פרש:408|אברמזון:407|בזרנו:407|גבסו:407|גדי:407",
  "מרוז:407|סתיו:407|קובל:407|בטיש:406|גרסי:406|טובלי:406|מולוקנדוב:406|סנבטו:406|פזרקר:406|צורדקר:406|קורסיה:406|דון:405|היימליך:405|חבקין:405|טמסוט:405|סיסאי:405|פארי:405|שפרבר:405|היילו:404|וייץ:404|חננאל:404|רוטלוי:404|רוש:404|אלפיה:403|וינד:403|סטרולוביץ:403|צפתי:403|קלצקין:403|רוזמרין:403|בהרב:402|בורגר:402|חחיאשוילי:402|לי:402|מישאל:402|סנה:402|פרידלר:402|בוטה:401|בן גל:401|גייר:401|דובין:401|וינפלד:401|לייטנר:401|מששה:401|שווארץ:401|בן-משה:400|בסט:400|גטו:400|דוברובסקי:400|דפני:400",
  "חסדאי:400|מרי:400|רודיק:400|שיקלי:400|אלקבס:399|ביידר:399|דאלי:399|דונר:399|דרחי:399|פרום:399|קלנטרוב:399|אלפרין:398|ארבילי:398|ואתורי:398|יומטוביאן:398|מוראד:398|מרזל:398|סיידה:398|אלישר:397|ברלינסקי:397|ברנדויין:397|גורנשטיין:397|הורוויץ:397|ישייב:397|לפלר:397|צישינסקי:397|קורלנסקי:397|אברהמס:396|אללי:396|גנדלר:396|וולקוביץ:396|חתוקה:396|טבצניק:396|מליח:396|נאמני:396|צבאן:396|קרדי:396|שמעונוביץ:396|בוטנרו:395|בלן:395|טלמון:395|יונתן:395|מליכוב:395|איליאגוייב:394|ביק:394|דיקשטיין:394|הרט:394",
  "טבצ'ניק:394|פרלוב:394|רבקין:394|רכס:394|רקובסקי:394|אברג'יל:393|גילמן:393|זוננפלד:393|זריהון:393|נימן:393|פרסטר:393|בלזר:392|בסר:392|סלמאן:392|בונפיל:391|בר עוז:391|דנדקר:391|קור:391|רמז:391|אוסי:390|בלייר:390|בלק:390|וורקנך:390|ויג:390|חנינה:390|טנצר:390|מיכלסון:390|מסר:390|מרדר:390|סויד:390|צ'רני:390|ריכמן:390|אושרוב:389|באואר:389|ברום:389|גורדין:389|דניאלס:389|ויימן:389|ירום:389|תורתי:389|אורפלי:388|אחיטוב:388|גדעון:388|דייויס:388|הראש:388|וולס:388|מולדבסקי:388|מלניקוב:388|סול:388|סלטון:388",
  "סנדרס:388|רחבי:388|ריטר:388|שנור:388|אנגלברג:387|ביאליק:387|ביר:387|גרינשטין:387|ברטל:386|ברנדר:386|חגאי:386|מרמורשטיין:386|נונה:386|סאקס:386|פיקסלר:386|גרינמן:385|דוייב:385|זוננשיין:385|זיגדון:385|לוגאסי:385|פל:385|פרמן:385|קמפינסקי:385|אלמה:384|חלפין:384|מטרני:384|נמיר:384|פבלוב:384|לייקין:383|מנדיל:383|מס:383|קם:383|אופן:382|אליאש:382|דיל:382|זאודה:382|חזני:382|חסקל:382|סמן טוב:382|פינקוס:382|פלומבו:382|פרייברג:382|קופשיץ:382|קרניאל:382|בלילה:381|גינצבורג:381|דרבה:381|הבלין:381|זנגי:381",
  "מיכלשוילי:381|סבר:381|פוקסברומר:381|פרוש גליקמן:381|שלייפר:381|בן מרדכי:380|בר כוכבא:380|ברץ:380|גיטמן:380|דוויט:380|מיכלאשוילי:380|רואימי:380|שפס:380|איזנשטיין:379|אמנו:379|בירו:379|הימלפרב:379|זילברשלג:379|צ'רניאבסקי:379|רוחם:379|אלבוחר:378|אלבחרי:378|גבל:378|גלב:378|כנפי:378|לבבי:378|נוני:378|פולישוק:378|קיסוס:378|גודלבסקי:377|הלברשטם:377|טוינה:377|לוקר:377|מטרסו:377|פסי:377|פרח:377|גורל:376|מסלה:376|ערמון:376|פיניאן:376|פלישמן:376|צ'קולה:376|צידון:376|קסוטו:376|שמאע:376|שניידמן:376",
  "אברהמוף:375|בן-שושן:375|בנבניסטי:375|ורטהיים:375|חוטה:375|חזנוב:375|פוריס:375|שמואלוב:375|אזרחי:374|ברנדוין:374|גנח:374|הרר:374|חמי:374|חרש:374|טוכמן:374|טנדלר:374|ינוביץ:374|לסמן:374|מויסה:374|פייסחוב:374|הברי:373|וינגוט:373|ורניק:373|חודדה:373|חייפץ:373|יאקאב:373|שר שלום:373|בר טל:372|גוזי:372|גוזמן:372|דרומי:372|זרוק:372|פנש:372|פרחן:372|קלמר:372|אייזין:371|בן יעיש:371|בריהון:371|זליגמן:371|מגד:371|מוצ'ניק:371|מתתוב:371|פלקה:371|קרליץ:371|רודניק:371|שובייב:371|ברס:370|זבידה:370|חוטובלי:370",
  "טאו:370|ירט:370|מיגירוב:370|מנלה:370|צימר:370|קסירר:370|קרבצוב:370|רודריגז:370|שמיאן:370|גלבשטיין:369|טייאר:369|פלדשטיין:369|קלוגמן:369|תוהמי:369|גוהר:368|ווסרמן:368|חבאני:368|מנס:368|אבנון:367|אורבוך:367|ארקין:367|בצלאלי:367|בשירי:367|דינור:367|הייזלר:367|מרחום:367|נבעה:367|נברו:367|סיידוף:367|אבדר:366|אשלג:366|בולוטין:366|בן טולילה:366|דאי:366|מורדכייב:366|עלוש:366|צביאלי:366|קורח:366|קנדלקר:366|בוגלה:365|דקר:365|לבייב:365|ליידרמן:365|פלקס:365|קרון:365|שינברגר:365|חרלפ:364|טורנר:364|לנדר:364",
  "פכטר:364|קולט:364|שומרון:364|שטין:364|שראל:364|אביגד:363|איילאו:363|גובר:363|גרוסברג:363|זיאת:363|זפרן:363|זץ:363|טרבולסי:363|ניימרק:363|צדק:363|קסטנר:363|קריספל:363|שיימן:363|שמייב:363|אופמן:362|אלבאז:362|אלנקוה:362|חנקין:362|כביר:362|לחמן:362|נגל:362|סלים:362|בלבן:361|ברנובסקי:361|גלאי:361|הירשהורן:361|וסילייב:361|טספאי:361|מקובר:361|סקלר:361|פקטור:361|בשרי:360|הלחמי:360|חיוט:360|טיילור:360|טרנר:360|עילם:360|קוטנר:360|רודמן:360|שואף:360|שווץ:360|איזיקוביץ:359|בוצר:359|בילו:359|בקלה:359",
  "בר גיל:359|גרזון:359|חוטר:359|מאי:359|פריאנטי:359|אביסדריס:358|אורנשטין:358|אלטרמן:358|בנג'ו:358|דני:358|וזאנה:358|זמורה:358|חלק:358|יורמן:358|מוצ'ה:358|נגלר:358|עלימה:358|פרומקין:358|קסטנבוים:358|קפח:358|קרקובסקי:358|שיכמן:358|חליפה:357|סמוחה:357|ציונוב:357|גוטשטיין:356|טרופ:356|לסר:356|סורוקה:356|סידס:356|סיונוב:356|סימוני:356|פינברג:356|רובינפלד:356|שאקי:356|אלקריאף:355|בן אדרת:355|בקיש:355|ווייסמן:355|פדל:355|ציטרין:355|קיש:355|שפלר:355|בוך:354|דוק:354|היזמי:354|אביאל:353|אזריאל:353",
  "בוריסוב:353|ג'קובס:353|גוליאן:353|חלף:353|מורה:353|סספורטס:353|צ'רנין:353|קהן:353|שיינמן:353|ברזין:352|טרנטו:352|מואס:352|פיצ'חדזה:352|קולקר:352|שקרוב:352|ששה:352|אבינועם:351|בר נוי:351|חממה:351|מחפודה:351|צ'רנוב:351|ברונשטין:350|דננברג:350|היקרי:350|זבולונוב:350|חטואל:350|טייר:350|כורש:350|מגדל:350|ערמי:350|שרשבסקי:350|אשוש:349|ברויער:349|ברשדסקי:349|דובקין:349|דודו:349|זרד:349|לנגה:349|מאושר:349|נירנברג:349|פופוביץ:349|פניני:349|צלר:349|אקר:348|בלפר:348|גרץ:348|יוספיאן:348|ילאו:348|לירן:348",
  "פרויליך:348|ראב:348|בן נאים:347|הרן:347|לייבל:347|מיזן:347|פס:347|קריימר:347|אואנונו:346|ברסלבסקי:346|ברשישט:346|זימן:346|זמר:346|סיימון:346|פרסי:346|צחור:346|קורש:346|קלימיאן:346|רדליך:346|שטרנבוך:346|תלם:346|אספה:345|בן עבו:345|יסחקוב:345|מדעי:345|מישל:345|מישקובסקי:345|עומסי:345|אפטקר:344|גוב:344|הלפגוט:344|חכמוב:344|לסטר:344|קרס:344|שעיבי:344|בר ציון:343|דודסון:343|חאיק:343|לב-ארי:343|מוס:343|מזון:343|קשאני:343|ארואס:342|אשכול:342|ביגל:342|בנסימון:342|ברזלאי:342|וולפין:342|חקלאי:342|יצקן:342",
  "כהן ארזי:342|לופוביץ:342|ליבל:342|לנציאנו:342|מלקר:342|פולטוב:342|שינקר:342|שרבני:342|שריבר:342|אהרני:341|ביליה:341|האן:341|סגלוביץ:341|קאן:341|רובן:341|שיטריט:341|שליסל:341|שממה:341|שרייבמן:341|אלעזרי:340|אמירוב:340|אנגלר:340|היילברון:340|טרי:340|טשומה:340|מנדה:340|עשהאל:340|קהת:340|קופילוביץ:340|קופפר:340|רייכנברג:340|שטורם:340|שמלוב:340|ברוינר:339|גילילוב:339|ווקסלר:339|ויץ:339|טרטקובסקי:339|לויטה:339|מיכלין:339|מקרוב:339|סמית:339|האוזי:338|וולודרסקי:338|לבובסקי:338|למדן:338|מירסקי:338",
  "סוכר:338|פוס:338|פיסחוב:338|שטריט:338|שמיל:338|אדלשטין:337|בלטר:337|ברמלי:337|ויינשטוק:337|זלושינסקי:337|לפקוביץ:337|מנגסטו:337|שליין:337|דויד:336|וכטל:336|סיום:336|עורקבי:336|קיפר:336|בוקאי:335|בזה:335|ביין:335|יצחייק:335|כורם:335|מתן:335|סוסנה:335|שביב:335|אשבל:334|בוקעי:334|זגרון:334|לוצקין:334|רודרמן:334|אדן:333|איגר:333|ביטרמן:333|לידני:333|סלר:333|עוקב:333|עפגין:333|פויכטונגר:333|פפנהיים:333|רובינזון:333|לייבו:332|מורסיאנו:332|פיס:332|פרדס:332|קדמון:332|קולטקר:332|רוטברג:332|אמונה:331",
  "אפנגר:331|בויקו:331|גולדפינגר:331|הנדלסמן:331|חבסוב:331|כסיף:331|מיכל:331|אינדורסקי:330|בלובשטיין:330|וולושין:330|לויטס:330|מורגן:330|סקס:330|עזיזה:330|שטח:330|אשטה:329|גניס:329|גרשוביץ:329|ויין:329|חרבי:329|טיומקין:329|ליב:329|מירילשוילי:329|קובר:329|רדאי:329|רוסמן:329|שם-טוב:329|טדגי:328|לורבר:328|קלאר:328|שמיע:328|בדני:327|גאולה:327|גינדין:327|דאוד:327|ימפולסקי:327|ספורטה:327|פרידריך:327|ארמוזה:326|ברלינגר:326|ג'ינו:326|היינה:326|וילדר:326|טביביאן:326|טרכטמן:326|יבין:326|כהן ששון:326",
  "פלינט:326|פרנסיס:326|פרסר:326|קרל:326|רבוח:326|שטרקמן:326|אוסלנדר:325|אפראימוב:325|אקסלרד:325|בן עטיה:325|וינרב:325|טביבי:325|מצלאוי:325|סביליה:325|עפרון:325|קמינצקי:325|תרשיש:325|אבזוב:324|בלסקי:324|בן עיון:324|בסיס:324|לולו:324|מיליס:324|משולמי:324|סמדר:324|רבן:324|רודריג:324|שבבו:324|שניאורסון:324|אלדן:323|אמרגי:323|ארנסט:323|זרחיה:323|חקאק:323|מולאי:323|מנדלר:323|מסינגר:323|פרלין:323|קוריש:323|שטיבלמן:323|שנברגר:323|אגיב:322|אסמרה:322|בלאס:322|בן סוסן:322|דאדון:322|זמור:322|כרם:322|מוסה:322",
  "מריאן:322|סולוביוב:322|פייגנבאום:322|קוזק:322|אחיאל:321|אלבאום:321|אלמעלם:321|בנעט:321|גבלי:321|דברשוילי:321|דואניס:321|הולצברג:321|יוסיפוביץ:321|מירו:321|פיטרו:321|קימלמן:321|קנטר:321|שטיינמן:321|אברהימי:320|גורלניק:320|דודאי:320|מורדי:320|צפר:320|קנטרוביץ:320|קצמן:320|רוזנוסר:320|שטמר:320|שטרום:320|גולברג:319|גולדפלד:319|גורשומוב:319|גרבלי:319|הרשטיין:319|זאנה:319|ליטוין:319|מדאר:319|מולדובן:319|סולם:319|פיקובסקי:319|במנולקר:318|בר טוב:318|וינטרויב:318|לבדב:318|מונדרי:318|סימנטוב:318|עוגן:318",
  "קישון:318|איזנמן:317|ברברמן:317|ברגינסקי:317|גיני:317|גלזמן:317|דדשב:317|חלא:317|חליף:317|כרסנטי:317|לנצנר:317|מדבדב:317|סינה:317|פינגולד:317|פיקר:317|בינר:316|ברוקר:316|גליצקי:316|דעוס:316|דרזנר:316|הלפר:316|זזון:316|זייבלד:316|טורצקי:316|טרונך:316|לינצקי:316|סואיסה:316|קורנבלום:316|אדוני:315|אוברלנדר:315|בחר:315|גרסטל:315|יושבייב:315|לומברוזו:315|מרקוב:315|סגמן:315|סטפנוב:315|אזרואל:314|איסמאילוב:314|בורלא:314|גלסמן:314|דניאלוב:314|טואטי:314|טולידאנו:314|מוסלי:314|פיטרמן:314|קלוש:314|שמוחה:314",
  "בן דוד יוסף:313|ברנפלד:313|דנוס:313|וידבסקי:313|מולא:313|פביאן:313|שייר:313|אלוס:312|אלחנתי:312|בניש:312|גיטלר:312|דיקר:312|ונגר:312|יעקוב:312|יתום:312|סויונוב:312|סמוכה:312|פורגס:312|רוטברט:312|שמעי:312|אולשנסקי:311|איש שלום:311|בריסק:311|טרופר:311|ניסנבאום:311|פייט:311|קוגלר:311|קורט:311|שטר:311|שרי:311|דואניאס:310|יקואל:310|שומינוב:310|שילוח:310|שמשוני:310|שרצר:310|בוקסר:309|בילר:309|ונדר:309|טנגי:309|יואלי:309|יונסי:309|קצנלבוגן:309|ארון:308|בורה:308|ג'רסי:308|גומל:308|זלמנוב:308|זנדברג:308",
  "לבנטל:308|צובארי:308|קורנברג:308|שלוח:308|איזנטל:307|וולפוביץ:307|מגירה:307|מגרלישוילי:307|סויסא:307|ספירו:307|ענקי:307|פטר:307|פיימן:307|צחי:307|קובלנקו:307|קונין:307|קרפט:307|ביננפלד:306|דרדיק:306|יונגרייז:306|מנחימוב:306|פשייב:306|צורן:306|צלניק:306|קליר:306|קלפר:306|שררה:306|אבולעפיה:305|אלגאלי:305|בן זכרי:305|בן מיכאל:305|ברנבוים:305|דבדה:305|הרציג:305|זיסר:305|זלוטניקוב:305|יוסיפון:305|כהן פור:305|כתבי:305|מנהיים:305|קטש:305|רוזנסקי:305|רומן:305|שדות:305|שימל:305|אברמס:304|אצלן:304",
  "גאלי:304|ווסקר:304|זאוי:304|זורע:304|כהנה:304|כוגן:304|מנע:304|נסימיאן:304|פרימו:304|קוקה:304|קפלנסקי:304|רבר:304|רג'ואן:304|שוורצברג:304|שיראזי:304|הוניגסברג:303|זיצר:303|חקון:303|טרגר:303|יגל:303|יהל:303|ילון:303|לוינטל:303|סומר:303|פפיאשוילי:303|צובירי:303|קריצ'בסקי:303|ארנברג:302|באבד:302|בן-יוסף:302|בראמי:302|גרייף:302|מייסטר:302|סטי:302|ספרן:302|פררה:302|שומן:302|שפק:302|איתח:301|אלמשעלי:301|בוסו:301|בלנגה:301|ברוסילובסקי:301|ברם:301|גילר:301|גן:301|חלבה:301|לברון:301|ליפסקי:301|למפל:301",
  "מרחב:301|קומר:301|קורול:301|רוזוב:301|אלטיט:300|בויאר:300|דישי:300|דרימר:300|וובנך:300|זליכה:300|טימור:300|טעפ:300|יסעור:300|לבין:300|סוסונוב:300|סעדו:300|פישבין:300|שמו:300|אהרונוף:299|בהרי:299|גוטפרוינד:299|גרובמן:299|טופר:299|טקו:299|נהוראי:299|סונגו:299|סורסקי:299|עטאר:299|עיאש:299|ענב:299|פינץ:299|פלטניק:299|קלבו:299|קרקוקלי:299|איליאייב:298|אספיר:298|ויזנר:298|וישנבסקי:298|יהושוע:298|נוב:298|נחשוני:298|סינגסון:298|קאיקוב:298|רדעי:298|רחמילוב:298|שאוליאן:298|שבצ'נקו:298|שולזינגר:298",
  "שטייף:298|שנפ:298|באבא:297|גייגר:297|הלאלי:297|ולרשטיין:297|זיטון:297|טורנהיים:297|טורס:297|לימור:297|מטודי:297|מנוח:297|ניזרי:297|סורין:297|עסור:297|פולסקי:297|פניאל:297|צאירי:297|אדזיאשוילי:296|אלחסוב:296|אלפרן:296|בוטביקה:296|ברטפלד:296|גריסרו:296|ווינר:296|זיגל:296|יעקובוביץ':296|לב טוב:296|מסינג:296|סלמי:296|ערן:296|פופקו:296|קטייב:296|קלצקי:296|שפושניק:296|שקל:296|אנטין:295|גולדרייך:295|גורה:295|גרניט:295|וויסמן:295|וילק:295|ורהפטיג:295|לחמיש:295|משאלי:295|ספרין:295|פרוימוביץ:295",
  "קרבצ'נקו:295|שכנר:295|אלמיהו:294|גבור:294|הלד:294|טוטיאן:294|יוסטר:294|מיכיילוב:294|מילשטין:294|סטריקובסקי:294|צציק:294|אייזיקוביץ:293|בדוסה:293|בובר:293|ביטמן:293|גובי:293|גנס:293|חפצדי:293|ליפסקר:293|קופולוביץ:293|קזקוב:293|קסטנבאום:293|קרפמן:293|רומנובסקי:293|שרת:293|אייטגב:292|ארנרייך:292|דב:292|הולנד:292|וויינשטיין:292|טבח:292|מיכלוביץ:292|פלאי:292|פרזון:292|קרו:292|אדמוב:291|ארנטרוי:291|בואנו:291|בן לוי:291|כהנוב:291|לידור:291|מדיוני:291|משי זהב:291|סמואלס:291|פרוסט:291|אדגו:290|טמם:290",
  "מגור:290|פלקוביץ:290|צביון:290|שטיבל:290|איוב:289|אלנקרי:289|אלעזרא:289|בוברוב:289|בלקר:289|בן איון:289|בנדק:289|בריימן:289|כהנים:289|נבות:289|סיגלוב:289|סילמן:289|קולין:289|קרש:289|רודוי:289|שילו:289|בן טל:288|גדייב:288|גורנו:288|דולגין:288|זטלאוי:288|טלה:288|מזין:288|נורמן:288|סדי:288|סולומוביץ:288|סיידון:288|צ'צ'יק:288|קגנוביץ':288|ריגר:288|רייבי:288|שלגי:288|אבדייב:287|איליאסוב:287|גויטה:287|גילה:287|גיספן:287|זנד:287|חצבני:287|כרמונה:287|לירון:287|מונטג:287|מזעקי:287|קסטוריאנו:287|רוסק:287",
  "שאואט:287|שויצר:287|איובי:286|אנגלרד:286|גליקסברג:286|טיאר:286|טיטלבאום:286|טרבס:286|יקותיאלי:286|לזרוב:286|נוריאלי:286|סוטו:286|צינמן:286|קפלינסקי:286|רץ:286|שפינר:286|אבורמד:285|אלנברג:285|בירון:285|גולי:285|גלרנטר:285|גרינוואלד:285|ווינברג:285|וולפמן:285|מגורי:285|מוזסון:285|מוסקל:285|מזיג:285|נמט:285|נקטלוב:285|סקופ:285|עירוני:285|פרנץ:285|קלפון:285|קסטן:285|קריספיל:285|ריזמן:285|איזקסון:284|אנקורי:284|בית הלחמי:284|בצר:284|גלנט:284|גרציאני:284|דין:284|חגואל:284|יעקובלב:284|לינדנר:284",
  "לפידוס:284|מוניס:284|פרוכטמן:284|קצין:284|שחל:284|שטייר:284|אברך:283|אקלר:283|בלבול:283|גזיאל:283|גשטטנר:283|זידמן:283|טראוב:283|מנדלביץ:283|נומה:283|סקלי:283|פוזננסקי:283|פירו:283|פרבשטיין:283|קנובל:283|רוזנשיין:283|ריבר:283|בונקר:282|בוקסבוים:282|בלסיאנו:282|בניון:282|גטר:282|טזזו:282|יושע:282|נשרי:282|סמין:282|קדוסי:282|קנופף:282|קסהון:282|קרטה:282|קריסי:282|קרלבך:282|רייניץ:282|שטינברגר:282|אבולפיה:281|איליזירוב:281|בליטי:281|גדיש:281|דזאנאשוילי:281|הרון:281|מילצקי:281|נדיר:281|עקשטיין:281",
  "צליק:281|רזילוב:281|אלירז:280|בודה:280|בן מרגי:280|חסידי:280|מוגס:280|סבוני:280|סקורניק:280|עמיצור:280|פינקלמן:280|צירלין:280|קוברסקי:280|קורסונסקי:280|שנפלד:280|אידל:279|אידלסון:279|אריאב:279|ברנהולץ:279|גולה:279|ולצר:279|זיידנר:279|מנדלמן:279|מריומה:279|סונינו:279|עמנו:279|פלורנטין:279|פרייזלר:279|פרקוביץ:279|קוסטיקה:279|קוריאל:279|קנדלר:279|ברלב:278|ברקי:278|זינר:278|מוניץ:278|מיזל:278|נדיב:278|סילם:278|קניאל:278|שריון:278|אוליצקי:277|בנק:277|ברייטמן:277|בריסקין:277|גורני:277|דואר:277",
  "דורה:277|חייבי:277|חסקי:277|טחלוב:277|טרייטל:277|יוסבשוילי:277|מצקין:277|קושנר:277|רויטר:277|שתיוי:277|תור:277|אולבסקי:276|אלימי:276|ברוד:276|דיכטר:276|דיק:276|הר זהב:276|וורטהיימר:276|זאורוב:276|חדי:276|טיקוצקי:276|ליפובצקי:276|מוסקונה:276|סביצקי:276|פלישר:276|פנסטר:276|צדקיהו:276|קיים:276|קרוב:276|רולניק:276|שוע:276|שורר:276|שקרצי:276|אלמסי:275|אלקרייף:275|אפלמן:275|גליל:275|גנדל:275|וינוגרדוב:275|ולנר:275|יוסים:275|מדן:275|מוצרי:275|מייזליש:275|פרין:275|קבלה:275|רבה:275|אליזרוב:274|גדרון:274",
  "גוהרי:274|גינסבורג:274|דוידיאן:274|דירנפלד:274|הרניק:274|חמלניצקי:274|לייבוביץ':274|סעידיאן:274|פורן:274|פרייב:274|פרקר:274|קופ:274|קינג:274|שקלר:274|אברבנל:273|אדוניה:273|אלבס:273|אקילוב:273|בקאל:273|בר ששת:273|ברומר:273|הלפמן:273|טנג'י:273|לבוב:273|לזרוס:273|נוימרק:273|נעמת:273|סקליאר:273|עינת:273|פלוטניק:273|שוייצר:273|שומרוני:273|שמה:273|אברמן:272|בלאיי:272|בנד:272|גוסלקר:272|הויזמן:272|הופרט:272|טרוזמן:272|יליזרוב:272|לזימי:272|לן:272|סלנט:272|סמדגה:272|סרדס:272|פינצבסקי:272|קובליו:272",
  "קקיאשוילי:272|שמריה:272|אידלשטיין:271|ברמץ:271|גוכמן:271|גיטלין:271|טייץ:271|לוגשי:271|פלקסר:271|קרלין:271|אבאייב:270|בר סלע:270|גלסנר:270|גרש:270|גרשקוביץ':270|דבורי:270|דקלו:270|הרשמן:270|ולדר:270|יונאי:270|מוסטקי:270|מירב:270|סימנדוייב:270|עג'מי:270|פורסט:270|פורקוש:270|פליק:270|פת:270|בואהרון:269|בוזנח:269|בלייכר:269|גלפר:269|גרצמן:269|וולקן:269|טרב:269|יעקובובסקי:269|לב רן:269|מדרי:269|מולו:269|מורוז:269|מיזלס:269|מנגד:269|עזרה:269|פלקר:269|פן:269|פריזנט:269|קיסרי:269|בין:268|הנפלינג:268",
  "זלטקין:268|זרוג:268|טקץ':268|לובצקי:268|לימן:268|לקר:268|סבה:268|סוקולסקי:268|פתחי:268|קוסייב:268|קריו:268|קרייזמן:268|רדא:268|שנהר:268|אברון:267|אלאשוילי:267|אסטרייכר:267|זוארי:267|זיגלבוים:267|חזין:267|לויה:267|ליטמנוביץ:267|מארקוביץ:267|מגנזי:267|מליאנקר:267|מנגשה:267|נג'ר:267|נוח:267|ציובוטרו:267|קוליק:267|רט:267|שוק:267|איסאקוב:266|אמסטר:266|אנקר:266|בלדב:266|ורקר:266|זינגרמן:266|חלואני:266|לפה:266|מטיאס:266|סמל:266|קובה:266|שעובי:266|שפילברג:266|אנגלשטיין:265|בנג'י:265|חברה:265",
  "ליטבינוב:265|סירקיס:265|פורטנוב:265|אלנה:264|אסטרין:264|בידר:264|גוגנהיים:264|הופר:264|הלברשטט:264|זיגמן:264|מסעוד:264|מקסומוב:264|עמירם:264|עקירב:264|פריינטה:264|קויתי:264|קנול:264|רובינס:264|רוגובסקי:264|רוזנס:264|איזנשטין:263|בנטולילה:263|בר חן:263|גונצ'רוב:263|הרוניאן:263|ורסולקר:263|טראב:263|לורנץ:263|מינקין:263|מלקה:263|סימני:263|עדוי:263|קוטר:263|קמה:263|שרקי:263|אלחדף:262|בלה:262|גנני:262|דולברג:262|חונדיאשוילי:262|כדר:262|סורני:262|פקטר:262|פריידין:262|קנטורוביץ:262|רוד:262|רול:262",
  "רפאלוביץ:262|שלח:262|בן זכאי:261|בר-טל:261|גירון:261|גרייבר:261|ורדיגר:261|טרגן:261|מעיין:261|צביק:261|קרצמן:261|שאנן:261|אבא שאול:260|אביחסירה:260|בלילתי:260|הילר:260|זלדין:260|לובינסקי:260|מסלאתי:260|סינאי:260|סמירה:260|פריג:260|קלינר:260|שמן:260|אבהר:259|אוסמו:259|אלשטיין:259|גידניאן:259|זיס:259|זנגר:259|חמוי:259|טורזמן:259|לדני:259|מוצניק:259|מרין:259|נחאיסי:259|קונסטנטיני:259|קוסמן:259|קפל:259|רוגל:259|שוראקי:259|אפיק:258|בלוצרקובסקי:258|בן ניסן:258|זכרי:258|טרם:258|ימהרן:258|לונטל:258",
  "מוזר:258|מלאייב:258|עמרוסי:258|קובלנץ:258|שוסטק:258|שקולניקוב:258|בן אלישע:257|בשה:257|גאוי:257|גדז:257|דאובר:257|דריקס:257|וורטמן:257|ויטנר:257|חומרי:257|חיזגילוב:257|חריטן:257|טאובה:257|כאהן:257|מורדוכייב:257|מורטוב:257|סויפר:257|סוסי:257|סיביליה:257|פריצקר:257|קובליוב:257|קוסטה:257|קרבל:257|רוזה:257|שלנגר:257|אטיק:256|בלומשטיין:256|ברלוביץ:256|גרינהויז:256|דישון:256|זילברג:256|טגנה:256|לבנברג:256|לקאו:256|מאזוז:256|מהרטו:256|נזר:256|פרגי:256|קומרוב:256|קוסובר:256|קימיאגרוב:256|שקליאר:256",
  "אשול:255|גימפל:255|וורוביוב:255|וקסלמן:255|מארי:255|מסד:255|סימונס:255|פייס:255|קבילו:255|קשני:255|רוסין:255|רינג:255|רסין:255|שנקמן:255|שפורן:255|שפירר:255|בוימל:254|גורוחובסקי:254|גססה:254|חבקוק:254|חמדני:254|טפיירו:254|ליף:254|מוספי:254|מיכאלוביץ:254|מינקוביץ:254|פינקס:254|קוקו:254|קרנץ:254|קרקובר:254|ריבן:254|רכטר:254|שהינו:254|שמידוב:254|שן:254|אנקווה:253|דרסו:253|טובל:253|יגיל:253|לשצ'ינסקי:253|שפרונג:253|אלל:252|אלנבוגן:252|ברוכיאן:252|גואל:252|גורוביץ:252|גנין:252|הלימי:252|ווינשטיין:252",
  "ורבר:252|יאשייב:252|יודוביץ:252|יצחק פור:252|ישראלוביץ:252|כוכבא:252|מנה:252|ניצני:252|נעמני:252|סטריק:252|סלה:252|קוקולייב:252|רובנר:252|שבילי:252|שינדר:252|איאסו:251|אלחדיף:251|אסידו:251|בלונדר:251|דודוב:251|דוידוביץ':251|וועג:251|וורצל:251|חסידה:251|יקובוב:251|כבודי:251|כובני:251|לגסה:251|לינדנפלד:251|מינסקי:251|נוישטט:251|סיגאוי:251|פודור:251|פוירשטיין:251|קורצקי:251|קליפר:251|קשטן:251|שטינפלד:251|שטרנליכט:251|איציקוביץ:250|דה פז:250|דוב:250|זלטין:250|חריף:250|לישע:250|מוריה:250|מירום:250",
  "נקב:250|פוגלמן:250|צלניקר:250|קפויה:250|שקי:250|אביעזר:249|אלפא:249|בונדרנקו:249|בנבנשתי:249|גרד:249|גרושקה:249|חודוס:249|ליטבין:249|נגש:249|סלונימסקי:249|סנדקה:249|ספנייב:249|פיזם:249|שהרבאני:249|ששונוב:249|אבוהב:248|אבטליון:248|אייזנמן:248|אליאך:248|בדלבייב:248|בנאבו:248|גוטר:248|זברו:248|טויג:248|לרון:248|מרודי:248|מרקוביץ':248|נובחוב:248|סולמי:248|סמיה:248|עורקובי:248|פוזאילוב:248|פילר:248|קלאורה:248|רכטשפר:248|שוקרי:248|שפרינצלס:248|בן סדון:247|בן פזי:247|ברוקמן:247|גרסיה:247|דדו:247",
  "וולברג:247|וסר:247|ורמן:247|זביב:247|קדושי:247|קירזנר:247|קלטר:247|ארץ קדושה:246|ברבש:246|גלמידי:246|הולץ:246|הנדלמן:246|זגה:246|זוילי:246|חזק:246|טרן:246|לייבמן:246|לייכטר:246|מינקוב:246|מספין:246|מצה:246|משאש:246|סופרין:246|פסין:246|קסוקר:246|קרוננברג:246|אורלובסקי:245|אידלשטין:245|אלבק:245|בלך:245|גורש:245|גילברט:245|הילל:245|יגורוב:245|מיה:245|נאורי:245|סלאם:245|פטנה:245|פלם:245|פרסקי:245|קולודני:245|קלמי:245|שגן:245|שריפי:245|אדיס:244|אלג'ם:244|אנדרייב:244|בלי:244|גרינימן:244|דזיאלובסקי:244",
  "דרך:244|וינגורט:244|זכאים:244|לנדס:244|נויברגר:244|סולוביציק:244|קורניק:244|אלמשלי:243|ארנשטיין:243|בהלול:243|בירנצויג:243|ג'יאן:243|גולדשלגר:243|גנז:243|דאנה:243|דויס:243|דים:243|וואקנין:243|חיימוף:243|לאלו:243|מושקט:243|מזל:243|מיוסט:243|מרקובסקי:243|נפש:243|קיין:243|שילמן:243|שפילר:243|אברבך:242|אינדיק:242|אלן:242|אסקין:242|בלין:242|בסו:242|גלוסקא:242|וויינברגר:242|יאנובסקי:242|ליברזון:242|לפין:242|סברנסקי:242|קולסקי:242|קצנלנבוגן:242|שומכר:242|אילישייב:241|אלברג:241|אלכסנדרוב:241",
  "בלומנקרנץ:241|ג'בלי:241|גוטין:241|גולדבלום:241|גולדנטל:241|גמרסני:241|גרמאי:241|גרשונוביץ:241|וובה:241|זקש:241|חיימוביץ':241|יגודה:241|יפלח:241|לבב:241|לייטמן:241|מזן:241|מנקר:241|משי:241|פלנר:241|צויבל:241|קינדה:241|שניטמן:241|אברהמוביץ:240|גרשנזון:240|וגמן:240|וולפרט:240|וולר:240|ולטמן:240|זבורוב:240|חוסיד:240|טריגר:240|יוסוביץ:240|יפתח:240|לשצינסקי:240|מלינסקי:240|מרקין:240|סימונוב:240|ערגי:240|פבר:240|צוויבל:240|צירולניק:240|קופרשמידט:240|קרוגר:240|שנידרמן:240|ארנבייב:239|בן דוד אוחיון:239",
  "בן יהושע:239|גינגולד:239|גרגי:239|גרגיר:239|זוארס:239|זיידנברג:239|ידגרוב:239|לוונשטיין:239|ליבני:239|ליפקוביץ:239|מקס:239|פרוינדליך:239|צעדי:239|קפוסטין:239|ריף:239|שטול:239|שטרנשוס:239|אביגזר:238|אלגאוי:238|אלנתן:238|אלקלאי:238|אמירי:238|אסל:238|הדדי:238|ווסקובויניק:238|זאודו:238|זברסקי:238|יקובוביץ:238|לוקשין:238|מכלין:238|סעידי:238|קוזין:238|קמין:238|רובינוביץ:238|רנרט:238|אהל:237|ביקוב:237|גיעאן:237|וחניש:237|זלקוביץ:237|חזום:237|כלימי:237|לבנטר:237|מוזיקנט:237|פלאוט:237|קוזליק:237",
  "קראוז:237|רודן:237|שמס:237|אזערי:236|ביזאוי:236|בלוק:236|ג'יבלי:236|גוברין:236|גורלי:236|דברת:236|וסרצוג:236|זיזוב:236|חומסקי:236|ים:236|סוקולובר:236|סקעת:236|פריליך:236|קלינסקי:236|קלנדרוב:236|קמרלקר:236|רואס:236|ריגלר:236|שידלובסקי:236|אביאני:235|אביצור:235|אוריון:235|אסבן:235|ברל:235|דאהן:235|ויסבלום:235|ז'ורנו:235|זמירי:235|חיימסון:235|טפטה:235|מבשב:235|מרנץ:235|משאל:235|נתנאלי:235|סימנה:235|פילץ:235|פינגר:235|פלטי:235|צבעוני:235|צופי:235|קאושנסקי:235|רדיע:235|איסטחרוב:234|בז'רנו:234",
  "ברשטיין:234|גומבו:234|גיטרמן:234|הדד:234|ווקס:234|חביביאן:234|חופי:234|טורם:234|לאטי:234|לנציצקי:234|מלכוב:234|מנוס:234|מצנר:234|מרצבך:234|משילקר:234|ניסל:234|סולומונוביץ:234|סעידוב:234|סרבי:234|פאוסט:234|פוטר:234|פרידמאן:234|צנוירט:234|רתם:234|אלבר:233|בידאני:233|בייליס:233|גזלה:233|דובוב:233|הלאל:233|יודקוביץ:233|מגריסו:233|עווד:233|עלפי:233|עמראן:233|רואה:233|רודיך:233|שבדרון:233|שומונוב:233|אדל:232|אוסטפלד:232|אורצקי:232|בוטרשוילי:232|בן בסת:232|ג'קסון:232|גילעד:232|דיבקר:232|ועלני:232",
  "זלאיט:232|חוזה:232|חרובי:232|חרסונסקי:232|חרר:232|טבג'ה:232|יאמפולסקי:232|יהונתן:232|מירל:232|נונו:232|סקגיו:232|ענאקי:232|קוניו:232|קטיעי:232|קלעי:232|קנדיל:232|שמלאשוילי:232|אברז'ל:231|אנוך:231|אספוב:231|בנש:231|ברודו:231|ברוטמן:231|גלוברמן:231|גליקסון:231|דוחובני:231|הרלינג:231|טויסטר:231|לוינשטין:231|מונסה:231|מלכאן:231|מפעי:231|סנטו:231|פיקל:231|פרילינג:231|צבאג:231|צימרינג:231|צרני:231|שימחייב:231|שמאייב:231|שמולוביץ:231|תפילינסקי:231|אלאל:230|אלגרסי:230|אלפנט:230|בודנהיימר:230|בייגל:230",
  "בן חנן:230|גרונברג:230|גרשטנקורן:230|דאנינו:230|חפיף:230|יואב:230|כהן פקשר:230|כתריאל:230|מונדרר:230|סוקניק:230|עזרתי:230|פלגי:230|פרוס:230|צ'רקסקי:230|אוזלבו:229|איסק:229|בליץ:229|ברזסקי:229|ברסי:229|דיאי:229|מהלל:229|נבנצל:229|נהיר:229|סאייג:229|עירון:229|פררו:229|קוזמין:229|רוזנשטוק:229|רייטמן:229|שופר:229|שטילמן:229|שירום:229|אלטרס:228|אמדו:228|אריש:228|בובלי:228|בינו:228|ברודצקי:228|גולדן:228|חליוא:228|טללה:228|יפרמוב:228|כבירי:228|מטמון:228|סאל:228|עדיני:228|פבריקנט:228|פיזנטי:228|פלור:228",
  "קורלנד:228|קורנט:228|קרמונה:228|שפט:228|אבוזגלו:227|אייכנשטיין:227|באבו:227|בוסני:227|בר יהודה:227|חבורה:227|חזיז:227|טאיב:227|טבריה:227|לוקס:227|מוריץ:227|נימני:227|סמולר:227|סמון:227|עזני:227|פיודורוב:227|פרולוב:227|קין:227|רויף:227|שצקי:227|אטיא:226|אלכסנדרוביץ:226|באור:226|בוגרד:226|בוזו:226|בוקי:226|בורמן:226|בלאק:226|דוד חי:226|ויסלר:226|זליגר:226|זלקינד:226|חודדטוב:226|חלאוי:226|חנוני:226|יונגרמן:226|כהן סקלי:226|סבתו:226|סיג:226|סידיס:226|עידאן:226|פרטיג:226|ציפר:226|צפורה:226",
  "קולסניקוב:226|קסנר:226|אדירי:225|אמירה:225|בנטוב:225|גלין:225|גלקין:225|דז'ורייב:225|דנקנר:225|חיאייב:225|מרש:225|פאלק:225|פיליבה:225|פיקס:225|פרבמן:225|צימט:225|קבלן:225|קוריץ:225|ריעני:225|שטוב:225|שטיינבוק:225|אדרת:224|אתגר:224|בראונשטין:224|דיגילוב:224|ווינברגר:224|ויזניצר:224|זנתי:224|מור חיים:224|קורל:224|קנדינוב:224|קראדי:224|קריבוס:224|רושו:224|אל:223|אליו:223|אשירוב:223|אשרם:223|בטט:223|בן זנו:223|בר לוי:223|ברהמי:223|גפרי:223|דדי:223|הולס:223|זייבאלד:223|יציב:223|לס:223|לסקי:223",
  "מינסטר:223|מירן:223|משייב:223|סגס:223|פליגלמן:223|פרמינגר:223|צגה:223|קסטלניץ:223|שולביץ:223|אזר:222|איינשטיין:222|ארם:222|ארנסטר:222|בן שאנן:222|וקסברגר:222|טורקניץ:222|יברוב:222|יגלניק:222|יער:222|לופט:222|לישה:222|מאירס:222|פובולוצקי:222|קרה:222|קרונפלד:222|קריביצקי:222|קרימולובסקי:222|אברמסקי:221|אוליבר:221|אידן:221|אמזל:221|בוירסקי:221|בוסידן:221|בננו:221|גורגוב:221|הרמלין:221|וויינר:221|חכמי:221|חלפה:221|ירמייב:221|לזנובסקי:221|לינדנבאום:221|סבא:221|סלינס:221|עקנין:221|פטאל:221|פרידר:221",
  "פשרל:221|צדיקוב:221|קורקין:221|רייזר:221|שאשה:221|שוירץ:221|שוישה:221|שולומון:221|שמלי:221|אביעוז:220|אברס:220|אווסקר:220|איגל:220|אייגר:220|אלכסייב:220|באשר:220|בגון:220|ברזון:220|בריח:220|ברקובסקי:220|גל אור:220|גלולה:220|גרדי:220|זוביב:220|זרי:220|טרייגר:220|ילינק:220|לזובסקי:220|מדלסי:220|מסטר:220|סמנדוייב:220|סמני:220|צפרי:220|ראוך:220|שנצר:220|שרגורודסקי:220|אוסטרן:219|בונדי:219|בן בשט:219|בנטל:219|ברוצקי:219|גלובינסקי:219|גרזי:219|גריגורייב:219|דוננפלד:219|חובל:219|לשץ:219|מינדל:219",
  "מרשל:219|סוריאנו:219|ענף:219|פולישצ'וק:219|פיגנבוים:219|ריינשטיין:219|אירני:218|בורוכוביץ:218|בית יעקב:218|בלילי:218|גורסקי:218|דובר:218|דעי:218|לאוב:218|ליזר:218|מיכה:218|מלח:218|מניס:218|סריקוב:218|פבלובסקי:218|פטמן:218|קן:218|קשתי:218|רייש:218|שועלי:218|שטנגר:218|אבא:217|אילין:217|ברייטשטיין:217|יבלונסקי:217|נואמה:217|פראג:217|צובוטרו:217|רבינסקי:217|שלוס:217|אספיס:216|בר זאב:216|גולומבק:216|גריאני:216|וצלר:216|זיגלר:216|טוויטו:216|טננהויז:216|ישרים:216|לארי:216|לזרב:216|ספרדי:216",
  "פוסטילניק:216|קרינסקי:216|קרסנופולסקי:216|רוזנבך:216|שושה:216|אומן:215|ארונסון:215|בניהו:215|ברינה:215|גלסברג:215|גרטלר:215|גרתי:215|האגר:215|טהורי:215|ידלין:215|יוספוביץ:215|לויסון:215|מואטי:215|מיליקובסקי:215|נורני:215|סקל:215|פפרמן:215|פרידל:215|פרנסס:215|צ'צ'שוילי:215|צוויג:215|ציונית:215|קוז'וקין:215|אוברמן:214|אלגרנטי:214|אלרואי:214|בורטמן:214|ביטאן:214|בן מיור:214|ברוידה:214|ברייב:214|גרבובסקי:214|גרי:214|הנקין:214|וורנר:214|חקשור:214|מונסטירסקי:214|מכאלי:214|מסטורוב:214|פאלי:214",
  "קלויזנר:214|רבזין:214|שנבל:214|שפירה:214|שק:214|אביזמיל:213|בר זיו:213|גהסי:213|דרסלר:213|וויל:213|ויגדר:213|ולדימירסקי:213|זייברט:213|חנוכוב:213|טובולסקי:213|מיימון:213|מסה:213|משורר:213|ספנוב:213|צפוני:213|קושמרו:213|קיל:213|ריץ:213|אודסר:212|אוקסמן:212|אמסטרדם:212|אנצל:212|ארזוני:212|בן סעיד:212|בנארוש:212|בראודה:212|גהלי:212|גלאור:212|גראד:212|דבאח:212|הירשלר:212|הר אבן:212|הררי רפול:212|ווגמן:212|וורונוב:212|ויטל:212|טרנופולסקי:212|לורנס:212|לרדו:212|מושיוב:212|מרקל:212|סבתי:212",
  "סוסנובסקי:212|סלטי:212|ספז:212|פייגנבוים:212|פרוז:212|קלבנוב:212|קצפ:212|רובס:212|רוהקר:212|שיאון:212|שלמן:212|בוכבוט:211|בייקר:211|בר-אור:211|גומברג:211|גוריון:211|גרוספלד:211|דגה:211|דהוקי:211|דויטשר:211|דומיניץ:211|וירצברגר:211|טרנובסקי:211|יאלאו:211|יודין:211|לויאשוילי:211|נפרסטק:211|סאס:211|סידון:211|פולד:211|צונה:211|צירקין:211|קסנטיני:211|קרויז:211|שבתייב:211|שווב:211|שלתיאל:211|איזנשטט:210|אמגר:210|בלזם:210|כזום:210|לכטמן:210|מדניק:210|נורדמן:210|סמוכיאן:210|סרברניק:210|פידלר:210",
  "פינסקר:210|פנר:210|פרוקופץ:210|קליינרמן:210|שטינמן:210|אדי:209|אטקין:209|אלגבסי:209|אלינסון:209|ארויו:209|אשטון:209|באומגרטן:209|ביקל:209|ברגשטיין:209|גסנר:209|זולטי:209|זרקא:209|יבלונקה:209|ליסק:209|מקובסקי:209|סטרוגו:209|סמימי:209|פייקין:209|פקטה:209|צייזלר:209|קופיט:209|רוטברד:209|שלמוב:209|אמין:208|בונפד:208|בלנדר:208|גבסי:208|גלט:208|דייני:208|הרמבם:208|זאק:208|זליבנסקי:208|לבנוני:208|לבר:208|לגאלי:208|לגזייל:208|לינקר:208|לסט:208|מייזלר:208|מינה:208|סטבון:208|פוברסקי:208|פוטשניק:208",
  "קוניק:208|קראוזה:208|קרשינסקי:208|רוזנולד:208|שאמי:208|שטינהרטר:208|שמולי:208|תמרוב:208|אביגל:207|אביוב:207|אוריין:207|איכילוב:207|אלבכרי:207|בוריה:207|בורר:207|בלאט:207|בר משה:207|ג'נח:207|גוסיינוב:207|גרינהוט:207|חנני:207|טקצ'נקו:207|ליבו:207|מורחיים:207|ממוקה:207|מנצורה:207|צ'ודנובסקי:207|צחייק:207|קוכמן:207|קולב:207|קרסנוב:207|שויחט:207|אדיבי:206|אודיז:206|אסאו:206|בוכנר:206|בטיט:206|גינוסר:206|דמקה:206|וייזל:206|ורטמן:206|זייגר:206|טייכר:206|כריסי:206|כרסנתי:206|לדאני:206|משומר:206|ניזר:206",
  "ניקיטין:206|קרימוב:206|רגימוב:206|אוסטרוב:205|אלמוגי:205|בן מנשה:205|בניסתי:205|בקשייב:205|בראלי:205|גרא:205|וינריך:205|לוברסקי:205|לוגר:205|מקייטן:205|נפוסי:205|פירוז:205|קורצמן:205|קרסניצקי:205|שוחמי:205|שנייר:205|תעסה:205|אוהנה:204|אילוביץ:204|אליעזרוב:204|אקלה:204|גון:204|דרויאן:204|וייסבלום:204|זנבה:204|חייטוב:204|ליזמי:204|מאוטנר:204|מרמלשטין:204|סובולב:204|סנדומירסקי:204|פידלמן:204|קורי:204|קפרא:204|רייכל:204|רינת:204|שוטלנד:204|שפושניקוב:204|אטר:203|בן זיקרי:203|בן סניור:203|גולדהבר:203",
  "גלפמן:203|דורמן:203|דיגורקר:203|דשא:203|חמני:203|יוזוק:203|כלילי:203|מולנר:203|מוסייב:203|מנוחין:203|נולמן:203|סטוליאר:203|צינצולקר:203|קיפרמן:203|קרימר:203|רזניצקי:203|שוגרמן:203|שמואילוב:203|אורין:202|אלמאסי:202|בראנס:202|דרקסלר:202|הלטובסקי:202|הר:202|זייתון:202|טטרואשווילי:202|ליטנר:202|לנדי:202|מלינובסקי:202|מרקביץ:202|סבאח:202|פישהוף:202|ציציאשוילי:202|קונסטנטינובסקי:202|קרוואני:202|קרט:202|קרין:202|רידר:202|שלפמן:202|אלעזרה:201|אפלאלו:201|בוגדנוב:201|בטוניאשוילי:201|בן-צבי:201|בנארי:201",
  "גולדברג ידלר:201|גלדשטיין:201|געדי:201|הורניק:201|היימס:201|וימר:201|זילביגר:201|חושן:201|חיימזון:201|חכימיאן:201|יוניוב:201|ימר:201|כהן שור:201|כנר:201|מיכאליס:201|מנטש:201|עוליאל:201|פיילר:201|שול:201|אושרוביץ:200|אשתמקר:200|בורוביק:200|בן-הרוש:200|גיטר:200|גינו:200|גינצברג:200|דואן:200|וולוביק:200|ויסבורד:200|חג'ג:200|לוקץ:200|ליפסון:200|מאיירס:200|מושקוביץ':200|מישאלי:200|נייזוב:200|סיאג:200|סרולוביץ:200|פוליקר:200|פלברבאום:200|פלצי:200|קופף:200|קפלר:200|ריינס:200|רק:200|שיבק:200|שלמוביץ:200",
  "אלפה:199|אלקן:199|ארואטי:199|גוטניק:199|גנם:199|הושמנד:199|וורמסר:199|חברון:199|טסרה:199|ירוסלבסקי:199|מטס:199|מר:199|מרה:199|סורקיס:199|עלמני:199|פורמנסקי:199|פק:199|קגנובסקי:199|קוסטינר:199|רביוב:199|רייטן:199|שטדלר:199|שקלובסקי:199|אבוביץ:198|אדיסו:198|איזראילוב:198|איטה:198|אשכולי:198|בוגומולני:198|בן-יהודה:198|בר-גיל:198|בשי:198|גידה:198|גלוסקין:198|גליזר:198|גנאור:198|ורובל:198|לופז:198|מילבסקי:198|סגיר:198|פטחוב:198|פינקוביץ:198|צימבלר:198|ציפין:198|צנטנר:198|קבקוב:198|קרוצי:198",
  "רויטנברג:198|רקנטי:198|שרבאני:198|תשבי:198|אביתן:197|אזוט:197|איזון:197|אליאסף:197|ארמוני:197|ביטר:197|בר-יוסף:197|גזל:197|דמיטרייב:197|ויינגרטן:197|ויקטור:197|חפוטה:197|יוזף:197|מיטניק:197|משגב:197|סרוגו:197|עבדייב:197|עזיזיאן:197|פלדהיים:197|פלצמן:197|פריז:197|פשה:197|צ'רטוק:197|ציגלמן:197|צרי:197|רבינא:197|ריימן:197|ריקלין:197|שמטוב:197|אוסובסקי:196|איליזרוב:196|ארובס:196|בנדט:196|בר אלי:196|הוכהויזר:196|חבס:196|טוהר:196|ידאעי:196|כסלו:196|לוזובסקי:196|ליכטנברג:196|מוליחי:196|מידני:196",
  "מעודי:196|ניגרקר:196|סולימאן:196|סמדזה:196|קורולקר:196|אביחסרה:195|אניסימוב:195|בכשי:195|בן אמו:195|בן רובי:195|בנאמו:195|בר-חן:195|גלי:195|וודיסלבסקי:195|זאווי:195|זגייה:195|זולוטריוב:195|זקבך:195|טיגר:195|יוסבאשוילי:195|לשינסקי:195|מולד:195|מקייס:195|ניני:195|נפשי:195|סימה:195|סליקטר:195|סלעי:195|סמסונוב:195|סרגייב:195|פרויד:195|צינמון:195|קהימקר:195|קוזניץ:195|קרטס:195|שייך:195|שלר:195|שמור:195|אוזון:194|אולייניק:194|אלרון:194|אמינוף:194|בהיר:194|בן מלך:194|בן-דור:194|בניאשוילי:194|בנישטי:194",
  "ברמוחה:194|גנטמן:194|גרבוז:194|דריהם:194|חלד:194|טאומן:194|מוטהדה:194|מיסק:194|ניזרד:194|סנדובסקי:194|סנדיק:194|עמרה:194|פסלר:194|קולינס:194|קנאפו:194|רמר:194|שוגר:194|אברזיל:193|המדני כהן:193|וורקה:193|זופניק:193|לוטם:193|לוסטיגמן:193|פוליצר:193|פליקס:193|פרוכט:193|צ'ורני:193|קוטיק:193|קוצ'ר:193|קיזנר:193|קלניצקי:193|קמפה:193|קרוגליאק:193|קרילקר:193|רובנשטיין:193|תקוה:193|איס:192|אנטונוב:192|אנשל:192|אצ'נפה:192|בוכריץ:192|בטאן:192|בקלו:192|ג'ייקובס:192|ג'נשוילי:192|גלאון:192|גלזנר:192|וילר:192",
  "ויצהנדלר:192|זכריהו:192|חגולי:192|חדיף:192|חרמץ:192|כהן סבן:192|לוברבום:192|מוטיעי:192|מוסא:192|מועלמי:192|נגבי:192|נדף:192|סימן-טוב:192|פאול:192|פאיז:192|פיינה:192|פינגרהוט:192|פיקדו:192|פרננדס:192|קפלוטו:192|רוזנטלר:192|שיינקמן:192|אביזוב:191|אבסקר:191|אציל:191|ארמון:191|ארנולד:191|אשוול:191|ביתאן:191|ברכץ:191|גלוק:191|דבלינגר:191|הדני:191|ויסברגר:191|ורולקר:191|זרקו:191|טגנייה:191|טוך:191|ליסיצין:191|מודזגברישוילי:191|מנקין:191|מקוריה:191|נאון:191|נוילנדר:191|פריס:191|פרסקו:191|ציבולסקי:191",
  "קלה:191|קרח:191|קרפוב:191|אסתרין:190|באומל:190|בביצקי:190|בורפקר:190|בלר:190|בנסטי:190|בסיל:190|הראלי:190|הרטשטיין:190|ווגל:190|וין:190|זנדר:190|טליאז:190|יפימוב:190|לאונוב:190|לכמן:190|מושינסקי:190|נדם:190|נויגרשל:190|סיקסיק:190|פויר:190|פלדי:190|פרינטי:190|קליערס:190|ריחני:190|ריידר:190|רפואה:190|שבצוב:190|שמני:190|ששונקר:190|אזרוב:189|אפנזר:189|בן-אור:189|גולמן:189|גרטל:189|הנסב:189|וייסר:189|זגר:189|זרובבל:189|טואף:189|טוילי:189|טיב:189|יוספזון:189|לונדנר:189|מלכיאלי:189|מנטקה:189|סררו:189",
  "פרפרה:189|קלאוזנר:189|רוטנשטרייך:189|רינסקי:189|שאג:189|אזיזוב:188|אימבר:188|אלבגלי:188|אלזרה:188|אלקיס:188|אמויל:188|בוקסבאום:188|ברנרד:188|גולץ:188|הורנשטין:188|הנדלס:188|ז'וקוב:188|חמאוי:188|טורי:188|יצחק הלוי:188|כובאני:188|כליפא:188|סולימנוב:188|סמילה:188|פלש:188|פסל:188|פריץ:188|קופילוב:188|קופלביץ:188|רחימוב:188|אברמובסקי:187|אופנר:187|אורזל:187|אורלב:187|אטיס:187|אלטרץ:187|אנקוה:187|בן שוהם:187|בן שמול:187|גולינסקי:187|גיספאן:187|גמל:187|גרוסי:187|גריינר:187|גרינצייג:187|הבה:187",
  "הרכבי:187|וויספיש:187|ויזן:187|וילמן:187|טלגאוקר:187|לקסר:187|מירוצ'ניק:187|נטר:187|סלפטר:187|צחר:187|קילימניק:187|קלינה:187|רבינוביץ ידלר:187|רויטברג:187|שירין:187|שללאשוילי:187|שמואליאן:187|שמלצר:187|שפדוב:187|שפריי:187|שרז:187|אורלנסקי:186|אידו:186|איליה:186|בורקובסקי:186|בך:186|בן דניאל:186|זינדאני:186|טרקין:186|יעקבס:186|לבקובסקי:186|לויפר:186|סונסינו:186|פרוים:186|קורלנדסקי:186|קליפה:186|רטר:186|רפלוביץ:186|שולב:186|תבל:186|אדמסו:185|אוהב שלום:185|איצקוביץ':185|ביטנר:185|בלוב:185",
  "ברנסון:185|ויגדור:185|חנגל:185|לידרמן:185|לילה:185|ליפניק:185|מלקמו:185|מנביץ':185|משל:185|נער:185|סאלח:185|סורוצקין:185|סלימאן:185|עדה:185|פידל:185|קוסוי:185|קופרשטוק:185|קליגמן:185|קסאי:185|קרוננפלד:185|קריס:185|רבינו:185|רייפר:185|שרצקי:185|בורדה:184|בן עזר:184|בן שבו:184|בניטח:184|בנסון:184|בריבי:184|גברי:184|גדיאן:184|גלימידי:184|גרודזינסקי:184|דומן:184|דופלט:184|הזה:184|היין:184|וישניה:184|זכריש:184|חוג'ה:184|חרדון:184|חרפוף:184|טלקאר:184|יפעי:184|לבנשטיין:184|מאורר:184|נובל:184",
  "נויהויז:184|סמולקין:184|פרנקיל:184|צפיר:184|קייזרמן:184|רביעי:184|שלוי:184|אלבום:183|אלמוזלינו:183|אקלו:183|בוטמן:183|ביבאס:183|בעדני:183|גולדיס:183|גריב:183|דמוזה:183|וילף:183|ויסברוד:183|חצור:183|יושובייב:183|ליברנט:183|לנץ:183|מנשרי:183|נריה:183|סלוצקר:183|עדין:183|עקריש:183|פיטל:183|פין:183|פצ'רסקי:183|קורס:183|קנדוב:183|קנט:183|קניבסקי:183|קרבציק:183|קרובי:183|קרפף:183|ראבד:183|רוסט:183|שרגר:183|תימור:183|אברוצקי:182|אהוד:182|אזרק:182|איסחרוב:182|בדור:182|בזיני:182|בידה:182|בינט:182",
  "ברטמן:182|גל און:182|גנזלר:182|דונסקי:182|זלבסקי:182|זריף:182|חלו:182|יוליס:182|נרדי:182|סילברה:182|סימנובסקי:182|סקר:182|פאוקר:182|פאל:182|פוזין:182|צרף:182|קיגל:182|רזייב:182|שוץ:182|שמרון:182|אברני:181|אדלה:181|אישטה:181|ארגס:181|ארני:181|בן עוליאל:181|ברוט:181|הייטנר:181|וסרשטיין:181|ורשנר:181|חאיט:181|חונן:181|טאייב:181|טוקצינסקי:181|לוביץ:181|מיזליש:181|מנשקו:181|משאט:181|סמג'ה:181|פרוביין:181|קלס:181|קץ:181|רומם:181|ריסין:181|שוכר:181|שולקין:181|תפארת:181|אבירן:180|אורלנציק:180|אידלס:180",
  "איינבינדר:180|אלדור:180|בבילה:180|בורטניק:180|בן-יעקב:180|ברושי:180|ברנדט:180|גיסר:180|גרנית:180|דואדי:180|דריימן:180|הכרי:180|וולנסקי:180|חמיאל:180|טקץ:180|טרבולוס:180|יזהר:180|לויס:180|לופס:180|לטין:180|ליבסטר:180|מירצקי:180|מנגל:180|נייהוז:180|סבי:180|סמואלוב:180|סעאדה:180|סצ'קוב:180|פודים:180|פונס:180|צבע:180|צירולניקוב:180|קויט:180|קיציס:180|קפילוטו:180|קפלושניק:180|קריצלר:180|שמעה:180|שנקולבסקי:180|שפריצר:180|ששוני:180|אבר:179|אסראף:179|בורקו:179|גראפי:179|גרייצר:179|גרצנשטיין:179",
  "דרברימדיקר:179|האופטמן:179|זריבי:179|זריצקי:179|חרותי:179|לבהר:179|לדיז'נסקי:179|לוסטגרטן:179|מישורי:179|מלובני:179|סולומונס:179|סלאמה:179|עצר:179|עקרי:179|פדן:179|פינגל:179|פלט:179|פרומוביץ:179|צבאח:179|קבלי:179|קירמאיר:179|ריסקין:179|שליפר:179|אודי:178|אייזקס:178|אלנקווה:178|אניס:178|אפנג'ר:178|בייך:178|בייר:178|ברפמן:178|ברקולין:178|גבירצמן:178|גודינגר:178|גיסין:178|גצל:178|דוידה:178|הנגבי:178|וורונין:178|וקסברג:178|חנה:178|טובין:178|טוביס:178|טרגנו:178|יברקן:178|ללו:178|מושקטל:178|נייגר:178",
  "נמרודי:178|סילברשטיין:178|סלצר:178|פולטורק:178|פרג'י:178|פרימר:178|קיז'נר:178|קנת:178|רהט:178|רשקובסקי:178|שטייגמן:178|שטרול:178|שמאש:178|שפע:178|שרבי:178|אנדרסון:177|אשטו:177|בירנברג:177|בן גרא:177|בניאן:177|בר נס:177|ברדא:177|גראומן:177|דיאמונד:177|דיסין:177|ויזנפלד:177|וישנבצקי:177|חסידוב:177|טופיק:177|כהן טוויל:177|להבי:177|סברו:177|פרימק:177|קוהן:177|קורצר:177|קרליבך:177|ריבקוב:177|אבלסון:176|אזובל:176|איילי:176|אייסו:176|ארגז:176|בודנשטיין:176|בורזיקובסקי:176|בלייברג:176|בן יחזקאל:176",
  "בן שם:176|בריגע:176|ברייער:176|בריף:176|גמבורג:176|גמר:176|גרטמן:176|וידנפלד:176|וימן:176|זונשיין:176|חורין:176|חלילוב:176|טגה:176|טיקוצינסקי:176|יזרעאל:176|יעקבוביץ:176|לולאי:176|מחדון:176|מיכאלשוילי:176|סובר:176|סטאר:176|סילס:176|סנפיר:176|פורטמן:176|פילבר:176|פינחס:176|פרייפלד:176|פרלה:176|פרתוק:176|ציטיאט:176|קוברינסקי:176|קוליקוב:176|קיקוזשוילי:176|קנדי:176|קריגל:176|שון:176|שטורך:176|אינגדאו:175|אנידג'ר:175|אסיס:175|אשוואל:175|באבייב:175|בינה:175|בלייך:175|ברגשטין:175|ברנדמן:175|גבצו:175",
  "דרנגר:175|חראזי:175|לנגרמן:175|מגוז:175|מלוביצקי:175|מקלב:175|נאוגאוקר:175|נדיבי:175|ניקולייב:175|סבין:175|פריזר:175|קובני:175|קוגוט:175|קליסקי:175|קלפוס:175|אויזרט:174|אורצל:174|אלמוזלינוס:174|ביצ'ה:174|בלקינד:174|גודל:174|דלי:174|זיידן:174|זיקרי:174|חננשוילי:174|טואשי:174|ידוב:174|לאו:174|לווי:174|ליבנת:174|ללוז:174|למל:174|מדי:174|מי טל:174|סידה:174|סינלניקוב:174|עיידן:174|פוריאן:174|פיינטוך:174|פלקון:174|צווייג:174|קאלו:174|קובלר:174|קוריס:174|רוגוב:174|ריזנר:174|ריחניאן:174|שיקלר:174",
  "שפייזר:174|אזימוב:173|אטש:173|אלישוב:173|אלתרמן:173|אקוניס:173|אשש:173|בוקצין:173|בטאשוילי:173|בטלמן:173|בינימינוב:173|בן ישעיהו:173|בן-יצחק:173|בר חי:173|ברמינקה:173|גולדווסר:173|גולדשטוף:173|גכט:173|דנציג:173|הדסי:173|ווייץ:173|זיגר:173|ידלר גולדברג:173|לבקוב:173|לולוי:173|ליבוב:173|מונרוב:173|משמור:173|סואד:173|סומפולינסקי:173|סופן:173|פיאטיגורסקי:173|פלמר:173|פרברוב:173|ציק:173|קוביטשעק:173|קום:173|קוצינסקי:173|רולניצקי:173|רקובר:173|שפייר:173|שפץ:173|שצמן:173|תרם:173|אומרדקר:172|אזגורי:172",
  "איזנברגר:172|איזקס:172|אלרן:172|ארדמן:172|בנדה:172|גואז:172|גודס:172|גולקו:172|גיאר:172|גינון:172|גרשברג:172|העליון:172|חבז:172|חלימה:172|טליס:172|לייטר:172|לילו:172|מאיוסט:172|מייטס:172|מישר:172|מרן:172|ספדיה:172|פויגל:172|פולצ'ק:172|פינשטיין:172|פרת:172|צוקרן:172|קהלת:172|קוסשוילי:172|רוזנהק:172|אטס:171|אידה:171|איזמן:171|ארי:171|בורודיאנסקי:171|בן-סימון:171|בנטורה:171|בר צבי:171|בר-דוד:171|גדלוביץ:171|דאוס:171|דבראשוילי:171|דוגמא:171|דיוויס:171|הרשוביץ:171|וויינברג:171|זורגר:171|זילברפרב:171",
  "חמווי:171|טגבה:171|טנצמן:171|יאנקו:171|יגאל:171|ייני:171|לוקסנבורג:171|לניר:171|מולי:171|מטוס:171|מלס:171|מלקין:171|מצפי:171|נגבקר:171|סולוביי:171|ספורטס:171|סקרה:171|סרגה:171|עוזי:171|פליס:171|פריצקי:171|צפרירי:171|קוץ:171|קורנגוט:171|קרץ:171|רוטבלט:171|ריאחי:171|אוקס:170|אלק:170|אסתרזון:170|בועזיז:170|בינג:170|בללו:170|בריכטא:170|ג'וזף:170|גולדהירש:170|גנוסר:170|וולפא:170|וידמן:170|וייסבורד:170|זהרי:170|חינקיס:170|חכמו:170|טגר:170|מילגרם:170|מלבסקי:170|מרד:170|נעמד:170|סטביצקי:170|פולנסקי:170",
  "קורצברג:170|קרישטל:170|שובע:170|שרטר:170|אולנובסקי:169|אורטנר:169|אוריאלי:169|אלבג:169|אליאס זדה:169|אלקאים:169|ברדיצבסקי:169|ברידזה:169|גופשטיין:169|גרומברג:169|גרנביץ:169|דולינגר:169|היילה:169|חזז:169|חמצני:169|חרמש:169|ישכיל:169|כהנא שפירא:169|ליימן:169|סוחר:169|עזריאלי:169|פינקר:169|פיתוסי:169|פרחים:169|פרילוצקי:169|צפניק:169|קארפ:169|קנדיוטי:169|קפש:169|רוברטס:169|רף:169|שטיינהרט:169|שינמן:169|אזרייב:168|איילו:168|איצר:168|אלקינד:168|אלרום:168|בלאושטיין:168|בלמן:168|בן סלמון:168|גסר:168",
  "גרנק:168|גרנר:168|דינוביץ:168|הופנר:168|המרמן:168|וייט:168|טויבר:168|טיאנו:168|יונגרייס:168|מאנע:168|ממיה:168|מנחמוב:168|נביא:168|נוביצקי:168|נוטמן:168|נסיר:168|סולימאני:168|סייר:168|סמילנסקי:168|ענבל:168|פורטה:168|פיסטינר:168|רוזמברג:168|שלסר:168|שמולה:168|אבן-חן:167|אלבלה:167|אלשוילי:167|בלטמן:167|בן שעיה:167|ברוקנר:167|דרייר:167|זייף:167|זילברשץ:167|טולצינסקי:167|טורובסקי:167|יוסטמן:167|לביד:167|למברסקי:167|מוראדי:167|מרמורשטין:167|נבנצאל:167|נרדיה:167|סוקר:167|סנדל:167|ספראי:167|קארה:167",
  "קונופניצקי:167|רודנקו:167|רעני:167|שובי:167|שטרנליב:167|שנל:167|תפוחי:167|אהרליך:166|אוסמן:166|אטנלוב:166|ארמיאס:166|בוגן:166|גיליאדוב:166|דיגה:166|דיויס:166|וורמן:166|וכסלר:166|זעפראני:166|חוה:166|טלמן:166|מאירוביץ':166|מודיאנו:166|מקיטן:166|נוסן:166|ספיאשווילי:166|סרבר:166|פול:166|פונק:166|פילוס:166|פלבני:166|קוסטין:166|קירז'נר:166|קן דרור:166|קנדרו:166|רוגינסקי:166|ריבנר:166|שופמן:166|שטמלר:166|שמחוביץ:166|שפוליאנסקי:166|שצ'רבקוב:166|שתיל:166|אבייה:165|ביכמן:165|בן קסוס:165|בריזל ליפשיץ:165",
  "גולובנציץ:165|גרוטס:165|גרוסברגר:165|דיבון:165|הינמן:165|ווטה:165|טבקה:165|טולמסוב:165|טורצ'ינסקי:165|יאלו:165|לזבניק:165|לינק:165|לסקין:165|מדואל:165|מונד:165|מחמלי:165|נחימוב:165|צעאדה:165|רבניאן:165|רוף:165|רחלין:165|אביתר:164|אבנילוב:164|אוכמן:164|אוריצקי:164|אילי:164|אלפאסי:164|בן-עזרא:164|בנדלק:164|הר פז:164|וואסה:164|וכטר:164|טיכמן:164|יוספאן:164|יתאח:164|מוסלאוי:164|מורחי:164|מסיל:164|מתוקי:164|נורמטוב:164|נינו:164|סיטי:164|סרי לוי:164|עיש:164|פורמנוב:164|פיגנבלט:164|קוריצקי:164|קסבי:164",
  "רוגוזינסקי:164|שטרייכר:164|שיזף:164|שיך:164|אדדי:163|אל על:163|אתר:163|ביצצו:163|בנר:163|גב:163|גירש:163|דובב:163|דוברין:163|הר ציון:163|ויכלדר:163|זולברג:163|חלובה:163|טאדסה:163|טימסית:163|טירונך:163|ינובר:163|מאירזון:163|מאלדה:163|מילרד:163|ממי:163|נובוסלסקי:163|נעם:163|סולניק:163|סט:163|סקלאר:163|עיואן:163|פזי:163|פינגלה:163|פנדו:163|פרן:163|פתיחי:163|קידושים:163|קרעי:163|רובינפיין:163|אביחיל:162|אגרנט:162|אלגם:162|אמדור:162|בוביס:162|בנגיו:162|בנזינו:162|גודלי:162|גרונדמן:162|הירשל:162",
  "הלברשטאם:162|וולשטיין:162|וייג:162|ויסר:162|ויצנר:162|וקרט:162|טונדובסקי:162|כלאף:162|לב-רן:162|סוסמן:162|סני:162|עמיקם:162|פרנסה:162|פרנקנטל:162|קוסובסקי שחור:162|קיטאי:162|קליבנסקי:162|רבהון:162|רדר:162|ריבין:162|שאו:162|תלמיד:162|אבין:161|אבינו:161|אלט:161|בביאן:161|בודיק:161|ביטנסקי:161|בלצר:161|בן נפתלי:161|בן-גל:161|בר זכאי:161|ברייש:161|ברינר:161|גליסקו:161|דרין:161|דרמן:161|הרינג:161|וונדם:161|וקשטוק:161|ורביצקי:161|זונטג:161|טבוך:161|טיטו:161|יכין:161|מוסטובוי:161|מייזליק:161|מלי:161",
  "משה זדה:161|עציץ:161|פלסר:161|קונובלוב:161|קנזי:161|קרווני:161|רובינצ'יק:161|שטיינבך:161|שלמוני:161|איזביצקי:160|ארוילי:160|בוטנר:160|בוימן:160|בטשוילי:160|בן אוליאל:160|גולדבאום:160|גליקשטיין:160|גשייד:160|דנק:160|הוכברגר:160|ולנשטין:160|טבקמן:160|טייטלר:160|טרויבע:160|כהן חדד:160|כהן ישר:160|לריה:160|מלל:160|סויבלמן:160|סיילס:160|סמוילוב:160|עייאש:160|פרנקפורט:160|קגנוב:160|קוגלמן:160|קריצמן:160|שולדינר:160|שנברג:160|אבורוס:159|אביי:159|אוהיון:159|אלאייב:159|אנקונה:159|אסטריכר:159|ארואסטי:159",
  "בוניאל:159|ביאדגלין:159|בלומין:159|בנאים:159|ברנזון:159|ברסון:159|גולנד:159|גולקרוב:159|גרפונקל:159|דרטלר:159|דריפוס:159|וואלעס:159|זייציק:159|זליקמן:159|זמרו:159|חלי:159|חמרי:159|טבשי:159|טייטל:159|טרסוב:159|יוסלביץ:159|לוקצקי:159|ליהמן:159|לינדן:159|ליפש:159|ליצמן:159|מדבדובסקי:159|סגיב:159|סוסתיאל:159|סלובטיצקי:159|סלומי:159|סעאת:159|סתוי:159|עם שלם:159|קמפנר:159|רבינוב:159|רוזליס:159|ריפס:159|שינר:159|אגי:158|אוסטרייכר:158|איזקוב:158|אינגל:158|אלקנה:158|בונין:158|ביסטריצקי:158|בכמן:158",
  "בן גוזי:158|ברסלב:158|גולברי:158|גורטלר:158|גלסר:158|גם זו לטובה:158|גפטר:158|וויצמן:158|וולפו:158|חנו:158|טילמן:158|טמקין:158|יטיב:158|ליכטנפלד:158|מורגנשטיין:158|סקה:158|צ'אנה:158|צראף:158|קופפרברג:158|קיסין:158|קנון:158|קרייטמן:158|ראפ:158|רדי:158|רייצס:158|שאטלאנד:158|שטרסר:158|שיינקר:158|שירמן:158|אברמוף:157|אדינייב:157|אוביידוב:157|איוניר:157|אייזמן:157|אלבוכר:157|אנטבי:157|אספאו:157|אפרימוב:157|אקב:157|אקוה:157|ארגאו:157|בליי:157|בן-עטר:157|בנודיז:157|ברוכין:157|גרו:157|ושלר:157|זוהרי:157",
  "זמנה:157|חאזי:157|חליו:157|יחבס:157|מורל:157|מלצב:157|מנביץ:157|מנת:157|פונט:157|פוסטבסקי:157|פינסון:157|פיקרסקי:157|פלינר:157|פניגשטיין:157|פסחוביץ:157|צוברה:157|צונץ:157|קובלבסקי:157|קייט:157|קסורלה:157|שוורצר:157|שטייניץ:157|שיפריס:157|שנלר:157|אוסטרליץ:156|איון:156|איילנברג:156|אסקפה:156|בוגין:156|ביגר:156|בלעדי:156|בן יתח:156|ברהה:156|גוזל:156|גוטהלף:156|גליקו:156|גרושקו:156|דושי:156|דינקין:156|דניס:156|היילפרין:156|ויינטרוב:156|חביה:156|יעקביאן:156|כרמיאל:156|ליכטשטיין:156|מטה:156|מסאס:156",
  "סברי:156|סטנובסקי:156|סילקו:156|עדות:156|פולבוי:156|פולג:156|פיקמן:156|קוזיאשוילי:156|קוטק:156|קייסי:156|קס:156|קרוטהמר:156|רוזוליו:156|שבייב:156|שוויצר:156|שוילי:156|איתמר:155|אליטוב:155|אנניה:155|אשטיבקר:155|בודק:155|בורוביץ:155|בלייש:155|בן זמרה:155|ברחד:155|ברקלי:155|גריבי:155|דורף:155|דינו:155|הריסון:155|ויזגן:155|וינריב:155|ז'וקובסקי:155|חפיזוב:155|טפיארו:155|יעקובס:155|לייכטמן:155|מזל טוב:155|מירזקנדוב:155|מראד:155|סוירי:155|פוזילוב:155|פרייד:155|ציינוירט:155|קודיש:155|קוטוב:155",
  "קיבוביץ:155|קרודו:155|קרלנשטיין:155|ראוכברגר:155|רחנייב:155|ריגל:155|שורדקר:155|שחטר:155|שטנר:155|שטרנבך:155|שנייד:155|שרלו:155|שרפמן:155|אגיבייב:154|אורדנטליך:154|איבנוב:154|אייזנשטט:154|בוטל:154|ברויר:154|גואלי:154|גולדפיין:154|גרשט:154|גרשנוביץ:154|דורלכר:154|הימל:154|וידס:154|חרס:154|טוניק:154|יומטוב:154|ליוברסקי:154|ליטינסקי:154|מאורי:154|מג'ר:154|מיטל:154|מירונוב:154|משיטה:154|נדג'ר:154|סודמי:154|סעדיאן:154|סרגוסטי:154|פילס:154|קוה:154|קלינרמן:154|קנובלוך:154|רופמן:154|שוורצבורד:154",
  "שויקה:154|שומסקי:154|שעשע:154|אליעד:153|ביברמן:153|בנדיט:153|ג'ורג'י:153|גולדפישר:153|גליצנשטיין:153|גלנדאור:153|דדש:153|הדאיה:153|הוידה:153|וידברג:153|טורקיה:153|טייבי:153|ללזרי:153|לנגזם:153|נמש:153|פונפדר:153|פורט:153|פלטנר:153|פליגמן:153|פרחיה:153|פרסלר:153|צביבל:153|צוובנר:153|ראט:153|רייפמן:153|שובה:153|שולם:153|שולר:153|אלטלף:152|אליאן:152|אסבג:152|אסנקה:152|ארגי:152|בלטי:152|בלסן:152|ברטי:152|גולדמברג:152|גורבן:152|דוכובני:152|דמן:152|הרדוף:152|ז'יטומירסקי:152|זורין:152|זקוטו:152",
  "יורן:152|יעקובישוילי:152|לושי:152|מוסקו:152|מליס:152|מצר:152|משעניה:152|נגולה:152|ניגרי:152|עלמיהו:152|פומין:152|פישרמן:152|פריג':152|קאירי:152|קורנר:152|קים:152|קנפלר:152|קרייזל:152|רוזיו:152|ריי:152|תהילה:152|אבדורחמנוב:151|אבן טוב:151|אוצ'יטל:151|אסרסה:151|בנקר:151|ברשי:151|גובזה:151|גוניקמן:151|גלבמן:151|דומני:151|הודס:151|הרשליקוביץ:151|ואטורי:151|זגורסקי:151|זיסקין:151|חודורוב:151|ליכטשיין:151|ליפץ:151|לירז:151|מוטעי:151|מקטה:151|נגאש:151|נטע:151|סולובייצ'יק:151|סקירה:151|עראקי:151",
  "פסטר:151|פרומין:151|פרצובסקי:151|צדיקי:151|צינוירט:151|קהא:151|קורלנדר:151|קליינברג:151|קסר:151|קרספיל:151|רוק:151|ריש:151|שילת:151|אבניאל:150|איכלר:150|אלגרישי:150|בבחנוב:150|ברגל:150|גילאור:150|דוסטוב:150|דזנאשוילי:150|הגרי:150|השכל:150|ווקסמן:150|ויונטה:150|זקון:150|זרגרוב:150|זרגריאן:150|טובה:150|טור:150|טוריאל:150|טריקי:150|יושעי:150|מכלוביץ:150|משש:150|נקסון:150|סקולסקי:150|פונטה:150|פילי:150|צ'רניאקוב:150|קגנסקי:150|קלמפנר:150|רוזנשטרוך:150|שפנר:150|אבידני:149|איאש:149|אלגזר:149",
  "אלזרקי:149|אסיאס:149|בובי:149|בוטביניק:149|בן סמון:149|בנית:149|גודין:149|גורודיסקי:149|דוניו:149|דייגי:149|דניסוב:149|האוסמן:149|ואזאנא:149|ווייספיש:149|וזאן:149|ויינבלט:149|ויניקוב:149|חובלאשוילי:149|טואג:149|טרייסטר:149|יוספן:149|כספין:149|לבוביץ':149|לובלסקי:149|לובן:149|ליין:149|לסנר:149|מורדקוביץ:149|מנקס:149|מש:149|נאומוב:149|נתני:149|סוגבקר:149|פיגנבאום:149|פילמר:149|פרופטה:149|פרייסלר:149|קולה:149|שיים:149|שרבף:149|אואזנה:148|אורלינסקי:148|אזרי:148|אילו:148|אימר:148|אליאל:148|אמקייס:148",
  "באבי:148|בביוב:148|בונומו:148|ברור:148|ברקוביצי:148|ברקין:148|גואדה:148|גושה:148|גרצ'יקוב:148|דז'נשוילי:148|הופשטיין:148|הרשיש:148|וינבך:148|ולעס:148|זיונץ:148|זקצר:148|חדר:148|טראובה:148|טשלה:148|ישפה:148|ישראל נעים:148|כתובים:148|לסלו:148|מחבר:148|מחפוץ:148|מרמר:148|ננקנסקי:148|סוסקין:148|סטל:148|סמנה:148|ספן:148|סרברו:148|עוואד:148|פרישר:148|צמרת:148|קלזן:148|קספו:148|קצנשטיין:148|קריינר:148|רוטפלד:148|רויזן:148|רינגלר:148|שונים:148|שטקל:148|שפינדלר:148|אבאיב:147|אבירי:147|אורטל:147",
  "אירנשטיין:147|איתם:147|אלופר:147|אסטמקר:147|בוקובסקי:147|בורוש:147|ביננשטוק:147|בן בנימין:147|בן כהן:147|ברסנו:147|גודו:147|גכטמן:147|גרוסו:147|דוברוב:147|ויל:147|חטאב:147|טירר:147|יבגי:147|כרבי:147|לור:147|מאן:147|מגלניק:147|מנסנו:147|נידאם:147|סוכצבסקי:147|סוריה:147|עצמוני:147|ערבליך:147|פיליפוב:147|פכט:147|פלום:147|פריברג:147|פרידנברג:147|קוליץ:147|קטריבס:147|קנדה:147|קשקש:147|רבינר:147|רוטנמר:147|שובר:147|שמגר:147|שפיטלניק:147|אבחסרה:146|אבן עזרא:146|אגוז:146|אגר:146|איגרא:146|אייזנשטין:146",
  "באס:146|בוטח:146|בן רחמים:146|בניאס:146|בר אדון:146|גריל:146|גתי:146|הנדרי:146|הפטר:146|וויזל:146|וינינגר:146|זולוטוב:146|זוננשין:146|חג'אג:146|חגירה:146|חודורקובסקי:146|לזרי:146|נוטה:146|סבגי:146|סחרוב:146|סירוטקין:146|סנדק:146|סנדרוב:146|עזראן:146|ענבה:146|עתיר:146|פינר:146|קופליק:146|קרייצר:146|רשקובן:146|שוואב:146|שרבט:146|שרמה:146|אברביה:145|אוש:145|אזיקרי:145|אטד:145|איסקוביץ:145|אלחנן:145|אסחייק:145|בוסתן:145|בז:145|בלומן:145|בליזינסקי:145|בלסון:145|בן ברק:145|בניאגוייב:145|ברדע:145",
  "גמבש:145|גרדוס:145|גרניק:145|דבורצקי:145|דונסקוי:145|דניארוב:145|ואזנר:145|ודעי:145|ווינשטוק:145|ויסבקר:145|זידנר:145|חובארה:145|לנגמן:145|מיודובניק:145|מיר:145|מלקוב:145|ממרוד:145|מרבך:145|מריאנובסקי:145|נדר:145|נפומניאשצ'י:145|סדרס:145|סוגאוקר:145|סון:145|סימוביץ:145|סמוטני:145|סמולנסקי:145|פניבילוב:145|פסקין:145|פרימוביץ:145|פשנוב:145|קוטון:145|קומרובסקי:145|קוניקוב:145|קוקס:145|קליקה:145|קפטה:145|קרייזלר:145|רזמוביץ:145|שבאבו:145|שבלב:145|ששו:145|אביגדורי:144|אלמנך:144|ביגון:144|בן-אבי:144",
  "גיימן:144|דוראני:144|הרצמן:144|ווייצמן:144|ויגלר:144|ויזנברג:144|ויינרמן:144|וילינגר:144|ונדרוולדה:144|זיוון:144|חנצינסקי:144|טייכנר:144|יגזאו:144|לבנט:144|מוחה:144|מישעלי:144|סנדורי:144|סרודי:144|עינבר:144|פיניש:144|פלדברג:144|פסטינגר:144|פפויפר:144|פרו:144|ציקורל:144|קאסיה:144|קלינג:144|קרבס:144|רדנסקי:144|רונס:144|שטובר:144|שיקמן:144|שלומאי:144|אינדפורקר:143|אררה:143|בגימוב:143|בליצקי:143|בראילובסקי:143|ג'ינג'יחשוילי:143|גורובוי:143|גילון:143|גלוסקינוס:143|דימנשטיין:143|הורונציק:143",
  "הילדסהיימר:143|הראתי:143|וידיסלבסקי:143|ויכמן:143|זר אביב:143|חבוב:143|חדרי:143|חוגג:143|חוחשוילי:143|טוקוב:143|יוטקובסקי:143|יום טוביאן:143|יפרגן:143|כהן תמים:143|כריף:143|לברן:143|מדקר:143|מונין:143|מקוב:143|מרצ'נקו:143|מרקדו:143|נוסבכר:143|סנואני:143|סקיטל:143|פינגרמן:143|פישקין:143|פליטמן:143|פסט:143|צוקרל:143|קמפלר:143|קרטר:143|שקיר:143|אוריאן:142|אלפסה:142|אתרוג:142|בבאייב:142|ברגיל:142|בריילובסקי:142|גבעולי:142|גדקר:142|גוזלנד:142|גליבוב:142|דמבינסקי:142|הזיזה:142|המבורג:142|הרלב:142",
  "וודובוז:142|זמר טוב:142|חרד:142|חרך:142|טיטלמן:142|יורב:142|יצהר:142|ירמיה:142|ליפוביץ:142|מגירא:142|מנגיסטה:142|נייאזוב:142|סטרובינסקי:142|פרדיס:142|צ'רטקוב:142|קולסניק:142|קלפנר:142|קנלר:142|קרא:142|קשרי:142|רביץ':142|רות:142|רזי:142|שטיינהויז:142|תדלה:142|אורלי:141|אחיון:141|אייכנטל:141|אקון:141|ארדן:141|בחור:141|בללטי:141|בן גד:141|בר גיורא:141|גינסברגר:141|גלבך:141|גלצר:141|גנה:141|דינין:141|דרוויש:141|האוזמן:141|הולינגר:141|ויסבלט:141|זיבאלד:141|זיק:141|טשינגל:141|יאני:141|יונש:141",
  "ישכר:141|לבאן:141|לובלינר:141|לחיני:141|ליבסקינד:141|מהסרי:141|מושקה:141|מליקוב:141|מרזן:141|נלסון:141|נפרין:141|סדובניק:141|סלוין:141|ספוזניקוב:141|פיסמן:141|פרדר:141|פרמון:141|קורנגולד:141|קורנרייך:141|קינדלר:141|קנופ:141|קריץ:141|רייזין:141|רמי:141|רסלר:141|שואל:141|שטרנגר:141|תעשה:141|אסקיו:140|בביץ':140|בוכרע:140|בולנדי:140|בולר:140|בורוס:140|בלז:140|בנדיק:140|ברילנט:140|ג'יקובס:140|גדילוב:140|גוטהרץ:140|גולדפדר:140|גולר:140|גריף:140|היינריך:140|ויינטרויב:140|וילסון:140|וסילבסקי:140",
  "וקחי:140|טויק:140|יודקביץ:140|ליברמנש:140|לנסקי:140|מדניקוב:140|מוסבכר:140|מוריאל:140|מנין:140|מניר:140|מנשורי:140|נוריאני:140|סטוליארוב:140|סיבי:140|סקאל:140|פאפו:140|פולציק:140|פלמון:140|פקרמן:140|פשקוס:140|צ'ולק:140|צבן:140|קולני:140|קוצ'וק:140|קירשטיין:140|קלמרו:140|קמל:140|קרספי:140|רטיג:140|שולומוב:140|שחיבר:140|שטלצר:140|אדריאן:139|אוסטרי:139|אזוב:139|איזאק:139|אפריימוב:139|ארושס:139|בוברובסקי:139|ביאזי:139|ביגלמן:139|בייזר:139|בלינסקי:139|במברון:139|בר ניב:139|ברוין:139|גבי:139|גיגר:139",
  "הקרי:139|וינטרניץ:139|זאדא:139|זולר:139|חנופה:139|חסקין:139|טבע:139|טימסטיט:139|ידידי:139|יולס:139|כהנר:139|כי טוב:139|מושיאב:139|מיוני:139|מרטינז:139|נחמנוביץ:139|נחתומי:139|ניסמן:139|סבצ'נקו:139|סטניסלבסקי:139|סלוצקין:139|פוזניאק:139|פלדינגר:139|פלוטניקוב:139|פראנק:139|צנציפר:139|קניזו:139|רוטרו:139|שורצברד:139|אהרנסון:138|אזן:138|אליאסזדה:138|אללין:138|בזר:138|בנוז:138|בעדאש:138|ברוכמן:138|ברר:138|גוזלי:138|גטאהון:138|גלעם:138|דג'ן:138|דונייבסקי:138|דיאמנד:138|דכטיאר:138|דמלאו:138|הוניגמן:138",
  "הר לב:138|וינדר:138|וירניק:138|זלוצובר:138|טהור:138|טריסטר:138|יוחייב:138|ינקלוביץ:138|לאל:138|ליסון:138|מושיאשווילי:138|מליחוב:138|נוטקין:138|סייאני:138|סלטר:138|סמוליאנסקי:138|סמוליאר:138|עזיזוב:138|עלי:138|ערמוני:138|פדה:138|פולט:138|פלדר:138|פלטין:138|פסקר:138|פרגו:138|פרדז'ב:138|פריידלין:138|פרנג'י:138|פתיה:138|צוררו:138|קדיש:138|קידרון:138|קיהן:138|קלימוב:138|קלינין:138|קריספי:138|קרמזין:138|שאתי:138|שטרלינג:138|אביטון:137|אגא:137|אורפז:137|אליסיאן:137|אנידגר:137|אקמן:137|אשחר:137",
  "בגייב:137|גיליס:137|גרייב:137|גרמי:137|דבוסקין:137|דוקטורי:137|דרסה:137|הבדלה:137|הכסטר:137|ויילר:137|ורטהים:137|זבורובסקי:137|זוניס:137|זקהיים:137|חזנוביץ:137|חלפי:137|חריטונוב:137|טבדידישוילי:137|טרייסטמן:137|יוסובוב:137|יעקובוף:137|יצקוביץ:137|כתבן:137|לבטון:137|ליבשין:137|ליש:137|מישור:137|נהמי:137|נחליאלי:137|סברדליק:137|סחר:137|סלב:137|ענטר:137|פורתי:137|פיטשון:137|פיינמן:137|פלזנשטיין:137|פרשה:137|פשיטיק:137|צרניאק:137|קאליש:137|קב:137|קביליו:137|שאולוף:137|שושי:137|שחוח:137|שטארק:137",
  "שמואלוף:137|אבחסירה:136|איסו:136|אסס:136|אפנסייב:136|ארבע:136|ברודנר:136|ברניס:136|גוטגולד:136|דוידסקו:136|דוקן:136|דזימיטרובסקי:136|הפטקה:136|וויץ:136|וייסלר:136|זוטא:136|זלינסקי:136|טופול:136|טסטה:136|טרומן:136|יגור:136|יוחננוף:136|כאוי:136|לבדינסקי:136|לביאן:136|לילינטל:136|ליפנר:136|לנגברג:136|מיטב:136|מינביץ':136|מלינה:136|סופייב:136|סידו:136|עהרנרייך:136|עזרייב:136|פוירשטין:136|פורטר:136|פיבוברוב:136|פינדר:136|צופיוף:136|קובלב:136|קוזמינסקי:136|קונורטי:136|קחטן:136|קירילוב:136|קניגסהפר:136",
  "קרטיס:136|רובנוב:136|רוזנווסר:136|רחמוט:136|רינות:136|שפרכר:136|תפילין:136|אבואף:135|אבנד:135|אורדן:135|אורנבך:135|אלקון:135|ארנפרוינד:135|בליאכר:135|בן זינו:135|בר זוהר:135|ברנדמרק:135|ג'מיל:135|גולדהמר:135|גופין:135|גריסריו:135|גריצמן:135|גריצר:135|דמבו:135|דקה:135|וולצר:135|ויתקין:135|וסרטיל:135|זגזג:135|זיכל:135|זיסוביץ:135|טוביאן:135|טרבילו:135|יונגמן:135|ישכרוב:135|ליצי:135|מדורסקי:135|מיילר:135|מישקין:135|מנדלאיל:135|מנשרוף:135|מסגדיאן:135|מרידור:135|נחומי:135|סובלמן:135|סטולוביץ:135",
  "סיקרון:135|סמק:135|ספונוב:135|ערקי:135|פולמן:135|פטרנקו:135|פרינס:135|צולר:135|צפור:135|קוזנץ:135|קלדס:135|קרופרו:135|רדין:135|רודובסקי:135|שבט:135|שוטן:135|שקלאר:135|אבדי:134|אישטו:134|אסאייג:134|ארוס:134|בדולח:134|בוקס:134|בחרי:134|ביניאשווילי:134|בן הלל:134|בקוש:134|ברוך אל:134|בריסקמן:134|ג'אנה:134|גראומן הלוי:134|גרג'י:134|גרשגורן:134|דאום:134|דבקרוב:134|דגון:134|דונל:134|דנטס:134|האריס:134|הולדר:134|ויסקי:134|זילברשטרום:134|זימרמן:134|יוסיפוף:134|ינקילביץ:134|לגטיוי:134|לוזיה:134|לורי:134",
  "מוגמי:134|מלטר:134|נתניאל:134|סורוקר:134|סילורה:134|סימניאן:134|פסקרו:134|פפיר:134|קאפ:134|קרז'נר:134|רייר:134|שבץ:134|שוברט:134|שיבי:134|שיפראו:134|שפטר:134|אברמציק:133|אונא:133|אורשלימי:133|איידלשטיין:133|אלטוסקי:133|אליגולשוילי:133|ארמי:133|בורגן:133|בן ראובן:133|בן תורה:133|בניה:133|בציר:133|ברהני:133|גוטשטין:133|גילן:133|גלוחובסקי:133|גלטשטיין:133|גלילה:133|גרודסקי:133|דוגה:133|הייט:133|ויטקובסקי:133|ויסברוט:133|זיסרמן:133|חייקה:133|טאובמן:133|טאוסיג:133|טורן:133|טורקוב:133|יגאלי:133",
  "יוזביץ:133|יונוסוב:133|יורובסקי:133|מגער:133|מורדכי:133|מרימי:133|נורקין:133|נכט:133|סיוון:133|סלומיאנסקי:133|סמך:133|סמרנו:133|ספירשטיין:133|פטרובר:133|פליסקין:133|קייסר:133|קיקוזאשוילי:133|קרסני:133|רייכרט:133|שובין:133|שירה:133|שצברג:133|תוינה:133|אמיד:132|בבדז'נוב:132|בוברמן:132|בוסקילא:132|ביידה:132|בריינין:132|בריקר:132|ג'ונס:132|גוטל:132|גולשבסקי:132|גרסימוב:132|הגוס:132|הנר:132|ורדימון:132|ז'וק:132|זבלי:132|זובקוב:132|טסקר:132|טרטנר:132|יזרסקי:132|לאופמן:132|לסקוב:132|מודחי:132|מרדלר:132",
  "מרשק:132|סיבהט:132|סידורנקו:132|סמייה:132|סנוף:132|פופובסקי:132|קונטנטה:132|קלופפר:132|קריתי:132|רוטהולץ:132|ריבה:132|ריבקינד:132|רכניץ:132|שטורמן:132|שטיירמן:132|אבגיל:131|אבסדריס:131|אייצ'או:131|אינאו:131|אלגרט:131|אלטרוביץ:131|אלטשול:131|אלראי:131|אמביאלה:131|אספרנסה:131|ארנבורג:131|בלול:131|בלומנברג:131|בליאבסקי:131|בנאיש:131|בר דיין:131|ברדס:131|בריטמן:131|גדלוב:131|גידו:131|גראואר:131|גרינפילד:131|דואיב:131|דולמן:131|דילר:131|דרמוני:131|הד:131|הזמי:131|הירשוביץ:131|ורחובסקי:131|זורבין:131",
  "חובשי:131|חני:131|טוראל:131|טיטוב:131|יאנג:131|יונתי:131|לביב:131|מוסן:131|מיאלי:131|נאווי:131|סולן:131|סיידו:131|פאשה:131|פיאלקוב:131|פייגלין:131|פנטהון:131|קגנוביץ:131|קונה:131|קצוני:131|קריימן:131|רודא:131|רזין:131|רייסמן:131|שדמון:131|שחמורוב:131|שטהל:131|שטיינגרט:131|שטלמן:131|שימון:131|שירגאוקר:131|שנאור:131|שרגל:131|אביזמר:130|אוקסנברג:130|אלו:130|ארולקר:130|ארקש:130|בורדו:130|בורי:130|בן עמו:130|בן-דב:130|בן-שבת:130|בעל צדקה:130|בר יעקב:130|ברשאי:130|גואלמן:130|גורג'י:130|גנסיה:130",
  "דודסקו:130|דלח:130|הנאו:130|וולטר:130|וזה:130|וידאל:130|זילברט:130|חבצלת:130|טימופייב:130|טמבור:130|טריצקי:130|יורדן:130|כהן סולל:130|לופסקו:130|לטמן:130|מינאי:130|מינקובסקי:130|מעלומי:130|מקוננט:130|סטריקוב:130|סירקין:130|סלוני:130|סלסקי:130|פוגרבינסקי:130|פסטובסקי:130|צלאל:130|קונשטט:130|קורשיה:130|קיזר:130|קמלמן:130|רחמיאן:130|רש:130|שטוק:130|שטרקר:130|שין:130|שליידר:130|שליסר:130|שמולביץ':130|שמרת:130|אליסון:129|אלכסנדרובסקי:129|אלפייה:129|אניג'ר:129|בוטניק:129|בטון:129|בן שיטריט:129",
  "בסלי:129|בעק:129|ברסקה:129|גרסטנר:129|דאדו:129|דרוטמן:129|דרפקין:129|הייס:129|וג:129|ווינטראוב:129|ויינמן:129|זהרוני:129|זכרייב:129|זרחין:129|חילו:129|יודשקין:129|יוסיאן:129|ישמח משה:129|לחם:129|מאמן:129|מהלר:129|מימראן:129|מרקוביצי:129|נברוצקי:129|נמצוב:129|נקדימון:129|סמליאנסקי:129|עבדיאן:129|פאור:129|פולר:129|פינקלר:129|צורישדי:129|קאו:129|קריינין:129|רוקמן:129|רחמאני:129|שופט:129|אוזאן:128|אטנאו:128|אלבין:128|אלגים:128|אס:128|ארקה:128|ביסטריצר:128|ברונפלד:128|ברכמן:128|ברנדל:128|גוטפלד:128",
  "גראוס:128|גרוניך:128|דונין:128|דייסי:128|דלומי:128|דמסקי:128|ורטש:128|טורוק:128|טייך:128|טספהון:128|יורקביץ:128|ישמח:128|לאובר:128|מאלי:128|מגידו:128|מהדב:128|מואב:128|ממליה:128|סבייב:128|סטאריק:128|סעתי:128|סרוקה:128|עבדיה:128|פחימא:128|פיטו:128|פישלוביץ:128|פקל:128|צזנה:128|צחורי:128|קובלצ'וק:128|קורב:128|קטנר:128|קישינבסקי:128|קרילוב:128|רדמי:128|ריבל:128|רייזברג:128|שאולקר:128|שאשו:128|שוסהיים:128|שימרון:128|שנרך:128|שתיאת:128|תזזו:128|אייזלר:127|אילה:127|אלחנטי:127|אמריליו:127|אפטרגוט:127",
  "אריק:127|בוכבזה:127|בן אורי:127|בנדו:127|בריס:127|גורשטיין:127|געש:127|דובובסקי:127|הכרמי:127|וגימה:127|ויגודה:127|ויליגר:127|וילמובסקי:127|זבדי:127|זונאבנד:127|זידנברג:127|חבוט:127|חיל:127|טוויק:127|מולינה:127|מטיס:127|מינדלין:127|מכליס:127|מרדו:127|נוסרתי:127|נרודיצקי:127|סאבו:127|סילוק:127|עמירן:127|פולאק:127|פולני:127|פייבוש:127|פייבל:127|פייזאקוב:127|פרלשטין:127|צייג:127|קובנר:127|קוטין:127|קרסניאנסקי:127|רסקאי:127|רקוב:127|שטרנהל:127|שנידמן:127|אויערבאך:126|אלנר:126|אמארה:126|אסקרוב:126",
  "בואזיז:126|בוזי:126|בור:126|בורץ:126|בלייב:126|בן גיאת:126|בן זימרה:126|בן-לולו:126|גולדובסקי:126|גוניק:126|גוסב:126|דומברובסקי:126|דיאן:126|דלמן:126|זגיה:126|חייבטוב:126|חלואה:126|חנונו:126|טרגרמן:126|טריכטר:126|יאירי:126|ליטווק:126|לנצר:126|מגרה:126|מונטה:126|מיירה:126|מכנס:126|מעיני:126|מרינברג:126|נוסם:126|נץ:126|סווירי:126|סימן:126|סירוקה:126|פרוסק:126|פרנטה:126|פרנקלין:126|ציבוטרו:126|צמיר:126|קופיטמן:126|קלף:126|קפצן:126|קצף:126|קשלס:126|רוניס:126|רטמן:126|שלכטר:126|אבונו:125|אדגה:125",
  "אדניה:125|אודסקי:125|אזולי:125|אטרקצי:125|איזמאילוב:125|בגה:125|בן גור:125|בן זכריה:125|בר שדה:125|בראז:125|ברינשטיין:125|ג'ורג':125|גולובב:125|גורדו:125|גם זה לטובה:125|גרינספן:125|גרצברג:125|דורן:125|דיסלר:125|דפן:125|הגואל:125|הקשר:125|וקראט:125|חודידה:125|חיימן:125|חרץ:125|טבדי:125|טייבר:125|יוסף חסידים:125|יעקובשוילי:125|ישראלזון:125|כהן קדוש:125|לכיש:125|מירוז:125|מלמה:125|ממאן:125|מקורי:125|נבטי:125|נייברג:125|סולובייציק:125|סטחי:125|סנד:125|עבדוש:125|עזורה:125|עזרזר:125|עיון:125",
  "עמיהוד:125|פאלוך:125|פופלינגר:125|פליט:125|פנקאר:125|פקלר:125|פרוביזור:125|צ'קלה:125|ציפורי:125|ציקואשוילי:125|קיסליוב:125|קיקוב:125|קנייבסקי:125|קרמני:125|רגיניאנו:125|רויטבורד:125|שזר:125|אבנט:124|אדמס:124|אלכסנדרוביץ':124|אלמדוי:124|אנקאוה:124|אסנקאו:124|ארביטמן:124|אשריאן:124|אתדגי:124|באוסי:124|בוקשטיין:124|בלומר:124|בן רפאל:124|בנגיגי:124|ברימר:124|גייסט:124|גמפל:124|גרב:124|הר טוב:124|ויט:124|זהביאן:124|חודז'ייב:124|חקקיאן:124|חרבון:124|טמנה:124|יהייס:124|כהאן:124|מורביה:124|סנקביץ:124",
  "פולצק:124|פטשניק:124|פיאמנטה:124|פרידקין:124|פש:124|צולמן:124|קירשבוים:124|קרצמר:124|רבנסרי:124|ריינה:124|שוט:124|שחמון:124|שטאל:124|שטרכמן:124|שניבלג:124|שפובלוב:124|שציגל:124|אהרוניאן:123|אלדי:123|אליוביץ:123|אלמי:123|אפט:123|אפרון:123|בויארסקי:123|בזל:123|בטר:123|בן גויה:123|בן עדי:123|בראשית:123|גוטנטג:123|גייזלר:123|גראור:123|גראשי:123|גרובנר:123|דה האס:123|דורות:123|דיקרמן:123|דרימן:123|וונדר:123|זנדמן:123|חולודנקו:123|חיניץ:123|חשמונאי:123|טרבלוס:123|יבור:123|לופטין:123|ליבלינג:123",
  "ליליאן:123|ליסקר:123|מאמאן:123|מסלוב:123|מסלם:123|ניאזוף:123|סוויסא:123|סולר:123|סטבסקי:123|סנבטה:123|סרן:123|עבדת:123|עמרי:123|פולין:123|פורטי:123|פזילוב:123|פיקאר:123|קטוע:123|קרוזר:123|רדלר:123|רומני:123|ריסמן:123|שויקי:123|שוקרני:123|שטוטמן:123|אגרנוביץ':122|אולך:122|אלגוב:122|ארץ:122|בוסאני:122|בליזובסקי:122|בן יחיאל:122|בן ישר:122|בן-יאיר:122|בקייב:122|ברמסון:122|ברקוב:122|גור ארי:122|גראו:122|דינקו:122|הול:122|וברמן:122|חורגין:122|חתואל:122|טיברג:122|טשרניחובסקי:122|כוחלני:122|לובוביץ:122",
  "ליבן:122|מודעי:122|מלא:122|מנדס:122|מרילי:122|מררו:122|נבל:122|נדאף:122|נוראני:122|נחמקין:122|ניאגו:122|נניקשוילי:122|סגיס:122|סוראני:122|סלקמון:122|עכו:122|פאליי:122|פייגלמן:122|פיירשטין:122|פילד:122|פניש:122|פפושדו:122|פקטורוביץ':122|פרישברג:122|צאושו:122|צדיקריו:122|צורני:122|צסלר:122|קמון:122|קמיניץ:122|קר:122|רודשטיין:122|רונין:122|רינר:122|שוודרון:122|שמיט:122|שפרמן:122|אביה:121|אביחצירא:121|אוסטין:121|איליאגויב:121|איסלר:121|איסר:121|אלב:121|ארניאס:121|באלי:121|באש:121|בירנהאק:121",
  "בר ניר:121|ברבן:121|ברמק:121|גוטסדינר:121|גולדרט:121|גילאון:121|גנט:121|גרילק:121|דודק:121|דוקס:121|דנישבסקי:121|הירט:121|ויינברנד:121|וילנציק:121|ויסברט:121|ונגרובר:121|חובה:121|חרפק:121|טהלר:121|טוסון:121|לר:121|מוסק:121|מורדוף:121|ממויה:121|נויברג:121|נור:121|נפתלוביץ:121|נר:121|ספטימוס:121|עותמי:121|עמי:121|פואה:121|פייל:121|פיסרבסקי:121|פלטו:121|פליי:121|פריאב:121|פרנצס:121|קוטאי:121|קימה:121|קנדחורוב:121|רוז'נסקי:121|רונה:121|רייכלין:121|שטוקמן:121|אברהמסון:120|אברט:120|אוהד:120",
  "אופטובסקי:120|אורליק:120|אלגבי:120|אלחלל:120|אלמיו:120|אסייאג:120|אריס:120|ביניק:120|בן אלול:120|בנג'יו:120|בסרגליק:120|בראמלי:120|גלובוס:120|גלז:120|דויב:120|דטנר:120|וויט:120|וויסברג:120|ולוטקר:120|זוננברג:120|זייצ'יק:120|חקשורי:120|טרוסמן:120|יזרייב:120|כהן זאדה:120|לונשטיין:120|לוסטמן:120|לוקסנברג:120|ליסנקו:120|מוטיאי:120|מנחמי:120|סיגורה:120|סידורוב:120|סילברסטון:120|סמינה:120|סקוט:120|עבדן:120|עקביאן:120|פיגה:120|פירון:120|פרידה:120|צ'יקבשוילי:120|צנדגאוקר:120|קונסטנטינוב:120|קוסטו:120",
  "קורנשטיין:120|קירזון:120|קרפן:120|רייצין:120|רנדל:120|שהראבני:120|שונפלד:120|שטרנהיים:120|שרלין:120|שרפשטיין:120|אביזוהר:119|אלקולומברה:119|בהריר:119|בולטיאנסקי:119|בוקסנבוים:119|ביידרמן:119|בייטנר:119|בכנר:119|בליברג:119|בן חי:119|בן קיקי:119|בנוני:119|בקון:119|בר אשר:119|גוטמכר:119|גוטשלק:119|גומן:119|גורלוב:119|גיטין:119|גלרמן:119|וידרמן:119|זוברמן:119|זלקין:119|זרדב:119|חבבו:119|כהן גדול:119|כובשי:119|כרובי:119|כרייף:119|לוב:119|ליבלר:119|ליוש:119|מודריק:119|מלקי:119|מנצל:119|מרקסון:119",
  "נניקישוילי:119|סוזין:119|סטרוק:119|סילברברג:119|סימאי:119|סרגוסי:119|עזיאל:119|פוליאנסקי:119|פיבניק:119|פלצ'י:119|פפרני:119|פרונט:119|ציקינובסקי:119|קולברג:119|קופציק:119|קלוג:119|קפרי:119|קריין:119|רייכברד:119|ריכנברג:119|רסולי:119|שמורק:119|שמלץ:119|שפונגין:119|שצדרוביצקי:119|אברמוביצי:118|אולשטיין:118|איזמיילוב:118|אלדרוב:118|אנושי:118|בבושקין:118|בטלר:118|ביאלוסטוצקי:118|בייגלמן:118|בר-עם:118|גדול:118|גוכברג:118|גוליק:118|גילינסקי:118|דברה:118|הייבלום:118|היל:118|הרשקוביצי:118|חגיגי:118",
  "חיקי:118|חרז:118|לויכטר:118|ליטוב:118|לימון:118|לינדנבוים:118|מאס:118|מהלא:118|מויל:118|מחרז:118|מייקל:118|מרטינוב:118|נודלר:118|נוטוביץ:118|סופי:118|סחראי:118|ספוזניק:118|ענו:118|עני:118|פוניס:118|קומפורטי:118|קורניצר:118|קלב:118|קלינגהופר:118|קלישר:118|רוטבאום:118|רחימה:118|רחמילביץ:118|שווייצר:118|שטסל:118|שנטל:118|שפייזמן:118|שצופק:118|אברוטין:117|אופנהימר:117|אטין:117|אלבלק:117|אנדר:117|אצ'ילדייב:117|אקדע:117|בבקוב:117|בואנוס:117|ביאלה:117|בייטמן:117|בן אסולי:117|בנארויה:117|בנדוד:117",
  "ברביבאי:117|גבירר:117|גבעול:117|גוזלאן:117|גולובוב:117|גונטמכר:117|גר:117|גרביאן:117|דבורין:117|דודקביץ:117|הרטוב:117|הרשקופף:117|ווייזר:117|ווליצקי:117|וונה:117|ולצמן:117|זכותא:117|זלנקו:117|זמנסקי:117|חנדלי:117|יאדגרוב:117|יוספוב:117|יסקוב:117|יששכרוב:117|לאוי:117|מונהייט:117|מזאה:117|מיגדל:117|מיס:117|מירז:117|מלינקר:117|מנטסנוט:117|מרינגר:117|נסרי:117|נעוס:117|סולמן:117|סטשבסקי:117|ססונוב:117|סרנה:117|פיוטרקובסקי:117|פייזייב:117|פרייר:117|צפני:117|קדרי:117|קונטורוביץ':117|קונסטנטין:117",
  "קורם:117|קיפגן:117|קליכמן:117|קצור:117|רודל:117|רוטה:117|אידי:116|אינגדה:116|אל עזרא:116|אסיאו:116|בונדרב:116|בוקסנבאום:116|בורגרקר:116|בילסקי:116|ביצצי:116|בן-אברהם:116|בנדרקר:116|ברני:116|גאז:116|גיברלטר:116|גרוסר:116|גרטנברג:116|גרסיאני:116|דאואן:116|המלי:116|וייסברגר:116|זבדה:116|חליווה:116|טורצ'ין:116|טרזי:116|יודקובסקי:116|לאקה:116|לוונטל:116|לוצאטו:116|לוצקר:116|ליכטיג:116|לינטופ:116|ליפל:116|מדויל:116|מטקו:116|מיזרחי:116|מיטשל:116|מייזנר:116|מישלי:116|מלמד כהן:116|מנשס:116|מסאמי:116",
  "מספי:116|נול:116|נחייסי:116|סימקוביץ:116|סלושץ:116|פינטר:116|פינשטין:116|ציקוואשוילי:116|צרום:116|קופיץ:116|קלופמן:116|קנפלמכר:116|קסו:116|קעניג:116|קרישר:116|רובננקו:116|רודוב:116|שאמה:116|שטילר:116|שייביץ:116|שינדלהיים:116|שיפטן:116|שמואלוביץ:116|שקרוקה:116|שרב:116|אבי:115|איחייב:115|אייזיקס:115|ארטמן:115|אשטמקאר:115|בודניק:115|בודקוב:115|בוקין:115|ביאלר:115|בלוסטוצקי:115|בלטנר:115|בלנרו:115|בן יונה:115|בן שהם:115|בנמוחה:115|בנשבת:115|בסוב:115|גומה:115|גימאני:115|גספן:115|גריי:115",
  "דויטשוילי:115|הילו:115|ולסוב:115|וסלי:115|חבאז:115|חייטין:115|חלבני:115|חנסב:115|חסקלוביץ:115|טוקרב:115|יאבו:115|ייגר:115|ירושלמי לובצקי:115|כנרי:115|לגריסי:115|לוי יצחק:115|מאירסדורף:115|מוליאן:115|מונטקיו:115|מילברג:115|ממה:115|מנדלאוי:115|מסעודה:115|מרכס:115|סנדברג:115|פיומי:115|פייפר:115|פלדשטין:115|פקמן:115|פרטמן:115|פרנגי:115|צוציאשוילי:115|ציפקין:115|קוזניצקי:115|קוינט:115|קיבל:115|קסיר:115|קרביס:115|קרוטמן:115|קרמיזי:115|רוקני:115|ריינגולד:115|רלבג:115|שבס:115|שווירץ:115|שלאין:115",
  "שליסלברג:115|שרירא:115|אדה:114|אדהנני:114|אונטרמן:114|אורקין:114|איזנשטדט:114|אלגביש:114|אלחנני:114|אלטון:114|אמיאל:114|אנגרט:114|אסקל:114|ארביבו:114|בולג:114|בן-צור:114|ברגה:114|ברייט:114|בריקנר:114|ברקליפה:114|גולדה:114|גליקין:114|דזאנשוילי:114|דרייזין:114|היינמן:114|הלפנד:114|המל:114|הן:114|ווהל:114|וחנון:114|וינוגרדסקי:114|ויספלד:114|וסרשטרום:114|חזקי:114|חסידוף:114|טאפרה:114|טוקטלי:114|טיגבה:114|טירם:114|טראו:114|יוז:114|כדיר:114|לבינסון:114|ליינר:114|לייפמן:114|לינדנברג:114|לקח:114",
  "מורינו:114|מטר:114|מידאני:114|מילרוד:114|מנצורי:114|נוס:114|נזירי:114|סוזנה:114|סונקין:114|סוקל:114|סמפסון:114|סניטקובסקי:114|סרלקר:114|פונומריוב:114|פיקהולץ:114|פירסטנברג:114|פליקר:114|פלך:114|פנצר:114|פרדי:114|פרייז:114|פרסיקו:114|פתיחה:114|צדקני:114|צובל:114|קונסקי:114|קזאז:114|קילשטיין:114|קיסליוק:114|קרוה:114|רבלין:114|רודי:114|רכבי:114|שאר ישוב:114|שואט:114|שובינסקי:114|שטטמן:114|שיאחי:114|שמל:114|שנפר:114|שפינדל:114|אבדלימוב:113|אגרנוב:113|אגרנובסקי:113|אדמסקי:113|אוצ'קובסקי:113|איזבי:113",
  "אילטוב:113|איפרגאן:113|אלייה:113|בנהרוש:113|בראור:113|דאדי:113|דדיאשוילי:113|דרף:113|הינריך:113|הספל:113|וייסנברג:113|ז'ק:113|זבצקי:113|חטשואל:113|חכם דוד:113|חצב:113|טסאו:113|יאנה:113|יונני:113|יושפה:113|ינוקא:113|לוקין:113|לזריאן:113|מדזר:113|מודן:113|מוהר:113|מועטי:113|מז'יבובסקי:113|מקרו:113|נייהויס:113|סוניגו:113|סטר:113|סטרוסלסקי:113|סיהו:113|סלטו:113|עואד:113|פוגץ':113|פיטי:113|פילצר:113|פריינטי:113|ציטאיאט:113|קוטלובסקי:113|קוסטנטינר:113|קינרייך:113|קלימנקו:113|קמרון:113|קסטון:113",
  "קסרי:113|קפאלה:113|קריצר:113|רודד:113|רינגר:113|שבנוב:113|שורש:113|שטנגל:113|שליטא:113|אביו:112|אבינר:112|אויקנין:112|אונונו:112|אידלברג:112|איציקסון:112|אלזס:112|אלחננוב:112|אלקסלאסי:112|באשי:112|בירנשטוק:112|בן איבגי:112|בנחיים:112|בשני:112|ג'נה:112|גהן:112|גוטקינד:112|גומון:112|גמרמן:112|גנן:112|גרגו:112|גרייפמן:112|גריפל:112|גרשפלד:112|דבס:112|דושניצקי:112|דינס:112|הומינער:112|הרבון:112|ווכטל:112|ונדרוב:112|וקשטיין:112|זמלר:112|טארקין:112|יואש:112|ירמקוב:112|כבתי:112|לואי:112|לוביש:112",
  "לטי:112|ליטני:112|לנר:112|מוטרו:112|מיסטריאל:112|מירובסקי:112|סוארי:112|סקולניק:112|פהלבני:112|פייזר:112|פלי:112|פציפיצי:112|פרטוש סבן:112|צ'יקו:112|צוראל:112|קוהלי:112|קיט:112|קצבמן:112|קרומהולץ:112|קרייב:112|ראוי:112|רוזנבום:112|רויז:112|רויכמן:112|רועה:112|שטה:112|שטוסל:112|שנירר:112|אוקרט:111|אפגין:111|בבין:111|בואר:111|בודניצקי:111|ביאר:111|בירק:111|בלואוסוב:111|בליק:111|בר-נס:111|ברזנר:111|ברכיה:111|ברנבאום:111|גימלשטיין:111|גם:111|גרינגרס:111|דישק:111|דרכי:111|הוף:111|הק:111|ויסוקר:111",
  "חיאק:111|חלוצי:111|חן ציון:111|חרירי:111|טופל:111|טלסניק:111|כהן ניסן:111|כוהן:111|כמון:111|כפיף:111|מקדסי:111|נגסה:111|נוחי:111|נטרה:111|סאידוב:111|סבלייב:111|סגן:111|סורפין:111|סיאדה:111|פירוב:111|פלוט:111|פסקו:111|פתל:111|צנגאוקר:111|קאופר:111|קונקי:111|קורייש:111|קלבנסקי:111|קלרק:111|קמפר:111|קמרמן:111|קנובלר:111|קרפין:111|ראזנבוים:111|רנן:111|שויד:111|שופל:111|שזיפי:111|אבואב:110|איבניצקי:110|איידלין:110|אימנילוב:110|איש:110|אלוביץ:110|אללו:110|אלשייך:110|אנגדה:110|באני:110|באסל:110",
  "בבלר:110|בומשטיין:110|בורדמן:110|בושושה:110|ביליג:110|בלנקה:110|בן אמוץ:110|בן נר:110|בנינו:110|בר נחום:110|ברוקנטל:110|בריינס:110|גולדיאן:110|גולשטיין:110|גזי:110|גרודקה:110|דבורץ:110|דראל:110|הנה:110|ווין:110|וייסרמן:110|וירט:110|ולט:110|ז'לזניאק:110|זוקובסקי:110|חנינא:110|חנציס:110|טאטי:110|טריף:110|יוליוס:110|יסייב:110|לופיאן:110|מאירפלד:110|מלישב:110|נהארי:110|נומברג:110|ניוטון:110|סטרומזה:110|סינוני:110|סירוטין:110|סקורצרו:110|פולקמן:110|פיליפסון:110|פרנקלך:110|פרצוביץ:110|צפרוני:110",
  "קובריגרו:110|קוזקוב:110|קולומבוס:110|קוקוי:110|קיזמן:110|קלינברגר:110|קרם:110|רובינגר:110|רוזינסקי:110|ריצ'מן:110|שברו:110|שליקר:110|שפסה:110|אורינג:109|אילנברג:109|אלינגר:109|אסאיג:109|אסלנוב:109|באשה:109|בדוח:109|בוץ:109|בזרוב:109|ביליק:109|בלסטרה:109|בנזימן:109|ברינגר:109|ברך:109|גודיס:109|גורצקי:109|גרביץ:109|דוליצקי:109|דמטאו:109|דשן:109|דשתי:109|ויכסלבאום:109|ולני:109|ולרשטין:109|זוסמנוביץ:109|זיבלי:109|חביליו:109|חתם:109|טלאור:109|כהן מגורי:109|כנרתי:109|ליטובסקי:109|מגנאזי:109",
  "מונדשיין:109|מטיקו:109|מינין:109|מיצמכר:109|מרדוכייב:109|נעמתי:109|סטביסקי:109|סלימי:109|סרלין:109|סתר:109|עמון:109|ענפי:109|פאס:109|פופלבסקי:109|פיאדה:109|פיקסמן:109|פלינק:109|פרויס:109|פרחאן:109|צוקרברג:109|קוטליארוב:109|קולנגייב:109|קושנירסקי:109|קלנדריוב:109|קסטה:109|קסימוב:109|קצר:109|רב:109|רבס:109|רוזיצקי:109|ריניץ:109|רכאח:109|שטיל:109|שטילרמן:109|שינדל:109|אבישיד:108|אגיון:108|אלמייהו:108|אלפנביין:108|אלקוצר:108|אלשך:108|אמריו:108|אמשיקשוילי:108|ארנוביץ:108|בידגלין:108|בינייב:108",
  "ביקובסקי:108|בכורי:108|בליטשטיין:108|בליכר:108|בן-פורת:108|בנתורה:108|בקנרוט:108|ברודמן:108|ברנדיס:108|גוב ארי:108|גורט:108|גלטר:108|גרדנר:108|דה יונג:108|דיאז:108|דיב:108|דימנטמן:108|דנאי:108|דרומר:108|הרצליך:108|הרצפלד:108|הרשנבוים:108|ואקרט:108|ווגנר:108|וורשבסקי:108|ונקרט:108|זהב:108|זוכוביצקי:108|חודפי:108|יוסף חי:108|יניר:108|לאמי:108|לאנדא:108|לבה:108|לינר:108|ליפינסקי:108|מדבינסקי:108|מוסיוף:108|מורגוליס:108|מורדיאן:108|מיזליק:108|מנוביץ:108|מרץ:108|נסטרוב:108|סגינר:108|סינקלר:108",
  "סלפוי:108|פבלוצקי:108|פבלנקו:108|פלה:108|פלוך:108|פלישטייב:108|פקין:108|פרידלס:108|פרידן:108|פרלסון:108|קולייב:108|קז'דן:108|קיסנר:108|קניס:108|רדוצקי:108|רונאל:108|ריזה:108|רכט:108|שוולב:108|שטוקהמר:108|שטריקר:108|תג'ר:108|אבריאל:107|אוזל:107|אוזר:107|אוסדצ'י:107|אחמדוב:107|איתיאל:107|איתני:107|אלחייק:107|אליחי:107|בהונקר:107|בהלקר:107|בוסל:107|בלסי:107|בן ימין:107|בר נר:107|גלאובך:107|גרשום:107|דובניקוב:107|דינקל:107|דליות:107|הלברטל:107|הסל:107|ואדעי:107|וורונה:107|וקשי:107|זכי:107|זכר:107",
  "זכרין:107|חלוץ:107|חמילבסקי:107|חפשי:107|טובבין:107|טווערסקי:107|טיירו:107|טפרברג:107|טרייבר:107|יהואלה:107|כהן גבורה:107|ליובין:107|מיטיקו:107|מיכלס:107|מיקל:107|מירושניצ'נקו:107|מליקין:107|מנקו:107|משינסקי:107|נפחא:107|נרינסקי:107|נתניאן:107|נתניה:107|סטרוגנו:107|סימפסון:107|סמרלי:107|סרפתי:107|עגייב:107|עין דור:107|פורוש:107|פלטיאל:107|פרימט:107|קופפרמן:107|קופצ'יק:107|קוקיס:107|קורוסטישבסקי:107|קיברט:107|קלוזנר:107|קרצו:107|רומננקו:107|ריינהרץ:107|שאדי:107|שמבה:107|שפונט:107|אביאלי:106",
  "אגאבאבא:106|אהרנטרוי:106|אושרנקו:106|אסלאן:106|אקבשב:106|אקהויז:106|ארייב:106|אשרוביץ:106|בורסוק:106|בלינוב:106|בן סיניור:106|בן-אבו:106|בן-ציון:106|בן-שטרית:106|בריגר:106|גולדינג:106|גולוביצקי:106|גוסמן:106|דאבי:106|דאון:106|דמסה:106|ווינטר:106|ויינשטין:106|וילוזני:106|וישינסקי:106|וקיל:106|זיברט:106|זילחה:106|חאוזי:106|חיי:106|טילינגר:106|טקיאר:106|יודקין:106|לובר:106|לויאב:106|לידסקי:106|ליקסנברג:106|לנגסם:106|מורזחנוב:106|מיבסקי:106|מססה:106|מרר:106|ניסנקורן:106|נמרי:106|סגרה:106|סולל:106",
  "סטופל:106|סלובודקין:106|סלוביק:106|סלומן:106|פוזדניאקוב:106|פיפרמן:106|פלאם:106|פרנקס:106|צינדר:106|צנחני:106|קבסו:106|קיס:106|קסא:106|קפקה:106|קרוצ'י:106|קרימלובסקי:106|רדומסקי:106|רדינסקי:106|רינצלר:106|שאר:106|שבע:106|שורין:106|שטורק:106|שטיצברג:106|שמביק:106|שמשיאן:106|שפורר:106|אגרסט:105|אדס:105|אהרפי:105|אינגר:105|אלמאיהו:105|אסידון:105|בבני:105|בורקיס:105|ביחובסקי:105|בלסבלג:105|בראך:105|ברודקין:105|ברנמן:105|בשור:105|גוס:105|גירו:105|גלעדוב:105|גפסו:105|דאובה:105|האואר:105|הוז:105",
  "הולר:105|וולמרק:105|וורמברנד:105|זיבלד:105|זלטופולסקי:105|זלנסקי:105|חייאב:105|כבל:105|לבקוביץ':105|לוזינסקי:105|ליבין:105|לימואי:105|מגאר:105|מגלשוילי:105|מגנאגי:105|מונסנגו:105|מוסקוביצי:105|מושקין:105|מזגאוקר:105|מירוב:105|מקטובי:105|מרחסין:105|מרטן:105|נילי:105|ספייב:105|ספרי:105|עוזיהו:105|עולמי:105|עין אלי:105|פונדק:105|פיינגרש:105|פיינרו:105|פנסקי:105|פסיקוב:105|פקשר:105|פרוקופייב:105|פרימרמן:105|פרק:105|צוקרוב:105|ציבולבסקי:105|קופרשמיט:105|קינר:105|קלייטמן:105|קמינקר:105|קפר:105",
  "קרידי:105|רבאני:105|רוביו:105|רוכלין:105|רייפן:105|רנצר:105|שטיגל:105|שמאלי:105|שנדורפי:105|שריקאר:105|בביץ:104|מנלי:104|ריזי:104"
].join('|');


  // ---- מה שמשתנה בשרת המהיר: שמירה ותקלות נשלחות לגוגל ברקע, ו"תושב רשום" נקרא ממה שנטען מראש
  var KNOWN_ = null, NAMES_SRC_ = null;
  var copy = function (x) { return x ? JSON.parse(JSON.stringify(x)) : null; };
  saveRow_ = function (s) { QUEUE.push({ fn: 'saveRow_', s: copy(s) }); };
  saveGemach_ = function (s) { QUEUE.push({ fn: 'saveGemach_', s: copy(s) }); };
  saveMessage_ = function (s) { QUEUE.push({ fn: 'saveMessage_', s: copy(s) }); };
  callFailed_ = function (err, s, v) {
    QUEUE.push({ fn: 'callFailed_', err: String(err && err.message || err), s: copy(s), v: copy(v) });
  };
  knownLookup_ = function (phone) {
    phone = String(phone || '').replace(/\D/g, '');
    return KNOWN_ && phone && KNOWN_[phone] || null;
  };
  knownPatch_ = function () {};
  // "תושב רשום": כתובת מוקראת רק ממה שאושר בתוכנה. עדכון שממתין לאישור (p) לא מוקרא
  var KV_PEND_ONLY_ = 'שלום. העדכון שלכם מהמספר הזה כבר התקבל, והוא ממתין לאישור. לעדכון מחדש של הפרטים, הקישו 1. אם אין שינוי, הקישו 2';
  var KV_PEND_ALSO_ = 'יש לכם עדכון שממתין לאישור';
  var KV_PEND_OK_ = 'תודה רבה. העדכון יטופל בהקדם. יום טוב';
  var kvPrompt0 = knownPrompt_, kvAnswer0 = knownAnswer_;
  knownPrompt_ = function (s, prefix) {
    var k = s.known || {};
    if (k.p && !k.s) return readTap_(msgs_(prefix, t_(KV_PEND_ONLY_)), nextParam_(s), 1, 1, '1.2');
    if (!k.p) return kvPrompt0(s, prefix);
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
    return kvAnswer0(s, ans);
  };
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

  return {
    run: function (v, mem, props, known) {
      MEM = mem; PROPS = props; QUEUE = []; KNOWN_ = known || null; SETTINGS_ = null;
      // רשימת השמות (כ-13,000) נבנית פעם אחת בלבד, ולא מחדש בכל דיבור. נבנית שוב רק כשמוסיפים שמות בלוח
      var names = mem.extra_names_v1 || '';
      if (names !== NAMES_SRC_) { NAMES_IDX_ = null; NAMES_SRC_ = names; }
      var body = safeRoute_(v);
      return { body: body, mem: MEM, queue: QUEUE };
    },
    // מכין את רשימת השמות מראש, בזמן שהמתקשר שומע את הפתיחה
    warm: function (mem, props) {
      MEM = mem; PROPS = props; SETTINGS_ = null;
      var names = mem.extra_names_v1 || '';
      if (names !== NAMES_SRC_) { NAMES_IDX_ = null; NAMES_SRC_ = names; }
      namesIndex_();
    },
    knownPart: function (phone) { return ('0' + String(phone).slice(-2)).slice(-2); }
  };
})();

// ---------------------------------------------------------------- מסד הנתונים (D1)
let TABLE_OK = false;
async function table(env) {
  if (TABLE_OK) return;                                  // פעם אחת לכל הפעלה של השרת
  await env.DB.prepare('CREATE TABLE IF NOT EXISTS kv (k TEXT PRIMARY KEY, v TEXT, t INTEGER)').run();
  TABLE_OK = true;
}
async function kvGet(env, k) { const r = await env.DB.prepare('SELECT v FROM kv WHERE k = ?').bind(k).first(); return r ? r.v : null; }
function kvPut(env, k, v) { return env.DB.prepare('INSERT INTO kv (k, v, t) VALUES (?, ?, ?) ON CONFLICT(k) DO UPDATE SET v = excluded.v, t = excluded.t').bind(k, v, Date.now()); }
function kvDel(env, k) { return env.DB.prepare('DELETE FROM kv WHERE k = ?').bind(k); }
async function runBatch(env, list) { for (let i = 0; i < list.length; i += 50) await env.DB.batch(list.slice(i, i + 50)); }

// ההגדרות, הרחובות, השמות והאיותים - נשמרים גם בזיכרון של השרת לדקה (קריאה אחת למסד בדקה)
const CFG_MAP = { settings: ['props', 'ivr_settings'], streets: ['mem', 'streets_v2'], names: ['mem', 'extra_names_v1'],
                  spell: ['mem', 'spell_v2'], units: ['mem', 'yemot_units'], voices: ['mem', 'voice_map_v1'] };
let SNAP = null, SNAP_AT = 0;
async function snapshot(env) {
  if (SNAP && Date.now() - SNAP_AT < 60000) return SNAP;
  const rows = (await env.DB.prepare("SELECT k, v FROM kv WHERE k LIKE 'cfg:%'").all()).results;
  const snap = { props: {}, mem: {} };
  rows.forEach(r => { const m = CFG_MAP[r.k.slice(4)]; if (m) snap[m[0]][m[1]] = r.v; });
  SNAP = snap; SNAP_AT = Date.now();
  return SNAP;
}

// ---------------------------------------------------------------- שיחה
async function ivr(params, env, ctx) {
  await table(env);
  const callId = params.ApiCallId;
  const snap = await snapshot(env);
  const mem = Object.assign({}, snap.mem);
  let raw = null, known = null;
  if (callId) {
    const caller = String(params.ApiPhone || '').replace(/\D/g, '');
    const reads = [env.DB.prepare('SELECT v FROM kv WHERE k = ?').bind('call:' + callId)];
    // "תושב רשום": החלק של המספר שמתקשר, וגם של מספר טלפון שהמתקשר הקיש (עדכון תושב קיים ממספר אחר)
    const parts = [caller].concat(Object.keys(params).filter(k => /^p\d+$/.test(k)).map(k => String(params[k] || '').replace(/\D/g, '')))
      .filter(x => /^0\d{8,9}$/.test(x)).map(x => APP.knownPart(x)).filter((x, i, a) => a.indexOf(x) === i).slice(0, 4);
    parts.forEach(pt => reads.push(env.DB.prepare('SELECT v FROM kv WHERE k = ?').bind('known:' + pt)));
    const res = await env.DB.batch(reads);
    raw = res[0].results.length ? res[0].results[0].v : null;
    res.slice(1).forEach(r => { if (r.results.length) { try { known = Object.assign(known || {}, JSON.parse(r.results[0].v)); } catch (e) {} } });
    if (raw !== null) mem[callId] = raw;
  }
  const out = APP.run(params, mem, Object.assign({}, snap.props), known);
  out.body = voiceBody(out.body, snap.mem.voice_map_v1, String(params.ApiPhone || '').replace(/\D/g, ''));
  const writes = [];
  if (callId) {                                         // מצב השיחה
    const now = out.mem[callId];
    if (now == null && raw !== null) writes.push(kvDel(env, 'call:' + callId));
    else if (now != null && now !== raw) writes.push(kvPut(env, 'call:' + callId, now));
  }
  // מה שצריך להגיע לגיליון: קודם נשמר כאן (כדי שלא יאבד), ואז נשלח לגוגל ברקע
  const items = out.queue.map((q, i) => Object.assign(q, { id: (callId || 'x') + '-' + Date.now() + '-' + i }));
  items.forEach(q => writes.push(kvPut(env, 'pend:' + q.id, JSON.stringify(q))));
  // מי שהשאיר עדכון נכנס מיד ל"תושב רשום" כאן, כ"ממתין לאישור" (בלי שהפרטים שלו יוקראו)
  const patch = {};
  items.forEach(q => {
    const s = q.s, d = s && s.d;
    if (q.fn !== 'saveRow_' || !d || !(d.last || d.first || d.street)) return;
    [s.phone, s.caller, s.known ? s.knownPhone : ''].map(x => String(x || '').replace(/\D/g, '')).filter(x => x.length >= 9).forEach(p => { patch[p] = { p: 1 }; });
  });
  items.forEach(q => {                                  // גמ"ח: גם הוא נכנס מיד כ"ממתין לאישור"
    const s = q.s;
    if (q.fn !== 'saveGemach_' || !s) return;
    [s.phone, s.caller, s.gkPhone].map(x => String(x || '').replace(/\D/g, '')).filter(x => x.length >= 9).forEach(p => { if (!patch[p]) patch[p] = { gp: 1 }; });
  });
  if (writes.length) await env.DB.batch(writes);
  if (Object.keys(patch).length) await knownPatch(env, patch);
  if (items.length) ctx.waitUntil(flush(env));
  if (callId && raw === null) ctx.waitUntil(new Promise(r => setTimeout(r, 50)).then(() => { try { APP.warm(Object.assign({}, snap.mem), Object.assign({}, snap.props)); } catch (e) {} }));
  return out.body;
}

async function knownPatch(env, patch) {
  const byPart = {};
  Object.keys(patch).forEach(p => { (byPart[APP.knownPart(p)] = byPart[APP.knownPart(p)] || {})[p] = patch[p]; });
  const writes = [];
  for (const part of Object.keys(byPart)) {
    const cur = await kvGet(env, 'known:' + part);
    const o = cur ? JSON.parse(cur) : {};
    // "ממתין לאישור" לא מוחק כתובת מאושרת: היא נשארת, ומתווסף לה הסימון
    // גמ"ח (gm) באותו מספר נשאר גם כשמעדכנים את התושב, ולהפך. gp = עדכון גמ"ח שממתין לאישור
    Object.keys(byPart[part]).forEach(p => {
      const nw = byPart[part][p], old = o[p] || {};
      let v;
      if (nw && nw.gp) v = Object.assign({}, old, { gm: Object.assign({}, old.gm || {}, { p: 1 }) });
      else if (nw && nw.p && !nw.s) v = Object.assign({}, old.s ? old : {}, { p: 1 });
      else v = nw;
      if (v && !v.gm && old.gm) v = Object.assign({}, v, { gm: old.gm });
      o[p] = v;
    });
    writes.push(kvPut(env, 'known:' + part, JSON.stringify(o)));
  }
  await runBatch(env, writes);
}

// שליחה לגוגל (Apps Script). מה שלא הצליח - נשלח שוב בהרצה של כל דקה
async function flush(env) {
  if (!env.GAS_URL || !env.SYNC_TOKEN) return;
  await table(env);
  const rows = (await env.DB.prepare("SELECT k, v FROM kv WHERE k LIKE 'pend:%' ORDER BY t LIMIT 20").all()).results;
  if (!rows.length) return;
  const items = rows.map(r => JSON.parse(r.v));
  let done = [];
  try {
    const url = env.GAS_URL + (env.GAS_URL.includes('?') ? '&' : '?') + 'action=worker';
    const res = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'application/json' }, redirect: 'follow',
      body: JSON.stringify({ token: env.SYNC_TOKEN, items: items.map(({ tries, ...x }) => x) }) });
    const text = await res.text();
    let out = null;
    try { out = JSON.parse(text); } catch (e) {}
    if (!out || !out.ok) await kvPut(env, 'meta:lastError', 'גוגל ענה: ' + text.slice(0, 200)).run();
    else done = out.done || [];
  } catch (e) {
    await kvPut(env, 'meta:lastError', 'אין חיבור לגוגל: ' + String(e)).run();
  }
  const writes = [];
  items.forEach(q => {
    if (done.indexOf(q.id) >= 0) { writes.push(kvDel(env, 'pend:' + q.id)); return; }
    q.tries = (q.tries || 0) + 1;                       // אחרי 200 ניסיונות (יותר מ-3 שעות) - נשמר בצד ולא נשלח שוב
    if (q.tries >= 200) { writes.push(kvDel(env, 'pend:' + q.id)); writes.push(kvPut(env, 'dead:' + q.id, JSON.stringify(q))); }
    else writes.push(env.DB.prepare('UPDATE kv SET v = ? WHERE k = ?').bind(JSON.stringify(q), 'pend:' + q.id));
  });
  await runBatch(env, writes);
}

// עדכון מגוגל: kv (הגדרות, רחובות, שמות, איותים, יחידות), knownAll (כל "תושב רשום"), knownPatch (טלפונים בודדים)
async function sync(body, env) {
  await table(env);
  const writes = [];
  Object.keys(body.kv || {}).forEach(k => { if (CFG_MAP[k]) writes.push(kvPut(env, 'cfg:' + k, String(body.kv[k]))); });
  if (body.knownAll) {
    const parts = {};
    for (let d = 0; d < 100; d++) parts[('0' + d).slice(-2)] = {};
    Object.keys(body.knownAll).forEach(p => { parts[APP.knownPart(p)][p] = body.knownAll[p]; });
    Object.keys(parts).forEach(k => writes.push(kvPut(env, 'known:' + k, JSON.stringify(parts[k]))));
    writes.push(kvPut(env, 'meta:knownAt', String(Date.now())));
  }
  await runBatch(env, writes);
  if (body.knownPatch) await knownPatch(env, body.knownPatch);
  SNAP = null;
  return { ok: true };
}

// ---------------------------------------------------------------- קבצי קול
// משפט קבוע שיש לו קובץ קול מוכן (הועלה לימות) מושמע מהקובץ, בלי זמן המתנה להמרת טקסט לקול.
// מה שאין לו קובץ (שמות, כתובות, נוסח ששונה בלוח) נשאר טקסט כמו קודם
let VOICE_SRC = null, VOICE = null;
function voiceCfg(src) {
  if (src !== VOICE_SRC) { VOICE_SRC = src; try { VOICE = src ? JSON.parse(src) : null; } catch (e) { VOICE = null; } }
  return VOICE;
}
function voiceBody(body, src, caller) {
  const v = voiceCfg(src);
  if (!v || !v.map || !(v.all || (v.test || []).indexOf(caller) >= 0)) return body;
  return String(body).replace(/(^read=|^id_list_message=|\.)t-([^.=&]+)/g, (m, pre, txt) => v.map[txt] ? pre + 'f-' + v.map[txt] : m);
}
// אילו משפטים הוקראו כטקסט (בלי קובץ) - כדי להשלים קבצים בפעם הבאה. רק משפטים קבועים, בלי מספרים ארוכים
function voiceMissing(body) {
  const pr = (String(body).match(/^(?:read|id_list_message)=([^=&]*)/) || [])[1] || '';
  return pr.split('.').filter(p => p.indexOf('t-') === 0).map(p => p.slice(2)).filter(t => t.length > 2 && t.length < 160);
}

// מדידת מהירות: כמה זמן לקח לשרת לענות, וכמה טקסט ימות צריכה להקריא (בלי פרטי המתקשר). 40 האחרונות
async function saveTime(env, ms, colo, body, ext) {
  const txt = String(body || ''), say = (decodeURIComponent(txt.replace(/\+/g, ' ')).match(/t-[^.=&]*/g) || []).join('').length;
  const r = await env.DB.batch([env.DB.prepare('SELECT v FROM kv WHERE k = ?').bind('meta:times'), env.DB.prepare('SELECT v FROM kv WHERE k = ?').bind('meta:said')]);
  const list = r[0].results.length ? JSON.parse(r[0].results[0].v) : [], said = r[1].results.length ? JSON.parse(r[1].results[0].v) : {};
  list.push({ at: Date.now(), ms: ms, colo: colo || '', chars: say });
  voiceMissing(txt).forEach(t => { said[t] = (said[t] || 0) + 1; });
  const keys = Object.keys(said); if (keys.length > 400) keys.sort((a, b) => said[a] - said[b]).slice(0, keys.length - 400).forEach(k => delete said[k]);
  const w = [kvPut(env, 'meta:times', JSON.stringify(list.slice(-40))), kvPut(env, 'meta:said', JSON.stringify(said))];
  if (ext) w.push(kvPut(env, 'meta:ext', String(ext)));
  await env.DB.batch(w);
}
async function health(env) {
  await table(env);
  const synced = await env.DB.prepare("SELECT COUNT(*) AS n FROM kv WHERE k = 'cfg:settings'").first();
  const pend = await env.DB.prepare("SELECT COUNT(*) AS n, MIN(t) AS t FROM kv WHERE k LIKE 'pend:%'").first();
  const dead = await env.DB.prepare("SELECT COUNT(*) AS n FROM kv WHERE k LIKE 'dead:%'").first();
  return { version: WORKER_VERSION, token: !!env.SYNC_TOKEN, gas: !!env.GAS_URL, synced: !!(synced && synced.n),
           knownAt: Number(await kvGet(env, 'meta:knownAt') || 0), outbox: pend ? pend.n : 0, oldestWaiting: pend && pend.t || 0,
           dead: dead ? dead.n : 0, lastError: await kvGet(env, 'meta:lastError'), speed: await speed(env),
           ext: await kvGet(env, 'meta:ext'),
           voices: await (async () => { const sn = await snapshot(env), v = voiceCfg(sn.mem.voice_map_v1); return v ? { files: Object.keys(v.map || {}).length, all: !!v.all, test: (v.test || []).length } : null; })() };
}
async function speed(env) {
  const cur = await kvGet(env, 'meta:times'), list = cur ? JSON.parse(cur) : [];
  if (!list.length) return 'עוד אין שיחות למדידה';
  const ms = list.map(x => x.ms).sort((a, b) => a - b);
  return { 'שיחות שנמדדו': list.length, 'זמן תשובה ממוצע (אלפיות שנייה)': Math.round(ms.reduce((a, b) => a + b, 0) / ms.length),
           'הכי איטי': ms[ms.length - 1], 'מיקום השרת': list[list.length - 1].colo,
           'אחרונות': list.slice(-15).map(x => x.ms + 'ms, ' + x.chars + ' תווים להקראה') };
}

async function params(req) {
  const url = new URL(req.url), p = {};
  url.searchParams.forEach((v, k) => { p[k] = v; });
  if (req.method === 'POST') {
    const type = req.headers.get('content-type') || '';
    if (type.includes('application/x-www-form-urlencoded') || type.includes('multipart/form-data')) {
      const f = await req.formData();
      f.forEach((v, k) => { p[k] = String(v); });
    }
  }
  return p;
}

// הסיסמה שבקישור של ימות. מותר לרשום כמה, מופרדות בפסיק, כדי להחליף סיסמה בלי לעצור את הקו.
// אם המשתנה לא הוגדר - הקו סגור
function keyOk(k, env) {
  return String(env.IVR_KEY || '').split(',').map(x => x.trim()).filter(Boolean).indexOf(String(k || '')) >= 0;
}

const TEXT = { 'Content-Type': 'text/plain; charset=utf-8' };
export default {
  async fetch(req, env, ctx) {
    const url = new URL(req.url);
    try {
      if (!env.DB) return new Response('חסר חיבור למסד הנתונים: להוסיף D1 בשם DB בהגדרות השרת', { status: 500, headers: TEXT });
      if (url.pathname === '/sync' && req.method === 'POST') {
        const body = await req.json();
        if (!env.SYNC_TOKEN || body.token !== env.SYNC_TOKEN) return new Response('forbidden', { status: 403 });
        return Response.json(await sync(body, env));
      }
      if (url.pathname === '/health') return Response.json(await health(env));
      // מה הוקרא כטקסט (כדי להשלים קבצי קול). יש בזה שמות וכתובות של מתקשרים, לכן רק עם הסיסמה המשותפת
      if (url.pathname === '/said' && req.method === 'POST') {
        const body = await req.json();
        if (!env.SYNC_TOKEN || body.token !== env.SYNC_TOKEN) return new Response('forbidden', { status: 403 });
        await table(env);
        return Response.json(JSON.parse(await kvGet(env, 'meta:said') || '{}'));
      }
      const p = await params(req);
      if (p.ApiCallId && !keyOk(p.key, env)) return new Response('id_list_message=t-גישה נדחתה&go_to_folder=hangup', { headers: TEXT });
      if (!p.ApiCallId) return new Response('השרת הטלפוני פועל. גרסה ' + WORKER_VERSION, { headers: TEXT });
      const t0 = Date.now(), body = await ivr(p, env, ctx), ms = Date.now() - t0;
      console.log(JSON.stringify({ ms: ms, colo: req.cf && req.cf.colo }));    // רק זמנים, בלי פרטי המתקשר
      ctx.waitUntil(saveTime(env, ms, req.cf && req.cf.colo, body, p.ApiExtension).catch(() => {}));
      return new Response(body, { headers: TEXT });
    } catch (e) {
      console.log(e && e.stack || e);
      return new Response('id_list_message=t-אירעה תקלה זמנית. אנא נסו שוב מאוחר יותר&go_to_folder=hangup', { headers: TEXT });
    }
  },
  async scheduled(ev, env, ctx) {
    if (!env.DB) return;
    await table(env);
    await flush(env);
    await env.DB.prepare("DELETE FROM kv WHERE k LIKE 'call:%' AND t < ?").bind(Date.now() - 3 * 3600 * 1000).run();
  }
};
