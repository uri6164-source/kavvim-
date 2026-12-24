// ================================================================
//  מערכת רישום טלפונית - ימות המשיח + גיליון גוגל
//  המתקשר אומר ברצף: "דוד ואתי כהן חזון איש 12"
//  המערכת מפרקת לשם, שם האישה, משפחה, רחוב ומספר בית,
//  ומקבלת רק רחובות מתוך הלשונית "רחובות" (מודיעין עילית).
//
//  יש לשנות רק את הסיסמה בשורה הבאה:
// ================================================================
var KEY = 'abc12345';

// ---- שליחה במייל ----
var EMAIL_TO = '';               // כתובת המייל לקבלת הדוח, למשל 'name@gmail.com'. כמה כתובות - מופרדות בפסיק
var EMAIL_HOUR = 20;             // באיזו שעה לשלוח כל יום (0 עד 23)

// מספרים שלא ייחשבו כטלפון של המתקשר (למשל המספר של מרכזיה שמעבירה שיחות). לדוגמה: ['0291234567']
var IGNORE_CALLERS = [];

var CITY_NAME = 'מודיעין עילית';
var STT_LANG = 'he-IL';
var MAX_EMPTY = 3;
var MAX_PARSE_FAILS = 2;         // אחרי 2 ניסיונות שלא הצליחו - שומרים את כל מה שנאמר, ומסמנים "לבדיקה"
var SILENCE_SEC = 3;             // כמה שניות שקט עד שהמערכת מחליטה שהמתקשר סיים לדבר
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
  if (e && e.parameter && e.parameter.action === 'kavvim') return kavvimPanel_(e);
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