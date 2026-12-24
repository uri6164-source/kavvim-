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

// להחליף את כל הפונקציה listUpsert_ הקיימת בקובץ Menu בקוד הזה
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
      var phones = [x.phone, x.caller].map(listPhone_).filter(String);       // לזיהוי בלבד: מי התושב
      var given = listPhone_(x.phone);                                       // לשמירה: רק המספר שהמתקשר אישר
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
        ? { family: x.family, street: x.street, house: x.house, gtype: x.gtype, phone: given }
        : { first: x.first, wife: x.wife, last: x.last, street: x.street, house: x.house, phone: given }, 'עדכון טלפוני');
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
      if (x.replacePhone && given) {                                 // "להחליף": המספר הישן (שממנו התקשרו) יוצא
        var old = listPhone_(x.caller);
        rp = rp.filter(function (p) { return p !== old && p !== given; });
        rp.unshift(given);
      } else if (given && rp.indexOf(given) < 0) rp.unshift(given);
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