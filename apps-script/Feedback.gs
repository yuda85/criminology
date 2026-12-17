/**
 * יום עיון "קירות נופלים בטיפול" – קליטת תשובות סקר המשוב (feedback.html) לגיליון Google Sheets.
 *
 * גיליון נפרד מגיליון ההרשמה: המשוב לא מתערבב עם הפרטים האישיים של הנרשמים.
 * הסקריפט לא שולח מיילים, ולכן מבקש הרשאה לגיליון בלבד.
 *
 * התקנה (פירוט מלא ב-README.md, בפרק "סקר המשוב"):
 *   1. בגיליון Google חדש: תוספים (Extensions) > Apps Script, ולהדביק את כל הקובץ הזה.
 *   2. להריץ פעם אחת את הפונקציה setup (ולאשר הרשאות).
 *   3. Deploy > New deployment > Web app | Execute as: Me | Who has access: Anyone.
 *   4. להעתיק את כתובת ה-Web app אל CONFIG.scriptUrl בקובץ feedback.html.
 *
 * ?action=stats מחזיר מספרים בלבד (כמה ענו, ממוצעים, התפלגות, איך שמעו) – בלי טקסט חופשי ובלי שמות.
 * כך דף הסיכום יכול להציג גרפים מתעדכנים בלי לחשוף תשובות.
 */

const CONFIG = {
  SHEET_NAME: 'משובים',
  TIMEZONE: 'Asia/Jerusalem',
  MAX_TEXT: 2000,
};

const LECTURES = [
  { key: 'l1', label: 'ד"ר קרן דאון – חלימה טלפתית' },
  { key: 'l2', label: "ג'ואנה אל משלי – The uninvited guest" },
  { key: 'l3', label: 'ד"ר קרן בונביט – עשיתי? או קרה לי?' },
  { key: 'l4', label: 'עמרי בינג – הסדק בחדר' },
  { key: 'l5', label: 'עדי בוזגלו – ממואר' },
];

const HEARD_OPTIONS = ['מייל', 'וואטסאפ', 'עמית/ה', 'מקום העבודה', 'רשתות חברתיות', 'אחר'];

/** כל עמודה בגיליון: key = שם השדה בטופס, type = rate (1–5) / text / list. */
const COLUMNS = [
  { key: 'overall', header: 'דירוג כללי ליום העיון', type: 'rate' },
  { key: 'food', header: 'שביעות רצון מהכיבוד', type: 'rate' },
]
  .concat(LECTURES.flatMap(l => [
    { key: l.key + '_rate', header: 'דירוג – ' + l.label, type: 'rate' },
    { key: l.key + '_text', header: 'מחשבות ותחושות – ' + l.label, type: 'text' },
  ]))
  .concat([
    { key: 'heard', header: 'איך שמעו על יום העיון', type: 'list' },
    { key: 'heardOther', header: 'איך שמעו – אחר', type: 'text' },
    { key: 'topics', header: 'נושאים ליום העיון הבא', type: 'text' },
    { key: 'comments', header: 'הערות והארות לצוות המארגן', type: 'text' },
    { key: 'name', header: 'שם', type: 'text' },
  ]);

const HEADERS = ['תאריך'].concat(COLUMNS.map(c => c.header));

/** להריץ פעם אחת מתוך עורך Apps Script: יוצר את הגיליון, הכותרות והעיצוב. */
function setup() {
  const sheet = getSheet_();
  sheet.getRange(1, 1, 1, HEADERS.length)
    .setValues([HEADERS])
    .setFontWeight('bold')
    .setBackground('#F2E7DA')
    .setFontColor('#2B2420')
    .setWrap(true)
    .setVerticalAlignment('middle');
  sheet.setFrozenRows(1);
  sheet.setRightToLeft(true);
  sheet.setColumnWidth(1, 140);
  COLUMNS.forEach((c, i) => {
    sheet.setColumnWidth(i + 2, c.type === 'rate' ? 110 : 260);
    if (c.type === 'text') sheet.getRange(2, i + 2, sheet.getMaxRows() - 1, 1).setWrap(true);
  });
  SpreadsheetApp.getActiveSpreadsheet().setSpreadsheetTimeZone(CONFIG.TIMEZONE);
}

function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'stats') return json_(stats_());
  return ContentService.createTextOutput('OK – טופס המשוב פעיל');
}

function doPost(e) {
  const params = (e && e.parameter) || {};

  // מלכודת בוטים: שדה נסתר שאנשים לא ממלאים
  if (params.website) return json_({ ok: true });

  const row = [Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss')];
  for (const c of COLUMNS) {
    const raw = params[c.key];
    if (c.type === 'rate') {
      const v = String(raw == null ? '' : raw).trim();
      if (v && !/^[1-5]$/.test(v)) return json_({ ok: false, error: 'rate', field: c.key });
      row.push(v ? Number(v) : '');
    } else if (c.type === 'list') {
      const picked = String(raw == null ? '' : raw).split(',').map(s => s.trim())
        .filter(s => HEARD_OPTIONS.indexOf(s) !== -1);
      row.push(picked.filter((s, i) => picked.indexOf(s) === i).join(', '));
    } else {
      row.push(safe_(cleanText_(raw)));
    }
  }

  if (row[1] === '') return json_({ ok: false, error: 'missing', fields: ['overall'] });

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    getSheet_().appendRow(row);
  } catch (err) {
    return json_({ ok: false, error: 'sheet: ' + err.message });
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true });
}

/* ---------------- סיכום מספרי (ללא טקסט) ---------------- */

function stats_() {
  const sheet = getSheet_();
  const n = Math.max(sheet.getLastRow() - 1, 0);
  const out = { ok: true, responses: n, ratings: {}, heard: {} };
  HEARD_OPTIONS.forEach(o => { out.heard[o] = 0; });

  const values = n ? sheet.getRange(2, 1, n, HEADERS.length).getValues() : [];
  COLUMNS.forEach((c, i) => {
    const col = i + 1; // עמודה 0 = תאריך
    if (c.type === 'rate') {
      const dist = [0, 0, 0, 0, 0];
      let sum = 0, count = 0;
      values.forEach(r => {
        const v = Number(r[col]);
        if (v >= 1 && v <= 5) { dist[v - 1]++; sum += v; count++; }
      });
      out.ratings[c.key] = { count: count, avg: count ? Math.round((sum / count) * 10) / 10 : null, dist: dist };
    } else if (c.type === 'list') {
      values.forEach(r => String(r[col]).split(',').map(s => s.trim()).forEach(s => {
        if (s in out.heard) out.heard[s]++;
      }));
    }
  });
  return out;
}

/* ---------------- עזרים ---------------- */

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(CONFIG.SHEET_NAME) || ss.insertSheet(CONFIG.SHEET_NAME);
}

/** שומר ירידות שורה, מנקה רווחים כפולים, מגביל אורך. */
function cleanText_(v) {
  return String(v == null ? '' : v)
    .replace(/\r\n?/g, '\n')
    .replace(/[ \t ]+/g, ' ')
    .replace(/ *\n */g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim()
    .slice(0, CONFIG.MAX_TEXT);
}

/** מונע הזרקת נוסחאות לגיליון (ערך שמתחיל ב- = + - @). */
function safe_(v) {
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
