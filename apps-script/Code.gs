/**
 * Google Apps Script — מערכת שיבוץ חדרים למורים מן החוץ
 * גרסה otp-v2:
 *  - כניסת מנהלים בקוד חד-פעמי שנשלח למייל (אין יותר סיסמת ניהול)
 *  - ביטול/שינוי שיבוץ ע"י מורה נבדק בשרת לפי הקוד האישי (או השם, לשיבוצים ישנים)
 *  - שינוי שיבוץ מתבצע בשרת כפעולה אחת: החדש נשמר והישן נמחק יחד
 *  - קודי הכניסה לחדרים נשלחים רק למנהלים, ולמורה — רק בסיום שיבוץ
 *
 * התקנה:
 * 1. להחליף את כל תוכן Code.gs בקובץ הזה. אם הוספת קודם קובץ AdminLogin — למחוק אותו.
 * 2. Project Settings ⚙️ → Script Properties → להוסיף:
 *      ADMIN_EMAILS = כתובות המנהלים מופרדות בפסיק
 *    (ADMIN_PASS הישן כבר לא בשימוש — אפשר למחוק.)
 * 3. Deploy → Manage deployments → ✏️ → Version: New version → Deploy
 *    ולאשר את ההרשאות (גם שליחת מיילים).
 */

const SPREADSHEET_ID = '1U2ryq2MWWUaN3Q_Kyywcst41zNF3iz2bt3uUX8qUMig';
const ROOMS_SHEET = 'Rooms';
const BOOKINGS_SHEET = 'Bookings';
const BUILD = 'otp-v2';
const BOOKING_HEADERS = ['id', 'createdAt', 'teacherName', 'semester', 'day', 'start', 'end', 'roomId', 'roomName', 'codeHash'];

const OTP_TTL_SEC = 600;           // תוקף קוד מייל: 10 דקות
const OTP_RESEND_SEC = 60;         // קוד חדש לכל היותר פעם בדקה
const OTP_MAX_TRIES = 5;           // ניסיונות שגויים לקוד מייל
const SESSION_TTL_SEC = 6 * 3600;  // חיבור מנהל: 6 שעות (המקסימום של CacheService)
const OWNER_MAX_TRIES = 5;         // ניסיונות שגויים לקוד אישי של שיבוץ
const OWNER_LOCK_SEC = 900;        // חסימה ל-15 דקות אחרי חריגה

function doGet(e) {
  return json_({ ok: true, message: 'Room booking API is active', build: BUILD });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = body.action;

    // ===== כניסת מנהלים =====
    const otp = handleAdminOtp_(body);
    if (otp) return otp;

    const admin = isAdminRequest_(body);
    const ADMIN_ONLY = ['upsertRoom', 'deleteRoom', 'deleteBooking', 'clearBookings'];
    if (ADMIN_ONLY.indexOf(action) !== -1 && !admin) {
      return json_({ ok: false, error: 'הרשאת ניהול נדרשת', authRequired: true });
    }

    ensureSheets_();

    if (action === 'getData') {
      return json_({ ok: true, build: BUILD, admin: admin, rooms: getRooms_(admin), bookings: getBookings_() });
    }
    if (action === 'addBooking') {
      const b = addBooking_(body.booking, '');
      return json_({ ok: true, booking: b, roomPassword: roomPassword_(b.roomId) });
    }
    if (action === 'checkBookingCode') {
      verifyOwner_(body.id, body.code, body.teacherName, admin);
      return json_({ ok: true });
    }
    if (action === 'cancelBooking') {
      verifyOwner_(body.id, body.code, body.teacherName, admin);
      deleteBooking_(body.id);
      return json_({ ok: true });
    }
    if (action === 'replaceBooking') {
      const old = verifyOwner_(body.oldId, body.code, body.teacherName, admin);
      const b = replaceBooking_(old, body.booking, body.code);
      return json_({ ok: true, booking: b, roomPassword: roomPassword_(b.roomId) });
    }
    if (action === 'upsertRoom') return json_({ ok: true, room: upsertRoom_(body.room) });
    if (action === 'deleteRoom') return json_({ ok: true, deleted: deleteRoom_(body.roomId) });
    if (action === 'deleteBooking') return json_({ ok: true, deleted: deleteBooking_(body.id) });
    if (action === 'clearBookings') return json_({ ok: true, cleared: clearBookings_() });

    return json_({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

/* ================= גיליונות ================= */

function ss_() { return SpreadsheetApp.openById(SPREADSHEET_ID); }

function ensureSheets_() {
  const ss = ss_();
  let rooms = ss.getSheetByName(ROOMS_SHEET);
  if (!rooms) {
    rooms = ss.insertSheet(ROOMS_SHEET);
    rooms.appendRow(['id', 'name', 'type', 'stations', 'password', 'active']);
    const defaults = [
      ['409א', '409 א׳', 'shared', 2, '123654 מפתח', true],
      ['213', '213', 'single', 1, '213312 מפתח', true],
      ['210', '210', 'single', 1, '210012 מפתח', true],
      ['212', '212', 'single', 1, '212121 מפתח', true],
      ['406', '406', 'shared', 2, '321456 מפתח', true],
      ['513', '513', 'shared', 2, '1235', true],
      ['535', '535', 'single', 1, '535365 מפתח', true],
      ['509א', '509 א׳', 'single', 1, '509#', true],
    ];
    rooms.getRange(2, 1, defaults.length, defaults[0].length).setValues(defaults);
  }
  let bookings = ss.getSheetByName(BOOKINGS_SHEET);
  if (!bookings) {
    bookings = ss.insertSheet(BOOKINGS_SHEET);
    bookings.appendRow(BOOKING_HEADERS);
  } else if (String(bookings.getRange(1, 10).getValue()) !== 'codeHash') {
    bookings.getRange(1, 10).setValue('codeHash');   // עמודה חדשה לשיבוצים קיימים
  }
}

function getRooms_(admin) {
  const values = ss_().getSheetByName(ROOMS_SHEET).getDataRange().getValues();
  return values.slice(1).filter(function (r) { return r[0]; }).map(function (r) {
    const room = {
      id: String(r[0]),
      name: String(r[1]),
      type: String(r[2]),
      stations: Number(r[3] || 1),
      active: String(r[5]).toLowerCase() !== 'false'
    };
    if (admin) room.password = String(r[4] || '');   // קוד הכניסה לחדר — רק למנהלים
    return room;
  });
}

function roomPassword_(roomId) {
  const values = ss_().getSheetByName(ROOMS_SHEET).getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(roomId)) return String(values[i][4] || '');
  }
  return '';
}

function getBookings_() {
  const values = ss_().getSheetByName(BOOKINGS_SHEET).getDataRange().getValues();
  return values.slice(1).filter(function (r) { return r[0]; }).map(function (r) {
    const id = String(r[0]);
    return {
      id: id,
      createdAt: String(r[1]),
      teacherName: String(r[2]),
      semester: String(r[3]),
      day: String(r[4]),
      start: String(r[5]),
      end: String(r[6]),
      roomId: String(r[7]),
      roomName: String(r[8]),
      hasCode: !!r[9] || !!legacyVerifier_(id)   // codeHash עצמו לא נשלח לדפדפן
    };
  });
}

function findBookingRow_(id) {
  const sh = ss_().getSheetByName(BOOKINGS_SHEET);
  const values = sh.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) return { sheet: sh, row: i + 1, values: values[i] };
  }
  return null;
}

function addBooking_(booking, codeHash) {
  if (!booking || !booking.id) throw new Error('Missing booking');
  const sh = ss_().getSheetByName(BOOKINGS_SHEET);
  const values = sh.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {   // מניעת כפילות אם אותה בקשה נשלחה פעמיים
    if (String(values[i][0]) === String(booking.id)) return publicBooking_(booking);
  }
  const hash = codeHash || (booking.code ? codeHash_(booking.code) : '');
  sh.appendRow([
    booking.id,
    booking.createdAt || new Date().toISOString(),
    booking.teacherName || '',
    booking.semester || '',
    booking.day || '',
    booking.start || '',
    booking.end || '',
    booking.roomId || '',
    booking.roomName || '',
    hash
  ]);
  SpreadsheetApp.flush();
  return publicBooking_(booking);
}

function publicBooking_(b) {
  const out = {};
  ['id', 'createdAt', 'teacherName', 'semester', 'day', 'start', 'end', 'roomId', 'roomName'].forEach(function (k) { out[k] = b[k]; });
  return out;
}

/** שינוי שיבוץ: שומר את החדש ומוחק את הישן באותה פעולה (תחת נעילה). הקוד האישי נשמר. */
function replaceBooking_(old, booking, code) {
  if (!booking || !booking.id) throw new Error('Missing booking');
  let hash = String(old.values[9] || '');
  if (booking.code) hash = codeHash_(booking.code);                         // קוד חדש (שיבוץ ישן ללא קוד)
  else if (!hash && code && legacyVerifier_(old.values[0])) hash = codeHash_(code);  // שדרוג קוד ישן
  const b = addBooking_(booking, hash);
  const again = findBookingRow_(old.values[0]);
  if (again) again.sheet.deleteRow(again.row);
  SpreadsheetApp.flush();
  return b;
}

function deleteBooking_(id) {
  if (!id) throw new Error('Missing booking id');
  const sh = ss_().getSheetByName(BOOKINGS_SHEET);
  const values = sh.getDataRange().getValues();
  for (let i = values.length - 1; i >= 1; i--) {
    if (String(values[i][0]) === String(id)) sh.deleteRow(i + 1);
  }
  SpreadsheetApp.flush();
  return true;
}

function clearBookings_() {
  const sh = ss_().getSheetByName(BOOKINGS_SHEET);
  const last = sh.getLastRow();
  if (last > 1) sh.deleteRows(2, last - 1);
  SpreadsheetApp.flush();
  return true;
}

function upsertRoom_(room) {
  if (!room || !room.id) throw new Error('Missing room');
  const sh = ss_().getSheetByName(ROOMS_SHEET);
  const values = sh.getDataRange().getValues();
  const row = [
    String(room.id),
    String(room.name || room.id),
    String(room.type || 'single'),
    Number(room.stations || 1),
    String(room.password || ''),
    room.active !== false
  ];
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(room.id)) {
      sh.getRange(i + 1, 1, 1, row.length).setValues([row]);
      SpreadsheetApp.flush();
      return room;
    }
  }
  sh.appendRow(row);
  SpreadsheetApp.flush();
  return room;
}

function deleteRoom_(roomId) {
  if (!roomId) throw new Error('Missing roomId');
  const sh = ss_().getSheetByName(ROOMS_SHEET);
  const values = sh.getDataRange().getValues();
  for (let i = values.length - 1; i >= 1; i--) {
    if (String(values[i][0]) === String(roomId)) sh.deleteRow(i + 1);
  }
  SpreadsheetApp.flush();
  return true;
}

/* ================= קוד אישי לשיבוץ ================= */

function normCode_(c) { return String(c || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); }
function normName_(s) { return String(s || '').trim().replace(/\s+/g, ' '); }

/** סוד שרת (נוצר אוטומטית בפעם הראשונה) — כך ה-hash לא ניתן לניחוש גם אם הגיליון דולף. */
function secret_() {
  const props = PropertiesService.getScriptProperties();
  let s = props.getProperty('CODE_SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('CODE_SECRET', s); }
  return s;
}
function codeHash_(code) { return sha256Hex_(secret_() + '|' + normCode_(code)); }

/** שיבוצים שנוצרו בגרסה הקודמת של האתר: טביעת הקוד מוצמדת למזהה ("~" + 24 תווי hex). */
function legacyVerifier_(id) {
  const m = String(id || '').match(/~([0-9a-f]{24})$/);
  return m ? m[1] : '';
}

/** PBKDF2-HMAC-SHA256 (60,000 סבבים, 8 בתים) — תואם לגרסת הדפדפן הקודמת. */
function pbkdf2Hex8_(password, salt, iterations) {
  const pw = Utilities.newBlob(password).getBytes();
  let u = Utilities.computeHmacSha256Signature(Utilities.newBlob(salt).getBytes().concat([0, 0, 0, 1]), pw);
  const t = u.slice(0, 8);
  for (let i = 1; i < iterations; i++) {
    u = Utilities.computeHmacSha256Signature(u, pw);
    for (let j = 0; j < 8; j++) t[j] ^= u[j];
  }
  return t.map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}

/** בודק שהמבקש/ת רשאי/ת לשנות את השיבוץ. מחזיר את השורה, או זורק שגיאה. */
function verifyOwner_(id, code, teacherName, admin) {
  const found = findBookingRow_(id);
  if (!found) throw new Error('השיבוץ לא נמצא — ייתכן שכבר שונה או בוטל');
  if (admin) return found;

  const cache = CacheService.getScriptCache();
  const key = 'own_' + sha256Hex_(String(id)).slice(0, 32);
  const tries = Number(cache.get(key) || 0);
  if (tries >= OWNER_MAX_TRIES) throw new Error('יותר מדי ניסיונות שגויים. נסו שוב בעוד 15 דקות או פנו למנהל/ת.');

  const stored = String(found.values[9] || '');
  const legacy = legacyVerifier_(found.values[0]);
  let ok, err;
  if (stored) { ok = stored === codeHash_(code); err = 'הקוד שגוי'; }
  else if (legacy) { ok = normCode_(code).length > 0 && pbkdf2Hex8_(normCode_(code), legacy.slice(0, 8), 60000) === legacy.slice(8); err = 'הקוד שגוי'; }
  else { ok = normName_(teacherName) !== '' && normName_(teacherName) === normName_(found.values[2]); err = 'השם אינו תואם בדיוק לשם שבשיבוץ'; }

  if (!ok) { cache.put(key, String(tries + 1), OWNER_LOCK_SEC); throw new Error(err); }
  cache.remove(key);
  return found;
}

/* ================= כניסת מנהלים בקוד במייל ================= */

function handleAdminOtp_(body) {
  if (!body || !body.action) return null;
  switch (body.action) {
    case 'requestAdminCode': return json_(requestAdminCode_(body.email));
    case 'verifyAdminCode':  return json_(verifyAdminCode_(body.email, body.code));
    case 'adminLogout':
      if (body.adminToken) CacheService.getScriptCache().remove('sess_' + body.adminToken);
      return json_({ ok: true });
    case 'login':
      return json_({ ok: false, error: 'הכניסה בסיסמה בוטלה. יש להיכנס עם קוד שנשלח למייל.' });
    case 'changePassword':
      return json_({ ok: false, error: 'אין יותר סיסמת ניהול.' });
  }
  return null;
}

function isAdminRequest_(body) {
  const t = body && body.adminToken;
  return !!(t && CacheService.getScriptCache().get('sess_' + t));
}

function adminEmails_() {
  return String(PropertiesService.getScriptProperties().getProperty('ADMIN_EMAILS') || '')
    .split(/[,;\s]+/).map(function (s) { return s.trim().toLowerCase(); }).filter(String);
}

function randomDigits_(n) {
  let out = '';
  while (out.length < n) {
    const hex = Utilities.getUuid().replace(/-/g, '');
    for (let i = 0; i + 1 < hex.length && out.length < n; i += 2) {
      const v = parseInt(hex.substr(i, 2), 16);
      if (v < 250) out += String(v % 10);
    }
  }
  return out;
}

function requestAdminCode_(email) {
  email = String(email || '').trim().toLowerCase();
  const cache = CacheService.getScriptCache();
  if (adminEmails_().indexOf(email) === -1) return { ok: true };   // אותה תשובה לכל כתובת
  if (cache.get('otp_wait_' + email)) return { ok: true };

  const code = randomDigits_(6);
  cache.put('otp_' + email, JSON.stringify({ h: sha256Hex_(code + '|' + email), tries: 0 }), OTP_TTL_SEC);
  cache.put('otp_wait_' + email, '1', OTP_RESEND_SEC);
  MailApp.sendEmail({
    to: email,
    subject: 'קוד כניסה למערכת שיבוץ החדרים: ' + code,
    body: 'קוד הכניסה שלך למערכת הניהול: ' + code + '\nהקוד בתוקף ל-10 דקות.\nאם לא ביקשת קוד — אפשר להתעלם מהמייל.',
    htmlBody:
      '<div dir="rtl" style="font-family:Arial,sans-serif;font-size:15px">' +
      '<p>קוד הכניסה שלך למערכת הניהול של שיבוץ החדרים:</p>' +
      '<p style="font-size:30px;font-weight:bold;letter-spacing:6px;direction:ltr;text-align:right">' + code + '</p>' +
      '<p>הקוד בתוקף ל-10 דקות.</p>' +
      '<p style="color:#777">אם לא ביקשת קוד — אפשר להתעלם מהמייל.</p></div>',
    name: 'מערכת שיבוץ חדרים'
  });
  return { ok: true };
}

function verifyAdminCode_(email, code) {
  email = String(email || '').trim().toLowerCase();
  code = String(code || '').replace(/\D/g, '');
  const cache = CacheService.getScriptCache();
  const key = 'otp_' + email;
  const raw = cache.get(key);
  if (!raw) return { ok: false, error: 'הקוד פג תוקף או שלא נשלח. בקשו קוד חדש.' };
  const st = JSON.parse(raw);
  if (st.h !== sha256Hex_(code + '|' + email)) {
    st.tries = (st.tries || 0) + 1;
    if (st.tries >= OTP_MAX_TRIES) {
      cache.remove(key);
      return { ok: false, error: 'יותר מדי ניסיונות שגויים. בקשו קוד חדש.' };
    }
    cache.put(key, JSON.stringify(st), OTP_TTL_SEC);
    return { ok: false, error: 'הקוד שגוי' };
  }
  cache.remove(key);
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  cache.put('sess_' + token, email, SESSION_TTL_SEC);
  return { ok: true, token: token, email: email, expiresIn: SESSION_TTL_SEC };
}

/* ================= עזר ================= */

function sha256Hex_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
