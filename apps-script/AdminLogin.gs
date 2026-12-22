/**
 * כניסת מנהלים בקוד חד-פעמי במייל — מערכת שיבוץ חדרים
 * Admin login with a one-time code sent by email.
 *
 * התקנה (פעם אחת):
 * 1. בפרויקט ה-Apps Script של הגיליון: ➕ ליד "Files" → Script → שם: AdminLogin → להדביק את כל הקובץ הזה.
 * 2. Project Settings (⚙️) → Script Properties → Add script property:
 *      Property: ADMIN_EMAILS
 *      Value:    כתובות המנהלים, מופרדות בפסיק. לדוגמה: a@mail.huji.ac.il,b@mail.huji.ac.il
 * 3. בקובץ הראשי, בתוך doPost — מיד אחרי השורה שקוראת את גוף הבקשה (JSON.parse(...)):
 *      const otp = handleAdminOtp_(body); if (otp) return otp;
 *    (אם המשתנה נקרא אחרת מ-body, להחליף בשם שלו.)
 * 4. בקובץ הראשי, בכל מקום שבו נבדקת סיסמת הניהול (השוואה ל-adminPass),
 *    להחליף את הבדיקה ב:  isAdminRequest_(body)
 * 5. Deploy → Manage deployments → ✏️ עריכה של הפריסה הקיימת → Version: New version → Deploy.
 *    (כך הכתובת נשארת זהה.) בפעם הראשונה Google תבקש אישור לשליחת מיילים — לאשר.
 */

const OTP_TTL_SEC = 600;          // תוקף קוד: 10 דקות
const OTP_RESEND_SEC = 60;        // אפשר לבקש קוד חדש פעם בדקה
const OTP_MAX_TRIES = 5;          // ניסיונות שגויים לפני פסילת הקוד
const SESSION_TTL_SEC = 6 * 3600; // חיבור מנהל תקף 6 שעות (המקסימום של CacheService)

/** מטפל בפעולות הכניסה. מחזיר תשובה, או null אם זו לא פעולת כניסה. */
function handleAdminOtp_(body) {
  if (!body || !body.action) return null;
  switch (body.action) {
    case 'requestAdminCode': return otpJson_(requestAdminCode_(body.email));
    case 'verifyAdminCode':  return otpJson_(verifyAdminCode_(body.email, body.code));
    case 'adminLogout':
      if (body.adminToken) CacheService.getScriptCache().remove('sess_' + body.adminToken);
      return otpJson_({ ok: true });
    case 'login': // כניסה בסיסמה בוטלה
      return otpJson_({ ok: false, error: 'הכניסה בסיסמה בוטלה. יש להיכנס עם קוד שנשלח למייל.' });
    case 'changePassword':
      return otpJson_({ ok: false, error: 'אין יותר סיסמת ניהול.' });
  }
  return null;
}

/** האם הבקשה הגיעה ממנהל/ת מחובר/ת. */
function isAdminRequest_(body) {
  const t = body && body.adminToken;
  return !!(t && CacheService.getScriptCache().get('sess_' + t));
}

function adminEmails_() {
  return String(PropertiesService.getScriptProperties().getProperty('ADMIN_EMAILS') || '')
    .split(/[,;\s]+/).map(function (s) { return s.trim().toLowerCase(); }).filter(String);
}

function sha256Hex_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}

function randomDigits_(n) {
  // מקור אקראיות: UUID (אקראי קריפטוגרפית) — ממירים לספרות
  let out = '';
  while (out.length < n) {
    const hex = Utilities.getUuid().replace(/-/g, '');
    for (let i = 0; i + 1 < hex.length && out.length < n; i += 2) {
      const v = parseInt(hex.substr(i, 2), 16);
      if (v < 250) out += String(v % 10); // בלי הטיה
    }
  }
  return out;
}

function requestAdminCode_(email) {
  email = String(email || '').trim().toLowerCase();
  const cache = CacheService.getScriptCache();
  // תמיד אותה תשובה — כדי לא לחשוף אילו כתובות מורשות
  if (adminEmails_().indexOf(email) === -1) return { ok: true };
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
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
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
  } finally {
    lock.releaseLock();
  }
}

function otpJson_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
