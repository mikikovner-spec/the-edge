/**
 * THE EDGE · רישום משתמשים
 * 1. מדביקים את הקוד ב-Apps Script של גיליון Google.
 * 2. מריצים פעם אחת את הפונקציה setup (בוחרים אותה למעלה ולוחצים "הפעלה") ומאשרים הרשאות.
 * 3. פריסה ← פריסה חדשה ← Web app ← Who has access: Anyone.
 */
const SHEET_ID = '1_VJfmEBSbDN3FtCDAAtFavrQUP5SBVrx7dEBtrUo3us';
const SITE = 'https://mikikovner-spec.github.io/the-edge/';
const TRIAL_DAYS = 30;
const INACTIVE_DAYS = 7;
const OWNER = 'mikikovner@gmail.com';
const PILOT_LABEL = 'פיילוט · חינם לכל החיים';
const FEEDBACK = 'הערות והארות';
const FB_HEAD = ['זמן', 'מייל', 'שם', 'סוג', 'הערה', 'מסך', 'מכשיר', 'גרסה', 'טופל?'];
const USERS = 'משתמשים';
const VISITS = 'כניסות';
const HEAD = ['מייל','שם','טלפון','ניסיון','סוג מסחר','חברות מימון','איך הגיעה','מאשר/ת עדכונים','נרשמ/ה','כניסה אחרונה','מספר כניסות','ימים פעילים','יום פעיל אחרון','מכשיר','גרסה','עסקאות ביומן','ימים עם סיכום','מזהה','סוף תקופת ניסיון','סטטוס','מייל ברוכים הבאים'];
const C = {}; HEAD.forEach(function (h, i) { C[h] = i; });

function sh_(name, head) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(head); s.setFrozenRows(1); s.setRightToLeft(true); s.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#1D1A42').setFontColor('#FFFFFF'); }
  return s;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function day_(d) { return Utilities.formatDate(d, 'Asia/Jerusalem', 'yyyy-MM-dd'); }
function findRow_(s, email) {
  const n = s.getLastRow(); if (n < 2) return -1;
  const vals = s.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < vals.length; i++) if (String(vals[i][0]).toLowerCase() === email) return i + 2;
  return -1;
}
function status_(row, now) {
  const last = row[C['כניסה אחרונה']] instanceof Date ? row[C['כניסה אחרונה']] : new Date(row[C['כניסה אחרונה']] || now);
  const idle = Math.floor((now - last) / 86400000);
  if (!(row[C['סוף תקופת ניסיון']] instanceof Date)) return idle >= INACTIVE_DAYS ? 'לא נכנס/ה ' + idle + ' ימים' : 'פיילוט · פעיל/ה';
  const end = row[C['סוף תקופת ניסיון']];
  const left = Math.ceil((end - now) / 86400000);
  if (left < 0) return 'ניסיון הסתיים';
  if (idle >= INACTIVE_DAYS) return 'לא נכנס/ה ' + idle + ' ימים';
  if (left <= 5) return 'ניסיון נגמר בעוד ' + left + ' ימים';
  return 'פעיל/ה';
}
function doPost(e) {
  try { const q = JSON.parse(e.postData.contents || '{}'); if (q.a === 'coach') return coach_(q); } catch (err) {}
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    const email = String(d.email || '').trim().toLowerCase();
    if (d.a === 'news') return news_();
    if (d.a === 'feedback') return feedback_(d, email);
    if (SYNC_ACTIONS.indexOf(d.a) >= 0) return sync_(d, email);
    if (!email || email.indexOf('@') < 1) return out_({ ok: false, err: 'email' });
    const s = sh_(USERS, HEAD), v = sh_(VISITS, ['זמן', 'מייל', 'מכשיר', 'גרסה']);
    const now = new Date(), today = day_(now);
    let r = findRow_(s, email), isNew = false;
    let row;
    if (r < 0) {
      isNew = true;
      row = HEAD.map(function () { return ''; });
      row[C['מייל']] = email; row[C['נרשמ/ה']] = now; row[C['מספר כניסות']] = 1; row[C['ימים פעילים']] = 1; row[C['יום פעיל אחרון']] = today;
      row[C['סוף תקופת ניסיון']] = d.pilot ? PILOT_LABEL : new Date(now.getTime() + TRIAL_DAYS * 86400000);
    } else {
      row = s.getRange(r, 1, 1, HEAD.length).getValues()[0];
      row[C['מספר כניסות']] = Number(row[C['מספר כניסות']] || 0) + 1;
      const lastDay = row[C['יום פעיל אחרון']] instanceof Date ? day_(row[C['יום פעיל אחרון']]) : String(row[C['יום פעיל אחרון']] || '');
      if (lastDay !== today) { row[C['ימים פעילים']] = Number(row[C['ימים פעילים']] || 0) + 1; row[C['יום פעיל אחרון']] = today; }
    }
    if (d.a === 'register' || isNew) {
      if (d.name) row[C['שם']] = d.name; if (d.phone) row[C['טלפון']] = d.phone; if (d.exp) row[C['ניסיון']] = d.exp;
      if (d.kind) row[C['סוג מסחר']] = d.kind; if (d.firms) row[C['חברות מימון']] = d.firms; if (d.source) row[C['איך הגיעה']] = d.source;
      if (typeof d.consent === 'boolean') row[C['מאשר/ת עדכונים']] = d.consent ? 'כן' : 'לא';
      if (d.uid) row[C['מזהה']] = d.uid;
    }
    row[C['כניסה אחרונה']] = now;
    if (d.device) row[C['מכשיר']] = d.device; if (d.ver) row[C['גרסה']] = d.ver;
    if (d.trades != null) row[C['עסקאות ביומן']] = d.trades; if (d.days != null) row[C['ימים עם סיכום']] = d.days;
    row[C['סטטוס']] = status_(row, now);
    if (!row[C['מייל ברוכים הבאים']]) { try { sendWelcome_(email, row[C['שם']]); row[C['מייל ברוכים הבאים']] = now; } catch (err) { row[C['מייל ברוכים הבאים']] = ''; } }
    if (isNew) { s.appendRow(row); r = s.getLastRow(); } else s.getRange(r, 1, 1, HEAD.length).setValues([row]);
    color_(s, r, row[C['סטטוס']]);
    v.appendRow([now, email, d.device || '', d.ver || '']);
    return out_({ ok: true, isNew: isNew });
  } catch (err) {
    return out_({ ok: false, err: String(err) });
  } finally { lock.releaseLock(); }
}
function feedback_(d, email) {
  const f = sh_(FEEDBACK, FB_HEAD), now = new Date();
  f.appendRow([now, email, d.name || '', d.ftype || '', String(d.text || '').slice(0, 3000), d.screen || '', d.device || '', d.ver || '', '']);
  if (String(d.ftype || '').indexOf('באג') >= 0) f.getRange(f.getLastRow(), 1, 1, FB_HEAD.length).setBackground('#ffe0e6');
  try { MailApp.sendEmail({ to: OWNER, subject: 'THE EDGE · ' + (d.ftype || 'הערה') + ' מ' + (d.name || email || 'משתמש/ת'), htmlBody: '<div dir="rtl" style="font-family:Arial">' + '<b>' + (d.ftype || '') + '</b> · ' + (d.name || '') + ' (' + email + ')<br>מסך: ' + (d.screen || '') + '<p style="white-space:pre-wrap">' + String(d.text || '').replace(/</g, '&lt;') + '</p></div>', name: 'THE EDGE' }); } catch (e) {}
  return out_({ ok: true });
}

/* ============ סנכרון בין מכשירים (מוצפן בצד המשתמש/ת) ============ */
// הנתונים מגיעים לכאן כבר מוצפנים בסיסמת היומן של המשתמש/ת. אי אפשר לקרוא אותם כאן.
const SYNC_ACTIONS = ['otp', 'verify', 'pull', 'push'];
const SYNC_FOLDER = 'THE EDGE · סנכרון מוצפן';
function hash_(s) { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s)).replace(/=+$/, ''); }
function folder_() { const it = DriveApp.getFoldersByName(SYNC_FOLDER); return it.hasNext() ? it.next() : DriveApp.createFolder(SYNC_FOLDER); }
function file_(email, create) {
  const name = hash_('edge|' + email).slice(0, 24) + '.edge', f = folder_(), it = f.getFilesByName(name);
  if (it.hasNext()) return it.next();
  return create ? f.createFile(name, '{}', MimeType.PLAIN_TEXT) : null;
}
function readFile_(file) { try { return JSON.parse(file.getBlob().getDataAsString() || '{}'); } catch (e) { return {}; } }
function token_(email, create) {
  const p = PropertiesService.getScriptProperties(), k = 'tok_' + hash_(email).slice(0, 30);
  let t = p.getProperty(k);
  if (!t && create) { t = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''); p.setProperty(k, t); }
  return t;
}
function sync_(d, email) {
  if (!email || email.indexOf('@') < 1) return out_({ ok: false, err: 'email' });
  const cache = CacheService.getScriptCache();
  if (d.a === 'otp') {
    const s = sh_(USERS, HEAD), r = findRow_(s, email);
    if (r < 0) return out_({ ok: false, err: 'notreg' });
    const nk = 'otpn_' + email, n = Number(cache.get(nk) || 0);
    if (n >= 5) return out_({ ok: false, err: 'rate' });
    cache.put(nk, String(n + 1), 1800);
    const code = ('000000' + Math.floor(Math.random() * 1000000)).slice(-6);
    cache.put('otp_' + email, code, 600); cache.remove('otpa_' + email);
    MailApp.sendEmail({ to: email, subject: 'THE EDGE · קוד כניסה: ' + code, name: 'THE EDGE',
      htmlBody: '<div dir="rtl" style="font-family:Arial,sans-serif;font-size:16px;line-height:1.7">הקוד שלך לחיבור המכשיר ל-THE EDGE:<div style="font-size:34px;font-weight:bold;letter-spacing:8px;margin:14px 0;color:#1D1A42">' + code + '</div>הקוד בתוקף ל-10 דקות. לא ביקשת קוד? אפשר להתעלם מהמייל הזה.</div>' });
    return out_({ ok: true });
  }
  if (d.a === 'verify') {
    const ak = 'otpa_' + email, a = Number(cache.get(ak) || 0);
    if (a >= 5) return out_({ ok: false, err: 'tries' });
    const code = cache.get('otp_' + email);
    if (!code || String(d.code || '').trim() !== code) { cache.put(ak, String(a + 1), 600); return out_({ ok: false, err: code ? 'code' : 'expired' }); }
    cache.remove('otp_' + email); cache.remove(ak);
    const s = sh_(USERS, HEAD), r = findRow_(s, email);
    const name = r > 0 ? s.getRange(r, C['שם'] + 1).getValue() : '';
    const f = file_(email, false), cur = f ? readFile_(f) : {};
    return out_({ ok: true, token: token_(email, true), hasData: !!cur.blob, ts: cur.ts || 0, name: name });
  }
  const tok = token_(email, false);
  if (!tok || d.token !== tok) return out_({ ok: false, err: 'auth' });
  if (d.a === 'pull') {
    const f = file_(email, false); if (!f) return out_({ ok: true, ts: 0 });
    const cur = readFile_(f);
    if (d.since && Number(d.since) === Number(cur.ts)) return out_({ ok: true, ts: cur.ts, same: true });
    return out_({ ok: true, ts: cur.ts || 0, blob: cur.blob || '' });
  }
  if (d.a === 'push') {
    if (!d.blob || String(d.blob).length > 40000000) return out_({ ok: false, err: 'size' });
    const f = file_(email, true), cur = readFile_(f);
    if (!d.force && cur.ts && Number(d.base) !== Number(cur.ts)) return out_({ ok: false, conflict: true, ts: cur.ts, blob: cur.blob });
    const ts = Math.max(Date.now(), Number(cur.ts || 0) + 1);
    f.setContent(JSON.stringify({ ts: ts, dev: d.device || '', blob: d.blob }));
    return out_({ ok: true, ts: ts });
  }
  return out_({ ok: false, err: 'action' });
}

/* ============ חדשות כלכליות (פרוקסי ללוח של ForexFactory, מטמון חצי שעה) ============ */
function news_() {
  const c = CacheService.getScriptCache(), hit = c.get('news_v1');
  if (hit) return out_(JSON.parse(hit));
  let items = [];
  ['thisweek', 'nextweek'].forEach(function (w) {
    try { const r = UrlFetchApp.fetch('https://nfs.faireconomy.media/ff_calendar_' + w + '.json', { muteHttpExceptions: true });
      if (r.getResponseCode() === 200) items = items.concat(JSON.parse(r.getContentText())); } catch (e) {}
  });
  items = items.filter(function (x) { return x.impact === 'High' || x.impact === 'Medium'; });
  const res = { ok: true, at: Date.now(), items: items };
  try { c.put('news_v1', JSON.stringify(res), 1800); } catch (e) {}
  return out_(res);
}
function doGet() { return out_({ ok: true, app: 'THE EDGE' }); }

function color_(s, r, st) {
  const bg = st.indexOf('לא נכנס') === 0 ? '#ffe0e6' : st.indexOf('ניסיון נגמר') === 0 ? '#fff3d6' : st === 'ניסיון הסתיים' ? '#eeeeee' : '#e3f7f3';
  s.getRange(r, 1, 1, HEAD.length).setBackground(bg);
}
/** רץ כל בוקר: מעדכן סטטוס לכל המשתמשים וצובע מי שלא נכנס/ה 7 ימים */
function dailyCheck() {
  const s = sh_(USERS, HEAD), n = s.getLastRow(); if (n < 2) return;
  const now = new Date(), data = s.getRange(2, 1, n - 1, HEAD.length).getValues();
  data.forEach(function (row, i) { row[C['סטטוס']] = status_(row, now); s.getRange(i + 2, C['סטטוס'] + 1).setValue(row[C['סטטוס']]); color_(s, i + 2, row[C['סטטוס']]); });
}
/** מריצים פעם אחת: יוצר את הגיליונות ואת הבדיקה היומית */
function setup() {
  sh_(USERS, HEAD); sh_(VISITS, ['זמן', 'מייל', 'מכשיר', 'גרסה']); sh_(FEEDBACK, FB_HEAD); folder_();
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'dailyCheck') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('dailyCheck').timeBased().atHour(8).everyDays(1).inTimezone('Asia/Jerusalem').create();
  MailApp.getRemainingDailyQuota();
}
function sendWelcome_(email, name) {
  const first = String(name || '').split(' ')[0] || '';
  const html = '<div dir="rtl" style="font-family:Arial,sans-serif;background:#141230;color:#F2F2F7;padding:28px;border-radius:18px;max-width:560px;margin:auto">'
    + '<div style="color:#FFC24A;font-weight:bold">היתרון שלך על השוק. עכשיו בידיים שלך.</div>'
    + '<h1 style="font-size:26px;margin:10px 0">' + (first ? first + ', ' : '') + 'ברוכים הבאים ל־THE EDGE</h1>'
    + '<p style="color:#c9c9d8;line-height:1.7">נרשמת לפיילוט של THE EDGE: המערכת ששומרת עליך מעצמך, מודדת כל עסקה ואומרת לך מתי בדיוק הזמן לגדול. כמשתתף/ת בפיילוט יש לך גישה מלאה, בחינם, לכל החיים, בתמורה לשיתוף פעולה מלא. מטרת הפיילוט: לשדרג את המערכת ולמצוא באגים, ביחד.</p>'
    + '<p style="line-height:1.7"><b>איך מתחילים:</b><br>1. בונים תכנית (כ־10 דקות)<br>2. מוסיפים תיק, ובנוסטרו בוחרים חברת מימון<br>3. בכל יום מסחר: פותחים סשן, ובבוקר 3 דקות בלשונית "מנטליות"</p>'
    + '<p style="margin:22px 0"><a href="' + SITE + '" style="background:#FFC24A;color:#141230;padding:13px 20px;border-radius:12px;text-decoration:none;font-weight:bold">כניסה למערכת</a></p>'
    + '<p style="line-height:1.9"><a href="' + SITE + 'welcome/" style="color:#5ED3C3">הקונספט של הפיילוט ומדיניות הפרטיות</a><br><a href="' + SITE + 'landing/" style="color:#5ED3C3">ההסבר המלא על המערכת</a></p>'
    + '<p style="color:#a9a9c0;font-size:13px;line-height:1.6">יש הערה, באג או תובנה? לוחצים על כפתור 💬 הערות בכל מסך במערכת, או פשוט עונים למייל הזה.<br>הפרטים שלך נשמרים אצלנו בלבד ולא מועברים לאף אחד. תוכן היומן שלך נשאר רק במכשיר שלך. כדי להסיר את הפרטים או להפסיק לקבל מיילים, עונים למייל ומבקשים.</p>'
    + '<p style="color:#8A8AA0;font-size:12px">THE EDGE · לכולם יש אסטרטגיה. למעטים יש סיסטם.</p></div>';
  MailApp.sendEmail({ to: email, subject: 'ברוכים הבאים ל־THE EDGE · מתחילים את הפיילוט', htmlBody: html, name: 'THE EDGE' });
}


/* ============ AI rules coach (proxy to Claude API) ============
   One-time setup: Project Settings → Script Properties → add ANTHROPIC_KEY = your key.
   Without the key the app falls back to the guided (no-AI) coach. */
const COACH_MODEL = 'claude-sonnet-5-5';
const COACH_DAILY = 40; // calls per user per day
function coach_(d) {
  const key = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_KEY');
  if (!key) return out_({ ok: false, err: 'nokey' });
  const prompt = String(d.prompt || '').slice(0, 24000);
  if (prompt.length < 20) return out_({ ok: false, err: 'empty' });
  const who = String(d.uid || d.email || 'anon').slice(0, 80);
  const c = CacheService.getScriptCache(), ck = 'coach|' + who + '|' + day_(new Date());
  const used = Number(c.get(ck) || 0);
  if (used >= COACH_DAILY) return out_({ ok: false, err: 'limit' });
  c.put(ck, String(used + 1), 6 * 3600);
  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({ model: COACH_MODEL, max_tokens: 1800,
      system: 'You return a single valid JSON object and nothing else. No markdown fences.',
      messages: [{ role: 'user', content: prompt }] })
  });
  if (res.getResponseCode() !== 200) return out_({ ok: false, err: 'api', code: res.getResponseCode() });
  const j = JSON.parse(res.getContentText());
  const txt = (j.content || []).map(function (b) { return b.text || ''; }).join('');
  const a = txt.indexOf('{'), b = txt.lastIndexOf('}');
  try { return out_({ ok: true, data: JSON.parse(txt.slice(a, b + 1)) }); }
  catch (err) { return out_({ ok: false, err: 'parse' }); }
}
