/**
 * THE EDGE · רישום משתמשים
 * מדביקים את הקוד הזה ב-Apps Script של גיליון Google חדש, ומפרסמים כ-Web app.
 * יוצר לבד שני גיליונות: "משתמשים" (שורה אחת לכל משתמש) ו"כניסות" (שורה לכל כניסה).
 */
const USERS = 'משתמשים';
const VISITS = 'כניסות';
const HEAD = ['מייל','שם','טלפון','ניסיון','סוג מסחר','חברות מימון','איך הגיעה','מאשרת עדכונים','נרשמה','כניסה אחרונה','מספר כניסות','ימים פעילים','יום פעיל אחרון','מכשיר','גרסה','עסקאות ביומן','ימים עם סיכום','מזהה'];

function sh_(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(head); s.setFrozenRows(1); s.setRightToLeft(true); s.getRange(1,1,1,head.length).setFontWeight('bold'); }
  return s;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function findRow_(s, email) {
  const n = s.getLastRow(); if (n < 2) return -1;
  const vals = s.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < vals.length; i++) if (String(vals[i][0]).toLowerCase() === email) return i + 2;
  return -1;
}
function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    const email = String(d.email || '').trim().toLowerCase();
    if (!email || email.indexOf('@') < 1) return out_({ ok: false, err: 'email' });
    const s = sh_(USERS, HEAD), v = sh_(VISITS, ['זמן','מייל','מכשיר','גרסה']);
    const now = new Date(), today = Utilities.formatDate(now, 'Asia/Jerusalem', 'yyyy-MM-dd');
    let r = findRow_(s, email);
    if (r < 0) {
      s.appendRow([email, d.name||'', d.phone||'', d.exp||'', d.kind||'', d.firms||'', d.source||'', d.consent?'כן':'לא', now, now, 1, 1, today, d.device||'', d.ver||'', d.trades||0, d.days||0, d.uid||'']);
      r = s.getLastRow();
    } else {
      const row = s.getRange(r, 1, 1, HEAD.length).getValues()[0];
      if (d.a === 'register') { // update profile fields if sent again
        ['name','phone','exp','kind','firms','source'].forEach(function(k, i){ if (d[k]) row[i+1] = d[k]; });
        if (typeof d.consent === 'boolean') row[7] = d.consent ? 'כן' : 'לא';
      }
      row[9] = now; row[10] = Number(row[10] || 0) + 1;
      const lastDay = row[12] instanceof Date ? Utilities.formatDate(row[12], 'Asia/Jerusalem', 'yyyy-MM-dd') : String(row[12] || '');
      if (lastDay !== today) { row[11] = Number(row[11] || 0) + 1; row[12] = today; }
      if (d.device) row[13] = d.device; if (d.ver) row[14] = d.ver;
      if (d.trades != null) row[15] = d.trades; if (d.days != null) row[16] = d.days;
      s.getRange(r, 1, 1, HEAD.length).setValues([row]);
    }
    v.appendRow([now, email, d.device || '', d.ver || '']);
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, err: String(err) });
  } finally { lock.releaseLock(); }
}
function doGet() { return out_({ ok: true, app: 'THE EDGE' }); }
