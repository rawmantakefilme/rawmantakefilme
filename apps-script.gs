// Paste into Google Sheet > Extensions > Apps Script
const ADMIN_EMAIL = 'rawmantakefilme@gmail.com';
const SECRET = 'raw@man99';   // admin password (stays private in your Google account)
const HEAD = ['Received','Name','Phone','Event','Service','Date','Venue','Notes','Status'];

function sh_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName('Bookings');
  if (!s) { s = ss.insertSheet('Bookings'); s.appendRow(HEAD); }
  return s;
}
function clean_(v) {
  v = String(v || '').slice(0, 1000);
  return /^[=+\-@]/.test(v) ? "'" + v : v;   // stop formula injection
}
function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  sh_().appendRow([new Date(), clean_(d.name), clean_(d.phone), clean_(d.event),
    clean_(d.service), clean_(d.date), clean_(d.venue), clean_(d.notes), 'New']);
  return ContentService.createTextOutput('ok');
}
function doGet(e) {
  const p = e.parameter, out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
  if (p.key !== SECRET || String(p.email).toLowerCase() !== ADMIN_EMAIL) return out({error: 'unauthorized'});
  const s = sh_();
  if (p.action === 'status') {
    const r = Number(p.row);
    if (r >= 2 && r <= s.getLastRow()) s.getRange(r, 9).setValue(clean_(p.value));
    return out({ok: true});
  }
  const v = s.getDataRange().getValues().slice(1);
  return out({rows: v.map((r, i) => ({row: i + 2, received: r[0], name: r[1], phone: r[2], event: r[3],
    service: r[4], date: String(r[5]), venue: r[6], notes: r[7], status: r[8] || 'New'})).reverse()});
}
