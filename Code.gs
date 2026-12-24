/** @OnlyCurrentDoc */
// Classic Ski Lines of Alaska: saves ballots to this Sheet and sends the results back to the page.
// Ballot codes never leave the Sheet; the page only gets a scrambled version of them.
const TAB = 'Form Responses 1';

function doGet() { return reply_({ ok: true, rows: rows_() }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const b = JSON.parse(e.postData.contents);
    const clean = (v, n) => String(v == null ? '' : v).slice(0, n).replace(/^(?=[=+\-@])/, "'");
    const row = [clean(b.name, 40), clean(b.top, 1500), clean(b.more, 6000), clean(b.code, 80)];
    if (!row[3] || (!row[1] && !row[2])) return reply_({ ok: false });
    lock.waitLock(20000);
    const sh = SpreadsheetApp.getActive().getSheetByName(TAB);
    if (sh.getLastRow() > 5000) return reply_({ ok: false });
    sh.appendRow([new Date()].concat(row));
    SpreadsheetApp.flush();
    return reply_({ ok: true, rows: rows_() });
  } catch (err) {
    return reply_({ ok: false });
  } finally {
    lock.releaseLock();
  }
}

function rows_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 2, n - 1, 4).getDisplayValues()
    .map((r, i) => ({ key: r[3].trim() ? h53_(r[3].trim()) : 'row' + (i + 2), name: r[0], top: r[1], more: r[2] }))
    .filter(r => r.name || r.top || r.more);
}

function reply_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function h53_(s) {
  let a = 0xdeadbeef, b = 0x41c6ce57;
  for (let i = 0; i < s.length; i++) { const c = s.charCodeAt(i); a = Math.imul(a ^ c, 2654435761); b = Math.imul(b ^ c, 1597334677); }
  a = Math.imul(a ^ (a >>> 16), 2246822507) ^ Math.imul(b ^ (b >>> 13), 3266489909);
  b = Math.imul(b ^ (b >>> 16), 2246822507) ^ Math.imul(a ^ (a >>> 13), 3266489909);
  return (4294967296 * (2097151 & b) + (a >>> 0)).toString(16);
}
