// טבלת שיאים לצוללת בננה – להדביק ב-Google Sheets: Extensions → Apps Script
// כל שחקן (לפי מזהה שהמשחק שומר בטלפון) מופיע בגיליון פעם אחת:
// השם נשמר מהפעם הראשונה, והניקוד מתעדכן רק אם השיא החדש גבוה יותר.
// למחיקת תוצאה מזויפת: פשוט מוחקים את השורה בגיליון.

const SIZE = 5;          // כמה שורות מוצגות בטבלה
const MAX_DEPTH = 2500;  // עומק הקרקעית במשחק
const MAX_SCORE = 200000;

function doGet(e) {
  const p = (e && e.parameter) || {};
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    if (sh.getLastRow() === 0) sh.appendRow(['id', 'name', 'score', 'depth', 'date']);
    const n = sh.getLastRow() - 1;
    const rows = n > 0 ? sh.getRange(2, 1, n, 4).getValues() : [];
    const id = String(p.id || '').slice(0, 40);
    let name = null;

    if (p.action === 'submit' && id) {
      const score = Math.floor(Number(p.score));
      const depth = Math.floor(Number(p.depth));
      // בלי תווים שגוגל שיטס מפרש כנוסחה
      const nm = String(p.name || '').replace(/^[=+\-@\s']+/, '').trim().slice(0, 12);
      if (nm && score > 0 && score <= MAX_SCORE && depth >= 0 && depth <= MAX_DEPTH) {
        const i = rows.findIndex(r => String(r[0]) === id);
        if (i >= 0) {
          name = String(rows[i][1]);                      // השם הראשון נשאר
          if (score > Number(rows[i][2])) {
            sh.getRange(i + 2, 3, 1, 3).setValues([[score, depth, new Date()]]);
            rows[i][2] = score; rows[i][3] = depth;
          }
        } else {
          const row = sh.getLastRow() + 1;
          sh.getRange(row, 1, 1, 2).setNumberFormat('@');   // מזהה ושם תמיד כטקסט
          sh.getRange(row, 1, 1, 5).setValues([[id, nm, score, depth, new Date()]]);
          rows.push([id, nm, score, depth]);
          name = nm;
        }
      }
    } else if (id) {
      const mine = rows.find(r => String(r[0]) === id);
      if (mine) name = String(mine[1]);
    }

    const top = rows
      .filter(r => r[0] !== '' && Number(r[2]) > 0)
      .sort((a, b) => Number(b[2]) - Number(a[2]))
      .slice(0, SIZE)
      .map(r => ({ name: String(r[1]), score: Number(r[2]), depth: Number(r[3]), me: id !== '' && String(r[0]) === id }));

    return ContentService.createTextOutput(JSON.stringify({ top: top, name: name }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}
