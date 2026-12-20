/**
 * 忘卻前夜 喚醒紀錄 — Google 試算表同步
 * 使用方式：貼到這份試算表的「擴充功能 → Apps Script」，改掉下面的密碼後部署成「網頁應用程式」。
 */

// ★ 改成你自己的密碼（網頁設定裡要填一樣的）
const PASSWORD = '請改成你自己的密碼';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const body = JSON.parse(e.postData.contents);
    if (PASSWORD === '請改成你自己的密碼') return out({ ok: false, error: '請先在 Apps Script 裡把密碼改掉，再重新部署' });
    if (body.key !== PASSWORD) return out({ ok: false, error: '同步密碼不對' });

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (body.action === 'save') {
      saveBackup(ss, body.state);
      writeTable(ss, '抽卡場次', body.sessions);
      writeTable(ss, 'SSR明細', body.ssr);
      return out({ ok: true });
    }
    if (body.action === 'load') {
      const sh = ss.getSheetByName('備份');
      if (!sh || sh.getLastRow() < 2) return out({ ok: false, error: '雲端還沒有備份，請先上傳一次' });
      const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
      const time = Utilities.formatDate(new Date(rows[0][0]), 'Asia/Taipei', 'yyyy-MM-dd HH:mm');
      return out({ ok: true, time: time, state: JSON.parse(rows.map(r => r[1]).join('')) });
    }
    return out({ ok: false, error: '不認得的動作' });
  } catch (err) {
    return out({ ok: false, error: '試算表發生錯誤：' + err.message });
  } finally {
    lock.releaseLock();
  }
}

// 完整備份：一格最多放 5 萬字，所以切成很多列存
function saveBackup(ss, state) {
  const sh = ss.getSheetByName('備份') || ss.insertSheet('備份');
  const text = JSON.stringify(state);
  const rows = [];
  for (let i = 0; i < text.length; i += 40000) rows.push([i === 0 ? new Date() : '', text.slice(i, i + 40000)]);
  sh.clearContents();
  sh.getRange(1, 1, 1, 2).setValues([['備份時間', '資料（請不要手動修改）']]);
  sh.getRange(2, 1, rows.length, 2).setValues(rows);
}

// 方便自己看的表格（每次上傳都會整張重寫）
function writeTable(ss, name, rows) {
  if (!rows || !rows.length) return;
  const sh = ss.getSheetByName(name) || ss.insertSheet(name, 0);
  sh.clearContents();
  const w = Math.max.apply(null, rows.map(r => r.length));
  const data = rows.map(r => { const a = r.slice(); while (a.length < w) a.push(''); return a; });
  sh.getRange(1, 1, data.length, w).setValues(data);
  sh.getRange(1, 1, 1, w).setFontWeight('bold');
  sh.setFrozenRows(1);
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
