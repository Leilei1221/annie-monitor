/**
 * 安妮考核台 雲端備份（Google Apps Script）
 *
 * 放在一份 Google 試算表的「擴充功能 → Apps Script」裡，部署成網頁應用程式。
 * 考核台每考完一場就把成績送過來：
 *   - 試算表：一班一個分頁（例如「305」），一人一列；補考列用紅字，依座號、考試時間排好
 *   - 試算表「中斷明細」分頁：每一次中斷
 *   - 雲端硬碟「CPR考核成績／班級」資料夾：這一場的成績卡（.html，下載後用瀏覽器開，可列印或存 PDF）
 * 同一場重送（例如考完才改座號）會先刪掉舊列再寫入，不會重複。
 *
 * © 2026 蕾蕾老師（花蓮高中）｜CC BY-NC 4.0：可修改分享，須標示原作者，不可商用
 * https://github.com/Leilei1221/annie-monitor
 */

// 改成您自己的密語，並在考核台「指南設定 → 雲端備份」填一樣的。
const TOKEN = '請改成您的密語';

// 成績卡要放的雲端硬碟資料夾名稱（第一次會自動建立在「我的雲端硬碟」）
const ROOT_FOLDER_NAME = 'CPR考核成績';

function doPost(e) {
  let p;
  try { p = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false, error: '資料格式不對' }); }
  if (TOKEN && p.token !== TOKEN) return out({ ok: false, error: '密語不對' });
  if (p.action === 'ping') return out({ ok: true, msg: '連線成功，雲端備份已就緒' });
  if (p.action !== 'session') return out({ ok: false, error: '不認得的動作' });

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.getActive();
    const cls = String(p.cls || '未填班級').replace(/[\[\]\*\?\/\\:]/g, '').slice(0, 90) || '未填班級';
    writeRows(ss, cls, p.sessionId, p.rows || [], true);
    writeRows(ss, '中斷明細', p.sessionId, p.pauses || [], false);
    if (p.html && p.fileName) saveCard(cls, String(p.fileName), String(p.html));
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function writeRows(ss, sheetName, sessionId, rows, isClassSheet) {
  const sh = ss.getSheetByName(sheetName) || ss.insertSheet(sheetName);
  const keys = rows.length ? Object.keys(rows[0]) : [];
  if (sh.getLastRow() === 0) {
    if (!keys.length) return;
    const header = ['場次ID'].concat(keys);
    sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  let header = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  // 新欄位補在最後面
  const missing = keys.filter(k => header.indexOf(k) < 0);
  if (missing.length) {
    sh.getRange(1, header.length + 1, 1, missing.length).setValues([missing]).setFontWeight('bold');
    header = header.concat(missing);
  }
  // 同一場重送：先刪舊列（由下往上刪）
  if (sh.getLastRow() > 1) {
    const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
    for (let i = ids.length - 1; i >= 0; i--) if (ids[i][0] === sessionId) sh.deleteRow(i + 2);
  }
  if (rows.length) {
    const values = rows.map(r => header.map(h => h === '場次ID' ? sessionId : (r[h] === undefined || r[h] === null ? '' : r[h])));
    sh.getRange(sh.getLastRow() + 1, 1, values.length, header.length).setValues(values);
  }
  if (isClassSheet) sortAndMark(sh, header);
}

// 依座號、考試時間排序；每個座號第一次＝正式，之後＝補考1、補考2…，補考整列紅字
function sortAndMark(sh, header) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return;
  const seatCol = header.indexOf('座號') + 1, timeCol = header.indexOf('考試時間') + 1, kindCol = header.indexOf('次別') + 1;
  const range = sh.getRange(2, 1, n, header.length);
  if (seatCol > 0 && timeCol > 0) range.sort([{ column: seatCol, ascending: true }, { column: timeCol, ascending: true }]);
  if (kindCol < 1 || seatCol < 1) return;
  const seats = sh.getRange(2, seatCol, n, 1).getValues();
  const seen = {}, kinds = [], colors = [];
  seats.forEach(r => {
    const k = String(r[0]);
    const i = k === '' ? 0 : (seen[k] = (seen[k] === undefined ? 0 : seen[k] + 1));
    const kind = i === 0 ? '正式' : '補考' + i;
    kinds.push([kind]);
    colors.push(new Array(header.length).fill(i === 0 ? '#000000' : '#d42a2a'));
  });
  sh.getRange(2, kindCol, n, 1).setValues(kinds);
  range.setFontColors(colors);
}

function saveCard(cls, fileName, html) {
  const root = rootFolder();
  const it = root.getFoldersByName(cls);
  const folder = it.hasNext() ? it.next() : root.createFolder(cls);
  const old = folder.getFilesByName(fileName);
  while (old.hasNext()) old.next().setTrashed(true);
  folder.createFile(fileName, html, MimeType.HTML);
}

function rootFolder() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('ROOT_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { /* 被刪了就重建 */ } }
  const f = DriveApp.createFolder(ROOT_FOLDER_NAME);
  props.setProperty('ROOT_FOLDER_ID', f.getId());
  return f;
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// 在編輯器按「執行」選這個函式一次，用來授權雲端硬碟與試算表（第一次部署前做）
function 授權測試() {
  rootFolder();
  SpreadsheetApp.getActive().getName();
}
