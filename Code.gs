// ▼ 必ず自分たちだけの合言葉に変えてください（変えるまでアプリは開けません）
const PASSWORD = 'ここを変える';

// 保存先スプレッドシートのID（URLの /d/ と /edit の間）。
// 「拡張機能」→「Apps Script」から開いた場合は空のままで大丈夫です
const SPREADSHEET_ID = '';
// ▼ 管理者（相場勇樹）だけの合言葉。上の合言葉とは別のものにする
// この合言葉で開いた人だけが、予定の削除とメンバーの管理をできる
const ADMIN_PASSWORD = '管理者の合言葉';
const SHEET_NAME = '予定';
const FIELDS = ['id', 'date', 'site', 'start', 'end', 'helper', 'memo', 'author', 'weather', 'work', 'material', 'updated'];
const HEADERS = ['ID', '日付', '現場名', '開始', '終了', '応援', '備考', '担当', '天気', '作業内容', '材料・道具', '更新番号'];

// アプリからの通信の入り口。下の4つの操作だけを受け付ける（どれも合言葉が必要）
function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    const api = { apiList: apiList, apiSave: apiSave, apiRemove: apiRemove, apiMember: apiMember };
    if (!Object.prototype.hasOwnProperty.call(api, req.fn)) throw new Error('INVALID');
    const result = api[req.fn].apply(null, req.args);
    out = { ok: true, result: result === undefined ? null : result };
  } catch (err) {
    out = { ok: false, error: String(err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function apiList(pass) {
  check_(pass);
  return { entries: rows_(sheet_()), members: members_(memberSheet_()), admin: isAdmin_(pass) };
}

// メンバーの登録・色の変更。color が空なら削除
function apiMember(pass, name, color) {
  admin_(pass);
  name = String(name || '').trim().slice(0, 20);
  color = String(color || '');
  if (!name || (color && !/^#[0-9a-f]{6}$/i.test(color))) throw new Error('INVALID');
  return locked_(function () {
    const sheet = memberSheet_();
    const i = members_(sheet).findIndex(function (m) { return m.name === name; });
    if (!color) {
      if (i >= 0) sheet.deleteRow(i + 2);
    } else {
      const row = i < 0 ? sheet.getLastRow() + 1 : i + 2;
      sheet.getRange(row, 1, 1, 2).setValues([["'" + name, "'" + color]]);
    }
    return members_(sheet);
  });
}

function memberSheet_() {
  const book = book_();
  let sheet = book.getSheetByName('メンバー');
  if (!sheet) {
    sheet = book.insertSheet('メンバー');
    sheet.appendRow(['名前', '色']);
  }
  return sheet;
}

function members_(sheet) {
  const last = sheet.getLastRow();
  if (last < 2) return [];
  return sheet.getRange(2, 1, last - 1, 2).getDisplayValues().map(function (r) {
    return { name: r[0], color: r[1] };
  });
}

function apiSave(pass, entry, base) {
  check_(pass);
  const clean = {};
  FIELDS.forEach(function (k) { clean[k] = String(entry[k] || '').slice(0, 2000); });
  if (!/^[a-z0-9]{1,40}$/i.test(clean.id) || !/^\d{4}-\d{2}-\d{2}$/.test(clean.date) ||
      !/^\d{2}:\d{2}$/.test(clean.start) || !/^\d{2}:\d{2}$/.test(clean.end) || !clean.site) {
    throw new Error('INVALID');
  }
  return locked_(function () {
    const sheet = sheet_();
    const list = rows_(sheet);
    const i = list.findIndex(function (e) { return e.id === clean.id; });
    // 開いた後に誰かが更新・削除していたら上書きしない
    if (i < 0 ? base : list[i].updated !== base) throw new Error('CONFLICT');
    clean.updated = String(Date.now());
    const row = i < 0 ? sheet.getLastRow() + 1 : i + 2;
    // 先頭の ' で文字のまま保存する（日付への自動変換や数式の実行を防ぐ）
    sheet.getRange(row, 1, 1, FIELDS.length).setValues([FIELDS.map(function (k) { return "'" + clean[k]; })]);
    return clean;
  });
}

function apiRemove(pass, id, base) {
  admin_(pass);
  locked_(function () {
    const sheet = sheet_();
    const list = rows_(sheet);
    const i = list.findIndex(function (e) { return e.id === id; });
    if (i < 0) return;
    if (list[i].updated !== base) throw new Error('CONFLICT');
    sheet.deleteRow(i + 2);
  });
}

function book_() {
  return SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

function check_(pass) {
  if (PASSWORD === 'ここを変える') throw new Error('SETUP');
  if (normal_(pass) !== normal_(PASSWORD) && !isAdmin_(pass)) throw new Error('AUTH');
}

// 全角・半角や空白の違いは同じとみなす
function normal_(s) {
  return String(s || '').normalize('NFKC').replace(/\s/g, '');
}

function isAdmin_(pass) {
  const admin = normal_(ADMIN_PASSWORD);
  return admin !== '' && admin !== '管理者の合言葉' && admin !== normal_(PASSWORD) && normal_(pass) === admin;
}

function admin_(pass) {
  check_(pass);
  if (!isAdmin_(pass)) throw new Error('FORBIDDEN');
}

function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const result = fn();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

function sheet_() {
  const book = book_();
  let sheet = book.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = book.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
  }
  return sheet;
}

function rows_(sheet) {
  const last = sheet.getLastRow();
  if (last < 2) return [];
  return sheet.getRange(2, 1, last - 1, FIELDS.length).getDisplayValues().map(function (row) {
    const e = {};
    FIELDS.forEach(function (k, i) { e[k] = row[i]; });
    return e;
  });
}
