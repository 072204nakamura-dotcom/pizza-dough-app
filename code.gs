// ============================================================
// パン生地育成アプリ バックエンド (Google Apps Script)
// ============================================================
// ▼▼▼ 保存先（設定済み・変更不要） ▼▼▼
const SPREADSHEET_ID = '1iIrtbU5ykB8x1qiEzZAOZqLsjsyTJ-m3Q52bPFVjPOA'; // 生地育成データ
const DRIVE_FOLDER_ID = '1JqGAMuKR6SOIgvuq4hyr0WS52FYBxOvt'; // 生地写真フォルダ
// ▲▲▲ ここまで ▲▲▲

// ▼▼▼ SwitchBotの鍵 ▼▼▼
// 鍵は「プロジェクトの設定 → スクリプト プロパティ」に
//   SWITCHBOT_TOKEN / SWITCHBOT_SECRET という名前で登録してください。
// そこに入れておけば、このコードを貼り替えても鍵は消えません。
// （下の2行に直接貼っても動きますが、貼り替えのたびに消えます）
const SWITCHBOT_TOKEN = '';
const SWITCHBOT_SECRET = '';
const SENSOR_DEVICES = {
  'ビガ置き場': 'D9642EC23AF6',   // 発酵置き場（SwitchBot側の名前はそのまま）
  '番重ラック': 'F3495E738E39',
  '冷蔵庫': 'EB6B0306594E'
};
// ▲▲▲ ここまで ▲▲▲

function sbToken_() {
  return PropertiesService.getScriptProperties().getProperty('SWITCHBOT_TOKEN') || SWITCHBOT_TOKEN;
}
function sbSecret_() {
  return PropertiesService.getScriptProperties().getProperty('SWITCHBOT_SECRET') || SWITCHBOT_SECRET;
}

// 【設定用】上の2行に鍵を貼ってこれを1回実行すると、鍵がプロジェクトに保存されます
function saveSwitchBotKeys() {
  if (!SWITCHBOT_TOKEN || !SWITCHBOT_SECRET) {
    Logger.log('先に上の SWITCHBOT_TOKEN と SWITCHBOT_SECRET に鍵を貼ってから実行してください');
    return;
  }
  PropertiesService.getScriptProperties().setProperties({
    SWITCHBOT_TOKEN: SWITCHBOT_TOKEN,
    SWITCHBOT_SECRET: SWITCHBOT_SECRET
  });
  Logger.log('鍵を保存しました。コード上の2行は空に戻して構いません。');
}

const SHEET_NAME = '記録';

// 列の定義：[シートの見出し, アプリ側の名前, 種類]
// 並び順は変えないこと（既にあるデータとずれます）。足すときは一番下に追加。
const COLUMNS = [
  ['保存日時', '_saved', 'date'],
  ['記録日時', 'recordedAt', 'text'],
  ['バッチID', 'batchId', 'text'],
  ['バッチ名', 'batchName', 'text'],
  ['工程', 'stage', 'text'],
  ['粉温', 'flourTemp', 'num'],
  ['室温', 'roomTemp', 'num'],
  ['水温', 'waterTemp', 'num'],
  ['捏ね上げ温度', 'doughTemp', 'num'],
  ['生イーストg', 'yeast', 'num'],
  ['玉数', 'balls', 'num'],
  ['発酵具合(1-5)', 'ferment', 'num'],
  ['仕上がり評価(1-5)', 'quality', 'num'],
  ['メモ', 'memo', 'text'],
  ['写真ID', 'photoId', 'photo'],
  ['担当者', 'staff', 'text'],
  ['サイズmm', 'sizes', 'text'],
  ['ピッツァ用粉g', 'flourPizza', 'num'],
  ['ゆめちからg', 'flourYume', 'num'],
  ['水ml', 'water', 'num'],
  ['塩g', 'salt', 'num'],
  ['米麹g', 'koji', 'num'],
  ['総生地量g', 'doughWeight', 'num'],
  ['玉重量g', 'ballWeight', 'num'],
  ['窯上火℃', 'ovenTop', 'num'],
  ['窯下火℃', 'ovenBottom', 'num'],
  ['焼成時間秒', 'bakeSec', 'num'],
  ['オリーブオイルg', 'oil', 'num'],
  ['分割日目', 'dayNo', 'num'],
  // ここから下がパン生地アプリで追加した列
  ['パンの種類', 'breadType', 'text'],
  ['製法', 'method', 'text'],
  ['粉g', 'flourStrong', 'num'],
  ['全粒粉g', 'flourSub', 'num'],
  ['牛乳ml', 'milk', 'num'],
  ['砂糖g', 'sugar', 'num'],
  ['バターg', 'butter', 'num'],
  ['卵g', 'egg', 'num'],
  ['モルトg', 'malt', 'num'],
  ['分割重量g', 'pieceWeight', 'num'],
  ['個数', 'pieces', 'num'],
  ['ベンチ分', 'benchMin', 'num'],
  ['発酵時間分', 'riseMin', 'num'],
  ['湿度%', 'humidity', 'num'],
  ['庫内温度℃', 'ovenTemp', 'num'],
  ['スチーム秒', 'steamSec', 'num'],
  ['焼成分', 'bakeMin', 'num']
];
const HEADERS = COLUMNS.map(function (c) { return c[0]; });

// シートを取得（無ければ作成してヘッダー行を入れる）
function getSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    return sheet;
  }
  // 列が増えたときは見出しを自動で足す（データはそのまま）
  if (sheet.getLastColumn() < HEADERS.length) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  }
  return sheet;
}

// 読み込み（GET）：全記録をJSONで返す
function doGet(e) {
  // 温度ログのリクエスト（生地が過ごした温度の集計用）
  if (e && e.parameter && e.parameter.action === 'templog') {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, log: getTempLog_(e.parameter.from, e.parameter.to) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  // 温度だけ欲しいリクエスト（記録フォームの自動入力用）
  if (e && e.parameter && e.parameter.action === 'temps') {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, temps: getSensorTemps_() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  const sheet = getSheet_();
  const values = sheet.getDataRange().getValues();
  const records = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    const rec = { row: i + 1 };
    for (let c = 0; c < COLUMNS.length; c++) {
      const key = COLUMNS[c][1];
      const v = (c < r.length && r[c] != null) ? r[c] : '';
      rec[key] = (COLUMNS[c][2] === 'num') ? v : String(v);
    }
    rec.savedAt = rec._saved;
    records.push(rec);
  }
  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, records: records }))
    .setMimeType(ContentService.MimeType.JSON);
}

// 保存（POST）：1件の記録を追加。写真があればDriveに保存
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);

    // 記録を直す
    if (data.action === 'update_record') {
      return ContentService
        .createTextOutput(JSON.stringify(updateRecord_(data)))
        .setMimeType(ContentService.MimeType.JSON);
    }
    // 記録を消す
    if (data.action === 'delete_record') {
      return ContentService
        .createTextOutput(JSON.stringify(deleteRecord_(data.row)))
        .setMimeType(ContentService.MimeType.JSON);
    }

    let photoId = '';
    if (data.photoBase64) {
      photoId = savePhoto_(data.photoBase64);
    }
    const sheet = getSheet_();
    sheet.appendRow(buildRow_(data, photoId, new Date()));
    SpreadsheetApp.flush();
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// 数値ならそのまま、空なら空文字を返す
function numOrBlank_(v) {
  if (v === undefined || v === null || v === '') return '';
  return Number(v);
}

// 写真をDriveフォルダに保存して、誰でも閲覧できる状態にする
function savePhoto_(dataUrl) {
  const parts = dataUrl.split(',');
  const mimeMatch = parts[0].match(/data:(.*?);/);
  const mime = mimeMatch ? mimeMatch[1] : 'image/jpeg';
  const bytes = Utilities.base64Decode(parts[1]);
  const ext = (mime === 'image/png') ? 'png' : 'jpg';
  const name = 'pizza_' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd_HHmmss') + '.' + ext;
  const blob = Utilities.newBlob(bytes, mime, name);
  const folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getId();
}


// ============================================================
// SwitchBot連携（温湿度計の現在値を取得）
// ============================================================

// SwitchBot API v1.1 の認証ヘッダーを作る
function switchbotHeaders_() {
  const t = Date.now().toString();
  const nonce = Utilities.getUuid();
  const data = sbToken_() + t + nonce;
  const sign = Utilities.base64Encode(
    Utilities.computeHmacSha256Signature(data, sbSecret_())
  );
  return {
    'Authorization': sbToken_(),
    'sign': sign,
    't': t,
    'nonce': nonce,
    'Content-Type': 'application/json'
  };
}

// 登録した全センサーの現在温度・湿度を取得（90秒キャッシュ）
function getSensorTemps_(noCache) {
  const cache = CacheService.getScriptCache();
  const cached = noCache ? null : cache.get('sensorTemps');
  if (cached) return JSON.parse(cached);
  const temps = {};
  if (!sbToken_() || !sbSecret_()) return temps;
  for (const name in SENSOR_DEVICES) {
    const id = SENSOR_DEVICES[name];
    if (!id || id.indexOf('ここに') === 0) continue;
    try {
      const res = UrlFetchApp.fetch(
        'https://api.switch-bot.com/v1.1/devices/' + id + '/status',
        { headers: switchbotHeaders_(), muteHttpExceptions: true }
      );
      const json = JSON.parse(res.getContentText());
      if (json.statusCode === 100 && json.body) {
        const b = json.body;
        // 温度・湿度・電池が全部0のときは「ハブが温湿度計の電波を受け取れていない」状態。
        // 本当の0℃ではないので、記録にも画面にも出さない
        const dead = (b.temperature === 0 && b.humidity === 0 && b.battery === 0);
        if (!dead) temps[name] = { temp: b.temperature, humidity: b.humidity };
      }
    } catch (err) {}
  }
  cache.put('sensorTemps', JSON.stringify(temps), 90);
  return temps;
}

// 【設定用】デバイスID確認：エディタでこの関数を選んで「実行」→ログにID一覧が出る
function listSwitchBotDevices() {
  const res = UrlFetchApp.fetch(
    'https://api.switch-bot.com/v1.1/devices',
    { headers: switchbotHeaders_(), muteHttpExceptions: true }
  );
  Logger.log(res.getContentText());
}

// 【点検用】センサーの生の応答を見る：この関数を選んで「実行」→ログに出る
// temperature・humidity・battery が全部0なら、ハブが温湿度計の電波を受け取れていない
function checkSensorStatus() {
  for (const name in SENSOR_DEVICES) {
    const res = UrlFetchApp.fetch(
      'https://api.switch-bot.com/v1.1/devices/' + SENSOR_DEVICES[name] + '/status',
      { headers: switchbotHeaders_(), muteHttpExceptions: true }
    );
    Logger.log(name + ' -> ' + res.getContentText());
  }
}


// ============================================================
// 温度の自動記録（15分ごと）
// ============================================================
const TEMP_LOG_SHEET = '温度ログ';
const TEMP_LOG_KEEP_DAYS = 45;

// 【設定用】エディタでこの関数を1回だけ実行すると、15分ごとの自動記録が始まります
function setupTemperatureLogging() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'logSensorTemps') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('logSensorTemps').timeBased().everyMinutes(15).create();
  logSensorTemps();
  Logger.log('15分ごとの温度記録を設定しました。温度ログシートを確認してください。');
}

// 15分ごとに自動実行され、全センサーの温度を温度ログシートに追記
function logSensorTemps() {
  const temps = getSensorTemps_(true);
  const names = Object.keys(temps);
  if (!names.length) return;
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(TEMP_LOG_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(TEMP_LOG_SHEET);
    sheet.appendRow(['日時', 'センサー名', '温度', '湿度']);
  }
  const now = new Date();
  const rows = names.map(function (n) {
    return [now, n, temps[n].temp, temps[n].humidity];
  });
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 4).setValues(rows);
  trimTempLog_(sheet);
}

// 古い記録を削除して肥大化を防ぐ
function trimTempLog_(sheet) {
  const last = sheet.getLastRow();
  if (last < 20000) return;
  const cutoff = new Date(Date.now() - TEMP_LOG_KEEP_DAYS * 86400000);
  const dates = sheet.getRange(2, 1, last - 1, 1).getValues();
  let del = 0;
  for (let i = 0; i < dates.length; i++) {
    if (dates[i][0] instanceof Date && dates[i][0] < cutoff) del++; else break;
  }
  if (del > 0) sheet.deleteRows(2, del);
}

// 指定期間の温度ログを返す
function getTempLog_(fromIso, toIso) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(TEMP_LOG_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const from = fromIso ? new Date(fromIso) : new Date(0);
  const to = toIso ? new Date(toIso) : new Date();
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues();
  const out = [];
  for (let i = 0; i < values.length; i++) {
    const d = values[i][0];
    if (!(d instanceof Date)) continue;
    if (d >= from && d <= to) {
      out.push({ t: d.toISOString(), name: String(values[i][1]), temp: Number(values[i][2]) });
    }
  }
  return out;
}


// ============================================================
// 記録の訂正・削除
// ============================================================

// 1行ぶんの記録を上書きする（保存日時・バッチIDはそのまま）
function updateRecord_(data) {
  const sheet = getSheet_();
  const row = parseInt(data.row, 10);
  if (!row || row < 2 || row > sheet.getLastRow()) return { ok: false, error: 'bad row: ' + data.row };
  const cur = sheet.getRange(row, 1, 1, HEADERS.length).getValues()[0];
  let photoId = cur[14];
  if (data.photoBase64) photoId = savePhoto_(data.photoBase64);
  // 保存日時・バッチIDは元のまま残す
  const keep = { _saved: cur[0], batchId: cur[2] };
  const values = buildRow_(data, photoId, cur[0], keep);
  sheet.getRange(row, 1, 1, values.length).setValues([values]);
  SpreadsheetApp.flush();
  return { ok: true, row: row };
}

// 1行ぶんのデータを列の定義どおりに並べる
function buildRow_(data, photoId, savedAt, keep) {
  return COLUMNS.map(function (c) {
    const key = c[1], type = c[2];
    if (key === '_saved') return (keep && keep._saved) ? keep._saved : savedAt;
    if (key === 'batchId') return (keep && keep.batchId) ? keep.batchId : (data.batchId || '');
    if (type === 'photo') return photoId || '';
    if (type === 'num') return numOrBlank_(data[key]);
    return data[key] || '';
  });
}

// 1行ぶんの記録を削除する
function deleteRecord_(rowNum) {
  const sheet = getSheet_();
  const row = parseInt(rowNum, 10);
  if (!row || row < 2 || row > sheet.getLastRow()) return { ok: false, error: 'bad row: ' + rowNum };
  sheet.deleteRow(row);
  SpreadsheetApp.flush();
  return { ok: true };
}
