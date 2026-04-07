// ============================================================
// 棚卸しアプリ - バックエンド
// ============================================================

const INV_SHEET_ID = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
const MASTER_SHEET = '商品マスター';
const RESULT_SHEET = '棚卸し結果';

// 商品マスター列定義
// A:商品ID, B:商品名, C:カテゴリ, D:サブカテゴリ, E:価格, F:単位, G:バーコード

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || '';

  // --- JSON API エンドポイント（外部フロントエンド用） ---
  if (action === 'getProducts') {
    const data = JSON.stringify(getProducts());
    // JSONP対応（CORS回避）
    if (e.parameter.callback) {
      return ContentService.createTextOutput(e.parameter.callback + '(' + data + ')')
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(data)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // 棚卸し保存（GETパラメータ経由 — CORS回避用）
  if (action === 'saveInventory') {
    const payload = JSON.parse(decodeURIComponent(e.parameter.data));
    const result = saveInventory(payload);
    const resData = JSON.stringify(result);
    if (e.parameter.callback) {
      return ContentService.createTextOutput(e.parameter.callback + '(' + resData + ')')
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
    return ContentService.createTextOutput(resData)
      .setMimeType(ContentService.MimeType.JSON);
  }

  if (action === 'register-key') {
    const props = PropertiesService.getScriptProperties();
    if (props.getProperty('SETUP_KEY')) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, message: 'Already registered' }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    registerSetupKey();
    return ContentService.createTextOutput(JSON.stringify({ ok: true, message: 'Key registered' }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (action === 'setup') {
    const validKey = PropertiesService.getScriptProperties().getProperty('SETUP_KEY');
    if (!validKey || e.parameter.key !== validKey) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, message: 'Unauthorized' }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    const result = setupSpreadsheet();
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  }
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('棚卸しアプリ')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// --- POST API（外部フロントエンドからの棚卸し保存用） ---
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    if (data.action === 'saveInventory') {
      const result = saveInventory(data.payload);
      return ContentService.createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    }
    if (data.action === 'importCsv') {
      const result = importProductsCsv(data.payload);
      return ContentService.createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    }
    return ContentService.createTextOutput(JSON.stringify({ ok: false, message: 'Unknown action' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ------------------------------------------------------------
// 商品マスターを取得
// ------------------------------------------------------------
function getProducts() {
  try {
    const ss    = SpreadsheetApp.openById(INV_SHEET_ID);
    const sheet = ss.getSheetByName(MASTER_SHEET);
    if (!sheet) return { ok: false, message: '商品マスターシートが見つかりません' };

    const rows = sheet.getDataRange().getValues();
    if (rows.length < 2) return { ok: true, products: [] };

    // 列: ID, 商品名, カテゴリ, サブカテゴリ, 価格, 単位, バーコード
    const products = rows.slice(1)
      .filter(r => r[1])
      .map(r => ({
        id:          String(r[0] || ''),
        name:        String(r[1] || ''),
        category:    String(r[2] || 'その他'),
        subcategory: String(r[3] || ''),
        price:       Number(r[4]) || 0,
        unit:        String(r[5] || '個'),
        barcode:     String(r[6] || ''),
      }));

    return { ok: true, products };
  } catch(e) {
    return { ok: false, message: e.message };
  }
}

// ------------------------------------------------------------
// 棚卸し結果を保存
// ------------------------------------------------------------
function saveInventory(payload) {
  try {
    const ss    = SpreadsheetApp.openById(INV_SHEET_ID);
    let sheet   = ss.getSheetByName(RESULT_SHEET);
    if (!sheet) {
      sheet = ss.insertSheet(RESULT_SHEET);
      sheet.appendRow(['日時', '商品ID', '商品名', 'カテゴリ', 'サブカテゴリ', '数量', '単位', '単価', '在庫金額', 'メモ', '実施者']);
    }

    const now  = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss');
    const date = payload.date || Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');

    payload.items.forEach(item => {
      sheet.appendRow([
        now,
        item.id,
        item.name,
        item.category,
        item.subcategory || '',
        item.count,
        item.unit,
        item.price || 0,
        (item.count || 0) * (item.price || 0),
        item.memo || '',
        payload.operator || '',
      ]);
    });

    // 月次棚卸しサマリーシートも更新
    _updateMonthlySummary(ss, date, payload.items);

    return { ok: true, count: payload.items.length, date };
  } catch(e) {
    return { ok: false, message: e.message };
  }
}

// ------------------------------------------------------------
// 月次サマリーシートを更新（当月の棚卸し結果を上書き）
// ------------------------------------------------------------
function _updateMonthlySummary(ss, date, items) {
  const month    = date.substring(0, 7);
  const sheetName = `棚卸し_${month}`;
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  } else {
    sheet.clearContents();
  }

  sheet.appendRow(['商品名', 'カテゴリ', 'サブカテゴリ', '数量', '単位', '単価', '在庫金額', 'メモ']);
  sheet.getRange(1, 1, 1, 8)
    .setFontWeight('bold')
    .setBackground('#2c7be5')
    .setFontColor('#ffffff');

  items.forEach(item => {
    sheet.appendRow([
      item.name, item.category, item.subcategory || '',
      item.count, item.unit,
      item.price || 0, (item.count || 0) * (item.price || 0),
      item.memo || ''
    ]);
  });

  sheet.setColumnWidth(1, 300);
  sheet.setFrozenRows(1);
}

// ------------------------------------------------------------
// 商品マスターの初期セットアップ（初回のみ実行）
// ------------------------------------------------------------
function setupMasterSheet() {
  const ss    = SpreadsheetApp.openById(INV_SHEET_ID);
  let sheet   = ss.getSheetByName(MASTER_SHEET);
  if (sheet) return 'すでに存在します';

  sheet = ss.insertSheet(MASTER_SHEET);
  sheet.appendRow(['商品ID', '商品名', 'カテゴリ', 'サブカテゴリ', '価格', '単位', 'バーコード']);
  sheet.getRange(1, 1, 1, 7)
    .setFontWeight('bold')
    .setBackground('#2c7be5')
    .setFontColor('#ffffff');
  sheet.setColumnWidth(2, 200);
  return '作成しました';
}

// ------------------------------------------------------------
// CSVから商品マスターを一括インポート（フロントから呼ばれる）
// ------------------------------------------------------------
function importProductsCsv(csvData) {
  try {
    const ss    = SpreadsheetApp.openById(INV_SHEET_ID);
    let sheet   = ss.getSheetByName(MASTER_SHEET);
    if (!sheet) {
      sheet = ss.insertSheet(MASTER_SHEET);
      sheet.appendRow(['商品ID', '商品名', 'カテゴリ', 'サブカテゴリ', '価格', '単位', 'バーコード']);
      sheet.getRange(1, 1, 1, 7)
        .setFontWeight('bold')
        .setBackground('#2c7be5')
        .setFontColor('#ffffff');
      sheet.setFrozenRows(1);
    }

    const rows = Utilities.parseCsv(csvData);
    if (rows.length < 2) return { ok: false, message: 'CSVにデータがありません' };

    // 既存データをクリア（ヘッダー行は残す）
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).clearContent();
    }

    // CSV列マッピング: 商品ID(0), 商品名(1), カテゴリ名(2), サブカテゴリ名(3), 価格(4), 発注用単位名(5)
    const importRows = [];
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      if (!r[0] || !r[1]) continue; // 空行スキップ
      importRows.push([
        r[0],                    // 商品ID
        r[1],                    // 商品名
        r[2] || 'その他',        // カテゴリ
        r[3] || '',              // サブカテゴリ
        Number(r[4]) || 0,       // 価格
        r[5] || '個',            // 単位
        '',                      // バーコード（将来用）
      ]);
    }

    if (importRows.length === 0) return { ok: false, message: '有効な商品データがありません' };

    sheet.getRange(2, 1, importRows.length, 7).setValues(importRows);
    sheet.setColumnWidth(2, 300);
    sheet.setFrozenRows(1);

    return { ok: true, count: importRows.length };
  } catch(e) {
    return { ok: false, message: e.message };
  }
}

// ------------------------------------------------------------
// 初期セットアップ：スプレッドシート作成 & SHEET_ID保存
// GASエディタから1回だけ手動実行してください
// ------------------------------------------------------------
function setupSpreadsheet() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('SHEET_ID')) {
    return { ok: true, message: 'すでに設定済み', sheetId: props.getProperty('SHEET_ID') };
  }
  const ss = SpreadsheetApp.create('リパレット棚卸し');
  // 商品マスターシート
  const master = ss.getActiveSheet();
  master.setName('商品マスター');
  master.appendRow(['商品ID', '商品名', 'カテゴリ', 'サブカテゴリ', '価格', '単位', 'バーコード']);
  master.getRange(1, 1, 1, 7).setFontWeight('bold').setBackground('#2c7be5').setFontColor('#fff');
  master.setColumnWidth(2, 300);
  master.setFrozenRows(1);
  // 棚卸し結果シート
  const invResult = ss.insertSheet('棚卸し結果');
  invResult.appendRow(['日時', '商品ID', '商品名', 'カテゴリ', '数量', '単位', 'メモ', '実施者']);
  invResult.getRange(1, 1, 1, 8).setFontWeight('bold').setBackground('#2c7be5').setFontColor('#fff');
  invResult.setFrozenRows(1);
  props.setProperty('SHEET_ID', ss.getId());
  return { ok: true, message: '作成完了', sheetId: ss.getId(), url: ss.getUrl() };
}

// ------------------------------------------------------------
// SETUP_KEY をScript Propertiesに登録（初回のみ実行）
// ------------------------------------------------------------
function registerSetupKey() {
  PropertiesService.getScriptProperties().setProperty('SETUP_KEY', '23b494fe532ddafef6af635f4dfff0b1');
  Logger.log('SETUP_KEY 登録完了');
}

// テスト用：商品マスターにサンプルデータを投入
function insertTestProducts() {
  const ss = SpreadsheetApp.openById(INV_SHEET_ID);
  let sheet = ss.getSheetByName(MASTER_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(MASTER_SHEET);
    sheet.appendRow(['商品ID', '商品名', 'カテゴリ', 'サブカテゴリ', '価格', '単位', 'バーコード']);
    sheet.getRange(1, 1, 1, 7).setFontWeight('bold').setBackground('#2c7be5').setFontColor('#fff');
    sheet.setFrozenRows(1);
  }
  sheet.appendRow(['TEST001', 'DARS ダースチョコ（ミルク）', 'お菓子', 'チョコレート', 200, '箱', '4902888256226']);
  return 'テストデータ投入完了';
}
