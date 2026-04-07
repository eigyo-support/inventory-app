const { getSheetsClient, getSheetId, checkAuth } = require('../lib/sheets');

module.exports = async function handler(req, res) {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type, X-Password');
  if (req.method === 'OPTIONS') return res.status(200).end();
  if (req.method !== 'POST') return res.status(405).json({ ok: false, message: 'Method not allowed' });

  if (!checkAuth(req)) {
    return res.status(401).json({ ok: false, message: 'Unauthorized' });
  }

  try {
    const { items, operator, date } = req.body;
    if (!items || !items.length) {
      return res.status(400).json({ ok: false, message: 'No items' });
    }

    const sheets = getSheetsClient();
    const spreadsheetId = getSheetId();
    const now = new Date().toLocaleString('ja-JP', { timeZone: 'Asia/Tokyo' });
    const inventoryDate = date || new Date().toISOString().substring(0, 10);

    // Ensure 棚卸し結果 sheet exists
    await ensureSheet(sheets, spreadsheetId, '棚卸し結果',
      ['日時', '商品ID', '商品名', 'カテゴリ', 'サブカテゴリ', '数量', '単位', '単価', '在庫金額', 'メモ', '実施者']);

    // Append rows to 棚卸し結果
    const appendRows = items.map(item => [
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
      operator || '',
    ]);

    await sheets.spreadsheets.values.append({
      spreadsheetId,
      range: '棚卸し結果!A:K',
      valueInputOption: 'USER_ENTERED',
      requestBody: { values: appendRows },
    });

    // Update monthly summary sheet
    await updateMonthlySummary(sheets, spreadsheetId, inventoryDate, items);

    return res.json({ ok: true, count: items.length, date: inventoryDate });
  } catch (e) {
    console.error('save error:', e.message);
    return res.status(500).json({ ok: false, message: e.message });
  }
};

async function ensureSheet(sheets, spreadsheetId, sheetName, headerRow) {
  try {
    const meta = await sheets.spreadsheets.get({ spreadsheetId });
    const exists = meta.data.sheets.some(s => s.properties.title === sheetName);
    if (exists) return;

    await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: {
        requests: [{ addSheet: { properties: { title: sheetName } } }],
      },
    });

    await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: `${sheetName}!A1`,
      valueInputOption: 'RAW',
      requestBody: { values: [headerRow] },
    });
  } catch (_) {
    // sheet may already exist
  }
}

async function updateMonthlySummary(sheets, spreadsheetId, date, items) {
  const month = date.substring(0, 7);
  const sheetName = `棚卸し_${month}`;

  // Ensure sheet exists
  await ensureSheet(sheets, spreadsheetId, sheetName,
    ['商品名', 'カテゴリ', 'サブカテゴリ', '数量', '単位', '単価', '在庫金額', 'メモ']);

  // Clear existing data (keep header)
  try {
    await sheets.spreadsheets.values.clear({
      spreadsheetId,
      range: `${sheetName}!A2:H`,
    });
  } catch (_) {}

  // Write summary rows
  const summaryRows = items.map(item => [
    item.name,
    item.category,
    item.subcategory || '',
    item.count,
    item.unit,
    item.price || 0,
    (item.count || 0) * (item.price || 0),
    item.memo || '',
  ]);

  if (summaryRows.length > 0) {
    await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: `${sheetName}!A2`,
      valueInputOption: 'USER_ENTERED',
      requestBody: { values: summaryRows },
    });
  }
}
