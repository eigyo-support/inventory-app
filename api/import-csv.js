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
    const { csvData } = req.body;
    if (!csvData) return res.status(400).json({ ok: false, message: 'No CSV data' });

    // Parse CSV
    const rows = parseCsv(csvData);
    if (rows.length < 2) return res.json({ ok: false, message: 'CSVにデータがありません' });

    const importRows = [];
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      if (!r[0] || !r[1]) continue;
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

    if (importRows.length === 0) return res.json({ ok: false, message: '有効な商品データがありません' });

    const sheets = getSheetsClient();
    const spreadsheetId = getSheetId();

    // Clear existing data (rows 2+)
    try {
      await sheets.spreadsheets.values.clear({
        spreadsheetId,
        range: '商品マスター!A2:G',
      });
    } catch (_) {}

    // Write new data
    await sheets.spreadsheets.values.update({
      spreadsheetId,
      range: '商品マスター!A2',
      valueInputOption: 'USER_ENTERED',
      requestBody: { values: importRows },
    });

    return res.json({ ok: true, count: importRows.length });
  } catch (e) {
    console.error('import-csv error:', e.message);
    return res.status(500).json({ ok: false, message: e.message });
  }
};

function parseCsv(text) {
  const lines = text.split(/\r?\n/);
  return lines.map(line => {
    const result = [];
    let current = '';
    let inQuotes = false;
    for (let i = 0; i < line.length; i++) {
      const ch = line[i];
      if (inQuotes) {
        if (ch === '"' && line[i + 1] === '"') { current += '"'; i++; }
        else if (ch === '"') { inQuotes = false; }
        else { current += ch; }
      } else {
        if (ch === '"') { inQuotes = true; }
        else if (ch === ',') { result.push(current.trim()); current = ''; }
        else { current += ch; }
      }
    }
    result.push(current.trim());
    return result;
  }).filter(r => r.some(cell => cell));
}
