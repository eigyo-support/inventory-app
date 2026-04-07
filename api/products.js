const { getSheetsClient, getSheetId, checkAuth } = require('../lib/sheets');

module.exports = async function handler(req, res) {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type, X-Password');
  if (req.method === 'OPTIONS') return res.status(200).end();

  if (!checkAuth(req)) {
    return res.status(401).json({ ok: false, message: 'Unauthorized' });
  }

  try {
    const sheets = getSheetsClient();
    const spreadsheetId = getSheetId();

    const result = await sheets.spreadsheets.values.get({
      spreadsheetId,
      range: '商品マスター!A:G',
    });

    const rows = result.data.values || [];
    if (rows.length < 2) {
      return res.json({ ok: true, products: [] });
    }

    // Skip header row, map columns: ID, Name, Category, Subcategory, Price, Unit, Barcode
    const products = rows.slice(1)
      .filter(r => r[1]) // skip rows without product name
      .map(r => ({
        id:          String(r[0] || ''),
        name:        String(r[1] || ''),
        category:    String(r[2] || 'その他'),
        subcategory: String(r[3] || ''),
        price:       Number(r[4]) || 0,
        unit:        String(r[5] || '個'),
        barcode:     String(r[6] || ''),
      }));

    return res.json({ ok: true, products });
  } catch (e) {
    console.error('getProducts error:', e.message);
    return res.status(500).json({ ok: false, message: e.message });
  }
};
