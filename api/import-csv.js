const { gasPost, checkAuth } = require('../lib/sheets');

module.exports = async function handler(req, res) {
  if (req.method === 'OPTIONS') return res.status(200).end();
  if (req.method !== 'POST') return res.status(405).json({ ok: false, message: 'Method not allowed' });

  if (!checkAuth(req)) {
    return res.status(401).json({ ok: false, message: 'Unauthorized' });
  }

  try {
    const { csvData } = req.body;
    if (!csvData) return res.status(400).json({ ok: false, message: 'No CSV data' });

    const data = await gasPost('importCsv', csvData);
    return res.json(data);
  } catch (e) {
    console.error('import-csv proxy error:', e.message);
    return res.status(500).json({ ok: false, message: e.message });
  }
};
