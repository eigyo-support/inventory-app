const { gasPost, checkAuth } = require('../lib/sheets');

module.exports = async function handler(req, res) {
  if (req.method === 'OPTIONS') return res.status(200).end();
  if (req.method !== 'POST') return res.status(405).json({ ok: false, message: 'Method not allowed' });

  if (!checkAuth(req)) {
    return res.status(401).json({ ok: false, message: 'Unauthorized' });
  }

  try {
    const data = await gasPost('saveInventory', req.body);
    return res.json(data);
  } catch (e) {
    console.error('save proxy error:', e.message);
    return res.status(500).json({ ok: false, message: e.message });
  }
};
