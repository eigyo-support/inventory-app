const { gasGet, checkAuth } = require('../lib/sheets');

module.exports = async function handler(req, res) {
  if (req.method === 'OPTIONS') return res.status(200).end();

  if (!checkAuth(req)) {
    return res.status(401).json({ ok: false, message: 'Unauthorized' });
  }

  try {
    const data = await gasGet('getProducts');
    return res.json(data);
  } catch (e) {
    console.error('products proxy error:', e.message);
    return res.status(500).json({ ok: false, message: e.message });
  }
};
