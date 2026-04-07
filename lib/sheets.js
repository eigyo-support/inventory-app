// GAS WebApp プロキシ用ヘルパー
// サービスアカウントが使えないため、GASを経由してSheetsにアクセスする

const GAS_URL = process.env.GAS_WEBAPP_URL;

async function gasGet(action, params) {
  if (!GAS_URL) throw new Error('GAS_WEBAPP_URL is not set');

  const url = new URL(GAS_URL);
  url.searchParams.set('action', action);
  if (params) {
    Object.entries(params).forEach(([k, v]) => url.searchParams.set(k, v));
  }

  const res = await fetch(url.toString(), { redirect: 'follow' });
  const text = await res.text();

  try {
    return JSON.parse(text);
  } catch {
    throw new Error('GAS response parse error: ' + text.substring(0, 200));
  }
}

async function gasPost(action, payload) {
  if (!GAS_URL) throw new Error('GAS_WEBAPP_URL is not set');

  const res = await fetch(GAS_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain' },
    body: JSON.stringify({ action, payload }),
    redirect: 'follow',
  });
  const text = await res.text();

  try {
    return JSON.parse(text);
  } catch {
    throw new Error('GAS response parse error: ' + text.substring(0, 200));
  }
}

function checkAuth(req) {
  const password = process.env.AUTH_PASSWORD;
  if (!password) return true;

  const fromQuery = req.query && req.query.password;
  const fromHeader = req.headers && req.headers['x-password'];
  return fromQuery === password || fromHeader === password;
}

module.exports = { gasGet, gasPost, checkAuth };
