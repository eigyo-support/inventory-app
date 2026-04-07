const { google } = require('googleapis');

let _sheets = null;

function getSheetsClient() {
  if (_sheets) return _sheets;

  const keyRaw = process.env.GOOGLE_SERVICE_ACCOUNT_KEY;
  if (!keyRaw) throw new Error('GOOGLE_SERVICE_ACCOUNT_KEY is not set');

  const keyData = JSON.parse(
    keyRaw.startsWith('{') ? keyRaw : Buffer.from(keyRaw, 'base64').toString()
  );

  const auth = new google.auth.GoogleAuth({
    credentials: keyData,
    scopes: ['https://www.googleapis.com/auth/spreadsheets'],
  });

  _sheets = google.sheets({ version: 'v4', auth });
  return _sheets;
}

function getSheetId() {
  const id = process.env.GOOGLE_SHEET_ID;
  if (!id) throw new Error('GOOGLE_SHEET_ID is not set');
  return id;
}

function checkAuth(req) {
  const password = process.env.AUTH_PASSWORD;
  if (!password) return true; // no password set = open access

  const fromQuery = req.query && req.query.password;
  const fromHeader = req.headers && req.headers['x-password'];
  return fromQuery === password || fromHeader === password;
}

module.exports = { getSheetsClient, getSheetId, checkAuth };
