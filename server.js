const express = require('express');
const path = require('path');
const axios = require('axios');
const UAParser = require('ua-parser-js');
const { google } = require('googleapis');
const cors = require('cors');
require('dotenv').config();

const app = express();
const PORT = process.env.PORT || 3000;

app.use(cors({ origin: process.env.ALLOWED_ORIGIN || '*' }));
app.use(express.json());
app.use(express.static(path.join(__dirname, 'Index')));

// Secrets — populated from .env on boot, overwritten by Key Vault if reachable
const secrets = {
  GOOGLE_CLIENT_EMAIL: process.env.GOOGLE_CLIENT_EMAIL,
  GOOGLE_PRIVATE_KEY: process.env.GOOGLE_PRIVATE_KEY?.replace(/\\n/g, '\n'),
  SHEET_ID: process.env.SHEET_ID,
  WEBHOOK_URL: process.env.WEBHOOK_URL || '',
};

async function loadSecretsFromKeyVault() {
  const { KEY_VAULT_URI, AZURE_TENANT_ID, AZURE_CLIENT_ID, AZURE_CLIENT_SECRET } = process.env;
  if (!KEY_VAULT_URI || !AZURE_TENANT_ID || !AZURE_CLIENT_ID || !AZURE_CLIENT_SECRET) return;

  try {
    const { SecretClient } = require('@azure/keyvault-secrets');
    const { ClientSecretCredential } = require('@azure/identity');

    const credential = new ClientSecretCredential(AZURE_TENANT_ID, AZURE_CLIENT_ID, AZURE_CLIENT_SECRET);
    const client = new SecretClient(KEY_VAULT_URI, credential);

    const [email, privKey, sheetId, webhookUrl] = await Promise.all([
      client.getSecret('GOOGLE-CLIENT-EMAIL'),
      client.getSecret('GOOGLE-PRIVATE-KEY'),
      client.getSecret('SHEET-ID'),
      client.getSecret('WEBHOOK-URL').catch(() => ({ value: '' })),
    ]);

    secrets.GOOGLE_CLIENT_EMAIL = email.value;
    secrets.GOOGLE_PRIVATE_KEY = privKey.value?.replace(/\\n/g, '\n');
    secrets.SHEET_ID = sheetId.value;
    secrets.WEBHOOK_URL = webhookUrl.value || '';

    console.log('✅ Secrets loaded from Azure Key Vault');
  } catch (err) {
    console.warn('⚠️ Key Vault unreachable, using .env secrets:', err.message);
  }
}

function getAuth() {
  return new google.auth.GoogleAuth({
    credentials: {
      client_email: secrets.GOOGLE_CLIENT_EMAIL,
      private_key: secrets.GOOGLE_PRIVATE_KEY,
    },
    scopes: ['https://www.googleapis.com/auth/spreadsheets'],
  });
}

// Tab 1: Visits — columns: timestamp | role | ip | city | country | isp | browser | os | device | referrer
async function appendVisit({ role, ip, city, country, isp, browser, os, device, referrer, timestamp }) {
  const client = await getAuth().getClient();
  const sheets = google.sheets({ version: 'v4', auth: client });
  await sheets.spreadsheets.values.append({
    spreadsheetId: secrets.SHEET_ID,
    range: 'Visits!A1',
    valueInputOption: 'RAW',
    requestBody: { values: [[timestamp, role, ip, city, country, isp, browser, os, device, referrer]] },
  });
}

// Tab 2: Behavior — columns: timestamp | session_id | screen | color_scheme | local_hour | returning |
//                            session_duration_ms | page_load_ms | idle_time_ms |
//                            sections_json | scroll_depth | cursor_quadrant | events_json
async function appendBehavior({ timestamp, session_id, screen, color_scheme, local_hour, returning,
  session_duration_ms, page_load_ms, idle_time_ms, sections_json, scroll_depth, cursor_quadrant, events_json }) {
  const client = await getAuth().getClient();
  const sheets = google.sheets({ version: 'v4', auth: client });
  await sheets.spreadsheets.values.append({
    spreadsheetId: secrets.SHEET_ID,
    range: 'Behavior!A1',
    valueInputOption: 'RAW',
    requestBody: {
      values: [[
        timestamp, session_id, screen, color_scheme, local_hour, returning,
        session_duration_ms, page_load_ms, idle_time_ms,
        sections_json, scroll_depth, cursor_quadrant, events_json,
      ]],
    },
  });
}

async function fireWebhook(payload) {
  if (!secrets.WEBHOOK_URL) return;
  try {
    await axios.post(secrets.WEBHOOK_URL, payload, { timeout: 5000 });
  } catch (_) {}
}

// POST /log — called on persona click; logs visit to Google Sheets
app.post('/log', async (req, res) => {
  const { role = 'unknown' } = req.body;
  const ip = (req.headers['x-forwarded-for'] || req.socket.remoteAddress || '').split(',')[0].trim();
  const ua = new UAParser(req.headers['user-agent']).getResult();
  const browser = `${ua.browser.name || 'Unknown'} ${ua.browser.version || ''}`.trim();
  const os = `${ua.os.name || 'Unknown'} ${ua.os.version || ''}`.trim();
  const device = ua.device.type || 'desktop';
  const referrer = req.headers['referer'] || 'Direct';
  const timestamp = new Date().toISOString();

  let city = '', country = '', isp = '';
  try {
    const geo = await axios.get(`http://ip-api.com/json/${ip}`, { timeout: 5000 });
    if (geo.data.status === 'success') {
      ({ city, country, isp } = geo.data);
    }
  } catch (_) {}

  try {
    await appendVisit({ role, ip, city, country, isp, browser, os, device, referrer, timestamp });
    fireWebhook({ role, location: `${city}, ${country} | ISP: ${isp}`, browser, os, time: timestamp });
    res.json({ ok: true });
  } catch (err) {
    console.error('❌ /log error:', err.message);
    res.status(500).json({ ok: false });
  }
});

// POST /track — called on page unload; logs behavioral analytics
app.post('/track', async (req, res) => {
  const {
    session_id = '',
    screen = '',
    colorScheme = '',
    localHour = -1,
    returning = false,
    sessionDuration = 0,
    pageLoadMs = 0,
    idleTime = 0,
    sections = {},
    scrollDepth = 0,
    cursorQuadrant = '',
    events = [],
  } = req.body;
  const timestamp = new Date().toISOString();

  try {
    await appendBehavior({
      timestamp,
      session_id,
      screen,
      color_scheme: colorScheme,
      local_hour: localHour,
      returning,
      session_duration_ms: sessionDuration,
      page_load_ms: pageLoadMs,
      idle_time_ms: idleTime,
      sections_json: JSON.stringify(sections),
      scroll_depth: scrollDepth,
      cursor_quadrant: cursorQuadrant,
      events_json: JSON.stringify(events),
    });
    res.json({ ok: true });
  } catch (err) {
    console.error('❌ /track error:', err.message);
    res.status(500).json({ ok: false });
  }
});

app.get('/', (req, res) => {
  res.sendFile(path.join(__dirname, 'Index', 'index.html'));
});

loadSecretsFromKeyVault().then(() => {
  app.listen(PORT, () => console.log(`🚀 Server running at http://localhost:${PORT}`));
});
