const express = require('express');
const path = require('path');
const axios = require('axios');
const UAParser = require('ua-parser-js');
const { google } = require('googleapis');
const cors = require('cors');
require('dotenv').config();

const app = express();
const PORT = process.env.PORT || 3000;

app.use(cors({
  origin: process.env.ALLOWED_ORIGIN || 'https://portfolio-server-4-kg3z.onrender.com',
  credentials: true,
}));
app.use(express.json());
app.use(express.static(path.join(__dirname, 'Index')));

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
    credentials: { client_email: secrets.GOOGLE_CLIENT_EMAIL, private_key: secrets.GOOGLE_PRIVATE_KEY },
    scopes: ['https://www.googleapis.com/auth/spreadsheets'],
  });
}

// ── Unified Events sheet ───────────────────────────────────────────────────────
// One row per event. Filter col D by type to see each stream.
//
// A  timestamp     B  token        C  session_id   D  type (VISIT|BEHAVIOR|AI)
// --- VISIT (E–M) ---
// E  role          F  city         G  country      H  browser      I  device
// J  name          K  company      L  purpose      M  feedback
// --- BEHAVIOR (N–V) ---
// N  scroll_%      O  duration_ms  P  idle_ms      Q  sections     R  events
// S  color_scheme  T  local_hour   U  returning    V  screen
// --- AI (W–AB) ---
// W  query         X  provider     Y  mode         Z  latency_ms
// AA providers_tried              AB reply_preview

const E = (n) => Array(n).fill('');

function visitRow(d) {
  return [
    d.timestamp, d.token, d.session_id || '', 'VISIT',
    d.role, d.city, d.country, d.browser, d.device,
    d.name, d.company, d.purpose, d.feedback,
  ];
}

function behaviorRow(d) {
  return [
    d.timestamp, d.token, d.session_id, 'BEHAVIOR',
    ...E(9),   // skip VISIT cols E–M
    d.scroll_depth, d.session_duration_ms, d.idle_time_ms,
    d.sections_json, d.events_json, d.color_scheme,
    d.local_hour, d.returning, d.screen,
  ];
}

function aiRow(d) {
  return [
    d.timestamp, d.token || '', d.session_id || '', 'AI',
    ...E(9),   // skip VISIT cols E–M
    ...E(9),   // skip BEHAVIOR cols N–V
    d.query, d.provider, d.mode, d.latency_ms,
    d.providers_tried, d.reply_preview,
  ];
}

async function appendEvent(row) {
  const client = await getAuth().getClient();
  const sheets = google.sheets({ version: 'v4', auth: client });
  await sheets.spreadsheets.values.append({
    spreadsheetId: secrets.SHEET_ID,
    range: 'Events!A1',
    valueInputOption: 'RAW',
    requestBody: { values: [row] },
  });
}

// ── Discord webhooks (unchanged) ───────────────────────────────────────────────

async function fireWebhook({ role, location, browser, os, time, name, company, purpose, feedback }) {
  if (!secrets.WEBHOOK_URL) return;
  try {
    const fields = [
      { name: '📍 Location', value: location || 'Unknown', inline: true },
      { name: '🖥️ Device',   value: `${browser} · ${os}`,  inline: true },
      { name: '🕐 Time',     value: new Date(time).toUTCString(), inline: false },
    ];
    if (name)     fields.push({ name: '👤 Name',    value: name,    inline: true });
    if (company)  fields.push({ name: '🏢 Company', value: company, inline: true });
    if (purpose)  fields.push({ name: '🎯 Purpose', value: purpose, inline: false });
    if (feedback) fields.push({ name: '💬 Feedback',value: feedback, inline: false });
    await axios.post(secrets.WEBHOOK_URL, {
      embeds: [{ title: `👤 ${(role || 'VISITOR').toUpperCase()} visited your portfolio`, color: 0x3b82f6, fields, footer: { text: 'portfolio · rlv-iith' } }],
    }, { timeout: 5000 });
  } catch (_) {}
}

async function fireBehaviorWebhook({ token, sessionDuration, scrollDepth, sections, events, idleTime, cursorQuadrant }) {
  if (!secrets.WEBHOOK_URL) return;
  try {
    const secs = JSON.parse(sections || '{}');
    const evts = JSON.parse(events || '[]');
    const topSections = Object.entries(secs).sort((a, b) => b[1] - a[1]).slice(0, 3).map(([n, ms]) => `${n}: ${Math.round(ms / 1000)}s`).join(', ') || 'none';
    const eventSummary = evts.length ? evts.map(e => e.type + (e.data?.title ? ` (${e.data.title})` : '')).join(', ') : 'none';
    await axios.post(secrets.WEBHOOK_URL, {
      embeds: [{ title: `📊 Session #${token} — behavior report`, color: 0x10b981, fields: [
        { name: '⏱️ Duration',    value: `${Math.round(sessionDuration / 1000)}s`, inline: true },
        { name: '📜 Scroll depth', value: `${scrollDepth}%`, inline: true },
        { name: '💤 Idle',        value: `${Math.round(idleTime / 1000)}s`, inline: true },
        { name: '🔍 Top sections', value: topSections, inline: false },
        { name: '🖱️ Cursor',      value: cursorQuadrant || 'n/a', inline: true },
        { name: '⚡ Events',      value: eventSummary, inline: false },
      ], footer: { text: 'portfolio · rlv-iith' } }],
    }, { timeout: 5000 });
  } catch (_) {}
}

// ── Routes ────────────────────────────────────────────────────────────────────

app.post('/log', async (req, res) => {
  const { role = 'unknown', token = '0000', session_id = '', name = '', company = '', purpose = '', feedback = '' } = req.body;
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
    if (geo.data.status === 'success') ({ city, country, isp } = geo.data);
  } catch (_) {}
  try {
    await appendEvent(visitRow({ timestamp, token, session_id, role, city, country, browser, device, name, company, purpose, feedback }));
    fireWebhook({ role, location: `${city}, ${country} | ISP: ${isp}`, browser, os, time: timestamp, name, company, purpose, feedback });
    res.json({ ok: true });
  } catch (err) {
    console.error('❌ /log error:', err.message);
    res.status(500).json({ ok: false });
  }
});

app.post('/track', async (req, res) => {
  const {
    token = '0000', session_id = '', screen = '', colorScheme = '', localHour = -1,
    returning = false, sessionDuration = 0, pageLoadMs = 0, idleTime = 0,
    sections = {}, scrollDepth = 0, cursorQuadrant = '', events = [],
  } = req.body;
  const timestamp = new Date().toISOString();
  try {
    await appendEvent(behaviorRow({
      timestamp, token, session_id, screen,
      scroll_depth: scrollDepth, session_duration_ms: sessionDuration,
      idle_time_ms: idleTime, sections_json: JSON.stringify(sections),
      events_json: JSON.stringify(events), color_scheme: colorScheme,
      local_hour: localHour, returning,
    }));
    fireBehaviorWebhook({ token, sessionDuration, scrollDepth, sections: JSON.stringify(sections), events: JSON.stringify(events), idleTime, cursorQuadrant });
    res.json({ ok: true });
  } catch (err) {
    console.error('❌ /track error:', err.message);
    res.status(500).json({ ok: false });
  }
});

app.post('/ai-log', async (req, res) => {
  const { token = '', session_id = '', query = '', provider = '', mode = 'RACE', latency_ms = 0, providers_tried = '', reply_preview = '' } = req.body;
  const timestamp = new Date().toISOString();
  try {
    await appendEvent(aiRow({
      timestamp, token, session_id,
      query: String(query).slice(0, 150),
      provider, mode, latency_ms: Number(latency_ms),
      providers_tried,
      reply_preview: String(reply_preview).slice(0, 100),
    }));
    res.json({ ok: true });
  } catch (err) {
    console.error('❌ /ai-log error:', err.message);
    res.status(500).json({ ok: false });
  }
});

// ── Admin dashboard ───────────────────────────────────────────────────────────

app.get('/api/stats', async (req, res) => {
  if (!process.env.ADMIN_TOKEN || req.query.token !== process.env.ADMIN_TOKEN) {
    return res.status(401).json({ error: 'unauthorized' });
  }
  try {
    const client = await getAuth().getClient();
    const sheets = google.sheets({ version: 'v4', auth: client });
    const r = await sheets.spreadsheets.values.get({ spreadsheetId: secrets.SHEET_ID, range: 'Events!A1:AB' });
    const rows = (r.data.values || []).slice(-300).reverse();
    res.json({ rows, ts: new Date().toISOString() });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.get('/admin', (req, res) => {
  if (!process.env.ADMIN_TOKEN || req.query.token !== process.env.ADMIN_TOKEN) {
    return res.status(401).send('<h1 style="font-family:monospace;color:red;padding:40px">401 Unauthorized</h1>');
  }
  res.send(ADMIN_HTML);
});

app.get('/', (req, res) => {
  res.sendFile(path.join(__dirname, 'Index', 'index.html'));
});

loadSecretsFromKeyVault().then(() => {
  app.listen(PORT, () => console.log(`🚀 Server running at http://localhost:${PORT}`));
});

// ── Admin dashboard HTML ──────────────────────────────────────────────────────

const ADMIN_HTML = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Portfolio Monitor · RLV</title>
<style>
*{box-sizing:border-box;margin:0;padding:0}
body{background:#080a0f;color:#cbd5e1;font-family:'Courier New',monospace;font-size:13px;padding:28px;min-height:100vh}
h1{color:#60a5fa;font-size:16px;letter-spacing:5px;margin-bottom:2px}
.sub{color:#374151;font-size:11px;margin-bottom:28px;display:flex;align-items:center;gap:12px}
.cards{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin-bottom:32px}
.card{background:#0f1624;border:1px solid #1e293b;padding:16px;border-radius:4px}
.card .label{color:#475569;font-size:10px;letter-spacing:2px;margin-bottom:8px}
.card .val{font-size:24px;font-weight:700;color:#f1f5f9}
.card .val.blue{color:#60a5fa}.card .val.green{color:#10b981}.card .val.yellow{color:#fbbf24}
section{margin-bottom:32px}
h2{color:#475569;font-size:10px;letter-spacing:3px;margin-bottom:12px;border-bottom:1px solid #0f1624;padding-bottom:6px}
.bars{display:flex;flex-direction:column;gap:10px}
.bar-row{display:flex;align-items:center;gap:10px}
.bar-name{width:90px;color:#94a3b8;font-size:12px;text-align:right}
.bar-track{flex:1;background:#0f1624;height:14px;border-radius:2px;overflow:hidden;border:1px solid #1e293b}
.bar-fill{height:100%;background:#3b82f6;transition:width .4s}
.bar-meta{width:200px;color:#475569;font-size:11px}
table{width:100%;border-collapse:collapse}
th{color:#475569;font-size:10px;letter-spacing:2px;text-align:left;padding:5px 10px;border-bottom:1px solid #1e293b}
td{padding:5px 10px;border-bottom:1px solid #0f1624;color:#94a3b8;font-size:12px}
tr:hover td{background:#0f1624}
.tag{display:inline-block;padding:1px 7px;border-radius:3px;font-size:10px;letter-spacing:1px}
.tag-groq{background:#1e3a5f;color:#60a5fa}
.tag-laptop{background:#14302a;color:#10b981}
.tag-gemini{background:#3a2a1e;color:#f97316}
.tag-mistral{background:#2a1e3a;color:#a78bfa}
.tag-xai{background:#2a2a1e;color:#fbbf24}
.tag-default{background:#1e293b;color:#64748b}
.tag-visit{background:#1e2a3a;color:#38bdf8}
.tag-ai{background:#1a2e1e;color:#86efac}
.tag-behavior{background:#2a1e1e;color:#fca5a5}
.tag-recruiter{background:#1e3a5f;color:#60a5fa}
.tag-visitor{background:#1e293b;color:#64748b}
.tag-professor{background:#2a1e3a;color:#a78bfa}
.refresh-btn{background:none;border:1px solid #1e293b;color:#475569;padding:3px 12px;cursor:pointer;font-family:inherit;font-size:11px;border-radius:3px}
.refresh-btn:hover{border-color:#60a5fa;color:#60a5fa}
#status{color:#374151;font-size:11px}
.truncate{max-width:220px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
</style>
</head>
<body>
<h1>PORTFOLIO MONITOR</h1>
<div class="sub">
  RLV-IITH &nbsp;·&nbsp; <span id="status">loading…</span>
  <button class="refresh-btn" onclick="load()">↻ REFRESH</button>
</div>

<div class="cards">
  <div class="card"><div class="label">TOTAL VISITS</div><div class="val blue" id="c-visits">—</div></div>
  <div class="card"><div class="label">AI CHATS</div><div class="val blue" id="c-chats">—</div></div>
  <div class="card"><div class="label">AVG AI LATENCY</div><div class="val" id="c-latency">—</div></div>
  <div class="card"><div class="label">TOP PROVIDER</div><div class="val green" id="c-top">—</div></div>
</div>

<section>
  <h2>AI PROVIDER PERFORMANCE</h2>
  <div class="bars" id="provider-bars"><span style="color:#374151">no data</span></div>
</section>

<section>
  <h2>RECENT AI CHATS</h2>
  <table>
    <thead><tr><th>TIME</th><th>TOKEN</th><th>QUERY</th><th>PROVIDER</th><th>MODE</th><th>LATENCY</th><th>OTHERS TRIED</th></tr></thead>
    <tbody id="ai-body"></tbody>
  </table>
</section>

<section>
  <h2>RECENT VISITORS</h2>
  <table>
    <thead><tr><th>TIME</th><th>TOKEN</th><th>ROLE</th><th>LOCATION</th><th>BROWSER</th><th>DEVICE</th><th>NAME / COMPANY</th></tr></thead>
    <tbody id="visits-body"></tbody>
  </table>
</section>

<section>
  <h2>BEHAVIOR EVENTS</h2>
  <table>
    <thead><tr><th>TIME</th><th>TOKEN</th><th>SCROLL %</th><th>DURATION</th><th>IDLE</th><th>TOP SECTIONS</th></tr></thead>
    <tbody id="behavior-body"></tbody>
  </table>
</section>

<script>
const token = new URLSearchParams(location.search).get('token') || '';

const tag = (text, cls) => '<span class="tag tag-' + cls + '">' + text + '</span>';

const provTag = p => {
  const safe = (p || 'unknown').toLowerCase().replace(/[^a-z]/g,'');
  const known = ['groq','laptop','gemini','mistral','xai'];
  return tag(p || '—', known.includes(safe) ? safe : 'default');
};

const typeTag = t => {
  const m = {VISIT:'visit', AI:'ai', BEHAVIOR:'behavior'};
  return tag(t, m[t] || 'default');
};

const roleTag = r => {
  const m = {'recruiter':'recruiter','professor':'professor','visitor':'visitor'};
  const k = (r||'visitor').toLowerCase();
  return tag(r||'visitor', m[k]||'visitor');
};

const fmt = t => t ? new Date(t).toLocaleTimeString() : '—';
const ms = v => v ? Math.round(Number(v)).toLocaleString() + 'ms' : '—';
const shortToken = t => t ? String(t).slice(0,8) + '…' : '—';

function topSections(json) {
  try {
    const s = JSON.parse(json || '{}');
    return Object.entries(s).sort((a,b)=>b[1]-a[1]).slice(0,3).map(([n,v])=>n+' '+Math.round(v/1000)+'s').join(', ')||'—';
  } catch { return '—'; }
}

async function load() {
  document.getElementById('status').textContent = 'refreshing…';
  try {
    const res = await fetch('/api/stats?token=' + encodeURIComponent(token));
    if (res.status === 401) { document.body.innerHTML = '<h1 style="color:red;padding:40px;font-family:monospace">401 Unauthorized</h1>'; return; }
    const { rows = [], ts } = await res.json();

    const visits   = rows.filter(r => r[3] === 'VISIT');
    const ai       = rows.filter(r => r[3] === 'AI');
    const behavior = rows.filter(r => r[3] === 'BEHAVIOR');

    // ── Cards
    document.getElementById('c-visits').textContent = visits.length;
    document.getElementById('c-chats').textContent  = ai.length;

    const lats = ai.map(r => parseFloat(r[25])||0).filter(Boolean);
    const avgLat = lats.length ? Math.round(lats.reduce((a,b)=>a+b,0)/lats.length) : 0;
    document.getElementById('c-latency').textContent = avgLat ? avgLat.toLocaleString()+'ms' : '—';

    // ── Provider stats
    const provMap = {};
    ai.forEach(r => {
      const p = r[23] || 'unknown';
      const lat = parseFloat(r[25]) || 0;
      if (!provMap[p]) provMap[p] = { wins: 0, totalLat: 0 };
      provMap[p].wins++;
      provMap[p].totalLat += lat;
    });
    const sorted = Object.entries(provMap).sort((a,b) => b[1].wins - a[1].wins);
    if (sorted.length) document.getElementById('c-top').textContent = sorted[0][0];

    const total = ai.length || 1;
    document.getElementById('provider-bars').innerHTML = sorted.length
      ? sorted.map(([p, s]) => {
          const pct = Math.round(s.wins / total * 100);
          const avgL = Math.round(s.totalLat / s.wins);
          return '<div class="bar-row">' +
            '<div class="bar-name">' + p + '</div>' +
            '<div class="bar-track"><div class="bar-fill" style="width:' + pct + '%"></div></div>' +
            '<div class="bar-meta">' + s.wins + ' wins (' + pct + '%) &nbsp;·&nbsp; avg ' + avgL.toLocaleString() + 'ms</div>' +
          '</div>';
        }).join('')
      : '<span style="color:#374151">no data</span>';

    // ── AI table: A=ts B=token C=session D=type W=query X=provider Y=mode Z=latency AA=tried AB=reply
    document.getElementById('ai-body').innerHTML = ai.slice(0,30).map(r =>
      '<tr>' +
        '<td>' + fmt(r[0]) + '</td>' +
        '<td style="color:#374151">' + shortToken(r[1]) + '</td>' +
        '<td class="truncate" title="' + (r[22]||'').replace(/"/g,'&quot;') + '">' + (r[22]||'—').slice(0,50) + '</td>' +
        '<td>' + provTag(r[23]) + '</td>' +
        '<td>' + (r[24]||'—') + '</td>' +
        '<td>' + ms(r[25]) + '</td>' +
        '<td class="truncate" style="color:#374151">' + (r[26]||'—') + '</td>' +
      '</tr>'
    ).join('') || '<tr><td colspan="7" style="color:#374151;text-align:center;padding:16px">no AI chats yet</td></tr>';

    // ── Visits table: E=role F=city G=country H=browser I=device J=name K=company
    document.getElementById('visits-body').innerHTML = visits.slice(0,30).map(r =>
      '<tr>' +
        '<td>' + fmt(r[0]) + '</td>' +
        '<td style="color:#374151">' + shortToken(r[1]) + '</td>' +
        '<td>' + roleTag(r[4]) + '</td>' +
        '<td>' + [r[5],r[6]].filter(Boolean).join(', ')||'—' + '</td>' +
        '<td class="truncate">' + (r[7]||'—').split(' ').slice(0,2).join(' ') + '</td>' +
        '<td>' + (r[8]||'—') + '</td>' +
        '<td class="truncate">' + [r[9],r[10]].filter(Boolean).join(' / ')||'—' + '</td>' +
      '</tr>'
    ).join('') || '<tr><td colspan="7" style="color:#374151;text-align:center;padding:16px">no visits yet</td></tr>';

    // ── Behavior table: N=scroll O=dur P=idle Q=sections
    document.getElementById('behavior-body').innerHTML = behavior.slice(0,20).map(r =>
      '<tr>' +
        '<td>' + fmt(r[0]) + '</td>' +
        '<td style="color:#374151">' + shortToken(r[1]) + '</td>' +
        '<td>' + (r[13]||'—') + '%</td>' +
        '<td>' + (r[14] ? Math.round(r[14]/1000)+'s' : '—') + '</td>' +
        '<td>' + (r[15] ? Math.round(r[15]/1000)+'s' : '—') + '</td>' +
        '<td class="truncate">' + topSections(r[16]) + '</td>' +
      '</tr>'
    ).join('') || '<tr><td colspan="6" style="color:#374151;text-align:center;padding:16px">no behavior data yet</td></tr>';

    document.getElementById('status').textContent = 'updated ' + new Date(ts).toLocaleTimeString();
  } catch(e) {
    document.getElementById('status').textContent = 'error: ' + e.message;
  }
}

load();
setInterval(load, 30000);
</script>
</body>
</html>`;
