#!/usr/bin/env node
/**
 * Standalone Outlook Inbox/Outbox Scanner
 *
 * Usage:
 *   node scan-inbox.js                  # Scan inbox + sent items (last 14 days)
 *   node scan-inbox.js --days 7         # Scan last 7 days
 *   node scan-inbox.js --count 50       # Fetch up to 50 emails per folder
 *   node scan-inbox.js --folder inbox   # Scan only inbox
 *   node scan-inbox.js --folder sent    # Scan only sent items
 *   node scan-inbox.js --search "deal"  # Search for keyword
 *   node scan-inbox.js --json           # Output as JSON
 */

const https = require('https');
const fs = require('fs');
const path = require('path');
const { URL } = require('url');

// -- Config --

const TOKEN_PATH = path.join(require('os').homedir(), '.outlook-mcp-tokens.json');
const ENV_PATH = path.join(__dirname, '.env');
const GRAPH_API = 'https://graph.microsoft.com/v1.0';

// -- Args --

const args = process.argv.slice(2);
function getArg(name, defaultVal) {
  const idx = args.indexOf('--' + name);
  if (idx === -1) return defaultVal;
  return args[idx + 1] || defaultVal;
}
const hasFlag = (name) => args.includes('--' + name);

const DAYS = parseInt(getArg('days', '14'));
const COUNT = parseInt(getArg('count', '25'));
const FOLDER = getArg('folder', 'all');
const SEARCH = getArg('search', '');
const JSON_OUTPUT = hasFlag('json');

// -- Env and Token helpers --

function loadEnv() {
  if (!fs.existsSync(ENV_PATH)) {
    console.error('WARNING: .env file not found at', ENV_PATH);
    return {};
  }
  const content = fs.readFileSync(ENV_PATH, 'utf8');
  const vars = {};
  content.split('\n').forEach(line => {
    const trimmed = line.trim();
    if (!trimmed || trimmed.startsWith('#')) return;
    const eqIdx = trimmed.indexOf('=');
    if (eqIdx > 0) {
      vars[trimmed.slice(0, eqIdx).trim()] = trimmed.slice(eqIdx + 1).trim();
    }
  });
  return vars;
}

function loadTokens() {
  if (!fs.existsSync(TOKEN_PATH)) {
    console.error('WARNING: Token file not found at', TOKEN_PATH);
    return null;
  }
  const raw = JSON.parse(fs.readFileSync(TOKEN_PATH, 'utf8'));
  return {
    accessToken: raw.accessToken || raw.access_token || '',
    refreshToken: raw.refreshToken || raw.refresh_token || '',
    expiresAt: raw.expiresAt || raw.expires_at || 0
  };
}

function saveTokens(tokens) {
  fs.writeFileSync(TOKEN_PATH, JSON.stringify(tokens, null, 2), { mode: 0o600 });
}

// -- HTTP helper --

function httpsRequest(url, options, body, timeoutMs = 30000) {
  return new Promise((resolve, reject) => {
    const parsed = new URL(url);
    const opts = {
      hostname: parsed.hostname,
      path: parsed.pathname + parsed.search,
      method: options.method || 'GET',
      headers: options.headers || {},
      timeout: timeoutMs
    };
    const req = https.request(opts, res => {
      let data = '';
      res.on('data', chunk => data += chunk);
      res.on('end', () => {
        try {
          resolve({ status: res.statusCode, data: JSON.parse(data) });
        } catch {
          resolve({ status: res.statusCode, data });
        }
      });
    });
    req.on('timeout', () => { req.destroy(); reject(new Error('Request timeout')); });
    req.on('error', reject);
    if (body) req.write(body);
    req.end();
  });
}

// -- Token refresh --

async function refreshAccessToken() {
  const tokens = loadTokens();
  if (!tokens || !tokens.refreshToken) {
    throw new Error('No refresh token. Re-authenticate via: npm run auth-server');
  }

  const env = loadEnv();
  const clientId = env.MS_CLIENT_ID || env.OUTLOOK_CLIENT_ID;
  const clientSecret = env.MS_CLIENT_SECRET || env.OUTLOOK_CLIENT_SECRET;

  console.error('DEBUG: ENV keys found:', Object.keys(env).join(', '));
  console.error('DEBUG: clientId present:', !!clientId, 'clientSecret present:', !!clientSecret);

  if (!clientId || !clientSecret) {
    throw new Error('Missing MS_CLIENT_ID / MS_CLIENT_SECRET in .env (path: ' + ENV_PATH + ')');
  }

  console.error('Refreshing access token...');

  const params = new URLSearchParams({
    client_id: clientId,
    client_secret: clientSecret,
    refresh_token: tokens.refreshToken,
    grant_type: 'refresh_token',
    scope: 'https://graph.microsoft.com/.default offline_access'
  });

  const resp = await httpsRequest(
    'https://login.microsoftonline.com/common/oauth2/v2.0/token',
    { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' } },
    params.toString()
  );

  if (resp.status !== 200) {
    throw new Error('Token refresh failed (HTTP ' + resp.status + '): ' + JSON.stringify(resp.data));
  }

  console.error('Token refreshed successfully');

  const newTokens = {
    accessToken: resp.data.access_token,
    refreshToken: resp.data.refresh_token || tokens.refreshToken,
    expiresAt: Date.now() + (resp.data.expires_in * 1000)
  };
  saveTokens(newTokens);
  return newTokens.accessToken;
}

async function getAccessToken() {
  const tokens = loadTokens();
  if (!tokens) throw new Error('Not authenticated. Run: npm run auth-server');
  const isExpired = tokens.expiresAt && Date.now() > tokens.expiresAt - 60000;
  console.error('DEBUG: Token expired:', isExpired, '(expires:', new Date(tokens.expiresAt).toISOString(), ')');
  if (isExpired) {
    return await refreshAccessToken();
  }
  return tokens.accessToken;
}

// -- Graph API with pagination --

async function graphGet(endpoint, params = {}) {
  const token = await getAccessToken();
  const qs = new URLSearchParams(params).toString();
  const url = `${GRAPH_API}${endpoint}${qs ? '?' + qs : ''}`;
  console.error('DEBUG: GET', endpoint);
  const resp = await httpsRequest(url, {
    method: 'GET',
    headers: { Authorization: `Bearer ${token}` }
  });
  if (resp.status === 401) {
    console.error('DEBUG: Got 401, refreshing token...');
    const newToken = await refreshAccessToken();
    const retry = await httpsRequest(url, {
      method: 'GET',
      headers: { Authorization: `Bearer ${newToken}` }
    });
    if (retry.status >= 400) throw new Error('Graph API error ' + retry.status + ': ' + JSON.stringify(retry.data));
    return retry.data;
  }
  if (resp.status >= 400) throw new Error('Graph API error ' + resp.status + ': ' + JSON.stringify(resp.data));
  return resp.data;
}

async function graphGetPaginated(endpoint, params, maxCount) {
  const allItems = [];
  let result = await graphGet(endpoint, params);
  allItems.push(...(result.value || []));

  while (result['@odata.nextLink'] && allItems.length < maxCount) {
    const token = await getAccessToken();
    const resp = await httpsRequest(result['@odata.nextLink'], {
      method: 'GET',
      headers: { Authorization: `Bearer ${token}` }
    });
    if (resp.status >= 400) break;
    result = resp.data;
    allItems.push(...(result.value || []));
  }

  return allItems.slice(0, maxCount);
}

// -- Formatters --

function formatInboxEmail(email, index) {
  const sender = email.from?.emailAddress || {};
  const date = new Date(email.receivedDateTime).toLocaleString();
  const read = email.isRead ? '      ' : '[NEW] ';
  const preview = (email.bodyPreview || '').replace(/\s+/g, ' ').slice(0, 120);
  return [
    '  ' + String(index + 1).padStart(2) + '. ' + read + date,
    '      From: ' + (sender.name || 'Unknown') + ' <' + (sender.address || '?') + '>',
    '      Subject: ' + (email.subject || '(no subject)'),
    '      Preview: ' + preview,
    ''
  ].join('\n');
}

function formatSentEmail(email, index) {
  const to = (email.toRecipients || []).map(r => r.emailAddress?.address).filter(Boolean).join(', ');
  const date = new Date(email.sentDateTime).toLocaleString();
  const preview = (email.bodyPreview || '').replace(/\s+/g, ' ').slice(0, 120);
  return [
    '  ' + String(index + 1).padStart(2) + '. ' + date,
    '      To: ' + (to || 'Unknown'),
    '      Subject: ' + (email.subject || '(no subject)'),
    '      Preview: ' + preview,
    ''
  ].join('\n');
}

// -- Main scan --

async function scanInbox() {
  const since = new Date(Date.now() - DAYS * 86400000).toISOString();
  const select = 'id,subject,from,receivedDateTime,bodyPreview,isRead,conversationId';

  let params;
  if (SEARCH) {
    params = {
      '$search': '"' + SEARCH + '"',
      '$select': select,
      '$top': String(Math.min(COUNT, 50))
    };
  } else {
    params = {
      '$filter': 'receivedDateTime ge ' + since,
      '$select': select,
      '$top': String(Math.min(COUNT, 50)),
      '$orderby': 'receivedDateTime desc'
    };
  }

  const emails = await graphGetPaginated('/me/mailFolders/inbox/messages', params, COUNT);
  return emails;
}

async function scanSent() {
  const since = new Date(Date.now() - DAYS * 86400000).toISOString();
  const select = 'id,subject,toRecipients,ccRecipients,sentDateTime,bodyPreview,conversationId';

  const params = {
    '$filter': 'sentDateTime ge ' + since,
    '$select': select,
    '$top': String(Math.min(COUNT, 50)),
    '$orderby': 'sentDateTime desc'
  };

  const emails = await graphGetPaginated('/me/mailFolders/sentitems/messages', params, COUNT);
  return emails;
}

// -- Run --

async function main() {
  try {
    const results = { inbox: [], sent: [] };

    if (FOLDER === 'all' || FOLDER === 'inbox') {
      if (!JSON_OUTPUT) {
        console.log('');
        console.log('  ==========================================');
        console.log('   OUTLOOK INBOX SCAN');
        console.log('   Last ' + DAYS + ' days - Up to ' + COUNT + ' emails');
        console.log('  ==========================================');
        console.log('');
        if (SEARCH) console.log('  Search: "' + SEARCH + '"\n');
        console.log('  -- INBOX ---------------------------------\n');
      }

      const inbox = await scanInbox();
      results.inbox = inbox;

      if (!JSON_OUTPUT) {
        if (inbox.length === 0) {
          console.log('  No emails found.\n');
        } else {
          console.log('  Found ' + inbox.length + ' emails:\n');
          inbox.forEach((e, i) => console.log(formatInboxEmail(e, i)));
        }
      }
    }

    if ((FOLDER === 'all' || FOLDER === 'sent') && !SEARCH) {
      if (!JSON_OUTPUT) {
        console.log('  -- SENT ITEMS ----------------------------\n');
      }

      const sent = await scanSent();
      results.sent = sent;

      if (!JSON_OUTPUT) {
        if (sent.length === 0) {
          console.log('  No sent emails found.\n');
        } else {
          console.log('  Found ' + sent.length + ' sent emails:\n');
          sent.forEach((e, i) => console.log(formatSentEmail(e, i)));
        }
      }
    }

    if (JSON_OUTPUT) {
      console.log(JSON.stringify(results, null, 2));
    } else {
      const total = results.inbox.length + results.sent.length;
      console.log('  ==========================================');
      console.log('  Scan complete: ' + results.inbox.length + ' inbox + ' + results.sent.length + ' sent = ' + total + ' total');
      console.log('  ==========================================\n');
    }

    return results;
  } catch (err) {
    console.error('\n  ERROR:', err.message);
    console.log('\n  ERROR: ' + err.message);
    if (err.message.includes('refresh')) {
      console.error('  -> Re-authenticate: cd ~/outlook-mcp && npm run auth-server');
    }
    process.exit(1);
  }
}

if (require.main === module) {
  main();
} else {
  module.exports = { scanInbox, scanSent, getAccessToken, graphGet, graphGetPaginated };
}
