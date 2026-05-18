const fs = require('fs');
const http = require('http');
const https = require('https');
const path = require('path');

const ROOT = path.join(__dirname, '..');
const ENV_PATH = path.join(ROOT, '.env');
const CALLBACK_PORT = Number(process.env.GMAIL_AUTH_PORT || 6280);
const REDIRECT_URI = process.env.GMAIL_REDIRECT_URI || `http://127.0.0.1:${CALLBACK_PORT}/oauth2callback`;
const SCOPES = [
  'https://www.googleapis.com/auth/gmail.readonly'
];

const env = loadEnv(ENV_PATH);
const clientId = env.GMAIL_CLIENT_ID || env.GOOGLE_CLIENT_ID;
const clientSecret = env.GMAIL_CLIENT_SECRET;

if (!clientId || !clientSecret) {
  console.error('Missing GMAIL_CLIENT_ID and/or GMAIL_CLIENT_SECRET in .env');
  process.exit(1);
}

const state = Math.random().toString(36).slice(2);
const authUrl = new URL('https://accounts.google.com/o/oauth2/v2/auth');
authUrl.searchParams.set('client_id', clientId);
authUrl.searchParams.set('redirect_uri', REDIRECT_URI);
authUrl.searchParams.set('response_type', 'code');
authUrl.searchParams.set('scope', SCOPES.join(' '));
authUrl.searchParams.set('access_type', 'offline');
authUrl.searchParams.set('prompt', 'consent');
authUrl.searchParams.set('state', state);

const server = http.createServer(async (req, res) => {
  try {
    const url = new URL(req.url, REDIRECT_URI);
    if (url.pathname !== '/oauth2callback') {
      res.writeHead(404);
      res.end('Not found');
      return;
    }

    if (url.searchParams.get('state') !== state) {
      res.writeHead(400);
      res.end('Invalid state');
      return;
    }

    const code = url.searchParams.get('code');
    if (!code) {
      res.writeHead(400);
      res.end(`Missing code: ${url.searchParams.get('error') || 'unknown error'}`);
      return;
    }

    const token = await exchangeCodeForToken(code);
    if (!token.refresh_token) {
      throw new Error('Google did not return a refresh_token. Revoke app access and try again with prompt=consent.');
    }

    updateEnvValue(ENV_PATH, 'GMAIL_REFRESH_TOKEN', token.refresh_token);
    res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
    res.end('<h1>Gmail connected</h1><p>You can close this tab and restart the app.</p>');
    console.log('GMAIL_REFRESH_TOKEN updated in .env');
    server.close();
  } catch (err) {
    res.writeHead(500, { 'Content-Type': 'text/plain; charset=utf-8' });
    res.end(err.message);
    console.error(err.message);
    server.close(() => process.exit(1));
  }
});

server.listen(CALLBACK_PORT, '127.0.0.1', () => {
  console.log('');
  console.log('Open this URL in your browser:');
  console.log(authUrl.toString());
  console.log('');
  console.log(`Waiting for Google callback on ${REDIRECT_URI}`);
});

function exchangeCodeForToken(code) {
  const body = new URLSearchParams({
    code,
    client_id: clientId,
    client_secret: clientSecret,
    redirect_uri: REDIRECT_URI,
    grant_type: 'authorization_code'
  }).toString();

  return requestJson('https://oauth2.googleapis.com/token', {
    method: 'POST',
    headers: {
      'Content-Type': 'application/x-www-form-urlencoded',
      'Content-Length': Buffer.byteLength(body)
    },
    body
  });
}

function requestJson(url, options) {
  return new Promise((resolve, reject) => {
    const req = https.request(url, options, res => {
      let data = '';
      res.setEncoding('utf8');
      res.on('data', chunk => data += chunk);
      res.on('end', () => {
        if (res.statusCode < 200 || res.statusCode >= 300) {
          reject(new Error(`Token request failed with ${res.statusCode}: ${data}`));
          return;
        }
        resolve(JSON.parse(data));
      });
    });
    req.on('error', reject);
    req.write(options.body);
    req.end();
  });
}

function loadEnv(filePath) {
  if (!fs.existsSync(filePath)) return {};
  const result = {};
  fs.readFileSync(filePath, 'utf8').split(/\r?\n/).forEach(line => {
    const trimmed = line.trim();
    if (!trimmed || trimmed.startsWith('#')) return;
    const idx = trimmed.indexOf('=');
    if (idx === -1) return;
    result[trimmed.slice(0, idx).trim()] = trimmed.slice(idx + 1).trim().replace(/^["']|["']$/g, '');
  });
  return result;
}

function updateEnvValue(filePath, key, value) {
  const lines = fs.existsSync(filePath) ? fs.readFileSync(filePath, 'utf8').split(/\r?\n/) : [];
  let replaced = false;
  const next = lines.map(line => {
    if (line.trim().startsWith(`${key}=`)) {
      replaced = true;
      return `${key}=${value}`;
    }
    return line;
  });
  if (!replaced) next.push(`${key}=${value}`);
  fs.writeFileSync(filePath, next.join('\n'));
}
