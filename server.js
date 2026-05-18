const fs = require('fs');
const http = require('http');
const https = require('https');
const path = require('path');

const ROOT = __dirname;
const PORT = Number(process.env.PORT || 6274);
const STATIC_TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.txt': 'text/plain; charset=utf-8'
};

loadEnv();
applyEnvAliases();

const server = http.createServer(async (req, res) => {
  try {
    const url = new URL(req.url, `http://${req.headers.host}`);

    if (req.method === 'POST' && url.pathname === '/api/sync-unread-emails') {
      const result = await syncUnreadEmails();
      return sendJson(res, result);
    }

    if (req.method === 'POST' && url.pathname === '/api/tracking-statuses') {
      const body = await readJson(req);
      const result = await getTrackingStatuses(body.orders || []);
      return sendJson(res, result);
    }

    if (req.method === 'GET' || req.method === 'HEAD') {
      return serveStatic(url.pathname, req, res);
    }

    sendJson(res, { error: 'Method not allowed' }, 405);
  } catch (err) {
    sendJson(res, { error: err.message || 'Server error' }, 500);
  }
});

server.listen(PORT, '127.0.0.1', () => {
  console.log(`Order tracker app: http://127.0.0.1:${PORT}/order-tracker.html`);
});

function loadEnv() {
  const envPath = path.join(ROOT, '.env');
  if (!fs.existsSync(envPath)) return;
  fs.readFileSync(envPath, 'utf8').split(/\r?\n/).forEach(line => {
    const trimmed = line.trim();
    if (!trimmed || trimmed.startsWith('#')) return;
    const idx = trimmed.indexOf('=');
    if (idx === -1) return;
    const key = trimmed.slice(0, idx).trim();
    const value = trimmed.slice(idx + 1).trim().replace(/^["']|["']$/g, '');
    if (!process.env[key]) process.env[key] = value;
  });
}

function applyEnvAliases() {
  aliasEnv('OUTLOOK_CLIENT_ID', 'MICROSOFT_CLIENT_ID');
  aliasEnv('OUTLOOK_CLIENT_SECRET', 'MICROSOFT_CLIENT_SECRET');
  aliasEnv('OUTLOOK_REFRESH_TOKEN', 'MICROSOFT_REFRESH_TOKEN');
  aliasEnv('GMAIL_CLIENT_ID', 'GOOGLE_CLIENT_ID');
}

function aliasEnv(primary, fallback) {
  if (!process.env[primary] && process.env[fallback]) {
    process.env[primary] = process.env[fallback];
  }
}

function serveStatic(rawPathname, req, res) {
  const pathname = decodeURIComponent(rawPathname === '/' ? '/order-tracker.html' : rawPathname);
  const filePath = path.normalize(path.join(ROOT, pathname));
  if (!filePath.startsWith(ROOT)) return sendText(res, 'Forbidden', 403);
  if (!fs.existsSync(filePath) || fs.statSync(filePath).isDirectory()) {
    return sendText(res, 'Not found', 404);
  }

  res.writeHead(200, {
    'Content-Type': STATIC_TYPES[path.extname(filePath)] || 'application/octet-stream',
    'Cache-Control': 'no-store'
  });
  if (req.method === 'HEAD') return res.end();
  fs.createReadStream(filePath).pipe(res);
}

async function syncUnreadEmails() {
  const localOrders = readLocalOrders();
  const gmailConfigured = process.env.GMAIL_CLIENT_ID &&
    process.env.GMAIL_CLIENT_SECRET &&
    process.env.GMAIL_REFRESH_TOKEN;
  const outlookConfigured = process.env.OUTLOOK_CLIENT_ID &&
    process.env.OUTLOOK_REFRESH_TOKEN;

  if (!gmailConfigured && !outlookConfigured) {
    return {
      orders: localOrders,
      warning: 'Email OAuth is not configured. Returning local extracted orders.'
    };
  }

  const warnings = [];
  const orders = [];
  let scanned = 0;

  if (gmailConfigured) {
    try {
      const gmail = await syncGmailUnread();
      orders.push(...gmail.orders);
      scanned += gmail.scanned;
    } catch (err) {
      warnings.push(`Gmail sync failed: ${err.message}`);
    }
  }

  if (outlookConfigured) {
    try {
      const outlook = await syncOutlookUnread();
      orders.push(...outlook.orders);
      scanned += outlook.scanned;
    } catch (err) {
      warnings.push(`Outlook sync failed: ${err.message}`);
    }
  }

  return {
    orders: dedupeOrders(orders),
    scanned,
    warning: warnings.join(' ') || (orders.length === 0 ? 'No unread order emails matched the parser.' : '')
  };
}

async function syncGmailUnread() {
  const accessToken = await getGmailAccessToken();
  const query = 'is:unread (subject:order OR subject:shipped OR subject:delivery OR subject:tracking OR subject:הזמנה OR subject:משלוח OR from:(temu.com OR aliexpress.com OR amazon.com OR paypal.com))';
  const list = await gmailRequest(`/gmail/v1/users/me/messages?q=${encodeURIComponent(query)}&maxResults=20`, accessToken);
  const messages = await Promise.all((list.messages || []).map(msg =>
    gmailRequest(`/gmail/v1/users/me/messages/${msg.id}?format=full`, accessToken)
  ));
  return {
    scanned: messages.length,
    orders: messages.map(extractOrderFromGmailMessage).filter(Boolean)
  };
}

async function syncOutlookUnread() {
  const accessToken = await getOutlookAccessToken();
  const fields = 'id,subject,from,receivedDateTime,bodyPreview,body,webLink,isRead';
  const result = await requestJson(`https://graph.microsoft.com/v1.0/me/messages?$filter=isRead eq false&$top=20&$select=${encodeURIComponent(fields)}`, {
    headers: { Authorization: `Bearer ${accessToken}` }
  });
  const messages = result.value || [];
  return {
    scanned: messages.length,
    orders: messages.map(extractOrderFromOutlookMessage).filter(Boolean)
  };
}

async function getTrackingStatuses(orders) {
  if (process.env.TRACKING_API_URL) {
    const payload = await requestJson(process.env.TRACKING_API_URL, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        ...(process.env.TRACKING_API_KEY ? { Authorization: `Bearer ${process.env.TRACKING_API_KEY}` } : {})
      },
      body: JSON.stringify({ orders })
    });
    return { updates: Array.isArray(payload.updates) ? payload.updates : [] };
  }

  return {
    updates: orders.map(inferTrackingStatus),
    warning: 'Tracking provider is not configured. Returning local inferred status.'
  };
}

function readLocalOrders() {
  const filePath = path.join(ROOT, 'orders-extracted.json');
  if (!fs.existsSync(filePath)) return [];
  return JSON.parse(fs.readFileSync(filePath, 'utf8'));
}

function extractOrderFromGmailMessage(message) {
  const headers = Object.fromEntries((message.payload.headers || []).map(h => [h.name.toLowerCase(), h.value]));
  const subject = headers.subject || '';
  const from = headers.from || '';
  const body = getMessageBody(message.payload);
  const text = `${subject}\n${body}`;
  const lower = text.toLowerCase();
  const orderId = matchFirst(text, [
    /order id:\s*#?([A-Z]{2,}-[\d-]+)/i,
    /\(#([A-Z]{2,}-[\d-]+)\)/i,
    /order number:\s*([A-Z0-9.-]+)/i,
    /\border\s+(\d{8,})\b/i,
    /package\s+([A-Z]{1,4}\d{6,}[A-Z0-9]*)/i
  ]);
  const tracking = matchFirst(text, [
    /tracking number is\s*([A-Z0-9-]*\d[A-Z0-9-]{5,})/i,
    /מספר מעקב[:\s]+([A-Z0-9-]*\d[A-Z0-9-]{5,})/i,
    /tracking[:\s#]+([A-Z0-9-]*\d[A-Z0-9-]{5,})/i,
    /package\s+([A-Z]{1,4}\d{6,}[A-Z0-9]*)/i
  ]);
  const amount = Number((matchFirst(text, [/₪\s?([\d,.]+)/, /([\d,.]+)\s?ILS/i]) || '').replace(/,/g, '')) || 0;
  const trackingUrl = matchFirst(body, [/\[Track your order\]\((https?:\/\/[^)]+)\)/i, /(https?:\/\/\S*tracking\S*)/i]) || '';
  const expectedDateText = matchFirst(text, [/delivered after ([A-Z][a-z]+ \d{1,2})/i]);
  const emailDate = Number(message.internalDate) ? new Date(Number(message.internalDate)) : new Date();

  if (!isLikelyOrderEmail({ subject, from, text, orderId, tracking, amount, trackingUrl })) return null;

  return {
    id: `mail-${orderId || tracking || message.id}`,
    name: inferName(subject, from),
    store: inferStore(from, subject),
    category: 'אחר',
    date: emailDate.toISOString().split('T')[0],
    amount,
    currency: 'ILS',
    status: lower.includes('delivered') || lower.includes('נמסר') ? 'delivered' :
      lower.includes('shipped') || lower.includes('נשלח') ? 'transit' : 'processing',
    tracking: tracking || orderId || '',
    trackingUrl,
    currentLocation: tracking ? 'נשלחה עם חברת שילוח' : '',
    locationDetails: compactLines([
      subject,
      tracking ? `מספר מעקב: ${tracking}` : '',
      orderId ? `מספר הזמנה: ${orderId}` : '',
      expectedDateText ? `מידע מהספק: אחרי ${expectedDateText}` : ''
    ]),
    syncSource: 'מיילים לא נקראו',
    createdAt: new Date().toISOString(),
    updatedAt: new Date().toISOString()
  };
}

function extractOrderFromOutlookMessage(message) {
  const subject = message.subject || '';
  const from = message.from && message.from.emailAddress
    ? `${message.from.emailAddress.name || ''} <${message.from.emailAddress.address || ''}>`
    : '';
  const body = stripHtml(message.body && message.body.content ? message.body.content : message.bodyPreview || '');
  const text = `${subject}\n${body}`;
  const lower = text.toLowerCase();
  const orderId = matchFirst(text, [
    /order id:\s*#?([A-Z]{2,}-[\d-]+)/i,
    /order number:\s*([A-Z0-9.-]+)/i,
    /מספר הזמנה[:\s]+([A-Z0-9.-]+)/i,
    /\border\s+(\d{8,})\b/i,
    /package\s+([A-Z]{1,4}\d{6,}[A-Z0-9]*)/i
  ]);
  const tracking = matchFirst(text, [
    /tracking number is\s*([A-Z0-9-]*\d[A-Z0-9-]{5,})/i,
    /tracking[:\s#]+([A-Z0-9-]*\d[A-Z0-9-]{5,})/i,
    /מספר מעקב[:\s]+([A-Z0-9-]*\d[A-Z0-9-]{5,})/i,
    /package\s+([A-Z]{1,4}\d{6,}[A-Z0-9]*)/i
  ]);
  const amount = Number((matchFirst(text, [/₪\s?([\d,.]+)/, /([\d,.]+)\s?ILS/i]) || '').replace(/,/g, '')) || 0;
  const emailDate = message.receivedDateTime ? new Date(message.receivedDateTime) : new Date();

  if (!isLikelyOrderEmail({ subject, from, text, orderId, tracking, amount, trackingUrl: message.webLink || '' })) return null;

  return {
    id: `outlook-${orderId || tracking || message.id}`,
    name: inferName(subject, from),
    store: inferStore(from, subject),
    category: 'אחר',
    date: emailDate.toISOString().split('T')[0],
    amount,
    currency: 'ILS',
    status: lower.includes('delivered') || lower.includes('נמסר') ? 'delivered' :
      lower.includes('shipped') || lower.includes('נשלח') ? 'transit' : 'processing',
    tracking: tracking || orderId || '',
    trackingUrl: message.webLink || '',
    currentLocation: tracking ? 'נשלחה עם חברת שילוח' : '',
    locationDetails: compactLines([
      subject,
      tracking ? `מספר מעקב: ${tracking}` : '',
      orderId ? `מספר הזמנה: ${orderId}` : ''
    ]),
    syncSource: 'Outlook לא נקרא',
    createdAt: new Date().toISOString(),
    updatedAt: new Date().toISOString()
  };
}

function isLikelyOrderEmail({ subject, from, text, orderId, tracking, amount, trackingUrl }) {
  const subjectLower = subject.toLowerCase();
  const fromLower = from.toLowerCase();
  const textLower = text.toLowerCase();
  const knownCommerceSender = [
    'temu',
    'aliexpress',
    'amazon',
    'paypal',
    'ebay',
    'ksp',
    'ivory',
    'super-pharm',
    'madi',
    'next retail'
  ].some(sender => fromLower.includes(sender) || subjectLower.includes(sender));
  const subjectOrderSignal = [
    'order',
    'shipped',
    'shipment',
    'delivery',
    'tracking',
    'receipt',
    'invoice',
    'הזמנה',
    'משלוח',
    'מעקב',
    'קבלה',
    'חשבונית'
  ].some(word => subjectLower.includes(word));
  const bodyOrderSignal = [
    'order id',
    'order number',
    'tracking number',
    'מספר הזמנה',
    'מספר מעקב',
    'נשלחה',
    'המשלוח'
  ].some(word => textLower.includes(word));
  const newsletterSignal = [
    'advertisement',
    'ad:',
    'promotion',
    'sale',
    'deal',
    'unsubscribe',
    'newsletter',
    'עדכונים',
    'מכירים את הכלי',
    'verify your email',
    'אשר את האימייל'
  ].some(word => textLower.includes(word));

  if (tracking || orderId) return true;
  if (newsletterSignal) return false;
  if (knownCommerceSender && (subjectOrderSignal || bodyOrderSignal || amount > 0)) return true;
  if (subjectOrderSignal && amount > 0) return true;
  return false;
}

function inferTrackingStatus(order) {
  const hasTrackingLink = Boolean(order.trackingUrl);
  return {
    id: order.id,
    status: order.status || (order.tracking ? 'transit' : 'processing'),
    currentLocation: order.currentLocation || (order.tracking ? 'נמצא במעקב אצל חברת השילוח' : 'אין מספר מעקב'),
    locationDetails: compactLines([
      order.locationDetails,
      order.tracking ? `מספר מעקב: ${order.tracking}` : '',
      hasTrackingLink ? 'יש קישור מעקב חיצוני לפתיחה ידנית.' : 'לא הוגדר ספק מעקב חי בשרת.'
    ]),
    trackingStatusSource: hasTrackingLink ? 'tracking-link' : 'local-inference',
    trackingCheckedAt: new Date().toISOString()
  };
}

function dedupeOrders(orders) {
  const result = [];
  const seen = new Map();
  orders.forEach(order => {
    const keys = getOrderKeys(order);
    const existingIndex = keys.map(key => seen.get(key)).find(index => index != null);
    if (existingIndex == null) {
      const index = result.length;
      result.push(order);
      keys.forEach(key => seen.set(key, index));
      return;
    }

    result[existingIndex] = mergeOrderRecords(result[existingIndex], order);
    getOrderKeys(result[existingIndex]).forEach(key => seen.set(key, existingIndex));
  });
  return result;
}

function getOrderKeys(order) {
  const keys = [];
  if (order.id) keys.push(`id:${order.id}`);
  if (order.tracking) keys.push(`tracking:${String(order.tracking).toLowerCase()}`);
  const text = [order.trackingUrl, order.notes, order.locationDetails, order.name].filter(Boolean).join(' ');
  const refs = text.match(/\b(?:PO-\d{3}-\d+|\d{10,}|GPA\.[\d.-]+|[A-Z]{1,4}\d{6,}[A-Z0-9]*)\b/g) || [];
  refs.forEach(ref => keys.push(`ref:${ref.toLowerCase()}`));
  return [...new Set(keys)];
}

function mergeOrderRecords(current, next) {
  const tracking = chooseTracking(current.tracking, next.tracking);
  return {
    ...current,
    ...Object.fromEntries(Object.entries(next).filter(([, value]) => value !== '' && value != null && value !== 0)),
    tracking,
    amount: current.amount || next.amount || 0,
    locationDetails: compactLines([current.locationDetails, next.locationDetails]),
    notes: compactLines([current.notes, next.notes]),
    updatedAt: new Date().toISOString()
  };
}

function chooseTracking(currentTracking, nextTracking) {
  const current = currentTracking || '';
  const next = nextTracking || '';
  if (!current) return next;
  if (!next) return current;
  if (isOrderReference(current) && !isOrderReference(next)) return next;
  return current;
}

function isOrderReference(value) {
  return /^PO-\d{3}-/i.test(value) || /^\d{10,}$/.test(value) || /^GPA\./i.test(value);
}

async function getGmailAccessToken() {
  const body = new URLSearchParams({
    client_id: process.env.GMAIL_CLIENT_ID,
    client_secret: process.env.GMAIL_CLIENT_SECRET,
    refresh_token: process.env.GMAIL_REFRESH_TOKEN,
    grant_type: 'refresh_token'
  }).toString();

  const token = await requestJson('https://oauth2.googleapis.com/token', {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body
  });
  return token.access_token;
}

async function getOutlookAccessToken() {
  const tenant = process.env.OUTLOOK_TENANT_ID || 'common';
  const params = {
    client_id: process.env.OUTLOOK_CLIENT_ID,
    refresh_token: process.env.OUTLOOK_REFRESH_TOKEN,
    grant_type: 'refresh_token',
    scope: process.env.OUTLOOK_SCOPE || 'https://graph.microsoft.com/Mail.Read offline_access'
  };
  if (process.env.OUTLOOK_CLIENT_SECRET) params.client_secret = process.env.OUTLOOK_CLIENT_SECRET;

  let token;
  try {
    token = await requestOutlookToken(tenant, params);
  } catch (err) {
    if (!String(err.message).includes('AADSTS700025')) throw err;
    const publicClientParams = { ...params };
    delete publicClientParams.client_secret;
    token = await requestOutlookToken(tenant, publicClientParams);
  }
  return token.access_token;
}

function requestOutlookToken(tenant, params) {
  return requestJson(`https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams(params).toString()
  });
}

function gmailRequest(pathname, accessToken) {
  return requestJson(`https://gmail.googleapis.com${pathname}`, {
    headers: { Authorization: `Bearer ${accessToken}` }
  });
}

function requestJson(url, options = {}) {
  return new Promise((resolve, reject) => {
    const parsed = new URL(url);
    const lib = parsed.protocol === 'https:' ? https : http;
    const req = lib.request(parsed, options, res => {
      let data = '';
      res.setEncoding('utf8');
      res.on('data', chunk => data += chunk);
      res.on('end', () => {
        if (res.statusCode < 200 || res.statusCode >= 300) {
          return reject(new Error(`Request failed with ${res.statusCode}: ${data}`));
        }
        try {
          resolve(data ? JSON.parse(data) : {});
        } catch (err) {
          reject(err);
        }
      });
    });
    req.on('error', reject);
    if (options.body) req.write(options.body);
    req.end();
  });
}

function getMessageBody(part) {
  const chunks = [];
  collectBodyParts(part, chunks);
  return chunks.join('\n');
}

function collectBodyParts(part, chunks) {
  if (!part) return;
  if (part.body && part.body.data) chunks.push(decodeBase64Url(part.body.data));
  (part.parts || []).forEach(child => collectBodyParts(child, chunks));
}

function decodeBase64Url(value) {
  return Buffer.from(value.replace(/-/g, '+').replace(/_/g, '/'), 'base64').toString('utf8');
}

function inferName(subject, from) {
  if (/temu/i.test(from)) return 'הזמנת Temu';
  return subject.replace(/\s*\([^)]*\)\s*/g, '').slice(0, 80) || 'הזמנה מהמייל';
}

function inferStore(from, subject) {
  const text = `${from} ${subject}`.toLowerCase();
  if (text.includes('temu')) return 'Temu';
  if (text.includes('aliexpress')) return 'AliExpress';
  if (text.includes('amazon')) return 'Amazon';
  if (text.includes('paypal')) return 'PayPal';
  return from.split('<')[0].trim() || 'לא ידוע';
}

function stripHtml(value) {
  return String(value)
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/p>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/g, ' ')
    .replace(/&amp;/g, '&')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/\s+\n/g, '\n')
    .replace(/[ \t]{2,}/g, ' ')
    .trim();
}

function matchFirst(text, patterns) {
  for (const pattern of patterns) {
    const match = text.match(pattern);
    if (match) return match[1];
  }
  return '';
}

function compactLines(lines) {
  return lines.filter(Boolean).join('\n');
}

function readJson(req) {
  return new Promise((resolve, reject) => {
    let data = '';
    req.setEncoding('utf8');
    req.on('data', chunk => data += chunk);
    req.on('end', () => {
      try {
        resolve(data ? JSON.parse(data) : {});
      } catch (err) {
        reject(err);
      }
    });
    req.on('error', reject);
  });
}

function sendJson(res, payload, status = 200) {
  res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8' });
  res.end(JSON.stringify(payload, null, 2));
}

function sendText(res, text, status = 200) {
  res.writeHead(status, { 'Content-Type': 'text/plain; charset=utf-8' });
  res.end(text);
}
