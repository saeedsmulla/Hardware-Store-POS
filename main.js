const { app, BrowserWindow, ipcMain, dialog, Menu, shell, clipboard } = require('electron');
const { autoUpdater } = require('electron-updater');
const log = require('electron-log');
const { execFile } = require('child_process');
const path = require('path');
const fs = require('fs');
const crypto = require('crypto');
const dns = require('dns').promises;
const initSqlJs = require('sql.js');
const XLSX = require('xlsx');
const nodemailer = require('nodemailer');
const http = require('http');
const https = require('https');
const QRCode = require('qrcode');
const pino = require('pino');
let baileysModulePromise = null;
async function getBaileys() {
  if (!baileysModulePromise) {
    baileysModulePromise = import('@whiskeysockets/baileys');
  }
  return baileysModulePromise;
}

let waSock = null;
let waConnecting = false;
let waConnected = false;
let waUserJid = '';
let waLatestQrDataUrl = '';
let waLastError = '';
let waManualLogout = false;

function getWaAuthDir() {
  return path.join(app.getPath('userData'), 'baileys_auth');
}

function getWaStatusPayload() {
  return {
    connected: Boolean(waConnected && waSock),
    connecting: Boolean(waConnecting),
    userJid: waUserJid || '',
    qrDataUrl: waLatestQrDataUrl || '',
    lastError: waLastError || ''
  };
}

let mainWindow = null;

function broadcastWaStatus() {
  const payload = getWaStatusPayload();
  if (mainWindow && !mainWindow.isDestroyed()) {
    mainWindow.webContents.send('wa:status', payload);
  }
}

const DEFAULT_GDRIVE_FOLDER_NAME = 'Hardware Store POS Backups';

let SQL;
let db;
let dbPath;
let currentUser = null;

function hashPassword(password) {
  return crypto.createHash('sha256').update(String(password)).digest('hex');
}

function formatLocalTimestamp(dateObj = new Date()) {
  const pad = (n) => String(n).padStart(2, '0');
  return `${dateObj.getFullYear()}-${pad(dateObj.getMonth() + 1)}-${pad(dateObj.getDate())} ${pad(dateObj.getHours())}:${pad(dateObj.getMinutes())}:${pad(dateObj.getSeconds())}`;
}

function saveDatabase() {
  if (!db || !dbPath) return;
  const data = db.export();
  fs.writeFileSync(dbPath, Buffer.from(data));
}

function queryAll(sql, params = []) {
  const stmt = db.prepare(sql);
  stmt.bind(params);
  const rows = [];
  while (stmt.step()) {
    rows.push(stmt.getAsObject());
  }
  stmt.free();
  return rows;
}

function getSetting(key, fallback = '') {
  const rows = queryAll('SELECT value FROM app_settings WHERE key = ?', [key]);
  return rows.length > 0 ? rows[0].value : fallback;
}

function setSetting(key, value) {
  db.run(
    `INSERT INTO app_settings (key, value) VALUES (?, ?)
     ON CONFLICT(key) DO UPDATE SET value = excluded.value`,
    [key, String(value ?? '')]
  );
}

function ensureColumn(tableName, columnName, definitionSql) {
  const cols = queryAll(`PRAGMA table_info(${tableName})`).map((c) => c.name);
  if (!cols.includes(columnName)) {
    db.run(`ALTER TABLE ${tableName} ADD COLUMN ${columnName} ${definitionSql}`);
  }
}

function requireAuth() {
  if (!currentUser) {
    throw new Error('Please sign in first.');
  }
}

function requireSuperAdmin() {
  requireAuth();
  if (currentUser.role !== 'super_admin') {
    throw new Error('This action requires Super Admin access.');
  }
}

function isAdminSession() {
  return Boolean(currentUser && currentUser.role === 'super_admin');
}

function normalizePhone(phone) {
  const digits = String(phone || '').replace(/\D/g, '').trim();
  if (digits.length === 12 && digits.startsWith('91')) {
    return digits.slice(2);
  }
  if (digits.length === 11 && digits.startsWith('0')) {
    return digits.slice(1);
  }
  return digits;
}

function isValidMobile(phone) {
  return /^[6-9]\d{9}$/.test(normalizePhone(phone));
}

function isValidEmail(email) {
  const clean = String(email || '').trim();
  if (!clean) return false;
  return /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(clean);
}

function normalizePaymentMode(mode) {
  const clean = String(mode || '').trim().toUpperCase();
  if (clean === 'UPI' || clean === 'CASH' || clean === 'CARD') {
    return clean;
  }
  throw new Error('Please select a valid payment mode: UPI, Cash, or Card.');
}

async function checkInternetAccess() {
  try {
    await dns.lookup('dns.google');
    return true;
  } catch (_err) {
    return false;
  }
}

function runScheduledLocalAutoBackupIfDue() {
  if (!db || !dbPath || !fs.existsSync(dbPath)) return;
  const freq = getSetting('local_auto_backup_freq', 'never');
  if (freq === 'never') return;

  const lastStr = getSetting('last_local_backup_at', '');
  const nowMs = Date.now();
  const intervalMap = {
    daily: 24 * 60 * 60 * 1000,
    weekly: 7 * 24 * 60 * 60 * 1000,
    monthly: 30 * 24 * 60 * 60 * 1000
  };
  const requiredMs = intervalMap[freq] || 24 * 60 * 60 * 1000;
  const lastMs = lastStr ? new Date(lastStr.replace(' ', 'T')).getTime() : 0;

  if (!lastMs || Number.isNaN(lastMs) || nowMs - lastMs >= requiredMs) {
    saveDatabase();
    const autoDir = path.join(app.getPath('userData'), 'auto_backups');
    fs.mkdirSync(autoDir, { recursive: true });
    const stamp = formatLocalTimestamp().replace(/[: ]/g, '-');
    const dest = path.join(autoDir, `auto-backup-${freq}-${stamp}.db`);
    fs.copyFileSync(dbPath, dest);
    setSetting('last_local_backup_at', formatLocalTimestamp());
    saveDatabase();
  }
}

function loadLocalDriveConfig() {
  const candidates = [
    path.join(__dirname, 'drive-oauth.local.json'),
    app.isPackaged ? path.join(process.resourcesPath, 'drive-oauth.local.json') : null,
    path.join(app.getPath('userData'), 'drive-oauth.local.json')
  ].filter(Boolean);

  for (const p of candidates) {
    if (fs.existsSync(p)) {
      try {
        return JSON.parse(fs.readFileSync(p, 'utf8'));
      } catch (_e) {}
    }
  }
  return {};
}

function getDriveClientCreds() {
  const localCfg = loadLocalDriveConfig();
  return {
    clientId:
      process.env.GOOGLE_DRIVE_CLIENT_ID ||
      localCfg.clientId ||
      getSetting('gdrive_client_id').trim() ||
      '',
    clientSecret:
      process.env.GOOGLE_DRIVE_CLIENT_SECRET ||
      localCfg.clientSecret ||
      getSetting('gdrive_client_secret').trim() ||
      ''
  };
}

function httpsJsonRequest(options, bodyString = null) {
  return new Promise((resolve, reject) => {
    const req = https.request(options, (res) => {
      let data = '';
      res.on('data', (chunk) => { data += chunk; });
      res.on('end', () => {
        try {
          const parsed = data ? JSON.parse(data) : {};
          if (res.statusCode >= 200 && res.statusCode < 300) {
            resolve(parsed);
          } else {
            reject(new Error(parsed.error_description || parsed.error?.message || `Google API error (${res.statusCode})`));
          }
        } catch (err) {
          reject(err);
        }
      });
    });
    req.on('error', reject);
    if (bodyString) req.write(bodyString);
    req.end();
  });
}

function httpsBinaryRequest(options) {
  return new Promise((resolve, reject) => {
    const req = https.request(options, (res) => {
      const chunks = [];
      res.on('data', (chunk) => chunks.push(chunk));
      res.on('end', () => {
        const bodyBuffer = Buffer.concat(chunks);
        if (res.statusCode >= 200 && res.statusCode < 300) {
          resolve(bodyBuffer);
        } else {
          let errMsg = `Google Drive download failed (${res.statusCode})`;
          try {
            const parsed = JSON.parse(bodyBuffer.toString('utf8'));
            errMsg = parsed.error?.message || errMsg;
          } catch (_e) {}
          reject(new Error(errMsg));
        }
      });
    });
    req.on('error', reject);
    req.end();
  });
}

function connectGoogleDriveViaBrowser() {
  return new Promise((resolve, reject) => {
    const { clientId, clientSecret } = getDriveClientCreds();
    if (!clientId || !clientId.endsWith('.apps.googleusercontent.com') || !clientSecret) {
      return reject(new Error('Google Drive OAuth Client ID and Secret are not configured in the app yet.'));
    }

    const server = http.createServer(async (req, res) => {
      try {
        const reqUrl = new URL(req.url, 'http://127.0.0.1');
        if (reqUrl.pathname !== '/oauth2callback') {
          res.writeHead(404);
          res.end('Not found');
          return;
        }

        const errorParam = reqUrl.searchParams.get('error');
        const code = reqUrl.searchParams.get('code');

        if (errorParam || !code) {
          res.writeHead(400, { 'Content-Type': 'text/html; charset=utf-8' });
          res.end('<h3>Google Drive connection cancelled.</h3><p>You can close this tab and return to Hardware Store POS.</p>');
          server.close();
          return reject(new Error(errorParam || 'Google Drive sign-in was cancelled.'));
        }

        const redirectUri = `http://127.0.0.1:${server.address().port}/oauth2callback`;
        const formBody = new URLSearchParams({
          client_id: clientId,
          client_secret: clientSecret,
          code,
          grant_type: 'authorization_code',
          redirect_uri: redirectUri
        }).toString();

        const tokenData = await httpsJsonRequest(
          {
            hostname: 'oauth2.googleapis.com',
            path: '/token',
            method: 'POST',
            headers: {
              'Content-Type': 'application/x-www-form-urlencoded',
              'Content-Length': Buffer.byteLength(formBody)
            }
          },
          formBody
        );

        if (!tokenData.refresh_token) {
          const msg = tokenData.error_description || tokenData.error || 'No refresh token returned by Google.';
          res.writeHead(400, { 'Content-Type': 'text/html; charset=utf-8' });
          res.end(`<h3>Connection failed.</h3><p>${msg}</p>`);
          server.close();
          return reject(new Error(msg));
        }

        let connectedEmail = '';
        if (tokenData.access_token) {
          try {
            const info = await httpsJsonRequest({
              hostname: 'www.googleapis.com',
              path: '/drive/v3/about?fields=user(emailAddress)',
              method: 'GET',
              headers: { Authorization: `Bearer ${tokenData.access_token}` }
            });
            connectedEmail = info?.user?.emailAddress || '';
          } catch (_e) {}
        }

        setSetting('gdrive_refresh_token', tokenData.refresh_token);
        setSetting('gdrive_connected_email', connectedEmail);
        saveDatabase();

        res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
        res.end('<h3>Google Drive Connected!</h3><p>Your backup account is linked. You can close this browser tab and return to Hardware Store POS.</p>');
        server.close();
        resolve({ ok: true, email: connectedEmail });
      } catch (err) {
        console.error('Google Drive OAuth callback error:', err);
        res.writeHead(500, { 'Content-Type': 'text/html; charset=utf-8' });
        res.end(`<h3>Connection failed.</h3><p>${err.message || 'Unknown error'}</p>`);
        server.close();
        reject(err);
      }
    });

    server.listen(0, '127.0.0.1', () => {
      const port = server.address().port;
      const redirectUri = `http://127.0.0.1:${port}/oauth2callback`;
      const authUrl =
        'https://accounts.google.com/o/oauth2/v2/auth?' +
        new URLSearchParams({
          client_id: clientId,
          redirect_uri: redirectUri,
          response_type: 'code',
          scope: 'https://www.googleapis.com/auth/drive.file',
          access_type: 'offline',
          prompt: 'consent'
        }).toString();

      shell.openExternal(authUrl);
    });

    setTimeout(() => {
      if (server.listening) {
        server.close();
        reject(new Error('Google sign-in timed out. Please try again.'));
      }
    }, 2 * 60 * 1000);
  });
}

async function getGoogleDriveAccessToken() {
  const { clientId, clientSecret } = getDriveClientCreds();
  const refreshToken = getSetting('gdrive_refresh_token').trim();

  if (!clientId || !clientSecret || !refreshToken) {
    throw new Error('Click "Connect / Switch Google Account" first to link Google Drive.');
  }

  const formBody = new URLSearchParams({
    client_id: clientId,
    client_secret: clientSecret,
    refresh_token: refreshToken,
    grant_type: 'refresh_token'
  }).toString();

  const tokenRes = await httpsJsonRequest(
    {
      hostname: 'oauth2.googleapis.com',
      path: '/token',
      method: 'POST',
      headers: {
        'Content-Type': 'application/x-www-form-urlencoded',
        'Content-Length': Buffer.byteLength(formBody)
      }
    },
    formBody
  );

  if (!tokenRes.access_token) {
    throw new Error('Could not refresh Google Drive access token. Please reconnect Google Account.');
  }
  return tokenRes.access_token;
}

async function getOrCreateGoogleDriveBackupFolder(accessToken) {
  const configuredFolder = getSetting('gdrive_backup_folder', '').trim() || DEFAULT_GDRIVE_FOLDER_NAME;

  const looksLikeFolderId = /^[A-Za-z0-9_-]{20,}$/.test(configuredFolder);
  if (looksLikeFolderId) {
    try {
      const folderMeta = await httpsJsonRequest({
        hostname: 'www.googleapis.com',
        path: `/drive/v3/files/${encodeURIComponent(configuredFolder)}?fields=id,name,mimeType,trashed`,
        method: 'GET',
        headers: { Authorization: `Bearer ${accessToken}` }
      });
      if (folderMeta && folderMeta.id && !folderMeta.trashed) {
        return { folderId: folderMeta.id, folderName: folderMeta.name || configuredFolder };
      }
    } catch (_err) {}
  }

  const escapedName = configuredFolder.replace(/\\/g, '\\\\').replace(/'/g, "\\'");
  const query = encodeURIComponent(
    `name = '${escapedName}' and mimeType = 'application/vnd.google-apps.folder' and trashed = false`
  );

  const searchRes = await httpsJsonRequest({
    hostname: 'www.googleapis.com',
    path: `/drive/v3/files?q=${query}&spaces=drive&fields=files(id,name)&pageSize=1`,
    method: 'GET',
    headers: { Authorization: `Bearer ${accessToken}` }
  });

  if (Array.isArray(searchRes.files) && searchRes.files.length > 0) {
    return { folderId: searchRes.files[0].id, folderName: searchRes.files[0].name };
  }

  const createBody = JSON.stringify({
    name: configuredFolder,
    mimeType: 'application/vnd.google-apps.folder'
  });

  const created = await httpsJsonRequest(
    {
      hostname: 'www.googleapis.com',
      path: '/drive/v3/files?fields=id,name',
      method: 'POST',
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': 'application/json; charset=UTF-8',
        'Content-Length': Buffer.byteLength(createBody)
      }
    },
    createBody
  );

  return { folderId: created.id, folderName: created.name || configuredFolder };
}

async function uploadDatabaseToGoogleDrive() {
  const online = await checkInternetAccess();
  if (!online) {
    throw new Error('No internet connection. Connect to the internet to upload backup to Google Drive.');
  }

  saveDatabase();
  const accessToken = await getGoogleDriveAccessToken();
  const { folderId, folderName } = await getOrCreateGoogleDriveBackupFolder(accessToken);
  const fileBuffer = fs.readFileSync(dbPath);
  const stamp = formatLocalTimestamp().replace(/[: ]/g, '-');
  const fileName = `hardware-store-backup-${stamp}.db`;
  const boundary = '----HardwarePOSBoundary' + Date.now();

  const metadata = {
    name: fileName,
    mimeType: 'application/octet-stream',
    ...(folderId ? { parents: [folderId] } : {})
  };

  const metadataPart =
    `--${boundary}\r\n` +
    `Content-Type: application/json; charset=UTF-8\r\n\r\n` +
    `${JSON.stringify(metadata)}\r\n`;

  const mediaHeader =
    `--${boundary}\r\n` +
    `Content-Type: application/octet-stream\r\n\r\n`;

  const closingPart = `\r\n--${boundary}--\r\n`;

  const payloadBuffer = Buffer.concat([
    Buffer.from(metadataPart, 'utf8'),
    Buffer.from(mediaHeader, 'utf8'),
    fileBuffer,
    Buffer.from(closingPart, 'utf8')
  ]);

  const uploaded = await new Promise((resolve, reject) => {
    const req = https.request(
      {
        hostname: 'www.googleapis.com',
        path: '/upload/drive/v3/files?uploadType=multipart',
        method: 'POST',
        headers: {
          Authorization: `Bearer ${accessToken}`,
          'Content-Type': `multipart/related; boundary=${boundary}`,
          'Content-Length': payloadBuffer.length
        }
      },
      (res) => {
        let raw = '';
        res.on('data', (c) => { raw += c; });
        res.on('end', () => {
          try {
            const parsed = raw ? JSON.parse(raw) : {};
            if (res.statusCode >= 200 && res.statusCode < 300) {
              resolve(parsed);
            } else {
              reject(new Error(parsed.error?.message || `Google Drive upload failed (${res.statusCode})`));
            }
          } catch (e) {
            reject(e);
          }
        });
      }
    );
    req.on('error', reject);
    req.write(payloadBuffer);
    req.end();
  });

  const nowStr = formatLocalTimestamp();
  setSetting('last_gdrive_backup_at', nowStr);
  saveDatabase();
  return { fileName, fileId: uploaded.id, folderName, uploadedAt: nowStr };
}

async function restoreLatestBackupFromGoogleDrive() {
  const online = await checkInternetAccess();
  if (!online) {
    throw new Error('No internet connection. Connect to the internet to restore backup from Google Drive.');
  }

  const accessToken = await getGoogleDriveAccessToken();
  const { folderId, folderName } = await getOrCreateGoogleDriveBackupFolder(accessToken);

  const parentClause = folderId ? `'${folderId}' in parents and ` : '';
  const query = encodeURIComponent(
    `${parentClause}name contains 'hardware-store-backup-' and trashed = false`
  );

  const listRes = await httpsJsonRequest({
    hostname: 'www.googleapis.com',
    path: `/drive/v3/files?q=${query}&spaces=drive&orderBy=createdTime%20desc&fields=files(id,name,createdTime)&pageSize=1`,
    method: 'GET',
    headers: { Authorization: `Bearer ${accessToken}` }
  });

  const latestFile = Array.isArray(listRes.files) && listRes.files.length > 0 ? listRes.files[0] : null;
  if (!latestFile || !latestFile.id) {
    throw new Error(`No backup file found in Google Drive folder "${folderName}".`);
  }

  const downloadedBuffer = await httpsBinaryRequest({
    hostname: 'www.googleapis.com',
    path: `/drive/v3/files/${encodeURIComponent(latestFile.id)}?alt=media`,
    method: 'GET',
    headers: { Authorization: `Bearer ${accessToken}` }
  });

  const candidateDb = new SQL.Database(new Uint8Array(downloadedBuffer));
  const check = candidateDb.exec(
    "SELECT name FROM sqlite_master WHERE type='table' AND name='items'"
  );
  if (!check.length || !check[0].values.length) {
    candidateDb.close();
    throw new Error(`Latest Google Drive file "${latestFile.name}" is not a valid Hardware Store backup.`);
  }

  db.close();
  db = candidateDb;
  ensureSchemaAndSeed();
  saveDatabase();

  return {
    ok: true,
    fileName: latestFile.name,
    folderName,
    createdTime: latestFile.createdTime || ''
  };
}

async function runScheduledGDriveAutoBackupIfDue() {
  if (!db || !dbPath || !fs.existsSync(dbPath)) return;
  const freq = getSetting('gdrive_auto_backup_freq', 'never');
  if (freq === 'never') return;

  const online = await checkInternetAccess();
  if (!online) return;

  const lastStr = getSetting('last_gdrive_backup_at', '');
  const nowMs = Date.now();
  const intervalMap = {
    daily: 24 * 60 * 60 * 1000,
    weekly: 7 * 24 * 60 * 60 * 1000,
    monthly: 30 * 24 * 60 * 60 * 1000
  };
  const requiredMs = intervalMap[freq] || 24 * 60 * 60 * 1000;
  const lastMs = lastStr ? new Date(lastStr.replace(' ', 'T')).getTime() : 0;

  if (!lastMs || Number.isNaN(lastMs) || nowMs - lastMs >= requiredMs) {
    try {
      await uploadDatabaseToGoogleDrive();
    } catch (_err) {}
  }
}

function getAnalyticsPeriodConfig(period) {
  const cleanPeriod = ['daily', 'weekly', 'monthly', 'yearly'].includes(period) ? period : 'daily';
  const now = new Date();
  const pad = (n) => String(n).padStart(2, '0');
  const toSqlDateTime = (d) =>
    `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
  const toDayKey = (d) =>
    `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  const toMonthKey = (d) =>
    `${d.getFullYear()}-${pad(d.getMonth() + 1)}`;
  const toYearKey = (d) =>
    `${d.getFullYear()}`;

  if (cleanPeriod === 'daily') {
    const start = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 13, 0, 0, 0);
    const prevStart = new Date(start.getTime() - 14 * 24 * 60 * 60 * 1000);
    const buckets = [];
    for (let i = 0; i < 14; i++) {
      const d = new Date(start.getFullYear(), start.getMonth(), start.getDate() + i);
      buckets.push({
        key: toDayKey(d),
        label: d.toLocaleDateString('en-IN', { day: '2-digit', month: 'short' })
      });
    }
    return {
      period: 'daily',
      startStr: toSqlDateTime(start),
      endStr: toSqlDateTime(now),
      prevStartStr: toSqlDateTime(prevStart),
      prevEndStr: toSqlDateTime(start),
      bucketType: 'day',
      buckets
    };
  }

  if (cleanPeriod === 'weekly') {
    const start = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 55, 0, 0, 0);
    const prevStart = new Date(start.getTime() - 56 * 24 * 60 * 60 * 1000);
    const buckets = [];
    for (let w = 0; w < 8; w++) {
      const wStart = new Date(start.getFullYear(), start.getMonth(), start.getDate() + w * 7);
      const wEnd = new Date(wStart.getFullYear(), wStart.getMonth(), wStart.getDate() + 6, 23, 59, 59);
      buckets.push({
        key: `W${w + 1}`,
        label: `${wStart.toLocaleDateString('en-IN', { day: '2-digit', month: 'short' })} - ${wEnd.toLocaleDateString('en-IN', { day: '2-digit', month: 'short' })}`,
        startMs: wStart.getTime(),
        endMs: wEnd.getTime()
      });
    }
    return {
      period: 'weekly',
      startStr: toSqlDateTime(start),
      endStr: toSqlDateTime(now),
      prevStartStr: toSqlDateTime(prevStart),
      prevEndStr: toSqlDateTime(start),
      bucketType: 'week',
      buckets
    };
  }

  if (cleanPeriod === 'monthly') {
    const start = new Date(now.getFullYear(), now.getMonth() - 11, 1, 0, 0, 0);
    const prevStart = new Date(now.getFullYear(), now.getMonth() - 23, 1, 0, 0, 0);
    const buckets = [];
    for (let m = 0; m < 12; m++) {
      const d = new Date(start.getFullYear(), start.getMonth() + m, 1);
      buckets.push({
        key: toMonthKey(d),
        label: d.toLocaleDateString('en-IN', { month: 'short', year: '2-digit' })
      });
    }
    return {
      period: 'monthly',
      startStr: toSqlDateTime(start),
      endStr: toSqlDateTime(now),
      prevStartStr: toSqlDateTime(prevStart),
      prevEndStr: toSqlDateTime(start),
      bucketType: 'month',
      buckets
    };
  }

  const start = new Date(now.getFullYear() - 4, 0, 1, 0, 0, 0);
  const prevStart = new Date(now.getFullYear() - 9, 0, 1, 0, 0, 0);
  const buckets = [];
  for (let y = 0; y < 5; y++) {
    const d = new Date(start.getFullYear() + y, 0, 1);
    buckets.push({
      key: toYearKey(d),
      label: String(d.getFullYear())
    });
  }
  return {
    period: 'yearly',
    startStr: toSqlDateTime(start),
    endStr: toSqlDateTime(now),
    prevStartStr: toSqlDateTime(prevStart),
    prevEndStr: toSqlDateTime(start),
    bucketType: 'year',
    buckets
  };
}

function mapTimestampToBucketKey(tsStr, cfg) {
  if (!tsStr) return null;
  const d = new Date(String(tsStr).replace(' ', 'T'));
  if (Number.isNaN(d.getTime())) return null;

  const pad = (n) => String(n).padStart(2, '0');
  if (cfg.bucketType === 'day') return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  if (cfg.bucketType === 'month') return `${d.getFullYear()}-${pad(d.getMonth() + 1)}`;
  if (cfg.bucketType === 'year') return `${d.getFullYear()}`;
  const ms = d.getTime();
  const found = cfg.buckets.find((b) => ms >= b.startMs && ms <= b.endMs);
  return found ? found.key : null;
}

function computeGrowthPct(currentVal, prevVal) {
  const curr = Number(currentVal) || 0;
  const prev = Number(prevVal) || 0;
  if (prev === 0) return curr > 0 ? 100 : 0;
  return Number((((curr - prev) / Math.abs(prev)) * 100).toFixed(1));
}

function buildAnalyticsDashboard(period = 'daily') {
  const cfg = getAnalyticsPeriodConfig(period);

  const billsInRange = queryAll(
    `SELECT * FROM bills
     WHERE COALESCE(doc_type, 'bill') = 'bill'
       AND created_at >= ? AND created_at <= ?
     ORDER BY created_at ASC`,
    [cfg.startStr, cfg.endStr]
  );

  const billsPrevRange = queryAll(
    `SELECT * FROM bills
     WHERE COALESCE(doc_type, 'bill') = 'bill'
       AND created_at >= ? AND created_at < ?`,
    [cfg.prevStartStr, cfg.prevEndStr]
  );

  const billItemsInRange = queryAll(
    `SELECT
       bi.*,
       b.created_at AS bill_created_at,
       COALESCE(i.purchase_price, 0) AS purchase_price,
       COALESCE(i.category, 'General') AS category
     FROM bill_items bi
     INNER JOIN bills b ON b.id = bi.bill_id
     LEFT JOIN items i ON i.id = bi.item_id
     WHERE COALESCE(b.doc_type, 'bill') = 'bill'
       AND b.created_at >= ? AND b.created_at <= ?`,
    [cfg.startStr, cfg.endStr]
  );

  const billItemsPrevRange = queryAll(
    `SELECT
       bi.*,
       COALESCE(i.purchase_price, 0) AS purchase_price
     FROM bill_items bi
     INNER JOIN bills b ON b.id = bi.bill_id
     LEFT JOIN items i ON i.id = bi.item_id
     WHERE COALESCE(b.doc_type, 'bill') = 'bill'
       AND b.created_at >= ? AND b.created_at < ?`,
    [cfg.prevStartStr, cfg.prevEndStr]
  );

  const restocksInRange = queryAll(
    `SELECT rl.*
     FROM restock_logs rl
     WHERE rl.restocked_at >= ? AND rl.restocked_at <= ?`,
    [cfg.startStr, cfg.endStr]
  );

  const allItems = queryAll('SELECT * FROM items');

  const billById = new Map(billsInRange.map((b) => [b.id, b]));
  const itemsSumByBillId = new Map();
  billItemsInRange.forEach((row) => {
    const prev = itemsSumByBillId.get(row.bill_id) || 0;
    itemsSumByBillId.set(row.bill_id, prev + (Number(row.line_total) || 0));
  });

  const seriesMap = new Map();
  cfg.buckets.forEach((b) => {
    seriesMap.set(b.key, {
      key: b.key,
      label: b.label,
      revenue: 0,
      profit: 0,
      discount: 0,
      billsCount: 0,
      soldQty: 0,
      soldValue: 0,
      restockQty: 0,
      restockValue: 0
    });
  });

  let totalRevenue = 0;
  let totalDiscount = 0;
  let totalCogs = 0;

  billsInRange.forEach((b) => {
    const itemSubtotal = Number(b.subtotal ?? b.grand_total ?? 0) || 0;
    const billDisc = Number(b.discount_amount || 0) || 0;
    const netProductSales = Math.max(0, itemSubtotal - billDisc);
    const disc = Number(b.total_discount_amount ?? b.discount_amount ?? 0) || 0;
    totalRevenue += netProductSales;
    totalDiscount += disc;

    const bKey = mapTimestampToBucketKey(b.created_at, cfg);
    if (bKey && seriesMap.has(bKey)) {
      const bucket = seriesMap.get(bKey);
      bucket.revenue = Number((bucket.revenue + netProductSales).toFixed(2));
      bucket.discount = Number((bucket.discount + disc).toFixed(2));
      bucket.billsCount += 1;
    }
  });

  const categoryMap = new Map();
  const productMap = new Map();

  billItemsInRange.forEach((row) => {
    const qty = Number(row.qty) || 0;
    const lineTotal = Number(row.line_total) || 0;
    const unitCost = Number(row.purchase_price) || 0;
    const lineCost = qty * unitCost;

    const parentBill = billById.get(row.bill_id);
    const overallBillDisc = parentBill ? (Number(parentBill.discount_amount) || 0) : 0;
    const billSubtotal = itemsSumByBillId.get(row.bill_id) || 0;
    const allocBillDisc = billSubtotal > 0 ? (lineTotal / billSubtotal) * overallBillDisc : 0;

    const netLineRevenue = Math.max(0, lineTotal - allocBillDisc);
    const lineProfit = netLineRevenue - lineCost;

    totalCogs += lineCost;

    const bKey = mapTimestampToBucketKey(row.bill_created_at, cfg);
    if (bKey && seriesMap.has(bKey)) {
      const bucket = seriesMap.get(bKey);
      bucket.profit = Number((bucket.profit + lineProfit).toFixed(2));
      bucket.soldQty = Number((bucket.soldQty + qty).toFixed(2));
      bucket.soldValue = Number((bucket.soldValue + lineTotal).toFixed(2));
    }

    const catName = String(row.category || 'General').trim() || 'General';
    const catCurr = categoryMap.get(catName) || { category: catName, revenue: 0, profit: 0, qty: 0 };
    catCurr.revenue = Number((catCurr.revenue + netLineRevenue).toFixed(2));
    catCurr.profit = Number((catCurr.profit + lineProfit).toFixed(2));
    catCurr.qty = Number((catCurr.qty + qty).toFixed(2));
    categoryMap.set(catName, catCurr);

    const pKey = String(row.item_name || 'Item').trim();
    const pCurr = productMap.get(pKey) || { name: pKey, revenue: 0, profit: 0, qty: 0 };
    pCurr.revenue = Number((pCurr.revenue + netLineRevenue).toFixed(2));
    pCurr.profit = Number((pCurr.profit + lineProfit).toFixed(2));
    pCurr.qty = Number((pCurr.qty + qty).toFixed(2));
    productMap.set(pKey, pCurr);
  });

  restocksInRange.forEach((rl) => {
    const qty = Number(rl.qty_added) || 0;
    if (qty <= 0) return;
    const pRate = Number(rl.purchase_price) || 0;
    const rVal = qty * pRate;
    const rKey = mapTimestampToBucketKey(rl.restocked_at, cfg);
    if (rKey && seriesMap.has(rKey)) {
      const bucket = seriesMap.get(rKey);
      bucket.restockQty = Number((bucket.restockQty + qty).toFixed(2));
      bucket.restockValue = Number((bucket.restockValue + rVal).toFixed(2));
    }
  });

  const netProfit = Number((totalRevenue - totalCogs).toFixed(2));
  const profitMarginPct = totalRevenue > 0 ? Number(((netProfit / totalRevenue) * 100).toFixed(1)) : 0;
  const billsCount = billsInRange.length;
  const avgOrderValue = billsCount > 0 ? Number((totalRevenue / billsCount).toFixed(2)) : 0;

  const prevRevenue = billsPrevRange.reduce((s, b) => {
    const sub = Number(b.subtotal ?? b.grand_total ?? 0) || 0;
    const disc = Number(b.discount_amount || 0) || 0;
    return s + Math.max(0, sub - disc);
  }, 0);
  const prevCogs = billItemsPrevRange.reduce(
    (s, r) => s + ((Number(r.qty) || 0) * (Number(r.purchase_price) || 0)),
    0
  );
  const prevProfit = prevRevenue - prevCogs;
  const prevBillsCount = billsPrevRange.length;
  const prevAvgOrder = prevBillsCount > 0 ? prevRevenue / prevBillsCount : 0;

  let stockPurchaseValue = 0;
  let stockRetailValue = 0;
  let healthyCount = 0;
  let lowStockCount = 0;
  let outOfStockCount = 0;

  allItems.forEach((it) => {
    const qty = Number(it.stock_qty) || 0;
    const pPrice = Number(it.purchase_price) || 0;
    const sPrice = Number(it.selling_price) || 0;
    stockPurchaseValue += qty * pPrice;
    stockRetailValue += qty * sPrice;

    if (qty <= 0) outOfStockCount += 1;
    else if (qty <= 10) lowStockCount += 1;
    else healthyCount += 1;
  });

  return {
    period: cfg.period,
    kpis: {
      revenue: Number(totalRevenue.toFixed(2)),
      revenueGrowthPct: computeGrowthPct(totalRevenue, prevRevenue),
      netProfit,
      profitGrowthPct: computeGrowthPct(netProfit, prevProfit),
      profitMarginPct,
      totalDiscount: Number(totalDiscount.toFixed(2)),
      billsCount,
      billsGrowthPct: computeGrowthPct(billsCount, prevBillsCount),
      avgOrderValue,
      avgOrderGrowthPct: computeGrowthPct(avgOrderValue, prevAvgOrder),
      stockPurchaseValue: Number(stockPurchaseValue.toFixed(2)),
      stockRetailValue: Number(stockRetailValue.toFixed(2)),
      totalCatalogItems: allItems.length
    },
    stockHealth: {
      healthy: healthyCount,
      lowStock: lowStockCount,
      outOfStock: outOfStockCount
    },
    series: Array.from(seriesMap.values()),
    categories: Array.from(categoryMap.values()).sort((a, b) => b.revenue - a.revenue),
    topProducts: Array.from(productMap.values()).sort((a, b) => b.revenue - a.revenue).slice(0, 5)
  };
}

function normalizeDiscount(type, value, baseAmount) {
  const cleanType = type === 'percent' || type === 'amount' ? type : 'none';
  const rawVal = Number(value);
  if (cleanType === 'none' || !Number.isFinite(rawVal) || rawVal <= 0) {
    return { disc_type: 'none', disc_value: 0, discount_amount: 0 };
  }
  if (cleanType === 'percent') {
    if (rawVal > 100) {
      throw new Error('Discount percentage cannot exceed 100%.');
    }
    const amt = Number(((baseAmount * rawVal) / 100).toFixed(2));
    return { disc_type: 'percent', disc_value: rawVal, discount_amount: amt };
  }
  const amt = Number(Math.min(baseAmount, rawVal).toFixed(2));
  return { disc_type: 'amount', disc_value: Number(rawVal.toFixed(2)), discount_amount: amt };
}

function normalizeGstRate(rawVal, fallback = 0) {
  if (rawVal === undefined || rawVal === null || String(rawVal).trim() === '') {
    return Number(fallback) || 0;
  }
  const num = Number(rawVal);
  if (!Number.isFinite(num) || num < 0 || num > 100) {
    throw new Error('GST rate must be between 0% and 100%.');
  }
  return Number(num.toFixed(2));
}

function normalizeShippingCharge(rawVal) {
  if (rawVal === undefined || rawVal === null || String(rawVal).trim() === '') {
    return 0;
  }
  const num = Number(rawVal);
  if (!Number.isFinite(num) || num < 0) {
    throw new Error('Shipping & packaging charge cannot be negative.');
  }
  return Number(num.toFixed(2));
}

function computeGstSlabBreakdown(lines, overallDiscType, overallDiscValue, gstEnabled, fallbackOverallRate = 0) {
  if (!gstEnabled) {
    return {
      gstMode: 'none',
      gstRate: 0,
      gstAmount: 0,
      slabs: []
    };
  }

  const subtotal = Number(
    lines.reduce((sum, l) => sum + (Number(l.line_total) || 0), 0).toFixed(2)
  );
  const overallDisc = normalizeDiscount(overallDiscType, overallDiscValue, subtotal);
  const overallDiscAmt = overallDisc.discount_amount;

  const hasPerItemRate = lines.some(
    (l) => l.gst_rate !== undefined && l.gst_rate !== null && String(l.gst_rate).trim() !== ''
  );

  const slabMap = new Map();
  let totalGst = 0;

  lines.forEach((l) => {
    const lineNet = Number(l.line_total) || 0;
    const rate = hasPerItemRate
      ? normalizeGstRate(l.gst_rate, fallbackOverallRate)
      : normalizeGstRate(fallbackOverallRate, 0);
    const allocDisc = subtotal > 0 ? (lineNet / subtotal) * overallDiscAmt : 0;
    const taxableLine = Number(Math.max(0, lineNet - allocDisc).toFixed(2));
    const lineGst = Number(((taxableLine * rate) / 100).toFixed(2));
    totalGst = Number((totalGst + lineGst).toFixed(2));

    const prev = slabMap.get(rate) || {
      rate,
      taxableAmount: 0,
      gstAmount: 0,
      cgstAmount: 0,
      sgstAmount: 0,
      totalWithGst: 0,
      itemCount: 0
    };
    prev.taxableAmount = Number((prev.taxableAmount + taxableLine).toFixed(2));
    prev.gstAmount = Number((prev.gstAmount + lineGst).toFixed(2));
    prev.cgstAmount = Number((prev.gstAmount / 2).toFixed(2));
    prev.sgstAmount = Number((prev.gstAmount / 2).toFixed(2));
    prev.totalWithGst = Number((prev.taxableAmount + prev.gstAmount).toFixed(2));
    prev.itemCount += 1;
    slabMap.set(rate, prev);
  });

  const slabs = Array.from(slabMap.values()).sort((a, b) => a.rate - b.rate);
  const effectiveRate = slabs.length === 1 ? slabs[0].rate : Number(fallbackOverallRate || 0);

  return {
    gstMode: hasPerItemRate ? 'per_item' : 'overall',
    gstRate: effectiveRate,
    gstAmount: totalGst,
    slabs
  };
}

function readSpreadsheetRows(filePath) {
  const workbook = XLSX.readFile(filePath);
  const firstSheetName = workbook.SheetNames[0];
  if (!firstSheetName) {
    throw new Error('The selected spreadsheet is empty.');
  }
  const sheet = workbook.Sheets[firstSheetName];
  return XLSX.utils.sheet_to_json(sheet, { defval: '' });
}

function ensureSchemaAndSeed() {
  db.run(`
    CREATE TABLE IF NOT EXISTS categories (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      name TEXT NOT NULL UNIQUE,
      created_at TEXT DEFAULT CURRENT_TIMESTAMP
    )
  `);

  db.run(`
    CREATE TABLE IF NOT EXISTS items (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      name TEXT NOT NULL,
      category TEXT NOT NULL DEFAULT 'General',
      unit TEXT NOT NULL DEFAULT 'pcs',
      purchase_price REAL NOT NULL DEFAULT 0,
      selling_price REAL NOT NULL DEFAULT 0,
      gst_rate REAL NOT NULL DEFAULT 0,
      stock_qty REAL NOT NULL DEFAULT 0,
      last_restocked_at TEXT,
      created_at TEXT DEFAULT CURRENT_TIMESTAMP
    )
  `);

  ensureColumn('items', 'category', "TEXT NOT NULL DEFAULT 'General'");
  ensureColumn('items', 'gst_rate', 'REAL NOT NULL DEFAULT 0');
  ensureColumn('items', 'last_restocked_at', 'TEXT');

  const catCount = queryAll('SELECT COUNT(*) AS cnt FROM categories')[0].cnt;
  if (Number(catCount) === 0) {
    ['General', 'Pipes & Fittings', 'Fasteners & Bolts', 'Electrical', 'Plumbing', 'Tools & Hardware'].forEach((c) => {
      db.run('INSERT OR IGNORE INTO categories (name) VALUES (?)', [c]);
    });
  }

  db.run(`
    CREATE TABLE IF NOT EXISTS customers (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      name TEXT NOT NULL,
      mobile TEXT NOT NULL UNIQUE,
      email TEXT DEFAULT '',
      address TEXT DEFAULT '',
      created_at TEXT DEFAULT CURRENT_TIMESTAMP
    )
  `);

  db.run(`
    CREATE TABLE IF NOT EXISTS vendors (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      vendor_name TEXT NOT NULL,
      mobile TEXT DEFAULT '',
      email TEXT DEFAULT '',
      address TEXT DEFAULT '',
      created_at TEXT DEFAULT CURRENT_TIMESTAMP
    )
  `);

  db.run(`
    CREATE TABLE IF NOT EXISTS restock_logs (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      item_id INTEGER NOT NULL,
      item_name TEXT NOT NULL,
      qty_added REAL NOT NULL,
      purchase_price REAL NOT NULL DEFAULT 0,
      vendor_id INTEGER,
      vendor_name TEXT DEFAULT '',
      note TEXT DEFAULT '',
      restocked_by TEXT DEFAULT 'admin',
      restocked_at TEXT DEFAULT CURRENT_TIMESTAMP
    )
  `);

  ensureColumn('restock_logs', 'vendor_id', 'INTEGER');
  ensureColumn('restock_logs', 'vendor_name', "TEXT DEFAULT ''");
  ensureColumn('restock_logs', 'note', "TEXT DEFAULT ''");

  db.run(`
    CREATE TABLE IF NOT EXISTS bills (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      doc_type TEXT NOT NULL DEFAULT 'bill',
      payment_mode TEXT NOT NULL DEFAULT 'CASH',
      customer_name TEXT NOT NULL DEFAULT 'Walk-in Customer',
      customer_mobile TEXT DEFAULT '',
      customer_email TEXT DEFAULT '',
      customer_address TEXT DEFAULT '',
      gross_total REAL NOT NULL DEFAULT 0,
      subtotal REAL NOT NULL DEFAULT 0,
      discount_type TEXT NOT NULL DEFAULT 'none',
      discount_value REAL NOT NULL DEFAULT 0,
      discount_amount REAL NOT NULL DEFAULT 0,
      total_discount_amount REAL NOT NULL DEFAULT 0,
      shipping_charge REAL NOT NULL DEFAULT 0,
      gst_enabled INTEGER NOT NULL DEFAULT 0,
      gst_mode TEXT NOT NULL DEFAULT 'none',
      gst_rate REAL NOT NULL DEFAULT 0,
      gst_amount REAL NOT NULL DEFAULT 0,
      gst_slabs_json TEXT DEFAULT '[]',
      hide_store_name INTEGER NOT NULL DEFAULT 0,
      grand_total REAL NOT NULL DEFAULT 0,
      created_by TEXT DEFAULT 'admin',
      created_at TEXT DEFAULT CURRENT_TIMESTAMP
    )
  `);

  ensureColumn('bills', 'doc_type', "TEXT NOT NULL DEFAULT 'bill'");
  ensureColumn('bills', 'payment_mode', "TEXT NOT NULL DEFAULT 'CASH'");
  ensureColumn('bills', 'customer_mobile', "TEXT DEFAULT ''");
  ensureColumn('bills', 'customer_email', "TEXT DEFAULT ''");
  ensureColumn('bills', 'customer_address', "TEXT DEFAULT ''");
  ensureColumn('bills', 'created_by', "TEXT DEFAULT 'admin'");
  ensureColumn('bills', 'gross_total', 'REAL NOT NULL DEFAULT 0');
  ensureColumn('bills', 'subtotal', 'REAL NOT NULL DEFAULT 0');
  ensureColumn('bills', 'discount_type', "TEXT NOT NULL DEFAULT 'none'");
  ensureColumn('bills', 'discount_value', 'REAL NOT NULL DEFAULT 0');
  ensureColumn('bills', 'discount_amount', 'REAL NOT NULL DEFAULT 0');
  ensureColumn('bills', 'total_discount_amount', 'REAL NOT NULL DEFAULT 0');
  ensureColumn('bills', 'shipping_charge', 'REAL NOT NULL DEFAULT 0');
  ensureColumn('bills', 'gst_enabled', 'INTEGER NOT NULL DEFAULT 0');
  ensureColumn('bills', 'gst_mode', "TEXT NOT NULL DEFAULT 'none'");
  ensureColumn('bills', 'gst_rate', 'REAL NOT NULL DEFAULT 0');
  ensureColumn('bills', 'gst_amount', 'REAL NOT NULL DEFAULT 0');
  ensureColumn('bills', 'gst_slabs_json', "TEXT DEFAULT '[]'");
  ensureColumn('bills', 'hide_store_name', 'INTEGER NOT NULL DEFAULT 0');

  db.run(`
    CREATE TABLE IF NOT EXISTS bill_items (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      bill_id INTEGER NOT NULL,
      item_id INTEGER NOT NULL,
      item_name TEXT NOT NULL,
      qty REAL NOT NULL,
      unit_price REAL NOT NULL,
      discount_type TEXT NOT NULL DEFAULT 'none',
      discount_value REAL NOT NULL DEFAULT 0,
      discount_amount REAL NOT NULL DEFAULT 0,
      gst_rate REAL NOT NULL DEFAULT 0,
      gst_amount REAL NOT NULL DEFAULT 0,
      line_total REAL NOT NULL
    )
  `);

  ensureColumn('bill_items', 'discount_type', "TEXT NOT NULL DEFAULT 'none'");
  ensureColumn('bill_items', 'discount_value', 'REAL NOT NULL DEFAULT 0');
  ensureColumn('bill_items', 'discount_amount', 'REAL NOT NULL DEFAULT 0');
  ensureColumn('bill_items', 'gst_rate', 'REAL NOT NULL DEFAULT 0');
  ensureColumn('bill_items', 'gst_amount', 'REAL NOT NULL DEFAULT 0');

  db.run(`
    CREATE TABLE IF NOT EXISTS users (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      username TEXT NOT NULL UNIQUE,
      password_hash TEXT NOT NULL,
      role TEXT NOT NULL DEFAULT 'staff',
      created_at TEXT DEFAULT CURRENT_TIMESTAMP
    )
  `);

  db.run(`
    CREATE TABLE IF NOT EXISTS app_settings (
      key TEXT PRIMARY KEY,
      value TEXT NOT NULL
    )
  `);

  const existingAdmins = queryAll("SELECT id FROM users WHERE role = 'super_admin'");
  if (existingAdmins.length === 0) {
    db.run(
      `INSERT OR IGNORE INTO users (username, password_hash, role)
       VALUES (?, ?, 'super_admin')`,
      ['admin', hashPassword('admin123')]
    );
  }
}

async function initDatabase() {
  const wasmPath = app.isPackaged
    ? path.join(process.resourcesPath, 'sql-wasm.wasm')
    : path.join(__dirname, 'node_modules', 'sql.js', 'dist', 'sql-wasm.wasm');

  SQL = await initSqlJs({
    locateFile: () => wasmPath
  });

  dbPath = path.join(app.getPath('userData'), 'hardware-store.db');

  if (fs.existsSync(dbPath)) {
    const fileBuffer = fs.readFileSync(dbPath);
    db = new SQL.Database(fileBuffer);
  } else {
    db = new SQL.Database();
  }

  ensureSchemaAndSeed();
  saveDatabase();
}

function createWindow() {
  const win = new BrowserWindow({
    width: 1380,
    height: 880,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false
    }
  });

  mainWindow = win;
  win.on('closed', () => {
    if (mainWindow === win) mainWindow = null;
  });

  win.loadFile('index.html');
}

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}


function numberToIndianWords(num) {
  const n = Math.floor(Math.abs(Number(num) || 0));
  if (n === 0) return 'Zero';
  const ones = ['', 'One', 'Two', 'Three', 'Four', 'Five', 'Six', 'Seven', 'Eight', 'Nine', 'Ten',
    'Eleven', 'Twelve', 'Thirteen', 'Fourteen', 'Fifteen', 'Sixteen', 'Seventeen', 'Eighteen', 'Nineteen'];
  const tens = ['', '', 'Twenty', 'Thirty', 'Forty', 'Fifty', 'Sixty', 'Seventy', 'Eighty', 'Ninety'];

  function twoDigitWords(val) {
    if (val < 20) return ones[val];
    return tens[Math.floor(val / 10)] + (val % 10 ? ' ' + ones[val % 10] : '');
  }

  function threeDigitWords(val) {
    const h = Math.floor(val / 100);
    const rem = val % 100;
    return (h ? ones[h] + ' Hundred' + (rem ? ' ' : '') : '') + (rem ? twoDigitWords(rem) : '');
  }

  let res = '';
  const crore = Math.floor(n / 10000000);
  const lakh = Math.floor((n % 10000000) / 100000);
  const thousand = Math.floor((n % 100000) / 1000);
  const rest = n % 1000;

  if (crore) res += twoDigitWords(crore) + ' Crore ';
  if (lakh) res += twoDigitWords(lakh) + ' Lakh ';
  if (thousand) res += twoDigitWords(thousand) + ' Thousand ';
  if (rest) res += threeDigitWords(rest);
  return res.trim();
}

function formatRupeesInWords(amount) {
  const num = Number(amount) || 0;
  const whole = Math.floor(num);
  const paise = Math.round((num - whole) * 100);
  let out = `INR ${numberToIndianWords(whole)} Rupees`;
  if (paise > 0) {
    out += ` and ${numberToIndianWords(paise)} Paise`;
  }
  return out + ' Only';
}

function sanitizeQrImageSrc(rawSrc) {
  const clean = String(rawSrc || '').trim();
  if (!clean) return '';
  if (/^data:image\/[a-zA-Z0-9.+-]+;base64,/i.test(clean) && clean.length > 40) {
    return clean;
  }
  if (clean.startsWith('file://')) return clean;
  if (fs.existsSync(clean)) {
    return 'file:///' + clean.replace(/\\/g, '/').replace(/^\/+/, '');
  }
  return '';
}

function renderBillHtmlForPrint(bill, items, config) {
  const isQuotation = String(bill.doc_type || 'bill') === 'quotation';
  const gstEnabled = Boolean(Number(bill.gst_enabled));
  const hideStoreName = Boolean(Number(bill.hide_store_name));
  const payMode = escapeHtml(String(bill.payment_mode || 'CASH').toUpperCase());

  const storeName = hideStoreName
    ? (isQuotation ? 'MATERIAL PRICE QUOTATION' : 'MATERIAL ESTIMATE')
    : escapeHtml(config.shop_name || 'Hardware Store');
  const storeAddress = hideStoreName ? '' : escapeHtml(config.store_address || '');
  const storePhone = hideStoreName ? '' : escapeHtml(config.sender_whatsapp || '');
  const storeEmail = hideStoreName ? '' : escapeHtml(config.sender_email || '');
  const storeGst = (hideStoreName || !gstEnabled) ? '' : escapeHtml(config.store_gst_number || '');

  let itemDiscSum = 0;
  let grossSum = 0;
  items.forEach((r) => {
    grossSum += (Number(r.qty) || 0) * (Number(r.unit_price) || 0);
    itemDiscSum += Number(r.discount_amount || 0);
  });

  const grossTotal = Number(bill.gross_total || grossSum);
  const subtotal = Number(bill.subtotal || (grossTotal - itemDiscSum));
  const billDiscAmt = Number(bill.discount_amount || 0);
  const totalDiscAmt = Number(bill.total_discount_amount ?? (itemDiscSum + billDiscAmt));
  const shippingCharge = Number(bill.shipping_charge || 0);
  const afterDiscount = Number(Math.max(0, subtotal - billDiscAmt).toFixed(2));
  const taxableAmount = afterDiscount;
  const gstRate = gstEnabled ? (Number(bill.gst_rate) || 0) : 0;
  const gstAmount = gstEnabled ? Number((bill.gst_amount ?? ((taxableAmount * gstRate) / 100)).toFixed(2)) : 0;
  const finalTotal = Number(bill.grand_total || (taxableAmount + gstAmount));

  const hasAnyDiscount = itemDiscSum > 0 || billDiscAmt > 0 || totalDiscAmt > 0;
  const qrSrc = (!isQuotation) ? sanitizeQrImageSrc(config.payment_qr_data || config.payment_qr_path) : '';
  const cellBorder = 'border:1px solid #cbd5e1;';
  const totalCgst = gstEnabled ? Number((gstAmount / 2).toFixed(2)) : 0;
  const totalSgst = gstEnabled ? Number((gstAmount / 2).toFixed(2)) : 0;
  const totalInWords = escapeHtml(formatRupeesInWords(finalTotal));
  const taxInWords = escapeHtml(formatRupeesInWords(gstAmount));

  let slabs = [];
  if (gstEnabled) {
    try {
      slabs = bill.gst_slabs_json ? JSON.parse(bill.gst_slabs_json) : [];
    } catch (_e) {
      slabs = [];
    }
    if (!Array.isArray(slabs) || slabs.length === 0) {
      slabs = [{
        rate: gstRate,
        taxableAmount,
        gstAmount,
        cgstAmount: Number((gstAmount / 2).toFixed(2)),
        sgstAmount: Number((gstAmount / 2).toFixed(2)),
        totalWithGst: Number((taxableAmount + gstAmount).toFixed(2))
      }];
    }
  }

  const docTitle = isQuotation
    ? (gstEnabled ? 'TAX QUOTATION' : 'QUOTATION')
    : (gstEnabled ? 'TAX INVOICE' : 'BILL OF SUPPLY');
  const docNumberText = isQuotation ? `QUOTE #${bill.id}` : `INV #${bill.id}`;

  // Distinct rich palette (Royal Indigo & Teal/Amber accents) different from reference sample
  const accentDark = isQuotation ? '#312e81' : (gstEnabled ? '#0f766e' : '#1e3a8a');
  const accentMid = isQuotation ? '#6d28d9' : (gstEnabled ? '#0d9488' : '#2563eb');
  const softHeaderBg = isQuotation ? '#eef2ff' : (gstEnabled ? '#f0fdfa' : '#eff6ff');
  const stripeBg = '#f8fafc';


  const itemRowsHtml = items.map((r, idx) => {
    const qty = Number(r.qty) || 0;
    const rate = Number(r.unit_price) || 0;
    const itemDisc = Number(r.discount_amount || 0);
    const lineNet = Number(r.line_total || 0);
    const rGstRate = Number(r.gst_rate || 0);
    const rGstAmt = Number(r.gst_amount || 0);
    const halfRate = (rGstRate / 2).toFixed(1).replace(/\.0$/, '');
    const halfAmt = (rGstAmt / 2).toFixed(2);
    const lineAmountWithGst = gstEnabled ? Number((lineNet + rGstAmt).toFixed(2)) : lineNet;

    return `
    <tr style="background:${idx % 2 === 1 ? stripeBg : '#ffffff'};">
      <td style="padding:8px 7px;${cellBorder}color:#475569;font-weight:600;">${idx + 1}</td>
      <td style="padding:8px 7px;${cellBorder}font-weight:700;color:#0f172a;">${escapeHtml(r.item_name)}</td>
      <td style="padding:8px 7px;${cellBorder}color:#334155;font-weight:600;">${Number(r.item_id) || '-'}</td>
      <td style="padding:8px 7px;${cellBorder}color:#0f172a;">${qty}</td>
      <td style="padding:8px 7px;${cellBorder}color:#0f172a;">₹${rate.toFixed(2)}</td>
      ${hasAnyDiscount ? `<td style="padding:8px 7px;${cellBorder}color:#059669;font-weight:600;">${itemDisc > 0 ? `-₹${itemDisc.toFixed(2)}` : '-'}</td>` : ''}
      ${gstEnabled ? `
        <td style="padding:8px 7px;${cellBorder}color:#0f766e;">
          <div><strong>₹${halfAmt}</strong> <span style="font-size:10.5px;color:#64748b;">(${halfRate}%)</span></div>
        </td>
        <td style="padding:8px 7px;${cellBorder}color:#0369a1;">
          <div><strong>₹${halfAmt}</strong> <span style="font-size:10.5px;color:#64748b;">(${halfRate}%)</span></div>
        </td>
      ` : ''}
      <td style="padding:8px 7px;${cellBorder}text-align:right;font-weight:700;color:#0f172a;">₹${lineAmountWithGst.toFixed(2)}</td>
    </tr>
  `;
  }).join('');

  const shippingRowHtml = shippingCharge > 0
    ? `
      <tr style="background:#fffbeb;">
       <td style="padding:8px 7px;${cellBorder}color:#92400e;">—</td>
       <td style="padding:8px 7px;${cellBorder}font-weight:700;color:#92400e;">Shipping &amp; Packaging</td>
       <td style="padding:8px 7px;${cellBorder}color:#92400e;">—</td>
       <td style="padding:8px 7px;${cellBorder}color:#92400e;">—</td>
       <td style="padding:8px 7px;${cellBorder}color:#92400e;">₹${shippingCharge.toFixed(2)}</td>
       ${hasAnyDiscount ? `<td style="padding:8px 7px;${cellBorder}color:#92400e;">-</td>` : ''}
       ${gstEnabled ? `
        <td style="padding:8px 7px;${cellBorder}color:#64748b;">-</td>
        <td style="padding:8px 7px;${cellBorder}color:#64748b;">-</td>
      ` : ''}
       <td style="padding:8px 7px;${cellBorder}text-align:right;font-weight:700;color:#92400e;">₹${shippingCharge.toFixed(2)}</td>
      </tr>
    `
    : '';

  const tableTotalRowHtml = `
    <tr style="background:${softHeaderBg};font-weight:800;color:${accentDark};">
      <td colspan="4" style="padding:6px 7px;${cellBorder}text-align:right;">TOTAL</td>
      <td style="padding:6px 7px;${cellBorder}">₹${afterDiscount.toFixed(2)}</td>
      ${hasAnyDiscount ? `<td style="padding:6px 7px;${cellBorder}color:#059669;">${totalDiscAmt > 0 ? `-₹${totalDiscAmt.toFixed(2)}` : '-'}</td>` : ''}
      ${gstEnabled ? `
        <td style="padding:6px 7px;${cellBorder}color:#0f766e;">₹${totalCgst.toFixed(2)}</td>
        <td style="padding:6px 7px;${cellBorder}color:#0369a1;">₹${totalSgst.toFixed(2)}</td>
      ` : ''}
      <td style="padding:6px 7px;${cellBorder}text-align:right;">₹${finalTotal.toFixed(2)}</td>
    </tr>
  `;

  const rightSummaryRows = [
    `<div style="display:flex;justify-content:space-between;padding:3px 0;"><span>Subtotal:</span><strong>₹${afterDiscount.toFixed(2)}</strong></div>`,
    shippingCharge > 0 ? `<div style="display:flex;justify-content:space-between;padding:3px 0;"><span>Shipping &amp; Packaging:</span><strong>₹${shippingCharge.toFixed(2)}</strong></div>` : '',
    (hasAnyDiscount && totalDiscAmt > 0) ? `<div style="display:flex;justify-content:space-between;padding:3px 0;color:#059669;"><span>Discount:</span><strong>-₹${totalDiscAmt.toFixed(2)}</strong></div>` : '',
    gstEnabled ? `<div style="display:flex;justify-content:space-between;padding:3px 0;color:#0f766e;"><span>Total CGST:</span><strong>+₹${totalCgst.toFixed(2)}</strong></div>` : '',
    gstEnabled ? `<div style="display:flex;justify-content:space-between;padding:3px 0;color:#0369a1;"><span>Total SGST:</span><strong>+₹${totalSgst.toFixed(2)}</strong></div>` : '',
    gstEnabled ? `<div style="display:flex;justify-content:space-between;padding:3px 0;color:${accentDark};font-weight:700;"><span>Total GST:</span><strong>+₹${gstAmount.toFixed(2)}</strong></div>` : '',
    !isQuotation ? `<div style="display:flex;justify-content:space-between;padding:3px 0;color:#334155;"><span>Paid Through:</span><strong>${payMode}</strong></div>` : ''
  ].filter(Boolean).join('');

  const qrBlockHtml = qrSrc
    ? `
    <div style="margin-bottom:8px;padding:6px 8px;background:#ffffff;border:1px solid #cbd5e1;border-radius:6px;display:inline-flex;flex-direction:column;align-items:center;gap:4px;">
      <img src="${qrSrc}" alt="QR Code" style="width:92px;height:92px;object-fit:contain;display:block;" />
      <span style="font-size:10.5px;font-weight:800;color:${accentDark};">Scan to Pay</span>
    </div>
  `
    : '';

  return `
  <!DOCTYPE html>
  <html>
  <head><meta charset="UTF-8" /></head>
  <body style="font-family:'Segoe UI',Arial,sans-serif;padding:14px 18px;color:#0f172a;background:#ffffff;">
    <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:20px;padding-bottom:14px;border-bottom:3px solid ${accentMid};">
      <div style="flex:1.2;">
        <div style="display:inline-block;background:${softHeaderBg};color:${accentDark};font-size:11px;font-weight:800;letter-spacing:0.08em;padding:3px 10px;border-radius:999px;margin-bottom:6px;border:1px solid ${accentMid}33;">${docTitle}</div>
        <div style="font-size:21px;font-weight:800;color:${accentDark};line-height:1.2;">${storeName}</div>
        ${storeAddress ? `<div style="font-size:12.5px;color:#334155;margin-top:5px;">${storeAddress}</div>` : ''}
        <div style="font-size:12px;color:#475569;margin-top:4px;">
          ${[
      storePhone ? `<strong>Phone:</strong> ${storePhone}` : '',
      storeEmail ? `<strong>Email:</strong> ${storeEmail}` : '',
      storeGst ? `<strong>GSTIN:</strong> ${storeGst}` : ''
    ].filter(Boolean).join(' &nbsp;|&nbsp; ')}
        </div>
      </div>

      <div style="text-align:right;min-width:190px;background:${softHeaderBg};padding:10px 14px;border-radius:10px;border:1px solid #cbd5e1;">
        <div style="font-size:15px;font-weight:800;color:${accentDark};">${docNumberText}</div>
        <div style="font-size:12px;color:#334155;margin-top:4px;"><strong>Date:</strong> ${escapeHtml(bill.created_at)}</div>
        <div style="font-size:12px;color:#334155;margin-top:3px;"><strong>State:</strong> Maharashtra (27)</div>
        ${isQuotation ? '' : `<div style="font-size:12px;color:#334155;margin-top:3px;"><strong>Paid Through:</strong> ${payMode}</div>`}
      </div>
    </div>

    <div style="margin:14px 0;padding:11px 14px;background:${stripeBg};border:1px solid #cbd5e1;border-left:4px solid ${accentMid};border-radius:8px;font-size:13px;">
      <div style="font-size:11px;font-weight:800;text-transform:uppercase;letter-spacing:0.06em;color:${accentMid};margin-bottom:4px;">${isQuotation ? 'Quotation To' : 'Bill To'}</div>
      <div>
        <strong>${escapeHtml(bill.customer_name)}</strong>
        ${bill.customer_mobile ? ` &nbsp;•&nbsp; <strong>Mobile:</strong> ${escapeHtml(bill.customer_mobile)}` : ''}
        ${bill.customer_email ? ` &nbsp;•&nbsp; <strong>Email:</strong> ${escapeHtml(bill.customer_email)}` : ''}
        ${bill.customer_address ? ` &nbsp;•&nbsp; <strong>Address:</strong> ${escapeHtml(bill.customer_address)}` : ''}
      </div>
    </div>

    <table style="width:100%;border-collapse:collapse;font-size:12px;border:1px solid #cbd5e1;margin-top:8px;">
      <thead>
        <tr style="background:${softHeaderBg};color:${accentDark};">
          <th style="padding:6px 6px;text-align:left;${cellBorder}border-bottom:2px solid ${accentMid};">#</th>
          <th style="padding:6px 6px;text-align:left;${cellBorder}border-bottom:2px solid ${accentMid};">Product / Item Name</th>
          <th style="padding:6px 6px;text-align:left;${cellBorder}border-bottom:2px solid ${accentMid};">HSN / ID</th>
          <th style="padding:6px 6px;text-align:left;${cellBorder}border-bottom:2px solid ${accentMid};">Qty</th>
          <th style="padding:6px 6px;text-align:left;${cellBorder}border-bottom:2px solid ${accentMid};">Rate</th>
          ${hasAnyDiscount ? `<th style="padding:6px 6px;text-align:left;${cellBorder}border-bottom:2px solid ${accentMid};">Discount</th>` : ''}
          ${gstEnabled ? `
            <th style="padding:6px 6px;text-align:left;${cellBorder}border-bottom:2px solid ${accentMid};">CGST</th>
            <th style="padding:6px 6px;text-align:left;${cellBorder}border-bottom:2px solid ${accentMid};">SGST</th>
          ` : ''}
          <th style="padding:6px 6px;text-align:right;${cellBorder}border-bottom:2px solid ${accentMid};">Amount</th>
        </tr>
      </thead>
      <tbody>
        ${itemRowsHtml}
        ${shippingRowHtml}
        ${tableTotalRowHtml}
      </tbody>
    </table>

    <div style="display:flex;justify-content:space-between;align-items:flex-end;gap:20px;margin-top:16px;flex-wrap:wrap;">
      <div style="flex:1.15;min-width:240px;font-size:12px;color:#334155;background:${stripeBg};padding:12px 14px;border-radius:8px;border:1px solid #cbd5e1;">
        ${qrBlockHtml}
        <div style="margin-bottom:8px;">
          <div style="font-size:11px;font-weight:800;text-transform:uppercase;color:${accentDark};">Amount Chargeable (in words)</div>
          <div style="font-weight:700;color:#0f172a;margin-top:2px;">${totalInWords}</div>
          ${gstEnabled ? `<div style="font-size:11.5px;color:#0f766e;margin-top:2px;"><strong>Tax Amount (in words):</strong> ${taxInWords}</div>` : ''}
        </div>
        <div style="border-top:1px dashed #cbd5e1;padding-top:8px;">
          <div style="font-weight:700;color:${accentDark};margin-bottom:2px;">Declaration</div>
          <div style="color:#475569;line-height:1.4;">${isQuotation
      ? 'We declare that this quotation is a tentative price estimate only and does not constitute a final sale or tax invoice.'
      : 'We declare that this invoice shows the actual price of the goods described and that all particulars are true and correct.'}</div>
        </div>
      </div>

      <div style="min-width:290px;background:${stripeBg};border:1px solid #cbd5e1;border-radius:10px;padding:12px 16px;font-size:12.5px;">
        ${rightSummaryRows}
        <div style="display:flex;justify-content:space-between;align-items:center;margin-top:8px;padding-top:8px;border-top:2px solid ${accentDark};font-size:16px;font-weight:800;color:${accentDark};">
          <span>Total Amount:</span>
          <span>₹${finalTotal.toFixed(2)}</span>
        </div>
        <div style="margin-top:18px;padding-top:10px;border-top:1px solid #cbd5e1;text-align:right;">
          <div style="font-size:11.5px;font-weight:700;color:#334155;">${hideStoreName ? 'For Authorised Desk' : `For ${storeName}`}</div>
          <div style="font-size:12px;font-weight:800;color:${accentDark};margin-top:22px;">Authorised Signatory</div>
        </div>
      </div>
    </div>
  </body>
  </html>
`;
}

async function buildBillPdfFile(bill, items, config) {
  const pdfDir = path.join(app.getPath('userData'), 'bills_pdf');
  fs.mkdirSync(pdfDir, { recursive: true });
  const prefix = String(bill.doc_type || 'bill') === 'quotation' ? 'Quotation' : 'Bill';
  const pdfPath = path.join(pdfDir, `${prefix}-${bill.id}-${Date.now()}.pdf`);

  const htmlContent = renderBillHtmlForPrint(bill, items, config);
  const printWin = new BrowserWindow({ show: false, webPreferences: { offscreen: true } });
  await printWin.loadURL(`data:text/html;charset=utf-8,${encodeURIComponent(htmlContent)}`);
  const pdfBuffer = await printWin.webContents.printToPDF({ printBackground: true });
  fs.writeFileSync(pdfPath, pdfBuffer);
  printWin.destroy();

  return pdfPath;
}

function sendUpdateStatus(payload) {
  if (mainWindow && !mainWindow.isDestroyed()) {
    mainWindow.webContents.send('update:status', payload);
  }
}

function setupAutoUpdater() {
  if (!app.isPackaged) return;

  autoUpdater.logger = log;
  log.transports.file.level = 'info';
  autoUpdater.autoDownload = true;

  autoUpdater.on('checking-for-update', () => {
    log.info('Checking for update...');
    sendUpdateStatus({ state: 'checking' });
  });

  autoUpdater.on('update-available', (info) => {
    log.info('Update available:', info.version);
    sendUpdateStatus({ state: 'available', version: info.version, percent: 0 });
  });

  autoUpdater.on('download-progress', (progress) => {
    sendUpdateStatus({
      state: 'downloading',
      percent: Math.round(progress.percent || 0)
    });
  });

  autoUpdater.on('update-downloaded', (info) => {
    log.info('Update downloaded:', info.version);
    sendUpdateStatus({ state: 'downloaded', version: info.version });
  });

  autoUpdater.on('update-not-available', () => {
    sendUpdateStatus({ state: 'idle' });
  });

  autoUpdater.on('error', (err) => {
    log.error('Auto-update error:', err);
    sendUpdateStatus({ state: 'error', message: err.message });
  });

  autoUpdater.checkForUpdates();
}

ipcMain.on('update:install-now', () => {
  autoUpdater.quitAndInstall(false, true);
});

ipcMain.handle('app:getVersion', () => app.getVersion());

app.whenReady().then(async () => {
  await initDatabase();

  if (app.isPackaged) {
    Menu.setApplicationMenu(null);
  }

  runScheduledLocalAutoBackupIfDue();
  await runScheduledGDriveAutoBackupIfDue();

  setInterval(async () => {
    runScheduledLocalAutoBackupIfDue();
    await runScheduledGDriveAutoBackupIfDue();
  }, 60 * 60 * 1000);

  // Auth, Password Reset & Store Settings
  ipcMain.handle('auth:listUsernames', () => {
    return queryAll('SELECT username FROM users ORDER BY id ASC').map((u) => u.username);
  });

  ipcMain.handle('auth:login', (_event, { username, password }) => {
    const cleanUser = String(username || '').trim();
    const cleanPass = String(password || '');
    if (!cleanUser || !cleanPass) {
      throw new Error('Please enter both username and password.');
    }

    const rows = queryAll(
      'SELECT id, username, role FROM users WHERE LOWER(username) = LOWER(?) AND password_hash = ?',
      [cleanUser, hashPassword(cleanPass)]
    );

    if (rows.length === 0) {
      throw new Error('Incorrect username or password.');
    }

    currentUser = rows[0];
    return currentUser;
  });

  ipcMain.handle('auth:logout', () => {
    currentUser = null;
    return { ok: true };
  });

  ipcMain.handle('auth:changePassword', (_event, { currentPassword, newPassword }) => {
    requireAuth();
    const curPass = String(currentPassword || '');
    const nextPass = String(newPassword || '');

    if (!curPass || !nextPass) {
      throw new Error('Please enter your current password and new password.');
    }
    if (nextPass.length < 4) {
      throw new Error('New password must be at least 4 characters long.');
    }

    const rows = queryAll(
      'SELECT id FROM users WHERE id = ? AND password_hash = ?',
      [Number(currentUser.id), hashPassword(curPass)]
    );

    if (rows.length === 0) {
      throw new Error('Current password is incorrect.');
    }

    db.run(
      'UPDATE users SET password_hash = ? WHERE id = ?',
      [hashPassword(nextPass), Number(currentUser.id)]
    );
    saveDatabase();
    return { ok: true };
  });

  ipcMain.handle('auth:recoverPassword', (_event, { username, recoveryCode, newPassword }) => {
    const cleanUser = String(username || '').trim();
    const cleanCode = String(recoveryCode || '').trim();
    const nextPass = String(newPassword || '');

    if (!cleanUser || !nextPass) {
      throw new Error('Please enter username and a new password.');
    }
    if (nextPass.length < 4) {
      throw new Error('New password must be at least 4 characters long.');
    }

    const userRows = queryAll('SELECT id, username, role FROM users WHERE LOWER(username) = LOWER(?)', [cleanUser]);
    if (userRows.length === 0) {
      throw new Error('No account found with that username.');
    }

    const savedCodeRow = queryAll("SELECT value FROM app_settings WHERE key = 'recovery_code'");
    const activeRecoveryCode = savedCodeRow.length > 0 ? savedCodeRow[0].value : 'STORE123';

    if (cleanCode !== activeRecoveryCode) {
      throw new Error('Invalid password recovery key.');
    }

    db.run(
      'UPDATE users SET password_hash = ? WHERE id = ?',
      [hashPassword(nextPass), Number(userRows[0].id)]
    );
    saveDatabase();
    return { ok: true, username: userRows[0].username };
  });

  ipcMain.handle('settings:getSenderConfig', () => {
    requireAuth();
    return {
      shop_name: getSetting('shop_name', 'Hardware Store'),
      store_address: getSetting('store_address', ''),
      store_gst_number: getSetting('store_gst_number', ''),
      default_gst_rate: Number(getSetting('default_gst_rate', '18')) || 18,
      sender_whatsapp: getSetting('sender_whatsapp', ''),
      sender_email: getSetting('sender_email', ''),
      sender_email_app_pass: getSetting('sender_email_app_pass', ''),
      recovery_code: isAdminSession() ? getSetting('recovery_code', 'STORE123') : '',
      local_auto_backup_freq: getSetting('local_auto_backup_freq', 'never'),
      last_local_backup_at: getSetting('last_local_backup_at', ''),
      gdrive_connected_email: getSetting('gdrive_connected_email', ''),
      gdrive_has_token: Boolean(getSetting('gdrive_refresh_token').trim()),
      gdrive_auto_backup_freq: getSetting('gdrive_auto_backup_freq', 'never'),
      last_gdrive_backup_at: getSetting('last_gdrive_backup_at', ''),
      gdrive_backup_folder: getSetting('gdrive_backup_folder', DEFAULT_GDRIVE_FOLDER_NAME),
      payment_qr_path: getSetting('payment_qr_path', ''),
      payment_qr_data: getSetting('payment_qr_data', '')
    };
  });

  ipcMain.handle('backup:saveLocalAutoConfig', (_event, freq) => {
    requireSuperAdmin();
    const valid = ['never', 'daily', 'weekly', 'monthly'];
    const cleanFreq = valid.includes(freq) ? freq : 'never';
    setSetting('local_auto_backup_freq', cleanFreq);
    saveDatabase();
    runScheduledLocalAutoBackupIfDue();
    return {
      ok: true,
      local_auto_backup_freq: cleanFreq,
      last_local_backup_at: getSetting('last_local_backup_at', '')
    };
  });

  ipcMain.handle('backup:openAutoFolder', () => {
    requireSuperAdmin();
    const autoDir = path.join(app.getPath('userData'), 'auto_backups');
    fs.mkdirSync(autoDir, { recursive: true });
    shell.openPath(autoDir);
    return { ok: true };
  });

  ipcMain.handle('gdrive:connectAccount', async () => {
    requireSuperAdmin();
    const online = await checkInternetAccess();
    if (!online) {
      throw new Error('No internet connection. Connect to the internet to sign in with Google Drive.');
    }
    return await connectGoogleDriveViaBrowser();
  });

  ipcMain.handle('gdrive:disconnectAccount', () => {
    requireSuperAdmin();
    setSetting('gdrive_refresh_token', '');
    setSetting('gdrive_connected_email', '');
    setSetting('gdrive_auto_backup_freq', 'never');
    saveDatabase();
    return { ok: true };
  });

  ipcMain.handle('gdrive:saveSchedule', (_event, gdrive_auto_backup_freq) => {
    requireSuperAdmin();
    const valid = ['never', 'daily', 'weekly', 'monthly'];
    const cleanFreq = valid.includes(gdrive_auto_backup_freq) ? gdrive_auto_backup_freq : 'never';
    setSetting('gdrive_auto_backup_freq', cleanFreq);
    saveDatabase();
    runScheduledGDriveAutoBackupIfDue();
    return {
      ok: true,
      gdrive_auto_backup_freq: cleanFreq,
      last_gdrive_backup_at: getSetting('last_gdrive_backup_at', '')
    };
  });

  ipcMain.handle('gdrive:uploadNow', async () => {
    requireSuperAdmin();
    return await uploadDatabaseToGoogleDrive();
  });

  ipcMain.handle('gdrive:saveFolder', (_event, folderName) => {
    requireSuperAdmin();
    const cleanFolder = String(folderName || '').trim() || DEFAULT_GDRIVE_FOLDER_NAME;
    setSetting('gdrive_backup_folder', cleanFolder);
    saveDatabase();
    return { ok: true, gdrive_backup_folder: cleanFolder };
  });

  ipcMain.handle('gdrive:restoreLatest', async () => {
    requireSuperAdmin();
    return await restoreLatestBackupFromGoogleDrive();
  });

  ipcMain.handle('analytics:getDashboard', (_event, period = 'daily') => {
    requireAuth();
    return buildAnalyticsDashboard(period);
  });

  ipcMain.handle('settings:saveSenderConfig', (_event, payload) => {
    requireAuth();
    const cleanShop = String(payload.shop_name || '').trim() || 'Hardware Store';
    const cleanAddress = String(payload.store_address || '').trim();
    const cleanGstNo = String(payload.store_gst_number || '').trim().toUpperCase();
    const cleanGstRate = normalizeGstRate(payload.default_gst_rate, 18);
    const cleanWa = normalizePhone(payload.sender_whatsapp);
    const cleanEmail = String(payload.sender_email || '').trim();
    const cleanAppPass = String(payload.sender_email_app_pass || '').replace(/\s+/g, '').trim();

    if (String(payload.sender_whatsapp || '').trim() && !isValidMobile(cleanWa)) {
      throw new Error('Please enter a valid 10-digit WhatsApp number.');
    }
    if (cleanEmail && !isValidEmail(cleanEmail)) {
      throw new Error('Please enter a valid sender email address.');
    }

    setSetting('shop_name', cleanShop);
    setSetting('store_address', cleanAddress);
    setSetting('store_gst_number', cleanGstNo);
    setSetting('default_gst_rate', String(cleanGstRate));
    setSetting('sender_whatsapp', cleanWa);
    setSetting('sender_email', cleanEmail);
    setSetting('sender_email_app_pass', cleanAppPass);

    if (payload.payment_qr_data !== undefined) {
      const rawQr = String(payload.payment_qr_data || '').trim();
      const qrFilePath = path.join(app.getPath('userData'), 'payment-qr-code.png');
      const match = rawQr.match(/^data:image\/([a-zA-Z0-9.+-]+);base64,(.+)$/i);
      if (match) {
        fs.writeFileSync(qrFilePath, Buffer.from(match[2], 'base64'));
        setSetting('payment_qr_path', qrFilePath);
        setSetting('payment_qr_data', rawQr);
      } else if (!rawQr) {
        if (fs.existsSync(qrFilePath)) {
          try { fs.unlinkSync(qrFilePath); } catch (_e) { }
        }
        setSetting('payment_qr_path', '');
        setSetting('payment_qr_data', '');
      }
    }

    saveDatabase();
    return { ok: true };
  });

  ipcMain.handle('settings:saveRecoveryCode', (_event, recoveryCode) => {
    requireSuperAdmin();
    const cleanCode = String(recoveryCode || '').trim();
    if (cleanCode.length < 4) {
      throw new Error('Recovery key must be at least 4 characters long.');
    }
    setSetting('recovery_code', cleanCode);
    saveDatabase();
    return { ok: true };
  });

  // Users (Super Admin)
  ipcMain.handle('users:list', () => {
    requireSuperAdmin();
    return queryAll('SELECT id, username, role, created_at FROM users ORDER BY id ASC');
  });

  ipcMain.handle('users:create', (_event, { username, password, role }) => {
    requireSuperAdmin();
    const cleanUser = String(username || '').trim();
    const cleanPass = String(password || '');
    const cleanRole = role === 'super_admin' ? 'super_admin' : 'staff';

    if (cleanUser.length < 3) {
      throw new Error('Username must be at least 3 characters long.');
    }
    if (cleanPass.length < 4) {
      throw new Error('Password must be at least 4 characters long.');
    }

    const dup = queryAll('SELECT id FROM users WHERE LOWER(username) = LOWER(?)', [cleanUser]);
    if (dup.length > 0) {
      throw new Error(`The username "${cleanUser}" is already taken.`);
    }

    db.run(
      'INSERT INTO users (username, password_hash, role) VALUES (?, ?, ?)',
      [cleanUser, hashPassword(cleanPass), cleanRole]
    );
    saveDatabase();
    return { ok: true };
  });

  ipcMain.handle('users:delete', (_event, userId) => {
    requireSuperAdmin();
    const targetId = Number(userId);
    if (currentUser && Number(currentUser.id) === targetId) {
      throw new Error('You cannot remove the account currently signed in.');
    }
    const targetRows = queryAll('SELECT id, role FROM users WHERE id = ?', [targetId]);
    if (targetRows.length === 0) {
      throw new Error('Selected user account was not found.');
    }
    if (targetRows[0].role === 'super_admin') {
      const adminCount = queryAll("SELECT COUNT(*) AS cnt FROM users WHERE role = 'super_admin'")[0].cnt;
      if (Number(adminCount) <= 1) {
        throw new Error('At least one Super Admin account must remain active.');
      }
    }

    db.run('DELETE FROM users WHERE id = ?', [targetId]);
    saveDatabase();
    return { ok: true };
  });

  // Customers (exclude quotations from customer billed counts & totals)
  ipcMain.handle('customers:list', () => {
    requireAuth();
    return queryAll(`
      SELECT
        c.*,
        COUNT(b.id) AS total_bills,
        COALESCE(SUM(b.grand_total), 0) AS total_spent
      FROM customers c
      LEFT JOIN bills b
        ON b.customer_mobile = c.mobile
       AND c.mobile != ''
       AND COALESCE(b.doc_type, 'bill') = 'bill'
      GROUP BY c.id
      ORDER BY c.name ASC
    `);
  });

  ipcMain.handle('customers:findByMobile', (_event, mobile) => {
    requireAuth();
    const cleanMobile = normalizePhone(mobile);
    if (!cleanMobile) return null;
    const rows = queryAll('SELECT * FROM customers WHERE mobile = ?', [cleanMobile]);
    return rows.length > 0 ? rows[0] : null;
  });

  ipcMain.handle('customers:createOrUpdate', (_event, { id, name, mobile, email, address }) => {
    requireAuth();
    const cleanName = String(name || '').trim();
    const cleanMobile = normalizePhone(mobile);
    const cleanEmail = String(email || '').trim();
    const cleanAddress = String(address || '').trim();

    if (!cleanName) {
      throw new Error('Customer name is required.');
    }
    if (!isValidMobile(cleanMobile)) {
      throw new Error('Please enter a valid 10-digit mobile number.');
    }
    if (cleanEmail && !isValidEmail(cleanEmail)) {
      throw new Error('Please enter a valid email address.');
    }

    if (id) {
      requireSuperAdmin();
      const targetId = Number(id);
      const conflict = queryAll('SELECT id FROM customers WHERE mobile = ? AND id != ?', [cleanMobile, targetId]);
      if (conflict.length > 0) {
        throw new Error('Another customer already uses this mobile number.');
      }
      db.run(
        `UPDATE customers
         SET name = ?, mobile = ?, email = ?, address = ?
         WHERE id = ?`,
        [cleanName, cleanMobile, cleanEmail, cleanAddress, targetId]
      );
      saveDatabase();
      return { ok: true, id: targetId, name: cleanName, mobile: cleanMobile, email: cleanEmail, address: cleanAddress };
    }

    const existing = queryAll('SELECT * FROM customers WHERE mobile = ?', [cleanMobile]);
    if (existing.length > 0) {
      db.run(
        `UPDATE customers
         SET name = ?,
             email = CASE WHEN ? != '' THEN ? ELSE email END,
             address = CASE WHEN ? != '' THEN ? ELSE address END
         WHERE id = ?`,
        [cleanName, cleanEmail, cleanEmail, cleanAddress, cleanAddress, existing[0].id]
      );
      saveDatabase();
      return { ok: true, id: existing[0].id, name: cleanName, mobile: cleanMobile, email: cleanEmail, address: cleanAddress };
    }

    db.run(
      `INSERT INTO customers (name, mobile, email, address)
       VALUES (?, ?, ?, ?)`,
      [cleanName, cleanMobile, cleanEmail, cleanAddress]
    );
    const newId = queryAll('SELECT last_insert_rowid() AS id')[0].id;
    saveDatabase();
    return { ok: true, id: newId, name: cleanName, mobile: cleanMobile, email: cleanEmail, address: cleanAddress };
  });

  ipcMain.handle('customers:deleteMany', (_event, ids) => {
    requireSuperAdmin();
    const list = Array.isArray(ids) ? ids.map(Number).filter(Boolean) : [];
    if (list.length === 0) {
      throw new Error('Select at least one customer to delete.');
    }
    db.run('BEGIN TRANSACTION');
    try {
      for (const cid of list) {
        db.run('DELETE FROM customers WHERE id = ?', [cid]);
      }
      db.run('COMMIT');
      saveDatabase();
      return { ok: true, deletedCount: list.length };
    } catch (err) {
      db.run('ROLLBACK');
      throw err;
    }
  });

  ipcMain.handle('customers:exportExcel', async () => {
    requireAuth();
    const rows = queryAll(`
      SELECT
        c.name,
        c.mobile,
        c.email,
        c.address,
        COUNT(b.id) AS total_bills,
        COALESCE(SUM(b.grand_total), 0) AS total_spent
      FROM customers c
      LEFT JOIN bills b
        ON b.customer_mobile = c.mobile
       AND c.mobile != ''
       AND COALESCE(b.doc_type, 'bill') = 'bill'
      GROUP BY c.id
      ORDER BY c.name ASC
    `);

    const today = new Date().toISOString().slice(0, 10);
    const { canceled, filePath } = await dialog.showSaveDialog({
      title: 'Download Customers List (Excel)',
      defaultPath: `customers-${today}.xlsx`,
      filters: [{ name: 'Excel Workbook', extensions: ['xlsx'] }]
    });

    if (canceled || !filePath) return { canceled: true };

    const data = rows.map((r) => ({
      'Customer Name': r.name,
      'Mobile No': r.mobile,
      'Email ID': r.email || '',
      Address: r.address || '',
      'Total Bills': Number(r.total_bills) || 0,
      'Total Billed (₹)': Number(r.total_spent) || 0
    }));

    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(data);
    XLSX.utils.book_append_sheet(wb, ws, 'Customers');
    XLSX.writeFile(wb, filePath);
    return { canceled: false, filePath, count: rows.length };
  });

  // Vendors
  ipcMain.handle('vendors:list', () => {
    requireAuth();
    return queryAll('SELECT * FROM vendors ORDER BY vendor_name ASC');
  });

  ipcMain.handle('vendors:create', (_event, { vendor_name, mobile, email, address }) => {
    requireAuth();
    const cleanName = String(vendor_name || '').trim();
    const cleanMobile = normalizePhone(mobile);
    const cleanEmail = String(email || '').trim();
    const cleanAddress = String(address || '').trim();

    if (!cleanName) {
      throw new Error('Vendor name is required.');
    }
    if (String(mobile || '').trim() && !isValidMobile(cleanMobile)) {
      throw new Error('Please enter a valid 10-digit mobile number.');
    }
    if (cleanEmail && !isValidEmail(cleanEmail)) {
      throw new Error('Please enter a valid email address.');
    }

    db.run(
      `INSERT INTO vendors (vendor_name, mobile, email, address)
       VALUES (?, ?, ?, ?)`,
      [cleanName, cleanMobile, cleanEmail, cleanAddress]
    );
    const id = queryAll('SELECT last_insert_rowid() AS id')[0].id;
    saveDatabase();
    return { id, vendor_name: cleanName, mobile: cleanMobile, email: cleanEmail, address: cleanAddress };
  });

  ipcMain.handle('vendors:update', (_event, { id, vendor_name, mobile, email, address }) => {
    requireSuperAdmin();
    const targetId = Number(id);
    const cleanName = String(vendor_name || '').trim();
    const cleanMobile = normalizePhone(mobile);
    const cleanEmail = String(email || '').trim();
    const cleanAddress = String(address || '').trim();

    if (!cleanName) {
      throw new Error('Vendor name is required.');
    }
    if (String(mobile || '').trim() && !isValidMobile(cleanMobile)) {
      throw new Error('Please enter a valid 10-digit mobile number.');
    }
    if (cleanEmail && !isValidEmail(cleanEmail)) {
      throw new Error('Please enter a valid email address.');
    }

    const existing = queryAll('SELECT id FROM vendors WHERE id = ?', [targetId]);
    if (existing.length === 0) {
      throw new Error('Vendor was not found.');
    }

    db.run(
      `UPDATE vendors
       SET vendor_name = ?, mobile = ?, email = ?, address = ?
       WHERE id = ?`,
      [cleanName, cleanMobile, cleanEmail, cleanAddress, targetId]
    );
    saveDatabase();
    return { ok: true };
  });

  ipcMain.handle('vendors:deleteMany', (_event, ids) => {
    requireSuperAdmin();
    const list = Array.isArray(ids) ? ids.map(Number).filter(Boolean) : [];
    if (list.length === 0) {
      throw new Error('Select at least one vendor to delete.');
    }
    db.run('BEGIN TRANSACTION');
    try {
      for (const vid of list) {
        db.run('DELETE FROM vendors WHERE id = ?', [vid]);
      }
      db.run('COMMIT');
      saveDatabase();
      return { ok: true, deletedCount: list.length };
    } catch (err) {
      db.run('ROLLBACK');
      throw err;
    }
  });

  // Categories
  ipcMain.handle('categories:list', () => {
    requireAuth();
    return queryAll('SELECT * FROM categories ORDER BY name ASC');
  });

  ipcMain.handle('categories:create', (_event, name) => {
    requireAuth();
    const cleanName = String(name || '').trim();
    if (!cleanName) {
      throw new Error('Please enter a category name.');
    }
    const existing = queryAll('SELECT * FROM categories WHERE LOWER(TRIM(name)) = LOWER(?)', [cleanName]);
    if (existing.length > 0) {
      return existing[0];
    }
    db.run('INSERT INTO categories (name) VALUES (?)', [cleanName]);
    const id = queryAll('SELECT last_insert_rowid() AS id')[0].id;
    saveDatabase();
    return { id, name: cleanName };
  });

  // Items & Stock
  ipcMain.handle('items:list', () => {
    requireAuth();
    return queryAll('SELECT * FROM items ORDER BY id DESC');
  });

  ipcMain.handle('items:createMaster', (_event, item) => {
    requireAuth();
    const cleanName = String(item.name || '').trim();
    if (!cleanName) {
      throw new Error('Product name is required.');
    }

    const dup = queryAll('SELECT id, name FROM items WHERE LOWER(TRIM(name)) = LOWER(?)', [cleanName]);
    if (dup.length > 0) {
      throw new Error(`"${dup[0].name}" is already registered in your Product Catalog.`);
    }

    const category = String(item.category || 'General').trim() || 'General';
    const unit = String(item.unit || 'pcs').trim() || 'pcs';
    const purchasePrice = item.purchase_price !== '' && item.purchase_price !== undefined
      ? Number(item.purchase_price)
      : 0;
    const sellingPrice = item.selling_price !== '' && item.selling_price !== undefined
      ? Number(item.selling_price)
      : 0;
    const gstRate = normalizeGstRate(item.gst_rate, 0);

    if (!Number.isFinite(purchasePrice) || purchasePrice < 0 || !Number.isFinite(sellingPrice) || sellingPrice < 0) {
      throw new Error('Rates must be 0 or higher.');
    }

    db.run('INSERT OR IGNORE INTO categories (name) VALUES (?)', [category]);

    db.run(
      `INSERT INTO items (name, category, unit, purchase_price, selling_price, gst_rate, stock_qty, last_restocked_at)
       VALUES (?, ?, ?, ?, ?, ?, 0, NULL)`,
      [cleanName, category, unit, purchasePrice, sellingPrice, gstRate]
    );

    const newId = queryAll('SELECT last_insert_rowid() AS id')[0].id;
    saveDatabase();
    return { ok: true, id: newId, name: cleanName, gst_rate: gstRate };
  });

  ipcMain.handle('items:updateCatalogItem', (_event, { id, name, category, unit, purchase_price, selling_price, gst_rate }) => {
    requireSuperAdmin();
    const targetId = Number(id);
    const cleanName = String(name || '').trim();
    if (!cleanName) {
      throw new Error('Product name is required.');
    }

    const existing = queryAll('SELECT * FROM items WHERE id = ?', [targetId]);
    if (existing.length === 0) {
      throw new Error('Product was not found.');
    }

    const dup = queryAll('SELECT id FROM items WHERE LOWER(TRIM(name)) = LOWER(?) AND id != ?', [cleanName, targetId]);
    if (dup.length > 0) {
      throw new Error(`Another product already uses the name "${cleanName}".`);
    }

    const cleanCat = String(category || 'General').trim() || 'General';
    const cleanUnit = String(unit || 'pcs').trim() || 'pcs';
    const pPrice = Number(purchase_price);
    const sPrice = Number(selling_price);
    const nextGstRate = gst_rate !== undefined
      ? normalizeGstRate(gst_rate, Number(existing[0].gst_rate) || 0)
      : (Number(existing[0].gst_rate) || 0);

    if (!Number.isFinite(pPrice) || pPrice < 0 || !Number.isFinite(sPrice) || sPrice < 0) {
      throw new Error('Purchase and selling rates must be 0 or higher.');
    }

    db.run('INSERT OR IGNORE INTO categories (name) VALUES (?)', [cleanCat]);
    db.run(
      `UPDATE items
       SET name = ?, category = ?, unit = ?, purchase_price = ?, selling_price = ?, gst_rate = ?
       WHERE id = ?`,
      [cleanName, cleanCat, cleanUnit, pPrice, sPrice, nextGstRate, targetId]
    );
    saveDatabase();
    return { ok: true };
  });

  ipcMain.handle('items:addStockByName', (_event, { itemName, addQty, newPurchasePrice, newSellingPrice, vendorId }) => {
    requireAuth();
    const cleanName = String(itemName || '').trim();
    if (!cleanName) {
      throw new Error('Please choose or type a registered product name.');
    }

    const matches = queryAll('SELECT * FROM items WHERE LOWER(TRIM(name)) = LOWER(?)', [cleanName]);
    if (matches.length === 0) {
      throw new Error(`ITEM_NOT_FOUND:${cleanName}`);
    }

    const item = matches[0];
    const qty = Number(addQty);
    if (!Number.isFinite(qty) || qty <= 0) {
      throw new Error('Please enter a stock quantity greater than 0.');
    }

    if (newPurchasePrice === undefined || newPurchasePrice === null || String(newPurchasePrice).trim() === '') {
      throw new Error('Purchase rate is required when adding stock.');
    }
    if (newSellingPrice === undefined || newSellingPrice === null || String(newSellingPrice).trim() === '') {
      throw new Error('Selling rate is required when adding stock.');
    }

    const pPrice = Number(newPurchasePrice);
    const sPrice = Number(newSellingPrice);

    if (!Number.isFinite(pPrice) || pPrice <= 0) {
      throw new Error('Purchase rate must be greater than ₹0.');
    }
    if (!Number.isFinite(sPrice) || sPrice <= 0) {
      throw new Error('Selling rate must be greater than ₹0.');
    }

    if (pPrice !== Number(item.purchase_price) && !isAdminSession()) {
      throw new Error('Only Super Admin can change purchase rates.');
    }
    if (sPrice !== Number(item.selling_price) && !isAdminSession()) {
      throw new Error('Only Super Admin can change selling rates.');
    }

    let vendorName = '';
    const vId = vendorId ? Number(vendorId) : null;
    if (vId) {
      const vRows = queryAll('SELECT id, vendor_name FROM vendors WHERE id = ?', [vId]);
      if (vRows.length > 0) {
        vendorName = vRows[0].vendor_name;
      }
    }

    const nowStr = formatLocalTimestamp();

    db.run(
      `UPDATE items
       SET stock_qty = ROUND(stock_qty + ?, 4),
           purchase_price = ?,
           selling_price = ?,
           last_restocked_at = ?
       WHERE id = ?`,
      [qty, pPrice, sPrice, nowStr, item.id]
    );

    db.run(
      `INSERT INTO restock_logs (item_id, item_name, qty_added, purchase_price, vendor_id, vendor_name, note, restocked_by, restocked_at)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`,
      [
        item.id,
        item.name,
        qty,
        pPrice,
        vId,
        vendorName,
        vendorName ? `Restocked (${vendorName})` : 'Stock Added',
        currentUser.username,
        nowStr
      ]
    );

    saveDatabase();
    return {
      ok: true,
      itemName: item.name,
      newStock: Number((Number(item.stock_qty) + qty).toFixed(4))
    };
  });

  ipcMain.handle('items:setStockQty', (_event, { id, newQty }) => {
    requireSuperAdmin();
    const qty = Number(newQty);
    if (!Number.isFinite(qty) || qty < 0) {
      throw new Error('Stock quantity cannot be negative.');
    }

    const rows = queryAll('SELECT * FROM items WHERE id = ?', [Number(id)]);
    if (rows.length === 0) {
      throw new Error('Product was not found.');
    }
    const item = rows[0];
    const diff = Number((qty - Number(item.stock_qty)).toFixed(4));
    const nowStr = formatLocalTimestamp();

    db.run(
      `UPDATE items
       SET stock_qty = ?,
           last_restocked_at = ?
       WHERE id = ?`,
      [qty, nowStr, item.id]
    );

    if (diff !== 0) {
      db.run(
        `INSERT INTO restock_logs (item_id, item_name, qty_added, purchase_price, note, restocked_by, restocked_at)
         VALUES (?, ?, ?, ?, 'Manual Stock Edit', ?, ?)`,
        [item.id, item.name, diff, Number(item.purchase_price) || 0, currentUser.username, nowStr]
      );
    }

    saveDatabase();
    return { ok: true };
  });

  ipcMain.handle('items:restockHistory', (_event, itemId) => {
    requireAuth();
    if (itemId) {
      return queryAll(
        'SELECT * FROM restock_logs WHERE item_id = ? ORDER BY id DESC',
        [Number(itemId)]
      );
    }
    return queryAll('SELECT * FROM restock_logs ORDER BY id DESC LIMIT 250');
  });

  ipcMain.handle('items:updatePricing', (_event, { id, purchasePrice, sellingPrice }) => {
    requireSuperAdmin();
    const pPrice = Number(purchasePrice);
    const sPrice = Number(sellingPrice);
    if (!Number.isFinite(pPrice) || pPrice <= 0 || !Number.isFinite(sPrice) || sPrice <= 0) {
      throw new Error('Purchase and selling rates must be greater than ₹0.');
    }

    db.run(
      `UPDATE items
       SET purchase_price = ?, selling_price = ?
       WHERE id = ?`,
      [pPrice, sPrice, Number(id)]
    );
    saveDatabase();
    return { ok: true };
  });

  ipcMain.handle('items:deleteMany', (_event, ids) => {
    requireSuperAdmin();
    const list = Array.isArray(ids) ? ids.map(Number).filter(Boolean) : [];
    if (list.length === 0) {
      throw new Error('Select at least one product to remove.');
    }
    db.run('BEGIN TRANSACTION');
    try {
      for (const itemId of list) {
        db.run('DELETE FROM items WHERE id = ?', [itemId]);
      }
      db.run('COMMIT');
      saveDatabase();
      return { ok: true, deletedCount: list.length };
    } catch (err) {
      db.run('ROLLBACK');
      throw err;
    }
  });

  ipcMain.handle('items:exportStockExcel', async () => {
    requireAuth();
    const rows = queryAll('SELECT * FROM items WHERE stock_qty > 0 ORDER BY name ASC');
    const today = new Date().toISOString().slice(0, 10);
    const { canceled, filePath } = await dialog.showSaveDialog({
      title: 'Download Active Stock (Excel)',
      defaultPath: `active-stock-${today}.xlsx`,
      filters: [{ name: 'Excel Workbook', extensions: ['xlsx'] }]
    });

    if (canceled || !filePath) return { canceled: true };

    const data = rows.map((r) => ({
      'Item Name': r.name,
      Category: r.category || 'General',
      Unit: r.unit,
      'Purchase Rate': Number(r.purchase_price) || 0,
      'Selling Rate': Number(r.selling_price) || 0,
      'GST (%)': Number(r.gst_rate) || 0,
      'Stock Qty': Number(r.stock_qty) || 0,
      'Last Restocked': r.last_restocked_at || ''
    }));

    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(data);
    XLSX.utils.book_append_sheet(wb, ws, 'Active Stock');
    XLSX.writeFile(wb, filePath);
    return { canceled: false, filePath, count: rows.length };
  });

  ipcMain.handle('items:exportCatalogExcel', async () => {
    requireAuth();
    const rows = queryAll('SELECT * FROM items ORDER BY name ASC');
    const today = new Date().toISOString().slice(0, 10);
    const { canceled, filePath } = await dialog.showSaveDialog({
      title: 'Download All Catalog Items (Excel)',
      defaultPath: `product-catalog-${today}.xlsx`,
      filters: [{ name: 'Excel Workbook', extensions: ['xlsx'] }]
    });

    if (canceled || !filePath) return { canceled: true };

    const data = rows.map((r) => ({
      'Item Name': r.name,
      Category: r.category || 'General',
      Unit: r.unit,
      'Purchase Rate': Number(r.purchase_price) || 0,
      'Selling Rate': Number(r.selling_price) || 0,
      'GST (%)': Number(r.gst_rate) || 0
    }));

    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(data);
    XLSX.utils.book_append_sheet(wb, ws, 'Product Catalog');
    XLSX.writeFile(wb, filePath);
    return { canceled: false, filePath, count: rows.length };
  });

  ipcMain.handle('items:downloadTemplate', async (_event, mode) => {
    requireAuth();
    const isCatalog = mode === 'catalog';
    const { canceled, filePath } = await dialog.showSaveDialog({
      title: isCatalog ? 'Save Sample Product Catalog Template' : 'Save Sample Stock Import Template',
      defaultPath: isCatalog ? 'sample-product-catalog-template.xlsx' : 'sample-stock-import-template.xlsx',
      filters: [{ name: 'Excel Workbook', extensions: ['xlsx'] }]
    });

    if (canceled || !filePath) return { canceled: true };

    const sampleRows = isCatalog
      ? [
          { 'Item Name': 'PVC Pipe 1 Inch', Category: 'Pipes & Fittings', Unit: 'mtr', 'Purchase Rate': 45, 'Selling Rate': 65, 'GST (%)': 12 },
          { 'Item Name': 'Hex Bolt 10mm', Category: 'Fasteners & Bolts', Unit: 'pcs', 'Purchase Rate': 4, 'Selling Rate': 7, 'GST (%)': 18 },
          { 'Item Name': 'Copper Wire 1.5mm', Category: 'Electrical', Unit: 'mtr', 'Purchase Rate': 18, 'Selling Rate': 26, 'GST (%)': 18 }
        ]
      : [
          { 'Item Name': 'PVC Pipe 1 Inch', 'Stock Qty': 120, 'Purchase Rate': 45, 'Selling Rate': 65 },
          { 'Item Name': 'Hex Bolt 10mm', 'Stock Qty': 500, 'Purchase Rate': 4, 'Selling Rate': 7 }
        ];

    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(sampleRows);
    XLSX.utils.book_append_sheet(wb, ws, isCatalog ? 'Catalog Template' : 'Stock Template');
    XLSX.writeFile(wb, filePath);
    return { canceled: false, filePath };
  });

  ipcMain.handle('items:previewImport', async (_event, { mode, filePath: droppedPath }) => {
    requireAuth();
    let targetPath = droppedPath;
    if (!targetPath) {
      const { canceled, filePaths } = await dialog.showOpenDialog({
        title: mode === 'catalog' ? 'Select Product Catalog File' : 'Select Stock Update File',
        properties: ['openFile'],
        filters: [{ name: 'Excel & CSV Files', extensions: ['xlsx', 'xls', 'csv'] }]
      });
      if (canceled || !filePaths || filePaths.length === 0) {
        return { canceled: true };
      }
      targetPath = filePaths[0];
    }

    const rawRows = readSpreadsheetRows(targetPath);
    if (rawRows.length === 0) {
      throw new Error('The selected spreadsheet has no data rows.');
    }

    const existingItems = queryAll('SELECT * FROM items');
    const existingByName = new Map(
      existingItems.map((i) => [String(i.name).trim().toLowerCase(), i])
    );

    const seenInFile = new Set();
    const reviewedRows = rawRows.map((raw, idx) => {
      const excelRowNum = idx + 2;
      const normalized = {};
      Object.keys(raw).forEach((k) => {
        normalized[k.trim().toLowerCase()] = raw[k];
      });

      const nameKey = Object.keys(normalized).find((k) => k.includes('name'));
      const catKey = Object.keys(normalized).find((k) => k.includes('cat'));
      const unitKey = Object.keys(normalized).find((k) => k.includes('unit'));
      const pRateKey = Object.keys(normalized).find((k) => k.includes('purchase'));
      const sRateKey = Object.keys(normalized).find((k) => k.includes('selling'));
      const gstKey = Object.keys(normalized).find((k) => k.includes('gst') || k.includes('tax'));
      const qtyKey = Object.keys(normalized).find((k) => k.includes('qty') || k.includes('stock'));

      const itemName = nameKey ? String(normalized[nameKey] ?? '').trim() : '';
      const category = catKey && String(normalized[catKey]).trim() ? String(normalized[catKey]).trim() : 'General';
      const unit = unitKey && String(normalized[unitKey]).trim() ? String(normalized[unitKey]).trim() : 'pcs';

      const rawPurchase = pRateKey !== undefined ? normalized[pRateKey] : '';
      const rawSelling = sRateKey !== undefined ? normalized[sRateKey] : '';
      const rawGst = gstKey !== undefined ? normalized[gstKey] : '';
      const rawQty = qtyKey !== undefined ? normalized[qtyKey] : '';

      const purchaseRate = rawPurchase !== '' ? Number(rawPurchase) : null;
      const sellingRate = rawSelling !== '' ? Number(rawSelling) : null;
      const gstRate = rawGst !== '' ? Number(rawGst) : 0;
      const stockQty = rawQty !== '' ? Number(rawQty) : null;

      const errors = [];

      if (!itemName) {
        errors.push('Item Name is missing.');
      } else {
        const lower = itemName.toLowerCase();
        if (seenInFile.has(lower)) {
          errors.push(`Duplicate "${itemName}" in uploaded file.`);
        }
        seenInFile.add(lower);

        if (mode === 'catalog') {
          if (existingByName.has(lower)) {
            errors.push(`"${itemName}" already exists in Product Catalog.`);
          }
        } else if (!existingByName.has(lower)) {
          errors.push(`"${itemName}" is missing in Product Catalog. Add it to Product Catalog first.`);
        }
      }

      if (purchaseRate !== null && (!Number.isFinite(purchaseRate) || purchaseRate < 0)) {
        errors.push('Invalid Purchase Rate.');
      }
      if (sellingRate !== null && (!Number.isFinite(sellingRate) || sellingRate < 0)) {
        errors.push('Invalid Selling Rate.');
      }
      if (!Number.isFinite(gstRate) || gstRate < 0 || gstRate > 100) {
        errors.push('Invalid GST %.');
      }

      if (mode === 'stock') {
        if (stockQty === null || !Number.isFinite(stockQty) || stockQty <= 0) {
          errors.push('Stock Qty must be greater than 0.');
        }
      }

      return {
        rowNumber: excelRowNum,
        itemName,
        category,
        unit,
        purchaseRate,
        sellingRate,
        gstRate,
        stockQty,
        valid: errors.length === 0,
        errors
      };
    });

    return {
      canceled: false,
      fileName: path.basename(targetPath),
      mode,
      rows: reviewedRows,
      validCount: reviewedRows.filter((r) => r.valid).length,
      invalidCount: reviewedRows.filter((r) => !r.valid).length
    };
  });

  ipcMain.handle('items:commitImport', (_event, { mode, validRows }) => {
    requireAuth();
    const rows = Array.isArray(validRows) ? validRows : [];
    if (rows.length === 0) {
      throw new Error('There are no valid rows to import.');
    }

    const canEditRates = isAdminSession();
    const nowStr = formatLocalTimestamp();
    let processedCount = 0;

    db.run('BEGIN TRANSACTION');
    try {
      for (const r of rows) {
        const cleanName = String(r.itemName || '').trim();
        if (!cleanName) continue;

        if (mode === 'catalog') {
          const dup = queryAll('SELECT id FROM items WHERE LOWER(TRIM(name)) = LOWER(?)', [cleanName]);
          if (dup.length > 0) continue;

          const cat = String(r.category || 'General').trim() || 'General';
          const unit = String(r.unit || 'pcs').trim() || 'pcs';
          const pRate = r.purchaseRate !== null ? Number(r.purchaseRate) || 0 : 0;
          const sRate = r.sellingRate !== null ? Number(r.sellingRate) || 0 : 0;
          const gRate = normalizeGstRate(r.gstRate, 0);

          db.run('INSERT OR IGNORE INTO categories (name) VALUES (?)', [cat]);
          db.run(
            `INSERT INTO items (name, category, unit, purchase_price, selling_price, gst_rate, stock_qty, last_restocked_at)
             VALUES (?, ?, ?, ?, ?, ?, 0, NULL)`,
            [cleanName, cat, unit, pRate, sRate, gRate]
          );
          processedCount++;
        } else {
          const matches = queryAll('SELECT * FROM items WHERE LOWER(TRIM(name)) = LOWER(?)', [cleanName]);
          if (matches.length === 0) continue;
          const ex = matches[0];
          const addQty = Number(r.stockQty) || 0;
          if (addQty <= 0) continue;

          const pRate = canEditRates && r.purchaseRate !== null && Number(r.purchaseRate) > 0
            ? Number(r.purchaseRate)
            : Number(ex.purchase_price);
          const sRate = canEditRates && r.sellingRate !== null && Number(r.selling_price) > 0
            ? Number(r.selling_price)
            : Number(ex.selling_price);

          db.run(
            `UPDATE items
             SET stock_qty = ROUND(stock_qty + ?, 4),
                 purchase_price = ?,
                 selling_price = ?,
                 last_restocked_at = ?
             WHERE id = ?`,
            [addQty, pRate, sRate, nowStr, ex.id]
          );

          db.run(
            `INSERT INTO restock_logs (item_id, item_name, qty_added, purchase_price, note, restocked_by, restocked_at)
             VALUES (?, ?, ?, ?, 'Bulk Excel Import', ?, ?)`,
            [ex.id, ex.name, addQty, pRate, currentUser.username, nowStr]
          );
          processedCount++;
        }
      }

      db.run('COMMIT');
      saveDatabase();
      return { ok: true, processedCount };
    } catch (err) {
      db.run('ROLLBACK');
      throw err;
    }
  });

  // Bills & Quotations
  ipcMain.handle('bills:list', () => {
    requireAuth();
    return queryAll('SELECT * FROM bills ORDER BY id DESC');
  });

  ipcMain.handle('bills:getDetails', (_event, billId) => {
    requireAuth();
    const bills = queryAll('SELECT * FROM bills WHERE id = ?', [Number(billId)]);
    if (bills.length === 0) {
      throw new Error('Bill / Quotation was not found.');
    }
    const items = queryAll('SELECT * FROM bill_items WHERE bill_id = ? ORDER BY id ASC', [Number(billId)]);
    return { bill: bills[0], items };
  });

  ipcMain.handle('bills:create', (_event, payload) => {
    requireAuth();
    const rawMobile = String(payload.customer_mobile || '').trim();
    const cleanMobile = normalizePhone(rawMobile);
    const cleanEmail = String(payload.customer_email || '').trim();
    const cleanAddress = String(payload.customer_address || '').trim();
    const customerName = (payload.customer_name || 'Walk-in Customer').trim() || 'Walk-in Customer';
    const lines = Array.isArray(payload.lines) ? payload.lines : [];

    const docType = payload.doc_type === 'quotation' ? 'quotation' : 'bill';
    const isQuotation = docType === 'quotation';
    const paymentMode = isQuotation
      ? 'N/A'
      : normalizePaymentMode(payload.payment_mode || 'CASH');
    const gstEnabled = Boolean(payload.gst_enabled);
    const gstTaxScope = payload.gst_tax_scope === 'per_item' ? 'per_item' : 'overall';
    const fallbackOverallRate = gstEnabled
      ? normalizeGstRate(payload.gst_rate, Number(getSetting('default_gst_rate', '18')) || 18)
      : 0;
    const hideStoreName = Boolean(payload.hide_store_name);
    const shippingCharge = normalizeShippingCharge(payload.shipping_charge);

    if (lines.length === 0) {
      throw new Error(`Please add at least one item to the ${isQuotation ? 'quotation' : 'bill'}.`);
    }
    if (rawMobile && !isValidMobile(cleanMobile)) {
      throw new Error('Please enter a valid 10-digit mobile number.');
    }
    if (cleanEmail && !isValidEmail(cleanEmail)) {
      throw new Error('Please enter a valid email address.');
    }

    const checkedLines = lines.map((line) => {
      const qty = Number(line.qty);
      if (!Number.isFinite(qty) || qty <= 0) {
        throw new Error('Quantity must be greater than 0.');
      }
      const rows = queryAll('SELECT * FROM items WHERE id = ?', [Number(line.item_id)]);
      if (rows.length === 0) {
        throw new Error('One of the selected items was not found.');
      }
      const dbItem = rows[0];
      if (!isQuotation && qty > Number(dbItem.stock_qty)) {
        throw new Error(
          `Only ${dbItem.stock_qty} ${dbItem.unit} of "${dbItem.name}" available in stock.`
        );
      }
      const unitPrice = Number(dbItem.selling_price) || 0;
      if (unitPrice <= 0) {
        throw new Error(`Selling price for "${dbItem.name}" is ₹0.00. Set a valid selling price first.`);
      }
      const grossLine = Number((qty * unitPrice).toFixed(2));
      const itemDisc = normalizeDiscount(line.disc_type, line.disc_value, grossLine);
      const lineTotal = Number(Math.max(0, grossLine - itemDisc.discount_amount).toFixed(2));

      const itemMasterGst = Number(dbItem.gst_rate) || 0;
      const lineGstRate = gstEnabled
        ? (gstTaxScope === 'per_item'
          ? normalizeGstRate(line.gst_rate !== undefined ? line.gst_rate : itemMasterGst, itemMasterGst)
          : fallbackOverallRate)
        : 0;

      return {
        item_id: dbItem.id,
        item_name: dbItem.name,
        qty,
        unit_price: unitPrice,
        gross_line: grossLine,
        disc_type: itemDisc.disc_type,
        disc_value: itemDisc.disc_value,
        discount_amount: itemDisc.discount_amount,
        gst_rate: lineGstRate,
        line_total: lineTotal
      };
    });

    const grossTotal = Number(
      checkedLines.reduce((sum, l) => sum + l.gross_line, 0).toFixed(2)
    );
    const itemDiscountSum = Number(
      checkedLines.reduce((sum, l) => sum + l.discount_amount, 0).toFixed(2)
    );
    const subtotal = Number(
      checkedLines.reduce((sum, l) => sum + l.line_total, 0).toFixed(2)
    );
    const overallDisc = normalizeDiscount(
      payload.discount_type,
      payload.discount_value,
      subtotal
    );
    const totalDiscountAmount = Number((itemDiscountSum + overallDisc.discount_amount).toFixed(2));
    const afterDiscount = Number(Math.max(0, subtotal - overallDisc.discount_amount).toFixed(2));

    const slabCalc = computeGstSlabBreakdown(
      checkedLines.map((l) => ({
        line_total: l.line_total,
        gst_rate: gstTaxScope === 'per_item' ? l.gst_rate : fallbackOverallRate
      })),
      payload.discount_type,
      payload.discount_value,
      gstEnabled,
      fallbackOverallRate
    );

    const linesWithGstAmt = checkedLines.map((l) => {
      if (!gstEnabled) {
        return { ...l, gst_rate: 0, gst_amount: 0 };
      }
      const allocDisc = subtotal > 0 ? (l.line_total / subtotal) * overallDisc.discount_amount : 0;
      const taxableLine = Math.max(0, l.line_total - allocDisc);
      const gstAmt = Number(((taxableLine * l.gst_rate) / 100).toFixed(2));
      return { ...l, gst_amount: gstAmt };
    });

    const gstAmount = slabCalc.gstAmount;
    const grandTotal = Number((afterDiscount + shippingCharge + gstAmount).toFixed(2));

    if (grandTotal <= 0) {
      throw new Error('Final amount cannot be ₹0.00.');
    }

    const nowStr = formatLocalTimestamp();

    db.run('BEGIN TRANSACTION');
    try {
      if (cleanMobile) {
        const existingCust = queryAll('SELECT id FROM customers WHERE mobile = ?', [cleanMobile]);
        if (existingCust.length > 0) {
          db.run(
            `UPDATE customers
             SET name = ?,
                 email = CASE WHEN ? != '' THEN ? ELSE email END,
                 address = CASE WHEN ? != '' THEN ? ELSE address END
             WHERE id = ?`,
            [customerName, cleanEmail, cleanEmail, cleanAddress, cleanAddress, existingCust[0].id]
          );
        } else if (String(payload.customer_name || '').trim()) {
          db.run(
            `INSERT INTO customers (name, mobile, email, address)
             VALUES (?, ?, ?, ?)`,
            [customerName, cleanMobile, cleanEmail, cleanAddress]
          );
        }
      }

      db.run(
        `INSERT INTO bills
          (doc_type, payment_mode, customer_name, customer_mobile, customer_email, customer_address, gross_total, subtotal, discount_type, discount_value, discount_amount, total_discount_amount, shipping_charge, gst_enabled, gst_mode, gst_rate, gst_amount, gst_slabs_json, hide_store_name, grand_total, created_by, created_at)
         VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`,
        [
          docType,
          paymentMode,
          customerName,
          cleanMobile,
          cleanEmail,
          cleanAddress,
          grossTotal,
          subtotal,
          overallDisc.disc_type,
          overallDisc.disc_value,
          overallDisc.discount_amount,
          totalDiscountAmount,
          shippingCharge,
          gstEnabled ? 1 : 0,
          slabCalc.gstMode,
          slabCalc.gstRate,
          gstAmount,
          JSON.stringify(slabCalc.slabs),
          hideStoreName ? 1 : 0,
          grandTotal,
          currentUser.username,
          nowStr
        ]
      );
      const billIdRows = queryAll('SELECT last_insert_rowid() AS id');
      const billId = billIdRows[0].id;

      for (const l of linesWithGstAmt) {
        db.run(
          `INSERT INTO bill_items
            (bill_id, item_id, item_name, qty, unit_price, discount_type, discount_value, discount_amount, gst_rate, gst_amount, line_total)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`,
          [
            billId,
            l.item_id,
            l.item_name,
            l.qty,
            l.unit_price,
            l.disc_type,
            l.disc_value,
            l.discount_amount,
            l.gst_rate,
            l.gst_amount,
            l.line_total
          ]
        );
        if (!isQuotation) {
          db.run(
            'UPDATE items SET stock_qty = ROUND(stock_qty - ?, 4) WHERE id = ?',
            [l.qty, l.item_id]
          );
        }
      }

      db.run('COMMIT');
      saveDatabase();
      return {
        billId,
        docType,
        paymentMode,
        grossTotal,
        subtotal,
        itemDiscountSum,
        billDiscountAmount: overallDisc.discount_amount,
        totalDiscountAmount,
        shippingCharge,
        gstEnabled,
        gstMode: slabCalc.gstMode,
        gstRate: slabCalc.gstRate,
        gstAmount,
        slabs: slabCalc.slabs,
        hideStoreName,
        grandTotal
      };
    } catch (err) {
      db.run('ROLLBACK');
      throw err;
    }
  });

  ipcMain.handle('bills:deleteMany', (_event, billIds) => {
    requireSuperAdmin();
    const list = Array.isArray(billIds) ? billIds.map(Number).filter(Boolean) : [];
    if (list.length === 0) {
      throw new Error('Select at least one record to remove.');
    }

    db.run('BEGIN TRANSACTION');
    try {
      for (const id of list) {
        const billRows = queryAll('SELECT doc_type FROM bills WHERE id = ?', [id]);
        const isQuotation = billRows.length > 0 && String(billRows[0].doc_type || 'bill') === 'quotation';
        if (!isQuotation) {
          const lineRows = queryAll('SELECT item_id, qty FROM bill_items WHERE bill_id = ?', [id]);
          for (const line of lineRows) {
            db.run(
              'UPDATE items SET stock_qty = ROUND(stock_qty + ?, 4) WHERE id = ?',
              [Number(line.qty), Number(line.item_id)]
            );
          }
        }
        db.run('DELETE FROM bill_items WHERE bill_id = ?', [id]);
        db.run('DELETE FROM bills WHERE id = ?', [id]);
      }
      db.run('COMMIT');
      saveDatabase();
      return { ok: true, deletedCount: list.length };
    } catch (err) {
      db.run('ROLLBACK');
      throw err;
    }
  });

  ipcMain.handle('bills:exportCsv', async () => {
    requireSuperAdmin();
    const rows = queryAll(`
      SELECT
        b.id AS bill_id,
        COALESCE(b.doc_type, 'bill') AS doc_type,
        COALESCE(b.payment_mode, 'CASH') AS payment_mode,
        b.created_at,
        b.customer_name,
        b.customer_mobile,
        b.customer_email,
        b.created_by,
        bi.item_name,
        bi.qty,
        bi.unit_price,
        bi.discount_amount AS item_discount,
        bi.line_total,
        bi.gst_rate AS item_gst_rate,
        bi.gst_amount AS item_gst_amount,
        b.gross_total,
        b.subtotal,
        b.discount_amount AS bill_discount,
        b.total_discount_amount,
        b.shipping_charge,
        b.gst_enabled,
        b.gst_rate,
        b.gst_amount,
        b.hide_store_name,
        b.grand_total
      FROM bills b
      LEFT JOIN bill_items bi ON bi.bill_id = b.id
      ORDER BY b.id DESC, bi.id ASC
    `);

    const today = new Date().toISOString().slice(0, 10);
    const { canceled, filePath } = await dialog.showSaveDialog({
      title: 'Download All Bills & Quotations (CSV)',
      defaultPath: `all-bills-${today}.csv`,
      filters: [{ name: 'CSV Spreadsheet', extensions: ['csv'] }]
    });

    if (canceled || !filePath) {
      return { canceled: true };
    }

    const headers = [
      'Record ID',
      'Type',
      'Paid Through',
      'Date',
      'Customer Name',
      'Mobile',
      'Email',
      'Created By',
      'Item Name',
      'Qty',
      'Unit Price',
      'Item Discount (₹)',
      'Net Line Total (₹)',
      'Item GST (%)',
      'Item GST Amt (₹)',
      'Original Total (₹)',
      'Overall Discount (₹)',
      'Total Discount Saved (₹)',
      'Shipping & Packaging (₹)',
      'GST Enabled',
      'Total GST Amt (₹)',
      'Store Name Hidden',
      'Final Amount (₹)'
    ];

    const escapeCsv = (val) => {
      const str = val === null || val === undefined ? '' : String(val);
      return `"${str.replace(/"/g, '""')}"`;
    };

    const csvLines = [
      headers.map(escapeCsv).join(','),
      ...rows.map((r) =>
        [
          r.bill_id,
          r.doc_type === 'quotation' ? 'Quotation' : 'Bill',
          r.payment_mode || 'CASH',
          r.created_at,
          r.customer_name,
          r.customer_mobile || '',
          r.customer_email || '',
          r.created_by,
          r.item_name,
          r.qty,
          r.unit_price,
          r.item_discount ?? 0,
          r.line_total,
          r.item_gst_rate ?? 0,
          r.item_gst_amount ?? 0,
          r.gross_total ?? r.grand_total,
          r.bill_discount ?? 0,
          r.total_discount_amount ?? r.bill_discount ?? 0,
          r.shipping_charge ?? 0,
          r.gst_enabled ? 'Yes' : 'No',
          r.gst_amount ?? 0,
          r.hide_store_name ? 'Yes' : 'No',
          r.grand_total
        ]
          .map(escapeCsv)
          .join(',')
      )
    ];

    fs.writeFileSync(filePath, '\uFEFF' + csvLines.join('\r\n'), 'utf8');
    return { canceled: false, filePath, count: rows.length };
  });

  ipcMain.handle('bills:shareWhatsappWithPdf', async (_event, billId) => {
    requireAuth();
    const online = await checkInternetAccess();
    if (!online) {
      throw new Error('No internet connection. Please connect to the internet to share on WhatsApp.');
    }

    const bills = queryAll('SELECT * FROM bills WHERE id = ?', [Number(billId)]);
    if (bills.length === 0) throw new Error('Record was not found.');
    const bill = bills[0];

    if (!isValidMobile(bill.customer_mobile)) {
      throw new Error('Customer does not have a valid 10-digit mobile number.');
    }

    const items = queryAll('SELECT * FROM bill_items WHERE bill_id = ? ORDER BY id ASC', [Number(billId)]);
    const config = {
      shop_name: getSetting('shop_name', 'Hardware Store'),
      store_address: getSetting('store_address', ''),
      store_gst_number: getSetting('store_gst_number', ''),
      sender_whatsapp: getSetting('sender_whatsapp', ''),
      sender_email: getSetting('sender_email', ''),
      payment_qr_data: getSetting('payment_qr_data', '')
    };

    const pdfPath = await buildBillPdfFile(bill, items, config);
    const waPhone = `91${normalizePhone(bill.customer_mobile)}`;
    const isQuotation = String(bill.doc_type || 'bill') === 'quotation';
    const hideStoreName = Boolean(Number(bill.hide_store_name));
    const senderLabel = hideStoreName ? 'our team' : `*${config.shop_name}*`;
    const docWord = isQuotation ? `Quotation #${bill.id}` : `Bill #${bill.id}`;
    const amountPart = isQuotation
      ? `(Total: ₹${Number(bill.grand_total).toFixed(2)})`
      : `(Total: ₹${Number(bill.grand_total).toFixed(2)} • Paid via ${bill.payment_mode || 'CASH'})`;
    const greeting = `Hello ${bill.customer_name}, please find your ${docWord} ${amountPart} PDF attached.\nRegards, ${senderLabel}`;

    // 1. Copy the actual PDF file to the Windows clipboard so Ctrl+V attaches it directly
    await new Promise((resolve) => {
      execFile(
        'powershell.exe',
        ['-NoProfile', '-Command', `Set-Clipboard -Path '${pdfPath.replace(/'/g, "''")}'`],
        () => resolve()
      );
    });

    // 2. Launch WhatsApp Desktop app directly (skips the slow browser redirect page)
    const desktopUrl = `whatsapp://send?phone=${waPhone}&text=${encodeURIComponent(greeting)}`;
    try {
      await shell.openExternal(desktopUrl);
    } catch (_err) {
      // Fallback to browser only if WhatsApp Desktop is not installed
      await shell.openExternal(`https://wa.me/${waPhone}?text=${encodeURIComponent(greeting)}`);
    }

    return {
      ok: true,
      pdfPath,
      recipient: normalizePhone(bill.customer_mobile)
    };
  });

  ipcMain.handle('bills:sendEmailPdfDirect', async (_event, billId) => {
    requireAuth();
    const online = await checkInternetAccess();
    if (!online) {
      throw new Error('No internet connection. Please connect to the internet to email the PDF.');
    }

    const bills = queryAll('SELECT * FROM bills WHERE id = ?', [Number(billId)]);
    if (bills.length === 0) throw new Error('Record was not found.');
    const bill = bills[0];

    if (!isValidEmail(bill.customer_email)) {
      throw new Error('Customer does not have a valid email ID.');
    }

    const config = {
      shop_name: getSetting('shop_name', 'Hardware Store'),
      store_address: getSetting('store_address', ''),
      store_gst_number: getSetting('store_gst_number', ''),
      sender_whatsapp: getSetting('sender_whatsapp', ''),
      sender_email: getSetting('sender_email', '').trim(),
      payment_qr_data: getSetting('payment_qr_data', '')
    };
    const appPassword = getSetting('sender_email_app_pass', '').trim();

    if (!isValidEmail(config.sender_email) || !appPassword) {
      throw new Error('Configure Store Gmail ID and 16-character Gmail App Password in Manage > Sender Setup first.');
    }

    const items = queryAll('SELECT * FROM bill_items WHERE bill_id = ? ORDER BY id ASC', [Number(billId)]);
    const pdfPath = await buildBillPdfFile(bill, items, config);

    const transporter = nodemailer.createTransport({
      service: 'gmail',
      auth: {
        user: config.sender_email,
        pass: appPassword
      }
    });

    const isQuotation = String(bill.doc_type || 'bill') === 'quotation';
    const hideStoreName = Boolean(Number(bill.hide_store_name));
    const displaySender = hideStoreName ? 'Quotation Desk' : config.shop_name;
    const docLabel = isQuotation ? `Quotation #${bill.id}` : `Bill #${bill.id}`;
    const pdfFileName = isQuotation ? `Quotation-${bill.id}.pdf` : `Bill-${bill.id}.pdf`;
    const greetingText = isQuotation
      ? `Please find attached ${docLabel} (Amount: ₹${Number(bill.grand_total).toFixed(2)}) in PDF format.`
      : `Please find attached ${docLabel} (Amount: ₹${Number(bill.grand_total).toFixed(2)}, Mode: ${bill.payment_mode || 'CASH'}) in PDF format. \n\nWarm regards,\n${displaySender}`;

    await transporter.sendMail({
      from: `"${displaySender}" <${config.sender_email}>`,
      to: bill.customer_email,
      subject: `${docLabel} - ${displaySender}`,
      text: greetingText,
      attachments: [
        {
          filename: pdfFileName,
          path: pdfPath
        }
      ]
    });

    return {
      ok: true,
      recipient: bill.customer_email
    };
  });

  ipcMain.handle('db:backup', async () => {
    requireSuperAdmin();
    saveDatabase();
    const today = new Date().toISOString().slice(0, 10);
    const { canceled, filePath } = await dialog.showSaveDialog({
      title: 'Save Database Backup (Pen Drive or Google Drive Folder)',
      defaultPath: `hardware-store-backup-${today}.db`,
      filters: [{ name: 'SQLite Database', extensions: ['db'] }]
    });

    if (canceled || !filePath) {
      return { canceled: true };
    }

    fs.copyFileSync(dbPath, filePath);
    return { canceled: false, filePath };
  });

  ipcMain.handle('db:restore', async () => {
    requireSuperAdmin();
    const { canceled, filePaths } = await dialog.showOpenDialog({
      title: 'Select Backup Database File to Restore',
      properties: ['openFile'],
      filters: [{ name: 'SQLite Database', extensions: ['db'] }]
    });

    if (canceled || !filePaths || filePaths.length === 0) {
      return { canceled: true };
    }

    const selectedPath = filePaths[0];
    const buffer = fs.readFileSync(selectedPath);
    const candidateDb = new SQL.Database(buffer);

    const check = candidateDb.exec(
      "SELECT name FROM sqlite_master WHERE type='table' AND name='items'"
    );
    if (!check.length || !check[0].values.length) {
      candidateDb.close();
      throw new Error('The selected file is not a valid Hardware Store backup.');
    }

    db.close();
    db = candidateDb;
    ensureSchemaAndSeed();
    saveDatabase();
    return { canceled: false, filePath: selectedPath };
  });

  createWindow();
  setupAutoUpdater();

  async function initWhatsAppBaileys(forceFreshQr = false) {
    if (waConnecting) return getWaStatusPayload();
    waConnecting = true;
    broadcastWaStatus();
    waLastError = '';
    waManualLogout = false;

    try {
      const authDir = getWaAuthDir();
      if (forceFreshQr && fs.existsSync(authDir)) {
        fs.rmSync(authDir, { recursive: true, force: true });
        waLatestQrDataUrl = '';
        waUserJid = '';
      }
      fs.mkdirSync(authDir, { recursive: true });

      const {
        default: makeWASocket,
        useMultiFileAuthState,
        fetchLatestBaileysVersion
      } = await getBaileys();

      const { state, saveCreds } = await useMultiFileAuthState(authDir);
      let version;
      try {
        const vRes = await fetchLatestBaileysVersion();
        version = vRes.version;
      } catch (_vErr) {
        version = undefined;
      }

      if (waSock) {
        try { waSock.end(undefined); } catch (_e) {}
        waSock = null;
      }

      const sock = makeWASocket({
        auth: state,
        ...(version ? { version } : {}),
        logger: pino({ level: 'silent' }),
        printQRInTerminal: false,
        browser: ['Hardware Store POS', 'Desktop', '1.0.0']
      });

      waSock = sock;
      sock.ev.on('creds.update', saveCreds);

      sock.ev.on('connection.update', async (update) => {
        const { connection, lastDisconnect, qr } = update;

        if (qr) {
          waConnected = false;
          try {
            waLatestQrDataUrl = await QRCode.toDataURL(qr, { width: 220, margin: 1 });
            broadcastWaStatus();
          } catch (_qrErr) {
            waLatestQrDataUrl = '';
          }
        }

        if (connection === 'open') {       
          waConnected = true;
          waConnecting = false;
          waLatestQrDataUrl = '';
          waLastError = '';
          waUserJid = sock.user?.id || '';
          broadcastWaStatus();
        } else if (connection === 'close') {
          waConnected = false;
          waConnecting = false;

          const statusCode = lastDisconnect?.error?.output?.statusCode;
          const { DisconnectReason } = await getBaileys();
          const loggedOut = statusCode === DisconnectReason.loggedOut || waManualLogout;

          if (loggedOut) {
            waUserJid = '';
            waLatestQrDataUrl = '';
            if (fs.existsSync(authDir)) {
              fs.rmSync(authDir, { recursive: true, force: true });
            }
          } else {
            waLastError = lastDisconnect?.error?.message || 'WhatsApp connection closed';
            setTimeout(() => {
              if (!waManualLogout && !waConnected) {
                initWhatsAppBaileys(false).catch(() => {});
              }
            }, 2500);
          }
          broadcastWaStatus();
        }
      });
    } catch (err) {
      broadcastWaStatus();
      waConnecting = false;
      waConnected = false;
      waLastError = err.message || 'Failed to start WhatsApp client';
    }

    return getWaStatusPayload();
  }

  async function resetWhatsAppLoginForChange() {
    waManualLogout = true;
    waConnected = false;
    waConnecting = false;
    waUserJid = '';
    waLatestQrDataUrl = '';
    waLastError = '';
    broadcastWaStatus();

    if (waSock) {
      try {
        await waSock.logout();
      } catch (_e) {
        try { waSock.end(undefined); } catch (_e2) { }
      }
      waSock = null;
    }

    // Give the old socket a moment to fully close before wiping auth & opening a new one
    await new Promise((resolve) => setTimeout(resolve, 1500));

    const authDir = getWaAuthDir();
    if (fs.existsSync(authDir)) {
      fs.rmSync(authDir, { recursive: true, force: true });
    }

    return await initWhatsAppBaileys(true);
  }

  async function uploadBillPdfToDriveAndGetLink(pdfPath, fileName) {
    const accessToken = await getGoogleDriveAccessToken();
    const { folderId } = await getOrCreateGoogleDriveBackupFolder(accessToken);
    const fileBuffer = fs.readFileSync(pdfPath);
    const boundary = '----HardwareBillPdfBoundary' + Date.now();

    const metadata = {
      name: fileName,
      mimeType: 'application/pdf',
      ...(folderId ? { parents: [folderId] } : {})
    };

    const part1 =
      `--${boundary}\r\n` +
      `Content-Type: application/json; charset=UTF-8\r\n\r\n` +
      `${JSON.stringify(metadata)}\r\n`;
    const part2 =
      `--${boundary}\r\n` +
      `Content-Type: application/pdf\r\n\r\n`;
    const part3 = `\r\n--${boundary}--\r\n`;

    const bodyBuf = Buffer.concat([
      Buffer.from(part1, 'utf8'),
      Buffer.from(part2, 'utf8'),
      fileBuffer,
      Buffer.from(part3, 'utf8')
    ]);

    const created = await new Promise((resolve, reject) => {
      const req = https.request(
        {
          hostname: 'www.googleapis.com',
          path: '/upload/drive/v3/files?uploadType=multipart&fields=id,webViewLink',
          method: 'POST',
          headers: {
            Authorization: `Bearer ${accessToken}`,
            'Content-Type': `multipart/related; boundary=${boundary}`,
            'Content-Length': bodyBuf.length
          }
        },
        (res) => {
          let raw = '';
          res.on('data', (c) => { raw += c; });
          res.on('end', () => {
            try {
              const parsed = raw ? JSON.parse(raw) : {};
              if (res.statusCode >= 200 && res.statusCode < 300) resolve(parsed);
              else reject(new Error(parsed.error?.message || `Drive upload failed (${res.statusCode})`));
            } catch (e) {
              reject(e);
            }
          });
        }
      );
      req.on('error', reject);
      req.write(bodyBuf);
      req.end();
    });

    if (!created.id) throw new Error('Google Drive did not return a file ID.');

    await httpsJsonRequest(
      {
        hostname: 'www.googleapis.com',
        path: `/drive/v3/files/${encodeURIComponent(created.id)}/permissions`,
        method: 'POST',
        headers: {
          Authorization: `Bearer ${accessToken}`,
          'Content-Type': 'application/json'
        }
      },
      JSON.stringify({ role: 'reader', type: 'anyone' })
    );

    return created.webViewLink || `https://drive.google.com/file/d/${created.id}/view?usp=sharing`;
  }

  ipcMain.handle('wa:getStatus', async () => {
    requireAuth();
    if (!waSock && !waConnecting && fs.existsSync(getWaAuthDir())) {
      await initWhatsAppBaileys(false);
      broadcastWaStatus();
    }
    return getWaStatusPayload();
  });

  ipcMain.handle('wa:startQr', async () => {
    requireSuperAdmin();
    return await initWhatsAppBaileys(false);
  });

  ipcMain.handle('wa:changeLogin', async () => {
    requireSuperAdmin();
    return await resetWhatsAppLoginForChange();
  });

  ipcMain.handle('bills:sendWhatsappOneClick', async (_event, billId) => {
    requireAuth();
    const online = await checkInternetAccess();
    if (!online) {
      throw new Error('No internet connection. Please connect to the internet to send via WhatsApp.');
    }

    const bills = queryAll('SELECT * FROM bills WHERE id = ?', [Number(billId)]);
    if (bills.length === 0) throw new Error('Record was not found.');
    const bill = bills[0];

    const phoneDigits = normalizePhone(bill.customer_mobile);
    if (!isValidMobile(phoneDigits)) {
      throw new Error('Customer does not have a valid 10-digit mobile number.');
    }

    const items = queryAll('SELECT * FROM bill_items WHERE bill_id = ? ORDER BY id ASC', [Number(billId)]);
    const config = {
      shop_name: getSetting('shop_name', 'Hardware Store'),
      store_address: getSetting('store_address', ''),
      store_gst_number: getSetting('store_gst_number', ''),
      sender_whatsapp: getSetting('sender_whatsapp', ''),
      sender_email: getSetting('sender_email', ''),
      payment_qr_data: getSetting('payment_qr_data', ''),
    };

    const pdfPath = await buildBillPdfFile(bill, items, config);
    const isQuotation = String(bill.doc_type || 'bill') === 'quotation';
    const hideStoreName = Boolean(Number(bill.hide_store_name));
    const senderLabel = hideStoreName ? 'our team' : `*${config.shop_name}*`;
    const docWord = isQuotation ? `Quotation #${bill.id}` : `Bill #${bill.id}`;
    const amountPart = isQuotation
      ? `(Total: ₹${Number(bill.grand_total).toFixed(2)}).`
      : `(Total: ₹${Number(bill.grand_total).toFixed(2)} • Mode: ${bill.payment_mode || 'CASH'}).`;
    const caption =
      `Hello ${bill.customer_name}, please find your ${docWord} ${amountPart}\n` +
      `Regards, ${senderLabel}`;

    const jid = `91${phoneDigits}@s.whatsapp.net`;

    try {
      if (!waSock || !waConnected) {
        await initWhatsAppBaileys(false);
        for (let i = 0; i < 8 && !waConnected; i++) {
          await new Promise((r) => setTimeout(r, 400));
        }
      }
      if (!waSock || !waConnected) {
        throw new Error('WhatsApp session is not linked.');
      }

      const pdfBuffer = fs.readFileSync(pdfPath);
      const pdfName = path.basename(pdfPath);
      await waSock.sendMessage(jid, {
        document: pdfBuffer,
        mimetype: 'application/pdf',
        fileName: pdfName,
        caption
      });

      return { ok: true, via: 'baileys', recipient: phoneDigits };
    } catch (_baileysErr) {
      try {
        const driveLink = await uploadBillPdfToDriveAndGetLink(pdfPath, path.basename(pdfPath));
        const linkMessage = `${caption}\nView PDF: ${driveLink}`;

        if (waSock && waConnected) {
          await waSock.sendMessage(jid, { text: linkMessage });
        } else {
          const waPhone = `91${phoneDigits}`;
          await shell.openExternal(`https://wa.me/${waPhone}?text=${encodeURIComponent(linkMessage)}`);
        }
        return { ok: true, via: 'drive_fallback', recipient: phoneDigits };
      } catch (_driveErr) {
        const waPhone = `91${phoneDigits}`;
        await shell.openExternal(`https://wa.me/${waPhone}?text=${encodeURIComponent(caption)}`);
        return { ok: true, via: 'text_fallback', recipient: phoneDigits };
      }
    }
  });

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});
