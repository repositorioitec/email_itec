const express = require('express');
const cors = require('cors');
const fs = require('fs');
const os = require('os');
const path = require('path');
const crypto = require('crypto');
const multer = require('multer');

process.on('uncaughtException', (err) => {
  console.warn('[Server uncaughtException]:', err.message);
});
process.on('unhandledRejection', (reason) => {
  console.warn('[Server unhandledRejection]:', reason?.message || reason);
});

const ImapService = require('./imap-service');
const SmtpService = require('./smtp-service');

const app = express();
const PORT = process.env.PORT || 4000;
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 25 * 1024 * 1024 } });
const backupUpload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 150 * 1024 * 1024 } });

app.use(cors());
app.use(express.json({ limit: '10mb' }));
app.use(express.urlencoded({ extended: true, limit: '10mb' }));

// Disable browser caching for real-time frontend updates
app.use((req, res, next) => {
  res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate, proxy-revalidate');
  res.setHeader('Pragma', 'no-cache');
  res.setHeader('Expires', '0');
  next();
});

app.use(express.static(path.join(__dirname, 'public'), { etag: false, maxAge: 0 }));

// Load configuration (supports both local disk and Vercel read-only /tmp environment)
const CONFIG_FILE = path.join(__dirname, 'config.json');
const TMP_CONFIG_FILE = path.join(os.tmpdir(), 'outlook_webmail_config.json');

function saveConfigSafe(cfg) {
  const jsonStr = JSON.stringify(cfg, null, 2);
  try {
    fs.writeFileSync(CONFIG_FILE, jsonStr, 'utf-8');
  } catch (err) {
    // On Vercel / Serverless, /var/task is read-only (EROFS). Save to /tmp instead!
    try {
      fs.writeFileSync(TMP_CONFIG_FILE, jsonStr, 'utf-8');
    } catch (tmpErr) {
      console.warn('[Config] Ambiente somente-leitura, mantendo configurações em memória:', tmpErr.message);
    }
  }
}

let appConfig = {
  imap: {
    host: 'h58.servidorhh.com',
    port: 993,
    secure: true,
    user: 'clodoaldo.silva@itecensino.com.br',
    password: ''
  },
  smtp: {
    host: 'h58.servidorhh.com',
    port: 465,
    secure: true,
    user: 'clodoaldo.silva@itecensino.com.br',
    password: ''
  },
  signature: {
    enabled: true,
    autoNewMail: true,
    autoReplyForward: true,
    template: 'executive',
    themeColor: '#0078d4',
    fullName: 'Clodoaldo José da Silva',
    jobTitle: 'Direção / Coordenação',
    company: 'ITEC Ensino - Volta Redonda',
    phone: '',
    email: 'clodoaldo.silva@itecensino.com.br',
    website: 'www.itecensino.com.br',
    logoDataUrl: '',
    html: '<div style="font-family: \'Segoe UI\', Tahoma, sans-serif; font-size: 13px; color: #323130; border-left: 3px solid #0078d4; padding-left: 12px; margin-top: 12px;"><div style="font-size: 15px; font-weight: 700; color: #0078d4;">Clodoaldo José da Silva</div><div style="font-size: 12px; font-weight: 600; color: #605e5c;">Direção / Coordenação | ITEC Ensino - Volta Redonda</div><div style="margin-top: 4px; font-size: 12px; color: #323130;">✉️ <a href="mailto:clodoaldo.silva@itecensino.com.br" style="color: #0078d4; text-decoration: none;">clodoaldo.silva@itecensino.com.br</a> &nbsp;|&nbsp; 🌐 www.itecensino.com.br</div></div>'
  },
  savedEmails: ['clodoaldo.silva@itecensino.com.br'],
  signaturesByUser: {},
  contactsByUser: {},
  deletedContactsByUser: {},
  calendarByUser: {},
  todosByUser: {},
  emailTemplates: [],
  messageLikes: {},
  outOfOfficeByUser: {},
  layoutByUser: {},
  layout: { readingPane: 'right' },
  demoModeIfDisconnected: true
};

// Load from /tmp (if running on Vercel warm instance) or local config.json
[CONFIG_FILE, TMP_CONFIG_FILE].forEach(file => {
  if (fs.existsSync(file)) {
    try {
      const raw = fs.readFileSync(file, 'utf-8');
      const parsed = JSON.parse(raw);
      appConfig = {
        ...appConfig,
        ...parsed,
        imap: { ...appConfig.imap, ...(parsed.imap || {}) },
        smtp: { ...appConfig.smtp, ...(parsed.smtp || {}) },
        signature: { ...appConfig.signature, ...(parsed.signature || {}) },
        savedEmails: Array.isArray(parsed.savedEmails) && parsed.savedEmails.length > 0
          ? parsed.savedEmails
          : [parsed.imap?.user || 'clodoaldo.silva@itecensino.com.br'].filter(Boolean),
        signaturesByUser: { ...(appConfig.signaturesByUser || {}), ...(parsed.signaturesByUser || {}) },
        contactsByUser: { ...(appConfig.contactsByUser || {}), ...(parsed.contactsByUser || {}) },
        deletedContactsByUser: { ...(appConfig.deletedContactsByUser || {}), ...(parsed.deletedContactsByUser || {}) },
        calendarByUser: { ...(appConfig.calendarByUser || {}), ...(parsed.calendarByUser || {}) },
        todosByUser: { ...(appConfig.todosByUser || {}), ...(parsed.todosByUser || {}) },
        emailTemplates: Array.isArray(parsed.emailTemplates) ? parsed.emailTemplates : (appConfig.emailTemplates || []),
        messageLikes: { ...(appConfig.messageLikes || {}), ...(parsed.messageLikes || {}) },
        outOfOfficeByUser: { ...(appConfig.outOfOfficeByUser || {}), ...(parsed.outOfOfficeByUser || {}) },
        layoutByUser: { ...(appConfig.layoutByUser || {}), ...(parsed.layoutByUser || {}) }
      };
    } catch (e) {
      console.error(`Erro ao carregar ${file}:`, e.message);
    }
  }
});

// Per-user isolated ImapService pool (prevents cross-user credential/socket leakage)
const imapServicePool = new Map();

function getUserSignature(email) {
  const cleanEmail = String(email || '').trim().toLowerCase();
  if (!cleanEmail) return null;
  appConfig.signaturesByUser = appConfig.signaturesByUser || {};
  if (appConfig.signaturesByUser[cleanEmail]) {
    return appConfig.signaturesByUser[cleanEmail];
  }
  const namePart = cleanEmail.split('@')[0].replace(/[._-]+/g, ' ').replace(/\b\w/g, l => l.toUpperCase());
  return {
    enabled: true,
    autoNewMail: true,
    autoReplyForward: true,
    template: 'executive',
    themeColor: '#0078d4',
    fullName: namePart,
    jobTitle: '',
    company: 'ITEC Ensino - Volta Redonda',
    phone: '',
    email: cleanEmail,
    website: 'www.itecensino.com.br',
    logoDataUrl: '',
    html: `<div style="font-family: 'Segoe UI', Tahoma, sans-serif; font-size: 13px; color: #323130; border-left: 3px solid #0078d4; padding-left: 12px; margin-top: 12px;"><div style="font-size: 15px; font-weight: 700; color: #0078d4;">${namePart}</div><div style="font-size: 12px; font-weight: 600; color: #605e5c;">ITEC Ensino - Volta Redonda</div><div style="margin-top: 4px; font-size: 12px; color: #323130;">✉️ <a href="mailto:${cleanEmail}" style="color: #0078d4; text-decoration: none;">${cleanEmail}</a> &nbsp;|&nbsp; 🌐 www.itecensino.com.br</div></div>`
  };
}

function getImapServiceForAuth(auth, userConfig) {
  const passHash = crypto.createHash('sha256').update(String(auth.password || '')).digest('hex').slice(0, 16);
  const poolKey = `${auth.user}|${auth.imapHost}|${auth.imapPort}|${passHash}`;
  let svc = imapServicePool.get(poolKey);
  if (!svc) {
    // Keep pool bounded
    if (imapServicePool.size >= 40) {
      const oldestKey = imapServicePool.keys().next().value;
      const oldestSvc = imapServicePool.get(oldestKey);
      if (oldestSvc && oldestSvc.activeClient) {
        try { oldestSvc.activeClient.logout(); } catch (e) {}
      }
      imapServicePool.delete(oldestKey);
    }
    svc = new ImapService(userConfig);
    imapServicePool.set(poolKey, svc);
  } else {
    // Keep signature up-to-date without resetting active socket
    svc.config.signature = userConfig.signature;
  }
  return svc;
}

// ── Server Boot ID ─────────────────────────────────────────────────────────────
// Generated once per process start. The browser compares this value to detect
// that the Node.js server was restarted (e.g. after a PC reboot) and forces
// re-login only in that case.
const SERVER_BOOT_ID = `boot_${Date.now()}_${Math.random().toString(36).slice(2, 10)}`;
app.get('/api/server-boot-id', (_req, res) => {
  res.json({ bootId: SERVER_BOOT_ID });
});
// ──────────────────────────────────────────────────────────────────────────────

// Keep default Roundcube / ServidorHH host & port (never let Gmail overwrite the default!)
const DEFAULT_IMAP_HOST = (appConfig.imap.host && !/gmail\.com|googlemail\.com/i.test(appConfig.imap.host))
  ? appConfig.imap.host
  : 'h58.servidorhh.com';
const DEFAULT_IMAP_PORT = appConfig.imap.port || '993';
const DEFAULT_SMTP_HOST = (appConfig.smtp.host && !/gmail\.com|googlemail\.com/i.test(appConfig.smtp.host))
  ? appConfig.smtp.host
  : 'h58.servidorhh.com';
const DEFAULT_SMTP_PORT = appConfig.smtp.port || '587';

const KNOWN_EMAIL_PROVIDERS = {
  'gmail.com':      { imapHost: 'imap.gmail.com',        imapPort: '993', smtpHost: 'smtp.gmail.com',        smtpPort: '465', stripSpaces: true },
  'googlemail.com': { imapHost: 'imap.gmail.com',        imapPort: '993', smtpHost: 'smtp.gmail.com',        smtpPort: '465', stripSpaces: true },
  'outlook.com':    { imapHost: 'outlook.office365.com', imapPort: '993', smtpHost: 'smtp-mail.outlook.com', smtpPort: '587' },
  'hotmail.com':    { imapHost: 'outlook.office365.com', imapPort: '993', smtpHost: 'smtp-mail.outlook.com', smtpPort: '587' },
  'live.com':       { imapHost: 'outlook.office365.com', imapPort: '993', smtpHost: 'smtp-mail.outlook.com', smtpPort: '587' },
  'yahoo.com':      { imapHost: 'imap.mail.yahoo.com',   imapPort: '993', smtpHost: 'smtp.mail.yahoo.com',   smtpPort: '465' },
  'yahoo.com.br':   { imapHost: 'imap.mail.yahoo.com',   imapPort: '993', smtpHost: 'smtp.mail.yahoo.com',   smtpPort: '465' },
  'icloud.com':     { imapHost: 'imap.mail.me.com',      imapPort: '993', smtpHost: 'smtp.mail.me.com',      smtpPort: '587' },
  'me.com':         { imapHost: 'imap.mail.me.com',      imapPort: '993', smtpHost: 'smtp.mail.me.com',      smtpPort: '587' },
  'uol.com.br':     { imapHost: 'imap.uol.com.br',       imapPort: '993', smtpHost: 'smtps.uol.com.br',      smtpPort: '465' },
  'bol.com.br':     { imapHost: 'imap.bol.com.br',       imapPort: '993', smtpHost: 'smtps.bol.com.br',      smtpPort: '465' },
  'terra.com.br':   { imapHost: 'imap.terra.com.br',     imapPort: '993', smtpHost: 'smtp.terra.com.br',     smtpPort: '587' }
};

function resolveServerForEmail(email, custom = {}) {
  const cleanEmail = String(email || '').trim().toLowerCase();
  const domain = cleanEmail.includes('@') ? cleanEmail.split('@')[1] : '';
  const preset = KNOWN_EMAIL_PROVIDERS[domain] || null;

  const imapHost = (custom.imapHost || '').trim() || (preset ? preset.imapHost : DEFAULT_IMAP_HOST);
  const imapPort = String((custom.imapPort || '').trim() || (preset ? preset.imapPort : DEFAULT_IMAP_PORT));
  const smtpHost = (custom.smtpHost || '').trim() || (preset ? preset.smtpHost : (custom.imapHost ? custom.imapHost.trim() : DEFAULT_SMTP_HOST));
  const smtpPort = String((custom.smtpPort || '').trim() || (preset ? preset.smtpPort : DEFAULT_SMTP_PORT));
  const stripSpaces = Boolean(preset?.stripSpaces || imapHost.toLowerCase().includes('gmail.com'));

  return { imapHost, imapPort, smtpHost, smtpPort, stripSpaces };
}

// Strict Per-Request Authentication & Isolation Middleware
// Every protected /api/* request MUST carry its own authenticated credentials in headers.
// Global appConfig.imap / appConfig.smtp are NEVER mutated per request, eliminating cross-user leaks.
app.use('/api', (req, res, next) => {
  const hdrUser = req.headers['x-imap-user'];
  const hdrPassB64 = req.headers['x-imap-pass'];

  if (hdrUser && hdrPassB64) {
    try {
      const cleanUser = String(hdrUser).trim().toLowerCase();
      const srv = resolveServerForEmail(cleanUser, {
        imapHost: req.headers['x-imap-host'] || '',
        imapPort: req.headers['x-imap-port'] || '',
        smtpHost: req.headers['x-smtp-host'] || '',
        smtpPort: req.headers['x-smtp-port'] || ''
      });
      let decodedPass = Buffer.from(String(hdrPassB64), 'base64').toString('utf8');
      if (srv.stripSpaces) decodedPass = decodedPass.replace(/\s+/g, '');

      if (cleanUser && decodedPass) {
        req.auth = {
          user: cleanUser,
          password: decodedPass,
          imapHost: srv.imapHost,
          imapPort: srv.imapPort,
          smtpHost: srv.smtpHost,
          smtpPort: srv.smtpPort
        };
        req.userConfig = {
          imap: {
            host: srv.imapHost,
            port: srv.imapPort,
            secure: String(srv.imapPort) === '993',
            user: cleanUser,
            password: decodedPass
          },
          smtp: {
            host: srv.smtpHost,
            port: srv.smtpPort,
            secure: String(srv.smtpPort) === '465',
            user: cleanUser,
            password: decodedPass
          },
          signature: getUserSignature(cleanUser)
        };
        req.imapService = getImapServiceForAuth(req.auth, req.userConfig);
        req.smtpService = new SmtpService(req.userConfig);
      }
    } catch (e) {}
  }

  // Public routes allowed before authentication
  const reqPath = req.path || '';
  const isPublic =
    reqPath === '/server-boot-id' ||
    reqPath === '/auth/login' ||
    reqPath === '/auth/verify-account' ||
    reqPath === '/auth/saved-email' ||
    (reqPath === '/config' && req.method === 'GET');

  if (!isPublic && !req.auth) {
    return res.status(401).json({
      success: false,
      code: 'UNAUTHENTICATED',
      error: 'Sessão não autenticada. Faça login novamente com seu e-mail e senha.',
      message: 'Sessão não autenticada. Faça login novamente com seu e-mail e senha.'
    });
  }

  next();
});

// API Endpoints

// Verify & connect an additional email account without overwriting the active account
app.post('/api/auth/verify-account', async (req, res) => {
  try {
    const email = (req.body.email || '').trim().toLowerCase();
    let password = req.body.password || '';
    const srv = resolveServerForEmail(email, {
      imapHost: req.body.imapHost,
      imapPort: req.body.imapPort,
      smtpHost: req.body.smtpHost,
      smtpPort: req.body.smtpPort
    });
    if (srv.stripSpaces) {
      password = password.replace(/\s+/g, '');
    }
    const { imapHost, imapPort, smtpHost, smtpPort } = srv;

    if (!email || !password) {
      return res.status(400).json({ success: false, message: 'Informe o e-mail e a senha da conta.' });
    }

    const tempConfig = {
      ...appConfig,
      imap: {
        ...appConfig.imap,
        host: imapHost,
        port: imapPort,
        user: email,
        password
      },
      smtp: {
        ...appConfig.smtp,
        host: smtpHost,
        port: smtpPort,
        user: email,
        password
      }
    };

    const tempService = new ImapService(tempConfig);
    const testResult = await tempService.testConnection();
    if (!testResult.success) {
      return res.status(401).json({
        success: false,
        message: testResult.message || 'Falha na autenticação. Verifique o e-mail e a senha.'
      });
    }

    const folders = await tempService.getFolders();
    if (tempService.activeClient) {
      try { await tempService.activeClient.logout(); } catch (e) {}
    }

    if (!Array.isArray(appConfig.savedEmails)) appConfig.savedEmails = [];
    if (!appConfig.savedEmails.some(e => e.toLowerCase() === email)) {
      appConfig.savedEmails.push(email);
      saveConfigSafe(appConfig);
    }

    res.json({
      success: true,
      email,
      imapHost: imapHost === DEFAULT_IMAP_HOST ? '' : imapHost,
      imapPort: String(imapPort) === String(DEFAULT_IMAP_PORT) ? '' : String(imapPort),
      smtpHost: smtpHost === DEFAULT_SMTP_HOST ? '' : smtpHost,
      smtpPort: String(smtpPort) === String(DEFAULT_SMTP_PORT) ? '' : String(smtpPort),
      folders
    });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

// Login & Switch User Account (supports Roundcube/ServidorHH, Gmail, Outlook, Yahoo, etc.)
app.post('/api/auth/login', async (req, res) => {
  try {
    const email = (req.body.email || '').trim().toLowerCase();
    let password = req.body.password || '';
    const rememberEmail = req.body.rememberEmail !== false;

    if (!email || !password) {
      return res.status(400).json({ success: false, message: 'Por favor, informe o e-mail e a senha.' });
    }

    const srv = resolveServerForEmail(email, {
      imapHost: req.body.imapHost,
      imapPort: req.body.imapPort,
      smtpHost: req.body.smtpHost,
      smtpPort: req.body.smtpPort
    });
    if (srv.stripSpaces) {
      password = password.replace(/\s+/g, '');
    }

    const tempConfig = {
      ...appConfig,
      imap: {
        ...appConfig.imap,
        host: srv.imapHost,
        port: srv.imapPort,
        secure: String(srv.imapPort) === '993',
        user: email,
        password: password
      },
      smtp: {
        ...appConfig.smtp,
        host: srv.smtpHost,
        port: srv.smtpPort,
        secure: String(srv.smtpPort) === '465',
        user: email,
        password: password
      }
    };

    const testService = new ImapService(tempConfig);
    const testResult = await testService.testConnection();

    if (!testResult.success) {
      return res.status(401).json({
        success: false,
        message: testResult.message || 'Falha na autenticação. Verifique seu e-mail e senha.'
      });
    }

    // Save email to savedEmails list (NEVER overwrite global appConfig.imap/smtp credentials!)
    if (!Array.isArray(appConfig.savedEmails)) {
      appConfig.savedEmails = [];
    }
    if (rememberEmail) {
      appConfig.savedEmails = [email, ...appConfig.savedEmails.filter(e => e.toLowerCase() !== email)];
    }

    // Load or initialize user-specific signature strictly for this authenticated email
    appConfig.signaturesByUser = appConfig.signaturesByUser || {};
    const userSig = getUserSignature(email);
    appConfig.signaturesByUser[email] = userSig;

    saveConfigSafe(appConfig);

    res.json({
      success: true,
      user: email,
      imapHost: srv.imapHost === DEFAULT_IMAP_HOST ? '' : srv.imapHost,
      imapPort: String(srv.imapPort) === String(DEFAULT_IMAP_PORT) ? '' : String(srv.imapPort),
      smtpHost: srv.smtpHost === DEFAULT_SMTP_HOST ? '' : srv.smtpHost,
      smtpPort: String(srv.smtpPort) === String(DEFAULT_SMTP_PORT) ? '' : String(srv.smtpPort),
      savedEmails: appConfig.savedEmails,
      signature: userSig
    });
  } catch (err) {
    res.status(500).json({ success: false, message: 'Erro ao autenticar: ' + err.message });
  }
});

// Remove a saved email from list
app.delete('/api/auth/saved-email', (req, res) => {
  try {
    const emailToRemove = (req.query.email || '').trim().toLowerCase();
    appConfig.savedEmails = (appConfig.savedEmails || []).filter(e => e.toLowerCase() !== emailToRemove);
    saveConfigSafe(appConfig);
    res.json({ success: true, savedEmails: appConfig.savedEmails });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

// Get config (strictly scoped to the authenticated user; public response exposes ZERO credentials)
app.get('/api/config', (req, res) => {
  if (!req.auth) {
    return res.json({
      authenticated: false,
      imap: { host: DEFAULT_IMAP_HOST, port: DEFAULT_IMAP_PORT, secure: true, user: '', hasPassword: false },
      smtp: { host: DEFAULT_SMTP_HOST, port: DEFAULT_SMTP_PORT, secure: false, user: '', hasPassword: false },
      signature: null,
      layout: { readingPane: 'right' },
      savedEmails: appConfig.savedEmails || []
    });
  }

  const userKey = req.auth.user;
  const userSig = getUserSignature(userKey);
  const userLayout = (appConfig.layoutByUser && appConfig.layoutByUser[userKey]) || appConfig.layout || { readingPane: 'right' };

  res.json({
    authenticated: true,
    imap: {
      host: req.auth.imapHost,
      port: req.auth.imapPort,
      secure: String(req.auth.imapPort) === '993',
      user: req.auth.user,
      hasPassword: !!req.auth.password
    },
    smtp: {
      host: req.auth.smtpHost,
      port: req.auth.smtpPort,
      secure: String(req.auth.smtpPort) === '465',
      user: req.auth.user,
      hasPassword: !!req.auth.password
    },
    signature: userSig,
    layout: userLayout,
    savedEmails: appConfig.savedEmails || []
  });
});

// Save config (strictly per authenticated user — NEVER mutates global credentials)
app.post('/api/config', (req, res) => {
  try {
    const userKey = req.auth.user;
    const { signature, layout } = req.body || {};
    let savedSig = getUserSignature(userKey);
    let savedLayout = (appConfig.layoutByUser && appConfig.layoutByUser[userKey]) || { readingPane: 'right' };

    if (signature) {
      appConfig.signaturesByUser = appConfig.signaturesByUser || {};
      savedSig = {
        ...savedSig,
        ...signature
      };
      appConfig.signaturesByUser[userKey] = savedSig;
    }
    if (layout) {
      appConfig.layoutByUser = appConfig.layoutByUser || {};
      savedLayout = {
        ...savedLayout,
        ...layout
      };
      appConfig.layoutByUser[userKey] = savedLayout;
    }

    saveConfigSafe(appConfig);
    res.json({ success: true, message: 'Configurações salvas com sucesso!', signature: savedSig, layout: savedLayout });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

// Test IMAP Connection (scoped to authenticated user or explicit test payload)
app.post('/api/imap/test', async (req, res) => {
  if (req.body && req.body.imap) {
    const tempConfig = {
      imap: {
        ...req.userConfig.imap,
        ...req.body.imap,
        password: (req.body.imap.password !== undefined && req.body.imap.password !== '') ? req.body.imap.password : req.userConfig.imap.password
      }
    };
    const testService = new ImapService(tempConfig);
    const result = await testService.testConnection();
    return res.json(result);
  }
  const result = await req.imapService.testConnection();
  res.json(result);
});

// Test SMTP Connection (scoped to authenticated user or explicit test payload)
app.post('/api/smtp/test', async (req, res) => {
  if (req.body && req.body.smtp) {
    const tempConfig = {
      smtp: {
        ...req.userConfig.smtp,
        ...req.body.smtp,
        password: (req.body.smtp.password !== undefined && req.body.smtp.password !== '') ? req.body.smtp.password : req.userConfig.smtp.password
      }
    };
    const result = await req.smtpService.testConnection(tempConfig);
    return res.json(result);
  }
  const result = await req.smtpService.testConnection();
  res.json(result);
});

// Get folders
app.get('/api/imap/folders', async (req, res) => {
  try {
    const folders = await req.imapService.getFolders();
    res.json({ success: true, folders });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

// Create folder or subfolder
app.post('/api/imap/folders', async (req, res) => {
  try {
    const { name, parentPath = '' } = req.body || {};
    const folder = await req.imapService.createFolder(name, parentPath);
    const folders = await req.imapService.getFolders();
    res.json({ success: true, folder, folders });
  } catch (err) {
    res.status(400).json({ success: false, error: err.message });
  }
});

// Delete custom folder or subfolder
app.delete('/api/imap/folders', async (req, res) => {
  try {
    const { path: folderPath } = req.body || {};
    await req.imapService.deleteFolder(folderPath);
    const folders = await req.imapService.getFolders();
    res.json({ success: true, folders });
  } catch (err) {
    res.status(400).json({ success: false, error: err.message });
  }
});

// Export emails backup directly to computer (.json bundle with full raw RFC822/.eml messages)
app.post('/api/backup/export', async (req, res) => {
  try {
    const { folderPath = '__ALL__', limitPerFolder = 0 } = req.body || {};
    const backupData = await req.imapService.exportBackup({ folderPath, limitPerFolder });
    const now = new Date();
    const pad = (n) => String(n).padStart(2, '0');
    const stamp = `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}_${pad(now.getHours())}-${pad(now.getMinutes())}`;
    const safeScope = folderPath === '__ALL__'
      ? 'completo'
      : String(folderPath).replace(/[^a-zA-Z0-9_-]+/g, '_').slice(0, 40);
    const filename = `backup-emails-${safeScope}-${stamp}.json`;

    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    res.setHeader('X-Backup-Filename', filename);
    res.setHeader('X-Backup-Count', String(backupData.totalMessages || 0));
    res.send(JSON.stringify(backupData, null, 2));
  } catch (err) {
    console.error('[API /api/backup/export] Erro:', err);
    res.status(500).json({ success: false, error: err.message });
  }
});

// Import emails backup from computer (.json backup bundle or .eml files)
app.post('/api/backup/import', backupUpload.array('files', 200), async (req, res) => {
  try {
    const files = req.files || [];
    const targetFolder = (req.body && req.body.targetFolder) ? String(req.body.targetFolder) : '__ORIGINAL__';
    if (files.length === 0) {
      return res.status(400).json({ success: false, error: 'Selecione pelo menos um arquivo de backup (.json ou .eml).' });
    }

    const messagesToImport = [];
    for (const f of files) {
      const lowerName = (f.originalname || '').toLowerCase();
      if (lowerName.endsWith('.json')) {
        let parsed;
        try {
          parsed = JSON.parse(f.buffer.toString('utf8'));
        } catch (e) {
          return res.status(400).json({ success: false, error: `Arquivo JSON inválido: ${f.originalname}` });
        }
        if (!parsed || !Array.isArray(parsed.messages)) {
          return res.status(400).json({ success: false, error: `Formato de backup não reconhecido em ${f.originalname}.` });
        }
        for (const m of parsed.messages) {
          if (m && m.rawBase64) {
            messagesToImport.push({
              folder: m.folder || 'INBOX',
              flags: Array.isArray(m.flags) ? m.flags : ['\\Seen'],
              internalDate: m.internalDate,
              rawBase64: m.rawBase64
            });
          }
        }
      } else if (lowerName.endsWith('.eml')) {
        messagesToImport.push({
          folder: targetFolder === '__ORIGINAL__' ? 'INBOX' : targetFolder,
          flags: ['\\Seen'],
          internalDate: new Date().toISOString(),
          rawBuffer: f.buffer
        });
      }
    }

    if (messagesToImport.length === 0) {
      return res.status(400).json({ success: false, error: 'Nenhuma mensagem válida (.json ou .eml) encontrada nos arquivos enviados.' });
    }

    const result = await req.imapService.importBackup({ messagesToImport, targetFolder });
    const folders = await req.imapService.getFolders();
    res.json({ success: true, ...result, folders });
  } catch (err) {
    console.error('[API /api/backup/import] Erro:', err);
    res.status(500).json({ success: false, error: err.message });
  }
});

// Get messages in folder
app.get('/api/imap/messages', async (req, res) => {
  try {
    const folder = req.query.folder || 'INBOX';
    const filter = req.query.filter || 'all';
    const search = req.query.search || '';
    const page = parseInt(req.query.page, 10) || 1;
    const limit = parseInt(req.query.limit, 10) || 50;

    const result = await req.imapService.getMessages(folder, { search, filter, page, limit });
    res.json({ success: true, ...result });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

// Get single message detail
app.get('/api/imap/message/:uid', async (req, res) => {
  try {
    const folder = req.query.folder || 'INBOX';
    const uid = req.params.uid;
    console.log(`[API /api/imap/message] Buscando mensagem UID: ${uid} (pasta: ${folder})`);
    const message = await req.imapService.getMessageDetail(folder, uid);
    if (!message) {
      console.warn(`[API /api/imap/message] Mensagem UID: ${uid} não encontrada`);
      return res.status(404).json({ success: false, error: 'Mensagem não encontrada' });
    }
    res.json({ success: true, message });
  } catch (err) {
    console.error(`[API /api/imap/message] Erro ao buscar mensagem:`, err);
    res.status(500).json({ success: false, error: err.message });
  }
});

// Download or preview single attachment
app.get('/api/imap/attachment/:uid/:partId', async (req, res) => {
  try {
    const folder = req.query.folder || 'INBOX';
    const uid = req.params.uid;
    const partId = req.params.partId;
    const isDownload = req.query.download === '1' || req.query.download === 'true';

    const att = await req.imapService.getAttachment(folder, uid, partId);
    if (!att || !att.content) {
      return res.status(404).json({ success: false, error: 'Anexo não encontrado' });
    }

    const safeFilename = encodeURIComponent(att.filename).replace(/['()]/g, escape).replace(/\*/g, '%2A');
    const disposition = isDownload ? 'attachment' : 'inline';

    res.setHeader('Content-Type', att.contentType || 'application/octet-stream');
    res.setHeader('Content-Disposition', `${disposition}; filename*=UTF-8''${safeFilename}`);
    res.send(att.content);
  } catch (err) {
    console.error(`[API /api/imap/attachment] Erro:`, err);
    res.status(500).json({ success: false, error: err.message });
  }
});

// Update flags (seen, flagged)
app.post('/api/imap/flags', async (req, res) => {
  try {
    const { folder = 'INBOX', uid, seen, flagged } = req.body;
    const result = await req.imapService.setFlags(folder, uid, { seen, flagged });
    res.json(result);
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

// Move message
app.post('/api/imap/move', async (req, res) => {
  try {
    const { fromFolder = 'INBOX', toFolder, uid } = req.body;
    const result = await req.imapService.moveMessage(fromFolder, toFolder, uid);
    res.json(result);
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

// Delete message
app.delete('/api/imap/message/:uid', async (req, res) => {
  try {
    const folder = req.query.folder || 'INBOX';
    const uid = req.params.uid;
    const result = await req.imapService.deleteMessage(folder, uid);
    res.json(result);
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

// Bulk delete messages
app.post('/api/imap/bulk-delete', async (req, res) => {
  try {
    const { folder = 'INBOX', uids = [] } = req.body;
    const result = await req.imapService.deleteMessages(folder, uids);
    res.json(result);
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

// Bulk update flags (seen, flagged)
app.post('/api/imap/bulk-flags', async (req, res) => {
  try {
    const { folder = 'INBOX', uids = [], seen, flagged } = req.body;
    const result = await req.imapService.setFlagsBulk(folder, uids, { seen, flagged });
    res.json(result);
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

// Save or update message draft in IMAP Drafts (Rascunhos)
app.post('/api/imap/draft', upload.array('attachments'), async (req, res) => {
  try {
    let { to = '', cc = '', subject = '', text = '', html = '', previousDraftUid = '' } = req.body;
    to = String(to || '').replace(/;/g, ',').trim();
    cc = String(cc || '').replace(/;/g, ',').trim();
    const attachments = req.files || [];
    const result = await req.imapService.saveDraftMessage({
      to,
      cc,
      subject,
      text,
      html,
      attachments,
      previousDraftUid: previousDraftUid || null
    });
    res.json(result);
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

// Remove a temporary draft by UID
app.delete('/api/imap/draft/:uid', async (req, res) => {
  try {
    const result = await req.imapService.removeDraftByUid(req.params.uid);
    res.json(result);
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

// Send message via SMTP
app.post('/api/smtp/send', upload.array('attachments'), async (req, res) => {
  try {
    let { to = '', cc = '', bcc = '', subject = '', text = '', html = '', draftUid } = req.body;
    to = String(to || '').replace(/;/g, ',').trim();
    cc = String(cc || '').replace(/;/g, ',').trim();
    bcc = String(bcc || '').replace(/;/g, ',').trim();
    const attachments = req.files || [];

    const result = await req.smtpService.sendMail({
      to,
      cc,
      bcc,
      subject,
      text,
      html,
      attachments
    });

    if (result.success && req.imapService.hasCredentials()) {
      await req.imapService.appendSentMessage({ to, cc, bcc, subject, text, html, attachments }).catch(() => {});
    }
    if (result.success && draftUid) {
      req.imapService.removeDraftByUid(draftUid).catch(() => {});
    }

    res.json(result);
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

// ========================
// Out of Office (Fora do Escritório) Endpoints & Auto-Reply Engine
// ========================
function getLocalDateIso() {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

function getDefaultOutOfOffice() {
  return {
    enabled: false,
    usePeriod: true,
    startDate: getLocalDateIso(),
    endDate: getLocalDateIso(),
    subject: 'Ausência temporária / Fora do escritório',
    html: '<p>Olá,</p><p>No momento estou fora do escritório e com acesso limitado ao e-mail. Assim que retornar, responderei sua mensagem o mais breve possível.</p><p>Atenciosamente,</p>',
    repliedSenders: {}
  };
}

function isOutOfOfficeActiveNow(cfg) {
  if (!cfg || !cfg.enabled) return false;
  if (!cfg.usePeriod) return true;
  const today = getLocalDateIso();
  const start = String(cfg.startDate || '').trim();
  const end = String(cfg.endDate || '').trim();
  if (start && today < start) return false;
  if (end && today > end) return false;
  return true;
}

app.get('/api/out-of-office', (req, res) => {
  const userKey = getActiveUserKey(req);
  const saved = (appConfig.outOfOfficeByUser && appConfig.outOfOfficeByUser[userKey]) || null;
  const cfg = { ...getDefaultOutOfOffice(), ...(saved || {}) };
  res.json({
    success: true,
    config: {
      enabled: !!cfg.enabled,
      usePeriod: cfg.usePeriod !== false,
      startDate: cfg.startDate || '',
      endDate: cfg.endDate || '',
      subject: cfg.subject || '',
      html: cfg.html || ''
    },
    activeNow: isOutOfOfficeActiveNow(cfg)
  });
});

app.post('/api/out-of-office', (req, res) => {
  try {
    const userKey = getActiveUserKey(req);
    const { enabled = false, usePeriod = true, startDate = '', endDate = '', subject = '', html = '' } = req.body || {};

    if (enabled && usePeriod && startDate && endDate && startDate > endDate) {
      return res.status(400).json({ success: false, error: 'A data de início não pode ser maior que a data de término.' });
    }
    if (enabled && !String(html || '').replace(/<[^>]*>/g, '').trim()) {
      return res.status(400).json({ success: false, error: 'Digite a mensagem de resposta automática antes de ativar.' });
    }

    appConfig.outOfOfficeByUser = appConfig.outOfOfficeByUser || {};
    const existing = appConfig.outOfOfficeByUser[userKey] || getDefaultOutOfOffice();
    const updated = {
      ...existing,
      enabled: !!enabled,
      usePeriod: !!usePeriod,
      startDate: String(startDate || '').trim(),
      endDate: String(endDate || '').trim(),
      subject: String(subject || 'Ausência temporária / Fora do escritório').trim(),
      html: String(html || '').trim(),
      updatedAt: new Date().toISOString()
    };

    appConfig.outOfOfficeByUser[userKey] = updated;
    saveConfigSafe(appConfig);

    res.json({
      success: true,
      config: {
        enabled: updated.enabled,
        usePeriod: updated.usePeriod,
        startDate: updated.startDate,
        endDate: updated.endDate,
        subject: updated.subject,
        html: updated.html
      },
      activeNow: isOutOfOfficeActiveNow(updated)
    });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.post('/api/out-of-office/process', async (req, res) => {
  try {
    const userKey = getActiveUserKey(req);
    const cfg = appConfig.outOfOfficeByUser && appConfig.outOfOfficeByUser[userKey];
    if (!isOutOfOfficeActiveNow(cfg) || !req.imapService.hasCredentials()) {
      return res.json({ success: true, sent: 0, activeNow: isOutOfOfficeActiveNow(cfg) });
    }

    const today = getLocalDateIso();
    cfg.repliedSenders = cfg.repliedSenders || {};
    const inboxData = await req.imapService.getMessages('INBOX', { filter: 'unread', limit: 25 });
    const unreadMsgs = (inboxData && Array.isArray(inboxData.messages)) ? inboxData.messages : [];
    let sent = 0;

    for (const msg of unreadMsgs) {
      const sender = String(msg.from?.address || '').trim().toLowerCase();
      if (!sender || !sender.includes('@') || sender === userKey) continue;
      if (/no-?reply|mailer-daemon|postmaster|bounce|do-not-reply|notifications?@/i.test(sender)) continue;
      const subj = String(msg.subject || '');
      if (/^(aus[eê]ncia|fora do escrit[oó]rio|out of office|auto:|👍)/i.test(subj)) continue;

      // Only reply to messages received within the active period (or today)
      const msgDateIso = msg.date ? new Date(msg.date).toISOString().slice(0, 10) : today;
      if (cfg.usePeriod && cfg.startDate && msgDateIso < cfg.startDate) continue;
      if (!cfg.usePeriod && msgDateIso < today) continue;

      // Prevent duplicate auto-replies to the same sender on the same day
      if (cfg.repliedSenders[sender] === today) continue;

      const replySubject = cfg.subject
        ? `${cfg.subject} (Re: ${subj || 'seu e-mail'})`
        : `Fora do escritório: ${subj || 'seu e-mail'}`;
      const plainText = String(cfg.html || '').replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim();

      try {
        const mailRes = await req.smtpService.sendMail({
          to: sender,
          subject: replySubject,
          text: plainText,
          html: cfg.html
        });
        if (mailRes && mailRes.success) {
          cfg.repliedSenders[sender] = today;
          sent++;
        }
      } catch (sendErr) {
        console.warn('[OutOfOffice Auto-Reply Error]:', sendErr.message);
      }
    }

    if (sent > 0) {
      saveConfigSafe(appConfig);
    }
    res.json({ success: true, sent, activeNow: true });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

// ========================
// Message Thumbs-Up / Like (Read Confirmation Reaction)
// ========================
function normalizeLikeKey(fromEmail, subject) {
  const cleanFrom = String(fromEmail || '').trim().toLowerCase();
  const cleanSubject = String(subject || '(sem assunto)')
    .replace(/^(re|fwd|enc|res)\s*:\s*/i, '')
    .trim()
    .toLowerCase();
  return `${cleanFrom}||${cleanSubject}`;
}

app.get('/api/messages/likes', (req, res) => {
  res.json({ success: true, likes: appConfig.messageLikes || {} });
});

app.post('/api/messages/like', async (req, res) => {
  try {
    const userKey = getActiveUserKey(req);
    const { fromEmail = '', fromName = '', subject = '', uid, folder = 'INBOX' } = req.body || {};
    const senderEmail = String(fromEmail || '').trim().toLowerCase();
    const cleanSubject = String(subject || '(Sem assunto)').trim();

    if (!senderEmail && !cleanSubject) {
      return res.status(400).json({ success: false, error: 'Dados da mensagem insuficientes para curtir.' });
    }

    appConfig.messageLikes = appConfig.messageLikes || {};
    const likeKey = normalizeLikeKey(senderEmail, cleanSubject);
    const currentLikes = Array.isArray(appConfig.messageLikes[likeKey]) ? appConfig.messageLikes[likeKey] : [];

    const existingIdx = currentLikes.findIndex(item => (item.user || '').toLowerCase() === userKey);
    let liked = false;
    let notifiedSender = false;

    if (existingIdx >= 0) {
      // Toggle off
      currentLikes.splice(existingIdx, 1);
      if (currentLikes.length === 0) {
        delete appConfig.messageLikes[likeKey];
      } else {
        appConfig.messageLikes[likeKey] = currentLikes;
      }
      liked = false;
    } else {
      const userSig = (appConfig.signaturesByUser && appConfig.signaturesByUser[userKey]) || appConfig.signature || {};
      const userName = (userSig.fullName && userKey === (userSig.email || '').toLowerCase())
        ? userSig.fullName
        : userKey;
      const nowIso = new Date().toISOString();
      const nowFormatted = new Date().toLocaleString('pt-BR', { timeZone: 'America/Sao_Paulo' });

      // Mark message as read in IMAP (non-blocking)
      if (uid && req.imapService.hasCredentials()) {
        req.imapService.setFlags(folder, uid, { seen: true }).catch(() => {});
      }

      // Notify sender via lightweight thumbs-up email if recipient != sender
      if (senderEmail && senderEmail.includes('@') && senderEmail !== userKey) {
        const htmlBody = `
          <div style="font-family: 'Segoe UI', Arial, sans-serif; max-width: 520px; margin: 0 auto; border: 1px solid #e1dfdd; border-radius: 10px; overflow: hidden; background: #ffffff;">
            <div style="background: #0078d4; color: #ffffff; padding: 14px 20px; display: flex; align-items: center; gap: 10px;">
              <span style="font-size: 22px;">👍</span>
              <span style="font-size: 15px; font-weight: 600;">Confirmação de leitura (Joinha)</span>
            </div>
            <div style="padding: 18px 20px; color: #323130; font-size: 14px; line-height: 1.5;">
              <p style="margin: 0 0 10px;">
                <strong>${userName}</strong> (<a href="mailto:${userKey}" style="color: #0078d4; text-decoration: none;">${userKey}</a>) curtiu com um <strong>👍 joinha</strong> e confirmou a leitura do seu e-mail:
              </p>
              <div style="background: #f3f2f1; border-left: 3px solid #0078d4; padding: 10px 14px; border-radius: 4px; margin: 12px 0;">
                <div style="font-weight: 600; color: #201f1e;">${cleanSubject}</div>
                <div style="font-size: 12px; color: #605e5c; margin-top: 4px;">Confirmado em ${nowFormatted}</div>
              </div>
            </div>
          </div>
        `;
        try {
          const mailRes = await req.smtpService.sendMail({
            to: senderEmail,
            subject: `👍 ${userName} curtiu seu e-mail: ${cleanSubject}`,
            text: `${userName} (${userKey}) curtiu com um joinha e confirmou a leitura do seu e-mail "${cleanSubject}" em ${nowFormatted}.`,
            html: htmlBody
          });
          notifiedSender = !!(mailRes && mailRes.success);
        } catch (mailErr) {
          console.warn('[Like Notification SMTP]:', mailErr.message);
        }
      }

      currentLikes.push({
        user: userKey,
        userName,
        likedAt: nowIso,
        notified: notifiedSender
      });
      appConfig.messageLikes[likeKey] = currentLikes;
      liked = true;
    }

    saveConfigSafe(appConfig);
    res.json({
      success: true,
      liked,
      notifiedSender,
      likeKey,
      likes: appConfig.messageLikes
    });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

// ========================
// Shared / Personal Email Templates Endpoints
// ========================
function getVisibleEmailTemplates(userKey) {
  const all = Array.isArray(appConfig.emailTemplates) ? appConfig.emailTemplates : [];
  return all.filter(t => t.shared !== false || (t.owner || '').toLowerCase() === userKey);
}

app.get('/api/email-templates', (req, res) => {
  const userKey = getActiveUserKey(req);
  res.json({ success: true, templates: getVisibleEmailTemplates(userKey) });
});

app.post('/api/email-templates', (req, res) => {
  try {
    const userKey = getActiveUserKey(req);
    const id = (req.body.id || `tpl_${Date.now()}`).trim();
    const name = String(req.body.name || '').trim();
    const subject = String(req.body.subject || '').trim();
    const html = String(req.body.html || '').trim();
    const shared = req.body.shared !== false;

    if (!name) {
      return res.status(400).json({ success: false, error: 'Informe o nome do modelo de e-mail.' });
    }
    if (!html) {
      return res.status(400).json({ success: false, error: 'Informe o conteúdo do modelo de e-mail.' });
    }

    appConfig.emailTemplates = Array.isArray(appConfig.emailTemplates) ? appConfig.emailTemplates : [];
    const idx = appConfig.emailTemplates.findIndex(t => t.id === id);
    const existing = idx >= 0 ? appConfig.emailTemplates[idx] : null;

    const templateObj = {
      id,
      name,
      subject,
      html,
      shared,
      owner: existing?.owner || userKey,
      updatedBy: userKey,
      updatedAt: new Date().toISOString()
    };

    if (idx >= 0) {
      appConfig.emailTemplates[idx] = templateObj;
    } else {
      appConfig.emailTemplates.push(templateObj);
    }

    appConfig.emailTemplates.sort((a, b) => (a.name || '').localeCompare(b.name || '', 'pt-BR', { sensitivity: 'base' }));
    saveConfigSafe(appConfig);
    res.json({ success: true, template: templateObj, templates: getVisibleEmailTemplates(userKey) });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.delete('/api/email-templates/:id', (req, res) => {
  try {
    const userKey = getActiveUserKey(req);
    const id = req.params.id;
    appConfig.emailTemplates = (appConfig.emailTemplates || []).filter(t => {
      if (t.id !== id) return true;
      const canDelete = t.shared !== false || (t.owner || '').toLowerCase() === userKey;
      return !canDelete;
    });
    saveConfigSafe(appConfig);
    res.json({ success: true, templates: getVisibleEmailTemplates(userKey) });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

// ========================
// Contacts Endpoints
// ========================
function getActiveUserKey(req) {
  if (!req || !req.auth || !req.auth.user) {
    throw new Error('Usuário não autenticado.');
  }
  return req.auth.user;
}

app.get('/api/contacts', (req, res) => {
  const userKey = getActiveUserKey(req);
  const list = (appConfig.contactsByUser && appConfig.contactsByUser[userKey]) || [];
  res.json({ success: true, contacts: list });
});

app.post('/api/contacts/sync', async (req, res) => {
  try {
    const userKey = getActiveUserKey(req);
    const serverContacts = await req.imapService.extractContactsFromServer(100);

    appConfig.contactsByUser = appConfig.contactsByUser || {};
    appConfig.deletedContactsByUser = appConfig.deletedContactsByUser || {};

    const existing = appConfig.contactsByUser[userKey] || [];
    const deletedSet = new Set((appConfig.deletedContactsByUser[userKey] || []).map(e => e.toLowerCase()));
    const mergedMap = new Map();

    existing.forEach(c => {
      if (c && c.email) mergedMap.set(c.email.toLowerCase(), c);
    });

    let addedCount = 0;
    serverContacts.forEach(sc => {
      const em = sc.email.toLowerCase();
      if (deletedSet.has(em)) return;
      if (!mergedMap.has(em)) {
        mergedMap.set(em, sc);
        addedCount++;
      } else {
        const cur = mergedMap.get(em);
        if ((!cur.name || cur.name === em.split('@')[0]) && sc.name) {
          cur.name = sc.name;
        }
      }
    });

    const finalContacts = Array.from(mergedMap.values()).sort((a, b) =>
      (a.name || a.email).localeCompare(b.name || b.email, 'pt-BR')
    );

    appConfig.contactsByUser[userKey] = finalContacts;
    saveConfigSafe(appConfig);

    res.json({
      success: true,
      added: addedCount,
      total: finalContacts.length,
      contacts: finalContacts
    });
  } catch (err) {
    console.error('[Contacts Sync Error]', err);
    res.status(500).json({ success: false, error: err.message });
  }
});

app.post('/api/contacts', (req, res) => {
  try {
    const userKey = getActiveUserKey(req);
    const email = (req.body.email || '').trim().toLowerCase();
    const name = (req.body.name || '').trim();
    const phone = (req.body.phone || '').trim();
    const company = (req.body.company || '').trim();
    const originalEmail = (req.body.originalEmail || '').trim().toLowerCase();

    if (!email || !email.includes('@')) {
      return res.status(400).json({ success: false, error: 'Informe um endereço de e-mail válido.' });
    }

    appConfig.contactsByUser = appConfig.contactsByUser || {};
    appConfig.deletedContactsByUser = appConfig.deletedContactsByUser || {};

    let list = appConfig.contactsByUser[userKey] || [];

    // Remove old entry if editing email
    if (originalEmail && originalEmail !== email) {
      list = list.filter(c => c.email.toLowerCase() !== originalEmail);
    }

    const idx = list.findIndex(c => c.email.toLowerCase() === email);
    const contactObj = {
      email,
      name: name || email.split('@')[0],
      phone,
      company,
      source: 'manual'
    };

    if (idx >= 0) {
      list[idx] = { ...list[idx], ...contactObj };
    } else {
      list.push(contactObj);
    }

    // Remove from deleted list if user explicitly re-adds it
    if (Array.isArray(appConfig.deletedContactsByUser[userKey])) {
      appConfig.deletedContactsByUser[userKey] = appConfig.deletedContactsByUser[userKey].filter(
        e => e.toLowerCase() !== email
      );
    }

    list.sort((a, b) => (a.name || a.email).localeCompare(b.name || b.email, 'pt-BR'));
    appConfig.contactsByUser[userKey] = list;
    saveConfigSafe(appConfig);

    res.json({ success: true, contacts: list, contact: contactObj });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.delete('/api/contacts', (req, res) => {
  try {
    const userKey = getActiveUserKey(req);
    const email = (req.query.email || '').trim().toLowerCase();
    if (!email) {
      return res.status(400).json({ success: false, error: 'E-mail não informado.' });
    }

    appConfig.contactsByUser = appConfig.contactsByUser || {};
    appConfig.deletedContactsByUser = appConfig.deletedContactsByUser || {};

    const list = (appConfig.contactsByUser[userKey] || []).filter(c => c.email.toLowerCase() !== email);
    appConfig.contactsByUser[userKey] = list;

    const deletedList = appConfig.deletedContactsByUser[userKey] || [];
    if (!deletedList.includes(email)) deletedList.push(email);
    appConfig.deletedContactsByUser[userKey] = deletedList;

    saveConfigSafe(appConfig);
    res.json({ success: true, contacts: list });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

// ========================
// Contact Groups Endpoints (Grupos de Envio)
// ========================
app.get('/api/contact-groups', (req, res) => {
  const userKey = getActiveUserKey(req);
  const groups = (appConfig.contactGroupsByUser && appConfig.contactGroupsByUser[userKey]) || [];
  res.json({ success: true, groups });
});

app.post('/api/contact-groups', (req, res) => {
  try {
    const userKey = getActiveUserKey(req);
    const id = (req.body.id || `grp_${Date.now()}`).trim();
    const name = (req.body.name || '').trim();
    const description = (req.body.description || '').trim();
    let members = Array.isArray(req.body.members) ? req.body.members : [];

    if (!name) {
      return res.status(400).json({ success: false, error: 'O nome do grupo é obrigatório.' });
    }

    // Clean, validate and deduplicate member emails
    const cleanMembers = Array.from(new Set(
      members.map(m => String(m || '').trim().toLowerCase())
             .filter(m => m.includes('@'))
    ));

    appConfig.contactGroupsByUser = appConfig.contactGroupsByUser || {};
    let list = appConfig.contactGroupsByUser[userKey] || [];

    const existingIdx = list.findIndex(g => g.id === id);
    const nowIso = new Date().toISOString();

    const groupObj = {
      id,
      name,
      description,
      members: cleanMembers,
      updatedAt: nowIso
    };

    if (existingIdx >= 0) {
      groupObj.createdAt = list[existingIdx].createdAt || nowIso;
      list[existingIdx] = groupObj;
    } else {
      groupObj.createdAt = nowIso;
      list.push(groupObj);
    }

    list.sort((a, b) => a.name.localeCompare(b.name, 'pt-BR'));
    appConfig.contactGroupsByUser[userKey] = list;
    saveConfigSafe(appConfig);

    res.json({ success: true, groups: list, group: groupObj });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.delete('/api/contact-groups/:id', (req, res) => {
  try {
    const userKey = getActiveUserKey(req);
    const id = req.params.id;
    appConfig.contactGroupsByUser = appConfig.contactGroupsByUser || {};
    let list = appConfig.contactGroupsByUser[userKey] || [];
    list = list.filter(g => g.id !== id);
    appConfig.contactGroupsByUser[userKey] = list;
    saveConfigSafe(appConfig);
    res.json({ success: true, groups: list });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

// ========================
// Calendar Events Endpoints
// ========================
app.get('/api/calendar', (req, res) => {
  const userKey = getActiveUserKey(req);
  const events = (appConfig.calendarByUser && appConfig.calendarByUser[userKey]) || [];
  res.json({ success: true, events });
});

app.post('/api/calendar', async (req, res) => {
  try {
    const userKey = getActiveUserKey(req);
    const {
      id,
      title,
      date,
      startTime = '09:00',
      endTime = '10:00',
      location = '',
      description = '',
      color = '#0078d4',
      attendees = '',
      sendInvite = false
    } = req.body;

    if (!title || !date) {
      return res.status(400).json({ success: false, error: 'Informe o título e a data do evento.' });
    }

    appConfig.calendarByUser = appConfig.calendarByUser || {};
    const list = appConfig.calendarByUser[userKey] || [];
    const eventId = id || ('evt_' + Date.now() + '_' + Math.random().toString(36).slice(2, 7));

    const eventObj = {
      id: eventId,
      title: String(title).trim(),
      date: String(date).trim(),
      startTime: String(startTime).trim(),
      endTime: String(endTime).trim(),
      location: String(location).trim(),
      description: String(description).trim(),
      color: color || '#0078d4',
      attendees: String(attendees).trim()
    };

    const idx = list.findIndex(ev => ev.id === eventId);
    if (idx >= 0) {
      list[idx] = eventObj;
    } else {
      list.push(eventObj);
    }

    list.sort((a, b) => `${a.date} ${a.startTime}`.localeCompare(`${b.date} ${b.startTime}`));
    appConfig.calendarByUser[userKey] = list;
    saveConfigSafe(appConfig);

    // Optional SMTP invite notification
    if (sendInvite && eventObj.attendees && req.smtpService) {
      const formattedDate = eventObj.date.split('-').reverse().join('/');
      const inviteHtml = `
        <div style="font-family: Arial, sans-serif; font-size: 14px; color: #201f1e; border-left: 4px solid ${eventObj.color}; padding-left: 14px;">
          <h3 style="margin: 0 0 8px 0; color: ${eventObj.color};">Convite de Evento: ${eventObj.title}</h3>
          <p style="margin: 4px 0;"><strong>Data:</strong> ${formattedDate}</p>
          <p style="margin: 4px 0;"><strong>Horário:</strong> ${eventObj.startTime} às ${eventObj.endTime}</p>
          ${eventObj.location ? `<p style="margin: 4px 0;"><strong>Local / Link:</strong> ${eventObj.location}</p>` : ''}
          ${eventObj.description ? `<p style="margin: 8px 0 0 0;">${eventObj.description}</p>` : ''}
        </div>
      `;
      req.smtpService.sendMail({
        to: eventObj.attendees,
        subject: `Convite: ${eventObj.title} (${formattedDate} ${eventObj.startTime})`,
        html: inviteHtml,
        text: `Convite: ${eventObj.title}\nData: ${formattedDate}\nHorário: ${eventObj.startTime} - ${eventObj.endTime}\nLocal: ${eventObj.location}\n${eventObj.description}`
      }).catch(e => console.warn('[Calendar Invite SMTP warn]:', e.message));
    }

    res.json({ success: true, event: eventObj, events: list });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.delete('/api/calendar/:id', (req, res) => {
  try {
    const userKey = getActiveUserKey(req);
    const id = req.params.id;
    appConfig.calendarByUser = appConfig.calendarByUser || {};
    const list = (appConfig.calendarByUser[userKey] || []).filter(ev => ev.id !== id);
    appConfig.calendarByUser[userKey] = list;
    saveConfigSafe(appConfig);
    res.json({ success: true, events: list });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

// ========================
// To Do Tasks Endpoints
// ========================
app.get('/api/todos', (req, res) => {
  const userKey = getActiveUserKey(req);
  const todos = (appConfig.todosByUser && appConfig.todosByUser[userKey]) || [];
  res.json({ success: true, todos });
});

app.post('/api/todos', (req, res) => {
  try {
    const userKey = getActiveUserKey(req);
    const {
      id,
      title,
      dueDate = '',
      important = false,
      completed = false,
      notes = ''
    } = req.body;

    if (!title || !String(title).trim()) {
      return res.status(400).json({ success: false, error: 'Informe o título da tarefa.' });
    }

    appConfig.todosByUser = appConfig.todosByUser || {};
    const list = appConfig.todosByUser[userKey] || [];
    const taskId = id || ('todo_' + Date.now() + '_' + Math.random().toString(36).slice(2, 7));

    const existingIdx = list.findIndex(t => t.id === taskId);
    const taskObj = {
      id: taskId,
      title: String(title).trim(),
      dueDate: String(dueDate || '').trim(),
      important: !!important,
      completed: !!completed,
      notes: String(notes || '').trim(),
      createdAt: existingIdx >= 0 ? (list[existingIdx].createdAt || new Date().toISOString()) : new Date().toISOString()
    };

    if (existingIdx >= 0) {
      list[existingIdx] = taskObj;
    } else {
      list.unshift(taskObj);
    }

    appConfig.todosByUser[userKey] = list;
    saveConfigSafe(appConfig);
    res.json({ success: true, todo: taskObj, todos: list });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.delete('/api/todos/:id', (req, res) => {
  try {
    const userKey = getActiveUserKey(req);
    const id = req.params.id;
    appConfig.todosByUser = appConfig.todosByUser || {};
    const list = (appConfig.todosByUser[userKey] || []).filter(t => t.id !== id);
    appConfig.todosByUser[userKey] = list;
    saveConfigSafe(appConfig);
    res.json({ success: true, todos: list });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

// Friendly JSON error handler (e.g. Multer attachment size limit / 413 payload too large)
app.use((err, req, res, next) => {
  if (!err) return next();
  if (err.code === 'LIMIT_FILE_SIZE' || err.type === 'entity.too.large' || err.status === 413) {
    return res.status(413).json({
      success: false,
      code: 'ATTACHMENT_TOO_LARGE',
      message: 'Não foi possível enviar o e-mail por causa do tamanho do anexo. O arquivo excede o limite permitido pelo servidor.'
    });
  }
  return res.status(err.status || 500).json({
    success: false,
    message: err.message || 'Erro interno no servidor.'
  });
});

if (require.main === module) {
  const http = require('http');
  app.listen(PORT, () => {
    console.log(`=======================================================`);
    console.log(` Sistema IMAP Outlook Webmail rodando na porta ${PORT} `);
    console.log(` Acesse: http://outlook.itec (ou http://localhost:${PORT})`);
    console.log(` Servidor IMAP Alvo: ${appConfig.imap.host}:993 (SSL) `);
    console.log(` Usuário: ${appConfig.imap.user}                        `);
    console.log(`=======================================================`);
  });

  // Also bind port 80 locally so http://outlook.itec works cleanly without :4000
  if (Number(PORT) !== 80) {
    const port80Server = http.createServer(app);
    port80Server.on('error', () => {
      // Port 80 unavailable (in use or restricted) — fallback gracefully to PORT (4000)
    });
    port80Server.listen(80, '127.0.0.1', () => {
      console.log(` Endereço amigável ativo: http://outlook.itec`);
    });
  }
}

module.exports = app;

