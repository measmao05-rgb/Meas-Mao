import crypto from 'node:crypto';
import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import 'dotenv/config';
import express, { type NextFunction, type Request, type Response } from 'express';
import { createServer as createViteServer } from 'vite';
import type { Range as XlsxRange } from 'xlsx';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

function resolveServerPort(): number {
  const argv = process.argv.slice(2);
  for (let i = 0; i < argv.length; i += 1) {
    if (argv[i] === '--port' && argv[i + 1]) {
      const n = Number(argv[i + 1]);
      if (Number.isInteger(n) && n > 0) return n;
    } else if (argv[i].startsWith('--port=')) {
      const n = Number(argv[i].slice('--port='.length));
      if (Number.isInteger(n) && n > 0) return n;
    }
  }
  if (process.env.NODE_ENV === 'production') {
    const envPort = Number(process.env.PORT);
    if (Number.isInteger(envPort) && envPort > 0) return envPort;
  }
  return 3000;
}

const PORT = resolveServerPort();
const GOOGLE_X509_CERTS_URL =
  'https://www.googleapis.com/robot/v1/metadata/x509/securetoken@system.gserviceaccount.com';

interface FirebaseConfigJson {
  projectId: string;
  firestoreDatabaseId?: string;
}

const firebaseConfig: FirebaseConfigJson = JSON.parse(
  fs.readFileSync(path.resolve(__dirname, 'firebase-applet-config.json'), 'utf8')
);

interface VerifiedFirebaseToken {
  uid: string;
  email: string;
  emailVerified: boolean;
  rawToken: string;
}

interface AuthenticatedRequest extends Request {
  authUser?: VerifiedFirebaseToken;
}

interface CertCache {
  certs: Record<string, string>;
  expiresAtMs: number;
}

let certCache: CertCache | null = null;

function isPlaceholderSecret(val: string | undefined): boolean {
  const trimmed = (val ?? '').trim();
  return !trimmed || trimmed.startsWith('MY_TELEGRAM_');
}

function getTelegramEnv(): { botToken: string; chatId: string; configured: boolean } {
  const rawToken = (process.env.TELEGRAM_BOT_TOKEN ?? '').trim();
  const rawChatId = (process.env.TELEGRAM_CHAT_ID ?? '').trim();
  const hasToken = !isPlaceholderSecret(rawToken);
  const hasChatId = !isPlaceholderSecret(rawChatId);
  return {
    botToken: hasToken ? rawToken : '',
    chatId: hasChatId ? rawChatId : '',
    configured: hasToken && hasChatId,
  };
}

function getPhnomPenhClock(now = new Date()): { dateStr: string; timeStr: string } {
  const dateFmt = new Intl.DateTimeFormat('en-CA', {
    timeZone: 'Asia/Phnom_Penh',
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
  });
  const timeFmt = new Intl.DateTimeFormat('en-GB', {
    timeZone: 'Asia/Phnom_Penh',
    hour: '2-digit',
    minute: '2-digit',
    hour12: false,
  });
  return {
    dateStr: dateFmt.format(now),
    timeStr: timeFmt.format(now),
  };
}

function base64UrlToBuffer(segment: string): Buffer {
  const normalized = segment.replace(/-/g, '+').replace(/_/g, '/');
  const padLen = (4 - (normalized.length % 4)) % 4;
  return Buffer.from(normalized + '='.repeat(padLen), 'base64');
}

async function getGooglePublicCerts(): Promise<Record<string, string>> {
  const now = Date.now();
  if (certCache && now < certCache.expiresAtMs) {
    return certCache.certs;
  }

  const res = await fetch(GOOGLE_X509_CERTS_URL);
  if (!res.ok) {
    throw new Error(`Failed to fetch Firebase auth certificates (HTTP ${res.status})`);
  }

  const cacheControl = res.headers.get('cache-control') ?? '';
  const maxAgeMatch = cacheControl.match(/max-age=(\d+)/i);
  const maxAgeSec = maxAgeMatch ? Number(maxAgeMatch[1]) : 3600;
  const certs = (await res.json()) as Record<string, string>;

  certCache = {
    certs,
    expiresAtMs: now + Math.max(60, maxAgeSec) * 1000,
  };
  return certs;
}

async function verifyFirebaseIdToken(idToken: string): Promise<VerifiedFirebaseToken> {
  const parts = idToken.split('.');
  if (parts.length !== 3) {
    throw new Error('Invalid Firebase ID token format');
  }

  const [headerB64, payloadB64, signatureB64] = parts;
  const header = JSON.parse(base64UrlToBuffer(headerB64).toString('utf8')) as {
    alg?: string;
    kid?: string;
  };
  if (header.alg !== 'RS256' || !header.kid) {
    throw new Error('Unsupported token algorithm or missing key ID');
  }

  const certs = await getGooglePublicCerts();
  const certPem = certs[header.kid];
  if (!certPem) {
    throw new Error('Unknown Firebase signing key');
  }

  const verifier = crypto.createVerify('RSA-SHA256');
  verifier.update(`${headerB64}.${payloadB64}`);
  verifier.end();
  const signatureValid = verifier.verify(certPem, base64UrlToBuffer(signatureB64));
  if (!signatureValid) {
    throw new Error('Invalid token signature');
  }

  const payload = JSON.parse(base64UrlToBuffer(payloadB64).toString('utf8')) as {
    aud?: string;
    iss?: string;
    sub?: string;
    exp?: number;
    iat?: number;
    email?: string;
    email_verified?: boolean;
  };

  const nowSec = Math.floor(Date.now() / 1000);
  const expectedIssuer = `https://securetoken.google.com/${firebaseConfig.projectId}`;
  if (payload.aud !== firebaseConfig.projectId) {
    throw new Error('Token audience mismatch');
  }
  if (payload.iss !== expectedIssuer) {
    throw new Error('Token issuer mismatch');
  }
  if (!payload.sub || payload.sub.length > 128) {
    throw new Error('Invalid token subject');
  }
  if (typeof payload.exp !== 'number' || payload.exp <= nowSec) {
    throw new Error('Firebase ID token expired');
  }
  if (typeof payload.iat !== 'number' || payload.iat > nowSec + 300) {
    throw new Error('Invalid token issue time');
  }

  return {
    uid: payload.sub,
    email: typeof payload.email === 'string' ? payload.email : '',
    emailVerified: payload.email_verified === true,
    rawToken: idToken,
  };
}

async function checkIsSchoolAdmin(tokenInfo: VerifiedFirebaseToken): Promise<boolean> {
  if (!tokenInfo.emailVerified) return false;

  const dbId = firebaseConfig.firestoreDatabaseId || '(default)';
  const baseUrl = `https://firestore.googleapis.com/v1/projects/${encodeURIComponent(
    firebaseConfig.projectId
  )}/databases/${encodeURIComponent(dbId)}/documents`;

  const adminDocUrl = `${baseUrl}/admins/${encodeURIComponent(tokenInfo.uid)}`;
  const res = await fetch(adminDocUrl, {
    headers: {
      Authorization: `Bearer ${tokenInfo.rawToken}`,
    },
  });
  if (res.ok) return true;

  const configRes = await fetch(`${baseUrl}/school_config/hsvr`, {
    headers: {
      Authorization: `Bearer ${tokenInfo.rawToken}`,
    },
  });
  if (!configRes.ok) return false;

  const configJson = (await configRes.json().catch(() => null)) as {
    fields?: {
      primaryAdminUid?: { stringValue?: string };
      adminEmails?: { arrayValue?: { values?: Array<{ stringValue?: string }> } };
    };
  } | null;

  const primaryUid = configJson?.fields?.primaryAdminUid?.stringValue ?? '';
  if (primaryUid && primaryUid === tokenInfo.uid) return true;

  const emailLower = tokenInfo.email.trim().toLowerCase();
  const allowedEmails = (configJson?.fields?.adminEmails?.arrayValue?.values ?? [])
    .map((v) => (v.stringValue ?? '').trim().toLowerCase())
    .filter(Boolean);
  return Boolean(emailLower && allowedEmails.includes(emailLower));
}

function extractFirebaseToken(req: Request): string | null {
  const customHeader = req.headers['x-firebase-auth'];
  if (typeof customHeader === 'string' && customHeader.trim()) {
    return customHeader.trim();
  }
  const authHeader = req.headers.authorization ?? '';
  const match = authHeader.match(/^Bearer\s+(.+)$/i);
  return match?.[1]?.trim() || null;
}

async function requireAdminAuth(
  req: AuthenticatedRequest,
  res: Response,
  next: NextFunction
): Promise<void> {
  const rawToken = extractFirebaseToken(req);
  if (!rawToken) {
    res.status(401).json({ ok: false, error: 'សូមចូលគណនីរដ្ឋបាលសាលាជាមុនសិន។' });
    return;
  }

  try {
    const tokenInfo = await verifyFirebaseIdToken(rawToken);
    const admin = await checkIsSchoolAdmin(tokenInfo);
    if (!admin) {
      res.status(403).json({ ok: false, error: 'មានតែរដ្ឋបាលសាលារៀនប៉ុណ្ណោះដែលអាចប្រើមុខងារនេះបាន។' });
      return;
    }
    req.authUser = tokenInfo;
    next();
  } catch {
    res.status(401).json({ ok: false, error: 'សិទ្ធិចូលប្រើប្រាស់មិនត្រឹមត្រូវ ឬផុតកំណត់។' });
  }
}

async function requireVerifiedUser(
  req: AuthenticatedRequest,
  res: Response,
  next: NextFunction
): Promise<void> {
  const rawToken = extractFirebaseToken(req);
  if (!rawToken) {
    res.status(401).json({ ok: false, error: 'សូមចូលគណនី Google ជាមុនសិន។' });
    return;
  }

  try {
    const tokenInfo = await verifyFirebaseIdToken(rawToken);
    if (!tokenInfo.emailVerified) {
      res.status(403).json({ ok: false, error: 'គណនី Google មិនទាន់បានផ្ទៀងផ្ទាត់អ៊ីមែលទេ។' });
      return;
    }
    req.authUser = tokenInfo;
    next();
  } catch {
    res.status(401).json({ ok: false, error: 'សិទ្ធិចូលប្រើប្រាស់មិនត្រឹមត្រូវ ឬផុតកំណត់។' });
  }
}

function parseContentDispositionTitle(headerValue: string | null): string {
  if (!headerValue) return '';
  const utf8Match = headerValue.match(/filename\*=UTF-8''([^;]+)/i);
  if (utf8Match?.[1]) {
    try {
      return decodeURIComponent(utf8Match[1]).replace(/\.xlsx$/i, '').trim();
    } catch {
      // ignore decode error
    }
  }
  const plainMatch = headerValue.match(/filename="?([^";]+)"?/i);
  if (plainMatch?.[1]) {
    return plainMatch[1].replace(/\.xlsx$/i, '').trim();
  }
  return '';
}

function splitTelegramChunks(text: string, maxLen = 3800): string[] {
  const clean = text.trim();
  if (!clean) return [];
  if (clean.length <= maxLen) return [clean];

  const lines = clean.split('\n');
  const chunks: string[] = [];
  let current = '';

  for (const line of lines) {
    if (line.length > maxLen) {
      if (current) {
        chunks.push(current);
        current = '';
      }
      for (let i = 0; i < line.length; i += maxLen) {
        chunks.push(line.slice(i, i + maxLen));
      }
      continue;
    }

    const candidate = current ? `${current}\n${line}` : line;
    if (candidate.length > maxLen) {
      chunks.push(current);
      current = line;
    } else {
      current = candidate;
    }
  }

  if (current) {
    chunks.push(current);
  }
  return chunks;
}

async function dispatchTelegramMessage(text: string): Promise<{ chunksSent: number }> {
  const { botToken, chatId, configured } = getTelegramEnv();
  if (!configured) {
    throw new Error(
      'មិនទាន់បានកំណត់ TELEGRAM_BOT_TOKEN និង TELEGRAM_CHAT_ID នៅក្នុង Secrets របស់ប្រព័ន្ធនៅឡើយទេ។'
    );
  }

  const chunks = splitTelegramChunks(text);
  if (chunks.length === 0) {
    throw new Error('មិនមានខ្លឹមសាររបាយការណ៍សម្រាប់ផ្ញើទៅ Telegram ទេ។');
  }

  for (const chunk of chunks) {
    const response = await fetch(`https://api.telegram.org/bot${botToken}/sendMessage`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({
        chat_id: chatId,
        text: chunk,
        disable_web_page_preview: true,
      }),
    });

    const json = (await response.json().catch(() => ({}))) as {
      ok?: boolean;
      description?: string;
    };

    if (!response.ok || !json.ok) {
      throw new Error(
        `មិនអាចផ្ញើទៅ Telegram បានទេ (${json.description || `HTTP ${response.status}`})`
      );
    }
  }

  return { chunksSent: chunks.length };
}

interface ServerScheduleCache {
  enabled: boolean;
  scheduleTime: string;
  reportText: string;
  incompleteCount: number;
  lastSentDate: string;
  lastSentAt: string;
  lastStatus: string;
  inFlight: boolean;
}

const serverSchedule: ServerScheduleCache = {
  enabled: false,
  scheduleTime: '17:00',
  reportText: '',
  incompleteCount: 0,
  lastSentDate: '',
  lastSentAt: '',
  lastStatus: '',
  inFlight: false,
};

async function runServerScheduleTick(): Promise<void> {
  if (!serverSchedule.enabled || serverSchedule.inFlight) return;
  if (!/^([01][0-9]|2[0-3]):[0-5][0-9]$/.test(serverSchedule.scheduleTime)) return;

  const { configured } = getTelegramEnv();
  if (!configured) return;

  const { dateStr, timeStr } = getPhnomPenhClock();
  if (serverSchedule.lastSentDate === dateStr) return;
  if (timeStr < serverSchedule.scheduleTime) return;
  if (serverSchedule.incompleteCount <= 0 || !serverSchedule.reportText.trim()) return;

  serverSchedule.inFlight = true;
  try {
    await dispatchTelegramMessage(serverSchedule.reportText);
    serverSchedule.lastSentDate = dateStr;
    serverSchedule.lastSentAt = new Date().toISOString();
    serverSchedule.lastStatus = `បានផ្ញើស្វ័យប្រវត្តិតាមកាលវិភាគ (${timeStr})`;
  } catch (err) {
    serverSchedule.lastStatus =
      err instanceof Error ? err.message.slice(0, 180) : 'ការផ្ញើស្វ័យប្រវត្តិមានបញ្ហា';
  } finally {
    serverSchedule.inFlight = false;
  }
}

async function startServer(): Promise<void> {
  const isProd = process.env.NODE_ENV === 'production';
  const devBootBuildId = (process.env.VITE_APP_BUILD_ID ?? '').trim() || 'dev';

  const readBuildVersion = (): { buildId: string; builtAt?: string } => {
    if (isProd) {
      const versionFile = path.resolve(__dirname, 'dist', 'app-version.json');
      try {
        if (fs.existsSync(versionFile)) {
          const parsed = JSON.parse(fs.readFileSync(versionFile, 'utf8')) as {
            buildId?: string;
            builtAt?: string;
          };
          if (parsed.buildId) {
            return { buildId: parsed.buildId, builtAt: parsed.builtAt };
          }
        }
      } catch {
        // Fallback below
      }
    }
    return { buildId: devBootBuildId };
  };

  const app = express();
  app.use(express.json({ limit: '4mb' }));

  const isAllowedAppsScriptWebhook = (raw: string): boolean => {
    try {
      const parsed = new URL(raw.trim());
      if (parsed.protocol !== 'https:' || parsed.hostname.toLowerCase() !== 'script.google.com') {
        return false;
      }
      return /^\/(?:macros\/(?:s|a\/[^/]+\/s)|a\/macros\/[^/]+\/s)\/[a-zA-Z0-9_-]+\/exec$/i.test(
        parsed.pathname
      );
    } catch {
      return false;
    }
  };

  const isAllowedAppsScriptRedirectHost = (hostname: string): boolean => {
    const h = hostname.toLowerCase();
    return h === 'script.google.com' || h === 'script.googleusercontent.com';
  };

  let cachedSchoolWebhook: { url: string; fetchedAtMs: number } = { url: '', fetchedAtMs: 0 };
  const getConfiguredWebhookUrl = async (forceRefresh = false): Promise<string> => {
    const now = Date.now();
    if (!forceRefresh && now - cachedSchoolWebhook.fetchedAtMs < 15_000 && cachedSchoolWebhook.url) {
      return cachedSchoolWebhook.url;
    }
    try {
      const dbId = firebaseConfig.firestoreDatabaseId || '(default)';
      const url = `https://firestore.googleapis.com/v1/projects/${encodeURIComponent(
        firebaseConfig.projectId
      )}/databases/${encodeURIComponent(dbId)}/documents/school_config/hsvr`;
      const resp = await fetch(url, { signal: AbortSignal.timeout(5000) });
      if (!resp.ok) return cachedSchoolWebhook.url;
      const json = (await resp.json().catch(() => null)) as {
        fields?: { liveWebhookUrl?: { stringValue?: string } };
      } | null;
      const liveUrl = (json?.fields?.liveWebhookUrl?.stringValue ?? '').trim();
      cachedSchoolWebhook = { url: liveUrl, fetchedAtMs: now };
      return liveUrl;
    } catch {
      return cachedSchoolWebhook.url;
    }
  };

  app.post('/api/sheets/webhook-proxy', async (req: Request, res: Response) => {
    res.setHeader('X-Hsvr-Webhook-Proxy', '1');
    const body = (req.body ?? {}) as Record<string, unknown>;
    const webhookUrl = typeof body.webhookUrl === 'string' ? body.webhookUrl.trim() : '';
    const payload = body.payload;

    if (!isAllowedAppsScriptWebhook(webhookUrl)) {
      res.status(400).json({
        ok: false,
        error: 'តំណលីង Google Apps Script Web App មិនត្រឹមត្រូវទេ។',
      });
      return;
    }

    if (!payload || typeof payload !== 'object') {
      res.status(400).json({
        ok: false,
        error: 'ទិន្នន័យសម្រាប់បញ្ជូនទៅ Google Sheet មិនត្រឹមត្រូវទេ។',
      });
      return;
    }

    // Authorize either a verified signed-in user OR a request targeting the school's configured liveWebhookUrl
    let authorized = false;
    const rawToken = extractFirebaseToken(req);
    if (rawToken) {
      try {
        const tokenInfo = await verifyFirebaseIdToken(rawToken);
        if (tokenInfo.emailVerified) {
          authorized = true;
        }
      } catch {
        // Fall through to configured webhook check
      }
    }
    if (!authorized) {
      const stripQuery = (u: string) => u.split('?')[0].trim();
      let configuredUrl = await getConfiguredWebhookUrl(false);
      if (!configuredUrl || stripQuery(configuredUrl) !== stripQuery(webhookUrl)) {
        configuredUrl = await getConfiguredWebhookUrl(true);
      }
      if (configuredUrl && stripQuery(configuredUrl) === stripQuery(webhookUrl)) {
        authorized = true;
      }
    }
    if (!authorized) {
      res.status(403).json({
        ok: false,
        error: 'មិនមានសិទ្ធិបញ្ជូនទៅ Apps Script នេះទេ។',
      });
      return;
    }

    try {
      const serializedPayload = JSON.stringify(payload);
      let currentUrl = webhookUrl;
      let currentMethod: 'POST' | 'GET' = 'POST';
      let scriptResp: globalThis.Response | null = null;

      for (let hop = 0; hop < 6; hop += 1) {
        const resp = await fetch(currentUrl, {
          method: currentMethod,
          redirect: 'manual',
          ...(currentMethod === 'POST'
            ? {
                headers: {
                  'Content-Type': 'text/plain;charset=utf-8',
                },
                body: serializedPayload,
              }
            : {}),
          signal: AbortSignal.timeout(25_000),
        });

        if (resp.status >= 300 && resp.status < 400) {
          const location = resp.headers.get('location');
          if (!location) {
            scriptResp = resp;
            break;
          }
          let nextUrl: URL;
          try {
            nextUrl = new URL(location, currentUrl);
          } catch {
            scriptResp = resp;
            break;
          }
          const nextHost = nextUrl.hostname.toLowerCase();
          if (nextHost === 'accounts.google.com') {
            res.status(403).json({
              ok: false,
              requiresAnyoneAccess: true,
              error:
                'តំណលីង Apps Script មិនទាន់បើកសិទ្ធិ "Anyone" នៅពេល Deploy ទេ។ សូមចូល Extensions → Apps Script → Deploy → Manage deployments ហើយកំណត់ Who has access = Anyone។',
            });
            return;
          }
          if (nextUrl.protocol !== 'https:' || !isAllowedAppsScriptRedirectHost(nextHost)) {
            res.status(502).json({
              ok: false,
              error: 'តំណបន្តពី Google Apps Script មិនត្រឹមត្រូវទេ។',
            });
            return;
          }
          currentUrl = nextUrl.toString();
          if (resp.status === 301 || resp.status === 302 || resp.status === 303) {
            currentMethod = 'GET';
          }
          continue;
        }

        scriptResp = resp;
        break;
      }

      if (!scriptResp) {
        res.status(502).json({
          ok: false,
          error: 'Google Apps Script បញ្ជូនបន្តច្រើនដងពេក។',
        });
        return;
      }

      const finalHost = (() => {
        try {
          return new URL(scriptResp.url || currentUrl).hostname.toLowerCase();
        } catch {
          return '';
        }
      })();
      const contentType = (scriptResp.headers.get('content-type') ?? '').toLowerCase();
      const rawText = await scriptResp.text();

      if (
        finalHost === 'accounts.google.com' ||
        contentType.includes('text/html') ||
        rawText.trim().startsWith('<') ||
        scriptResp.status === 401 ||
        scriptResp.status === 403
      ) {
        res.status(403).json({
          ok: false,
          requiresAnyoneAccess: true,
          error:
            'តំណលីង Apps Script មិនទាន់បើកសិទ្ធិ "Anyone" នៅពេល Deploy ទេ។ សូមចូល Extensions → Apps Script → Deploy → Manage deployments ហើយកំណត់ Who has access = Anyone។',
        });
        return;
      }

      if (!scriptResp.ok) {
        res.status(502).json({
          ok: false,
          error: `Google Apps Script តបមកវិញ HTTP ${scriptResp.status}។`,
        });
        return;
      }

      try {
        const parsed = JSON.parse(rawText) as Record<string, unknown>;
        res.json(parsed);
      } catch {
        res.json({ ok: true, raw: rawText.slice(0, 300) });
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      res.status(502).json({
        ok: false,
        error: `មិនអាចភ្ជាប់ទៅ Google Apps Script បានទេ (${msg.slice(0, 120)})។`,
      });
    }
  });

  app.get('/api/app-version', (_req: Request, res: Response) => {
    res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate, proxy-revalidate');
    res.setHeader('Pragma', 'no-cache');
    res.setHeader('Expires', '0');
    const info = readBuildVersion();
    res.json({ ok: true, ...info });
  });

  app.get('/api/check-share-url', requireVerifiedUser, async (req: Request, res: Response) => {
    const rawUrl = typeof req.query.url === 'string' ? req.query.url.trim() : '';
    let parsed: URL;
    try {
      parsed = new URL(rawUrl);
    } catch {
      res.status(400).json({ ok: false, reachableByTeachers: false, reason: 'invalid_url' });
      return;
    }
    const host = parsed.hostname.toLowerCase();
    if (
      host === 'drive.google.com' ||
      host === 'docs.google.com' ||
      host === 'script.google.com' ||
      host === 'script.googleusercontent.com' ||
      host === 'ai.studio' ||
      host === 'aistudio.google.com'
    ) {
      res.json({ ok: true, reachableByTeachers: false, reason: 'non_app_google_link' });
      return;
    }
    const isAllowedHost = parsed.protocol === 'https:' && host.endsWith('.run.app');
    if (!isAllowedHost) {
      res.json({ ok: true, reachableByTeachers: false, reason: 'unsupported_host' });
      return;
    }
    if (host.startsWith('ais-dev-')) {
      res.json({ ok: true, reachableByTeachers: false, reason: 'dev_only' });
      return;
    }

    try {
      const checkHeaders: Record<string, string> = host.startsWith('ais-pre-')
        ? { Cookie: '__SECURE-aistudio_auth_flow_may_set_cookies=true' }
        : {};
      const resp = await fetch(parsed.toString(), {
        method: 'GET',
        redirect: 'manual',
        headers: checkHeaders,
        signal: AbortSignal.timeout(5000),
      });

      const loc = resp.headers.get('location') ?? '';
      if (resp.status >= 300 && resp.status < 400) {
        if (
          loc.includes('applet-auth-bridge') ||
          loc.includes('accounts.google.com') ||
          loc.includes('aistudio.google.com')
        ) {
          res.json({ ok: true, reachableByTeachers: false, reason: 'auth_bridge' });
          return;
        }
      }
      if (resp.status === 404) {
        res.json({ ok: true, reachableByTeachers: false, reason: 'not_found' });
        return;
      }
      if (resp.ok) {
        res.json({ ok: true, reachableByTeachers: true, reason: 'public_ok' });
        return;
      }
      res.json({ ok: true, reachableByTeachers: false, reason: `http_${resp.status}` });
    } catch {
      res.json({ ok: true, reachableByTeachers: false, reason: 'network_error' });
    }
  });

  app.post('/api/sheets/read-public', requireVerifiedUser, async (req: Request, res: Response) => {
    const body = (req.body ?? {}) as Record<string, unknown>;
    const spreadsheetId = typeof body.spreadsheetId === 'string' ? body.spreadsheetId.trim() : '';
    if (!/^[a-zA-Z0-9-_]{15,120}$/.test(spreadsheetId)) {
      res.status(400).json({ ok: false, requiresOAuth: false, error: 'លេខសម្គាល់ Google Sheet មិនត្រឹមត្រូវទេ។' });
      return;
    }

    const exportUrl = `https://docs.google.com/spreadsheets/d/${encodeURIComponent(spreadsheetId)}/export?format=xlsx`;
    try {
      let currentUrl = exportUrl;
      let response: globalThis.Response | null = null;
      for (let hop = 0; hop < 5; hop += 1) {
        const resp = await fetch(currentUrl, { redirect: 'manual' });
        if (resp.status >= 300 && resp.status < 400) {
          const loc = resp.headers.get('location');
          if (!loc) break;
          const resolved = new URL(loc, currentUrl);
          if (resolved.hostname === 'accounts.google.com') {
            res.json({ ok: false, requiresOAuth: true });
            return;
          }
          if (
            resolved.protocol !== 'https:' ||
            (!resolved.hostname.endsWith('.google.com') &&
              !resolved.hostname.endsWith('.googleusercontent.com'))
          ) {
            res.json({ ok: false, requiresOAuth: true });
            return;
          }
          currentUrl = resolved.toString();
          continue;
        }
        response = resp;
        break;
      }

      if (!response) {
        res.json({ ok: false, requiresOAuth: true });
        return;
      }

      if (response.status === 401 || response.status === 403) {
        res.json({ ok: false, requiresOAuth: true });
        return;
      }

      if (response.status === 404) {
        res.json({
          ok: false,
          requiresOAuth: false,
          error: 'រកមិនឃើញ Google Sheet នេះទេ (សូមពិនិត្យលីងម្តងទៀត)។',
        });
        return;
      }

      if (!response.ok) {
        res.json({ ok: false, requiresOAuth: true });
        return;
      }

      const contentType = (response.headers.get('content-type') ?? '').toLowerCase();
      if (contentType.includes('text/html')) {
        res.json({ ok: false, requiresOAuth: true });
        return;
      }

      const arrayBuf = await response.arrayBuffer();
      if (arrayBuf.byteLength === 0 || arrayBuf.byteLength > 15 * 1024 * 1024) {
        res.json({ ok: false, requiresOAuth: true });
        return;
      }

      const buf = Buffer.from(arrayBuf);
      // Verify ZIP/XLSX magic header ('PK')
      if (buf.length < 4 || buf[0] !== 0x50 || buf[1] !== 0x4b) {
        res.json({ ok: false, requiresOAuth: true });
        return;
      }

      const XLSX = await import('xlsx');
      const workbook = XLSX.read(buf, { type: 'buffer' });
      const sheetTitles = workbook.SheetNames ?? [];
      const tabs = sheetTitles.map((sheetTitle) => {
        const ws = workbook.Sheets[sheetTitle];
        let rawMatrix: unknown[][] = [];
        if (ws) {
          let anchoredRange: XlsxRange | undefined;
          if (ws['!ref']) {
            const decoded = XLSX.utils.decode_range(ws['!ref']);
            decoded.s.r = 0;
            decoded.s.c = 0;
            anchoredRange = decoded;
          }
          rawMatrix = XLSX.utils.sheet_to_json(ws, {
            header: 1,
            raw: false,
            defval: '',
            ...(anchoredRange ? { range: anchoredRange } : {}),
          }) as unknown[][];
        }
        const rows = rawMatrix.slice(0, 5000).map((r) =>
          Array.isArray(r)
            ? r.map((cell) => (cell === null || cell === undefined ? '' : String(cell)))
            : []
        );
        return { title: sheetTitle, rows };
      });

      const title = parseContentDispositionTitle(response.headers.get('content-disposition'));
      res.json({
        ok: true,
        title,
        sheetTitles,
        tabs,
      });
    } catch {
      res.json({ ok: false, requiresOAuth: true });
    }
  });

  app.get('/api/telegram/status', requireAdminAuth, (_req: Request, res: Response) => {
    const rawToken = (process.env.TELEGRAM_BOT_TOKEN ?? '').trim();
    const rawChatId = (process.env.TELEGRAM_CHAT_ID ?? '').trim();
    const hasToken = !isPlaceholderSecret(rawToken);
    const hasChatId = !isPlaceholderSecret(rawChatId);
    const clock = getPhnomPenhClock();

    res.json({
      ok: true,
      configured: hasToken && hasChatId,
      hasToken,
      hasChatId,
      scheduledSyncActive: serverSchedule.enabled,
      scheduleTime: serverSchedule.scheduleTime,
      serverLastSentDate: serverSchedule.lastSentDate || null,
      serverLastSentAt: serverSchedule.lastSentAt || null,
      serverLastStatus: serverSchedule.lastStatus || null,
      currentPhnomPenhDate: clock.dateStr,
      currentPhnomPenhTime: clock.timeStr,
    });
  });

  app.post('/api/telegram/schedule-sync', requireAdminAuth, (req: Request, res: Response) => {
    const body = (req.body ?? {}) as Record<string, unknown>;
    const enabled = body.enabled === true;
    const scheduleTime = typeof body.scheduleTime === 'string' ? body.scheduleTime.trim() : '';
    const reportText = typeof body.reportText === 'string' ? body.reportText.slice(0, 12000) : '';
    const incompleteCount =
      typeof body.incompleteCount === 'number' && Number.isFinite(body.incompleteCount)
        ? Math.max(0, Math.floor(body.incompleteCount))
        : 0;
    const clientLastSentDate =
      typeof body.lastSentDate === 'string' ? body.lastSentDate.trim().slice(0, 16) : '';

    if (scheduleTime && !/^([01][0-9]|2[0-3]):[0-5][0-9]$/.test(scheduleTime)) {
      res.status(400).json({ ok: false, error: 'ទម្រង់ម៉ោងមិនត្រឹមត្រូវទេ (ត្រូវជា HH:mm)។' });
      return;
    }

    serverSchedule.enabled = enabled;
    if (scheduleTime) serverSchedule.scheduleTime = scheduleTime;
    serverSchedule.reportText = reportText;
    serverSchedule.incompleteCount = incompleteCount;
    if (clientLastSentDate && clientLastSentDate > serverSchedule.lastSentDate) {
      serverSchedule.lastSentDate = clientLastSentDate;
    }

    res.json({
      ok: true,
      serverLastSentDate: serverSchedule.lastSentDate || null,
      serverLastSentAt: serverSchedule.lastSentAt || null,
      serverLastStatus: serverSchedule.lastStatus || null,
    });
  });

  app.post('/api/telegram/send-report', requireAdminAuth, async (req: Request, res: Response) => {
    const body = (req.body ?? {}) as Record<string, unknown>;
    const text = typeof body.text === 'string' ? body.text.trim() : '';
    const autoTrigger = body.autoTrigger === true;
    const dateKey =
      typeof body.dateKey === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(body.dateKey.trim())
        ? body.dateKey.trim()
        : getPhnomPenhClock().dateStr;

    if (!text || text.length > 12000) {
      res.status(400).json({
        ok: false,
        error: 'ខ្លឹមសាររបាយការណ៍មិនត្រឹមត្រូវ ឬវែងហួសកំណត់។',
      });
      return;
    }

    if (autoTrigger && serverSchedule.lastSentDate === dateKey) {
      res.json({
        ok: true,
        alreadySent: true,
        sentDate: serverSchedule.lastSentDate,
        sentAt: serverSchedule.lastSentAt,
        chunksSent: 0,
      });
      return;
    }

    if (serverSchedule.inFlight) {
      res.status(409).json({
        ok: false,
        error: 'កំពុងបញ្ជូនរបាយការណ៍ទៅ Telegram សូមរង់ចាំបន្តិច។',
      });
      return;
    }

    serverSchedule.inFlight = true;
    try {
      const { chunksSent } = await dispatchTelegramMessage(text);
      const sentAt = new Date().toISOString();
      if (autoTrigger) {
        serverSchedule.lastSentDate = dateKey;
      }
      serverSchedule.lastSentAt = sentAt;
      serverSchedule.lastStatus = autoTrigger
        ? 'បានផ្ញើស្វ័យប្រវត្តិតាមកាលវិភាគ'
        : 'បានផ្ញើដោយផ្ទាល់ដោយជោគជ័យ';

      res.json({
        ok: true,
        alreadySent: false,
        chunksSent,
        sentDate: dateKey,
        sentAt,
      });
    } catch (err) {
      const message =
        err instanceof Error ? err.message : 'មិនអាចផ្ញើរបាយការណ៍ទៅ Telegram បានទេ។';
      serverSchedule.lastStatus = message.slice(0, 180);
      res.status(400).json({ ok: false, error: message });
    } finally {
      serverSchedule.inFlight = false;
    }
  });

  const httpServer = http.createServer(app);

  if (!isProd) {
    const viteReadyPromise = createViteServer({
      server: {
        middlewareMode: true,
        hmr: process.env.DISABLE_HMR === 'true' ? false : { server: httpServer },
      },
      appType: 'spa',
    });
    app.use(async (req: Request, res: Response, next: NextFunction) => {
      try {
        const vite = await viteReadyPromise;
        vite.middlewares(req, res, next);
      } catch (err) {
        next(err);
      }
    });
  } else {
    const distDir = path.resolve(__dirname, 'dist');
    app.use(
      express.static(distDir, {
        setHeaders: (res, filePath) => {
          if (filePath.endsWith('.html') || filePath.endsWith('app-version.json')) {
            res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate');
          }
        },
      })
    );
    app.get('*', (_req: Request, res: Response) => {
      res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate');
      res.sendFile(path.join(distDir, 'index.html'));
    });
  }

  setInterval(() => {
    void runServerScheduleTick();
  }, 20_000);

  httpServer.listen(PORT, '0.0.0.0', () => {
    console.log(`School Score System server listening on http://localhost:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start School Score System server:', err);
  process.exit(1);
});
