import express, { type Request, type Response } from 'express';
import { createServer } from 'node:http';
import { fileURLToPath } from 'node:url';
import { dirname, join, resolve } from 'node:path';
import { existsSync, promises as fsp } from 'node:fs';
import { WebSocket, WebSocketServer } from 'ws';

import type {
  OutlookAccountInput,
  OutlookAccountPatchInput,
  OutlookAccountSafe,
  OutlookDeleteMode,
  RegisterStartArgs,
  SystemHealth,
  SystemHealthCheck
} from '@shared/ipc';
import type { AppSettings } from '@shared/settings';
import type { RunEvent } from '@shared/runEvents';
import { loadSettings, saveSettings, dataDir } from './settingsStore.js';
import { registerBot } from './bot/registerBot.js';
import { listAccounts } from './accountStore.js';
import {
  deleteOutlookAccount,
  deleteOutlookAccounts,
  getOutlookAccountSecret,
  importOutlookAccounts,
  listOutlookAccounts,
  patchOutlookAccount,
  toSafeOutlookAccount,
  updateOutlookAccountRuntime,
  upsertOutlookAccount
} from './outlookAccountStore.js';
import { checkForUpdate, currentVersion } from './updateCheck.js';
import { fetchEmails, extractVerificationCode, fetchLatestCodeByAddress } from './api/emailApi.js';
import { collectOutlookMessages, findLatestOutlookCode } from './api/outlookMailApi.js';
import { checkSso } from './ssoCheck.js';
import {
  authBootstrapInfo,
  changeCredentials,
  getAuthState,
  getAuthStateFromCookie,
  login,
  logout
} from './authStore.js';

const __dirname = dirname(fileURLToPath(import.meta.url));
const PORT = Number(process.env.PORT || 6657);
const HOST = process.env.BIND_HOST || '0.0.0.0';
const STATIC_ROOT = resolve(
  process.env.STATIC_ROOT || join(__dirname, '..', '..', '..', '..', 'out', 'renderer')
);
const ALLOWED_ORIGINS = (process.env.ALLOWED_ORIGINS || process.env.PUBLIC_ORIGIN || '')
  .split(',')
  .map((origin) => origin.trim())
  .filter(Boolean);

const app = express();
app.disable('x-powered-by');
app.use(express.json({ limit: '5mb' }));

const rateBuckets = new Map<string, { count: number; resetAt: number }>();
const MAX_SSO_CHECK_ITEMS = 100;

function rateLimitKey(req: Request, scope: string): string {
  return `${scope}:${req.ip || req.socket.remoteAddress || 'unknown'}`;
}

function enforceRateLimit(req: Request, res: Response, scope: string, limit: number, windowMs: number): boolean {
  const key = rateLimitKey(req, scope);
  const now = Date.now();
  const bucket = rateBuckets.get(key);
  if (!bucket || bucket.resetAt <= now) {
    rateBuckets.set(key, { count: 1, resetAt: now + windowMs });
    return true;
  }
  if (bucket.count >= limit) {
    res.status(429).json({ error: '请求过于频繁，请稍后再试' });
    return false;
  }
  rateBuckets.set(key, { ...bucket, count: bucket.count + 1 });
  return true;
}

app.use((_req, res, next) => {
  res.setHeader('Referrer-Policy', 'same-origin');
  res.setHeader('X-Content-Type-Options', 'nosniff');
  res.setHeader('X-Frame-Options', 'DENY');
  next();
});

async function requireApiAuth(req: Request, res: Response, next: () => void) {
  const state = await getAuthState(req);
  if (!state.authenticated) {
    res.status(401).json({ error: 'unauthorized' });
    return;
  }
  if (state.mustChangePassword) {
    res.status(403).json({ error: 'must_change_password' });
    return;
  }
  next();
}

function compactError(value: unknown): string {
  return (value instanceof Error ? value.message : String(value || ''))
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 800);
}

function redactSensitiveText(value: unknown, knownSecrets: string[] = []): string {
  const text = compactError(value)
    .replace(/((?:access[_-]?token|refresh[_-]?token|accessToken|refreshToken|password|clientSecret)\s*[=:]\s*)[^&\s"'}]+/gi, '$1[REDACTED]')
    .replace(/("(?:access[_-]?token|refresh[_-]?token|accessToken|refreshToken|password|clientSecret)"\s*:\s*")[^"]+/gi, '$1[REDACTED]')
    .replace(/(Authorization\s*:\s*Bearer\s+)[^\s"'}]+/gi, '$1[REDACTED]');
  return knownSecrets
    .filter((secret) => secret.length > 3)
    .reduce((acc, secret) => acc.split(secret).join('[REDACTED]'), text);
}

function badRequest(res: Response, message: string) {
  res.status(400).json({ error: message });
}

function serverError(res: Response, err: unknown) {
  res.status(500).json({ error: redactSensitiveText(err) || '服务器内部错误' });
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return !!value && typeof value === 'object' && !Array.isArray(value);
}

function isValidEmail(value: string): boolean {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(value);
}

function isHttpUrl(value: string): boolean {
  try {
    const url = new URL(value);
    return url.protocol === 'http:' || url.protocol === 'https:';
  } catch {
    return false;
  }
}

function isAllowedOrigin(origin: string | undefined, host: string | undefined): boolean {
  if (!origin) return false;
  if (ALLOWED_ORIGINS.includes(origin)) return true;
  try {
    const originUrl = new URL(origin);
    return !!host && originUrl.host === host;
  } catch {
    return false;
  }
}

function parseOutlookAccountInput(body: unknown): OutlookAccountInput {
  if (!isRecord(body)) throw new Error('请求体格式无效');
  const email = String(body.email || '').trim().toLowerCase();
  const clientId = String(body.clientId || '').trim();
  const refreshToken = String(body.refreshToken || '').trim();
  if (!isValidEmail(email)) throw new Error('邮箱格式无效');
  if (!clientId) throw new Error('缺少 client_id');
  if (!refreshToken) throw new Error('缺少 refresh_token');
  return { email, clientId, refreshToken };
}

function parseOutlookAccountPatch(body: unknown): OutlookAccountPatchInput {
  if (!isRecord(body)) throw new Error('请求体格式无效');
  const patch: OutlookAccountPatchInput = {};
  if (body.email !== undefined) {
    const email = String(body.email || '').trim().toLowerCase();
    if (!isValidEmail(email)) throw new Error('邮箱格式无效');
    patch.email = email;
  }
  if (body.clientId !== undefined) {
    const clientId = String(body.clientId || '').trim();
    if (!clientId) throw new Error('client_id 不能为空');
    patch.clientId = clientId;
  }
  if (body.refreshToken !== undefined) {
    const refreshToken = String(body.refreshToken || '').trim();
    if (!refreshToken) throw new Error('refresh_token 不能为空');
    patch.refreshToken = refreshToken;
  }
  if (body.enabled !== undefined) {
    if (typeof body.enabled !== 'boolean') throw new Error('enabled 必须是布尔值');
    patch.enabled = body.enabled;
  }
  if (body.used !== undefined) {
    if (typeof body.used !== 'boolean') throw new Error('used 必须是布尔值');
    patch.used = body.used;
  }
  if (body.status !== undefined) {
    const status = String(body.status || '').trim();
    if (status !== 'pending' && status !== 'authorized' && status !== 'error') {
      throw new Error('账号状态无效');
    }
    patch.status = status;
  }
  return patch;
}

app.get('/api/auth/me', async (req, res) => {
  try {
    res.json(await getAuthState(req));
  } catch (err) {
    serverError(res, err);
  }
});

app.post('/api/auth/login', async (req, res) => {
  if (!enforceRateLimit(req, res, 'login', 8, 60_000)) return;
  try {
    const state = await login(req, res);
    if (!state) {
      res.status(401).json({ error: '用户名或密码不正确' });
      return;
    }
    res.json(state);
  } catch (err) {
    serverError(res, err);
  }
});

app.post('/api/auth/logout', async (req, res) => {
  try {
    await logout(req, res);
    res.json({ ok: true });
  } catch (err) {
    serverError(res, err);
  }
});

app.post('/api/auth/change', async (req, res) => {
  if (!enforceRateLimit(req, res, 'auth-change', 8, 60_000)) return;
  try {
    res.json(await changeCredentials(req, req.body));
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    res.status(message === 'unauthorized' ? 401 : 400).json({ error: message });
  }
});

app.use('/api', requireApiAuth);

app.get('/api/settings', async (_req, res) => {
  try {
    res.json(await loadSettings());
  } catch (err) {
    serverError(res, err);
  }
});

app.put('/api/settings', async (req: Request, res: Response) => {
  try {
    const body = req.body as AppSettings;
    await saveSettings(body);
    res.json({ ok: true });
  } catch (err) {
    badRequest(res, redactSensitiveText(err));
  }
});

app.get('/api/system/health', async (_req, res) => {
  try {
    res.json(await buildSystemHealth());
  } catch (err) {
    serverError(res, err);
  }
});

app.get('/api/system/version', (_req, res) => {
  res.json({ current: currentVersion() });
});

app.get('/api/system/update-check', async (_req, res) => {
  try {
    res.json(await checkForUpdate());
  } catch (err) {
    serverError(res, err);
  }
});

app.get('/api/run/status', async (_req, res) => {
  res.json(registerBot.getStatus());
});

app.post('/api/run/start', async (req: Request, res: Response) => {
  if (!enforceRateLimit(req, res, 'run-start', 10, 60_000)) return;
  try {
    const args = (req.body ?? {}) as RegisterStartArgs;
    res.json(await registerBot.start({ runCountOverride: args.runCount }));
  } catch (err) {
    res.status(400).json({ error: (err as Error).message });
  }
});

app.post('/api/run/stop', async (_req, res) => {
  try {
    await registerBot.stop();
    res.json({ ok: true });
  } catch (err) {
    serverError(res, err);
  }
});

app.get('/api/accounts', async (_req, res) => {
  try {
    res.json(await listAccounts());
  } catch (err) {
    serverError(res, err);
  }
});

app.get('/api/outlook-accounts', async (_req, res) => {
  try {
    const settings = await loadSettings();
    res.json(await listOutlookAccounts(settings.outlookPool.poolPath));
  } catch (err) {
    serverError(res, err);
  }
});

app.post('/api/outlook-accounts/import', async (req: Request, res: Response) => {
  if (!enforceRateLimit(req, res, 'outlook-import', 20, 60_000)) return;
  try {
    const text = String(req.body?.text || '');
    if (!text.trim()) {
      badRequest(res, '缺少导入内容');
      return;
    }
    const settings = await loadSettings();
    res.json(await importOutlookAccounts(text, settings.outlookPool.poolPath));
  } catch (err) {
    badRequest(res, compactError(err));
  }
});

app.post('/api/outlook-accounts', async (req: Request, res: Response) => {
  if (!enforceRateLimit(req, res, 'outlook-write', 60, 60_000)) return;
  try {
    const input = parseOutlookAccountInput(req.body);
    const settings = await loadSettings();
    res.json(await upsertOutlookAccount(input, settings.outlookPool.poolPath));
  } catch (err) {
    badRequest(res, redactSensitiveText(err));
  }
});

app.patch('/api/outlook-accounts/:id', async (req: Request, res: Response) => {
  if (!enforceRateLimit(req, res, 'outlook-write', 60, 60_000)) return;
  try {
    const patch = parseOutlookAccountPatch(req.body);
    const settings = await loadSettings();
    res.json(await patchOutlookAccount(req.params.id, patch, settings.outlookPool.poolPath));
  } catch (err) {
    badRequest(res, redactSensitiveText(err));
  }
});

app.delete('/api/outlook-accounts/:id', async (req: Request, res: Response) => {
  if (!enforceRateLimit(req, res, 'outlook-write', 60, 60_000)) return;
  try {
    const settings = await loadSettings();
    res.json(await deleteOutlookAccount(req.params.id, settings.outlookPool.poolPath));
  } catch (err) {
    serverError(res, err);
  }
});

app.post('/api/outlook-accounts/delete-bulk', async (req: Request, res: Response) => {
  if (!enforceRateLimit(req, res, 'outlook-write', 60, 60_000)) return;
  try {
    const rawMode = String(req.body?.mode || '').trim();
    if (rawMode !== 'used' && rawMode !== 'all' && rawMode !== 'ids') {
      throw new Error('删除模式无效');
    }
    const ids = Array.isArray(req.body?.ids)
      ? req.body.ids.map((id: unknown) => String(id || '').trim()).filter(Boolean)
      : [];
    if (rawMode === 'ids' && ids.length === 0) {
      throw new Error('请选择要删除的账号');
    }
    const settings = await loadSettings();
    res.json(await deleteOutlookAccounts(rawMode as OutlookDeleteMode, ids, settings.outlookPool.poolPath));
  } catch (err) {
    badRequest(res, compactError(err));
  }
});

app.post('/api/outlook-accounts/:id/verify', async (req: Request, res: Response) => {
  if (!enforceRateLimit(req, res, 'outlook-verify', 30, 60_000)) return;
  let settings: AppSettings;
  let account: Awaited<ReturnType<typeof getOutlookAccountSecret>>;
  try {
    settings = await loadSettings();
    account = await getOutlookAccountSecret(req.params.id, settings.outlookPool.poolPath);
  } catch (err) {
    serverError(res, err);
    return;
  }
  if (!account) {
    res.status(404).json({ error: 'Outlook 账号不存在' });
    return;
  }
  if (!account.refreshToken || !account.clientId) {
    let updated: OutlookAccountSafe | null = null;
    try {
      updated = await updateOutlookAccountRuntime(
        account.id,
        { status: 'error', lastError: '缺少 client_id 或 refresh_token' },
        settings.outlookPool.poolPath
      );
    } catch {
      updated = null;
    }
    res.json({
      ok: false,
      account: updated ?? toSafeOutlookAccount(account),
      message: '缺少 client_id 或 refresh_token',
      error: '缺少 client_id 或 refresh_token'
    });
    return;
  }

  try {
    const result = await collectOutlookMessages(account, settings.proxy);
    const updated = await updateOutlookAccountRuntime(
      account.id,
      {
        ...(result.nextRefreshToken ? { refreshToken: result.nextRefreshToken } : {}),
        status: 'authorized',
        lastAuthAt: new Date().toISOString(),
        lastError: ''
      },
      settings.outlookPool.poolPath
    );
    res.json({
      ok: true,
      account: updated ?? toSafeOutlookAccount(account),
      message: `连接成功，读取到 ${result.messages.length} 封邮件`,
      transport: result.transport,
      tokenEndpoint: result.tokenEndpoint,
      messageCount: result.messages.length
    });
  } catch (err) {
    const error = redactSensitiveText(err, [account.refreshToken]);
    let updated: OutlookAccountSafe | null = null;
    try {
      updated = await updateOutlookAccountRuntime(
        account.id,
        { lastError: error },
        settings.outlookPool.poolPath
      );
    } catch {
      updated = null;
    }
    res.json({
      ok: false,
      account: updated ?? toSafeOutlookAccount(account),
      message: 'Outlook 账号验证失败',
      error
    });
  }
});

app.post('/api/outlook-accounts/:id/latest-code', async (req: Request, res: Response) => {
  if (!enforceRateLimit(req, res, 'outlook-code', 30, 60_000)) return;
  let settings: AppSettings;
  let account: Awaited<ReturnType<typeof getOutlookAccountSecret>>;
  try {
    settings = await loadSettings();
    account = await getOutlookAccountSecret(req.params.id, settings.outlookPool.poolPath);
  } catch (err) {
    serverError(res, err);
    return;
  }
  if (!account) {
    res.status(404).json({ error: 'Outlook 账号不存在' });
    return;
  }
  if (!account.refreshToken || !account.clientId) {
    let updated: OutlookAccountSafe | null = null;
    try {
      updated = await updateOutlookAccountRuntime(
        account.id,
        { status: 'error', lastError: '缺少 client_id 或 refresh_token' },
        settings.outlookPool.poolPath
      );
    } catch {
      updated = null;
    }
    res.json({
      ok: false,
      account: updated ?? toSafeOutlookAccount(account),
      code: null,
      subject: null,
      receivedAt: null,
      mailbox: null,
      error: '缺少 client_id 或 refresh_token'
    });
    return;
  }

  try {
    const result = await findLatestOutlookCode(account, settings.proxy);
    const updated = await updateOutlookAccountRuntime(
      account.id,
      {
        ...(result.nextRefreshToken ? { refreshToken: result.nextRefreshToken } : {}),
        status: 'authorized',
        lastAuthAt: new Date().toISOString(),
        lastError: result.code ? '' : '未找到验证码'
      },
      settings.outlookPool.poolPath
    );
    res.json({
      ok: !!result.code,
      account: updated ?? toSafeOutlookAccount(account),
      code: result.code ? result.code.replace('-', '') : null,
      subject: result.subject,
      receivedAt: result.receivedAt,
      mailbox: result.mailbox,
      transport: result.transport,
      tokenEndpoint: result.tokenEndpoint,
      error: result.code ? undefined : '未找到验证码'
    });
  } catch (err) {
    const error = redactSensitiveText(err, [account.refreshToken]);
    let updated: OutlookAccountSafe | null = null;
    try {
      updated = await updateOutlookAccountRuntime(
        account.id,
        { lastError: error },
        settings.outlookPool.poolPath
      );
    } catch {
      updated = null;
    }
    res.json({
      ok: false,
      account: updated ?? toSafeOutlookAccount(account),
      code: null,
      subject: null,
      receivedAt: null,
      mailbox: null,
      error
    });
  }
});

app.get('/api/mail/code', async (req: Request, res: Response) => {
  if (!enforceRateLimit(req, res, 'mail-code', 30, 60_000)) return;
  const address = String(req.query.address || '').trim();
  if (!address || !isValidEmail(address)) {
    res.status(400).json({ error: '邮箱地址格式无效' });
    return;
  }
  try {
    const settings = await loadSettings();
    const result = await fetchLatestCodeByAddress(
      address,
      { apiBase: settings.mail.apiBase, adminAuth: settings.mail.adminAuth },
      settings.proxy
    );
    res.json(result);
  } catch (err) {
    badRequest(res, redactSensitiveText(err));
  }
});

app.post('/api/sso/check', async (req: Request, res: Response) => {
  if (!enforceRateLimit(req, res, 'sso-check', 12, 60_000)) return;
  const items = Array.isArray(req.body?.items) ? req.body.items : [];
  if (items.length === 0) {
    res.status(400).json({ error: '缺少待验活的 sso 列表' });
    return;
  }
  if (items.length > MAX_SSO_CHECK_ITEMS) {
    res.status(400).json({ error: `单次最多验活 ${MAX_SSO_CHECK_ITEMS} 条 SSO` });
    return;
  }
  let settings: AppSettings;
  try {
    settings = await loadSettings();
  } catch (err) {
    serverError(res, err);
    return;
  }
  const proxy = settings.proxy;

  // 限并发 5，避免对 grok 发起过多并发请求
  const CONCURRENCY = 5;
  const results: unknown[] = [];
  for (let i = 0; i < items.length; i += CONCURRENCY) {
    const batch = items.slice(i, i + CONCURRENCY) as { id: string; sso: string }[];
    const settled = await Promise.all(
      batch.map(async (item) => {
        const outcome = await checkSso(item.sso, proxy);
        return { id: item.id, ...outcome, checkedAt: new Date().toISOString() };
      })
    );
    results.push(...settled);
  }
  res.json({ results });
});

app.post('/api/verify-code', async (req, res) => {
  try {
    const jwt = req.body.jwt;
    if (!jwt) throw new Error("缺少 jwt");
    const settings = await loadSettings();
    if (!settings.mail?.apiBase) throw new Error("缺少邮箱后端地址配置");
    const emails = await fetchEmails(jwt, settings.mail.apiBase, 10);
    let code = null;
    for (const msg of emails) {
      if (msg && msg.raw) {
        code = extractVerificationCode(msg.raw);
        if (code) break;
      }
    }
    res.json({ code: code?.replace('-', '') || null });
  } catch (err) {
    res.status(400).json({ error: redactSensitiveText(err) });
  }
});

app.post('/api/test/mail', async (req, res) => {
  if (!enforceRateLimit(req, res, 'test-mail', 20, 60_000)) return;
  try {
    const { apiBase, adminAuth, domain } = req.body;
    if (!apiBase || !adminAuth || !domain) {
      return res.json({ ok: false, message: '缺少邮箱后端配置参数' });
    }
    if (!isHttpUrl(String(apiBase))) {
      return res.json({ ok: false, message: '邮箱后端地址必须是 http(s) URL' });
    }

    const controller = new AbortController();
    const timeout = setTimeout(() => controller.abort(), 10_000);
    try {
      const response = await fetch(`${String(apiBase).replace(/\/+$/, '')}/api/mails?limit=1`, {
        method: 'GET',
        signal: controller.signal
      });

      if (response.status === 401 || response.status === 200) {
        return res.json({ ok: true, message: '邮箱服务器连接成功' });
      }
      return res.json({ ok: false, message: `服务器返回了异常状态码: ${response.status}` });
    } finally {
      clearTimeout(timeout);
    }
  } catch (e: unknown) {
    return res.json({ ok: false, message: `连接失败: ${redactSensitiveText(e)}` });
  }
});

if (existsSync(STATIC_ROOT)) {
  app.use(express.static(STATIC_ROOT, { index: 'index.html' }));
  app.get(/^\/(?!api).*/, (_req, res) => {
    res.sendFile(join(STATIC_ROOT, 'index.html'));
  });
} else {
  app.get('/', (_req, res) => {
    res
      .status(503)
      .type('text/plain')
      .send(
        `Web UI not built.\nRun \`npm run server:build\` to produce ${STATIC_ROOT}.\nAPI is still online at /api.`
      );
  });
}

const httpServer = createServer(app);
const wss = new WebSocketServer({ noServer: true });
const clients = new Set<WebSocket>();

function sendEvent(ws: WebSocket, event: RunEvent) {
  if (ws.readyState !== WebSocket.OPEN) return;
  ws.send(JSON.stringify(event));
}

function broadcast(event: RunEvent) {
  for (const ws of clients) {
    sendEvent(ws, event);
  }
}

registerBot.on('event', (event: RunEvent) => {
  broadcast(event);
});

wss.on('connection', (ws) => {
  clients.add(ws);
  for (const event of registerBot.getReplay()) {
    sendEvent(ws, event);
  }
  ws.on('close', () => {
    clients.delete(ws);
  });
});

httpServer.on('upgrade', async (request, socket, head) => {
  const pathname = (() => {
    try {
      return new URL(request.url || '/', 'http://localhost').pathname;
    } catch {
      return '/';
    }
  })();

  if (pathname !== '/ws') {
    socket.destroy();
    return;
  }

  if (!isAllowedOrigin(request.headers.origin, request.headers.host)) {
    socket.write('HTTP/1.1 403 Forbidden\r\nConnection: close\r\n\r\n');
    socket.destroy();
    return;
  }

  const state = await getAuthStateFromCookie(request.headers.cookie);
  if (!state.authenticated) {
    socket.write('HTTP/1.1 401 Unauthorized\r\nConnection: close\r\n\r\n');
    socket.destroy();
    return;
  }
  if (state.mustChangePassword) {
    socket.write('HTTP/1.1 403 Forbidden\r\nConnection: close\r\n\r\n');
    socket.destroy();
    return;
  }

  wss.handleUpgrade(request, socket, head, (ws) => {
    wss.emit('connection', ws, request);
  });
});

httpServer.listen(PORT, HOST, () => {
  console.log(`[grok-reg-tool] listening on http://${HOST}:${PORT}`);
  console.log(`[grok-reg-tool] data dir: ${dataDir()}`);
  console.log(
    `[grok-reg-tool] static UI: ${existsSync(STATIC_ROOT) ? STATIC_ROOT : '(not built)'}`
  );
  void authBootstrapInfo().then((info) => {
    if (info.mustChangePassword) {
      console.log(`[grok-reg-tool] bootstrap account: ${info.defaultUsername}`);
      if (info.bootstrapPasswordSource === 'environment') {
        console.log('[grok-reg-tool] bootstrap password: configured via WEBUI_INITIAL_PASSWORD');
      } else if (info.bootstrapPassword) {
        console.log(`[grok-reg-tool] bootstrap password (generated): ${info.bootstrapPassword}`);
      }
      console.log('[grok-reg-tool] bootstrap password is active and must be changed after login');
    } else {
      console.log(`[grok-reg-tool] web account configured: ${info.username}`);
    }
  });
});

async function buildSystemHealth(): Promise<SystemHealth> {
  const checks: SystemHealthCheck[] = [];
  const pushCheck = (check: SystemHealthCheck) => checks.push(check);

  pushCheck(await checkRegisterScript());
  pushCheck(await checkDataDirWritable());

  const summary = checks.reduce(
    (acc, check) => {
      acc[check.level] += 1;
      acc.total += 1;
      return acc;
    },
    { ok: 0, warn: 0, error: 0, total: 0 }
  );

  return {
    checkedAt: new Date().toISOString(),
    summary,
    checks
  };
}

async function checkRegisterScript(): Promise<SystemHealthCheck> {
  const settings = await loadSettings();
  const registerDir = registerBot.resolveRegisterDir(settings.registerDir);
  const scriptPath = registerDir ? join(registerDir, 'runner.py') : '';
  const legacyScriptPath = registerDir ? join(registerDir, 'DrissionPage_example.py') : '';
  if ((scriptPath && existsSync(scriptPath)) || (legacyScriptPath && existsSync(legacyScriptPath))) {
    return {
      id: 'register-script',
      label: 'Python 注册机',
      level: 'ok',
      message: '注册脚本已就绪',
      detail: existsSync(scriptPath) ? scriptPath : legacyScriptPath
    };
  }
  return {
    id: 'register-script',
    label: 'Python 注册机',
    level: 'warn',
    message: '未找到内置注册脚本，请检查镜像或项目 register/ 目录',
    detail: settings.registerDir || process.env.REGISTER_DIR || '(未配置 registerDir)'
  };
}

async function checkDataDirWritable(): Promise<SystemHealthCheck> {
  const targetDir = dataDir();
  const probeFile = join(targetDir, `.health-${Date.now()}.tmp`);
  try {
    await fsp.mkdir(targetDir, { recursive: true });
    await fsp.writeFile(probeFile, 'ok', 'utf-8');
    await fsp.unlink(probeFile);
    return {
      id: 'data-dir',
      label: '数据目录',
      level: 'ok',
      message: '数据目录可写',
      detail: targetDir
    };
  } catch (err) {
    return {
      id: 'data-dir',
      label: '数据目录',
      level: 'error',
      message: '数据目录不可写',
      detail: err instanceof Error ? err.message : String(err)
    };
  }
}

async function shutdown(sig: string) {
  console.log(`[grok-reg-tool] received ${sig}, stopping...`);
  await registerBot.stop().catch(() => undefined);
  wss.close();
  httpServer.close(() => process.exit(0));
  setTimeout(() => process.exit(0), 8000).unref();
}

process.on('SIGINT', () => void shutdown('SIGINT'));
process.on('SIGTERM', () => void shutdown('SIGTERM'));
