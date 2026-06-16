/**
 * 服务端版本的设置存储。
 * 没有 Electron safeStorage，落盘到 DATA_DIR/config.json。
 * Linux 用户应该把 DATA_DIR 挂成 docker volume 以保留配置。
 */
import { promises as fsp, existsSync } from 'node:fs';
import { isAbsolute, join, relative, resolve } from 'node:path';
import { type AppSettings, DEFAULT_SETTINGS, type MailProviderMode } from '@shared/settings';

const DATA_DIR = resolve(process.env.DATA_DIR || '/data');
const CONFIG_PATH = join(DATA_DIR, 'config.json');

let cache: AppSettings | null = null;

function parseBooleanEnv(value: string | undefined, fallback: boolean): boolean {
  if (value === undefined) return fallback;
  const normalized = value.trim().toLowerCase();
  if (!normalized) return fallback;
  return ['1', 'true', 'yes', 'on'].includes(normalized);
}

function parseIntegerEnv(value: string | undefined, fallback: number, min: number, max: number): number {
  if (value === undefined || value.trim() === '') return fallback;
  const parsed = Number(value);
  if (!Number.isInteger(parsed) || parsed < min || parsed > max) return fallback;
  return parsed;
}

function parseMailProvider(value: string | undefined, fallback: MailProviderMode): MailProviderMode {
  return value === 'outlook' || value === 'cloudflare' ? value : fallback;
}

function resolveDataDirPath(value: string): string {
  const trimmed = value.trim();
  const resolved = trimmed ? resolve(DATA_DIR, trimmed) : '';
  if (!resolved) return '';
  const rel = relative(DATA_DIR, resolved);
  if (rel.startsWith('..') || isAbsolute(rel)) {
    throw new Error('Outlook 账号池路径必须位于 DATA_DIR 目录内');
  }
  return resolved;
}

function applyEnvDefaults(s: AppSettings, source: Partial<AppSettings>): AppSettings {
  // Docker 友好：环境变量只作为“配置文件缺省值”，不覆盖 WebUI 已保存的字段。
  const env = process.env;
  const envRunCount = env.RUN_COUNT ? Number(env.RUN_COUNT) : undefined;
  const useEnvRunCount =
    source.runCount === undefined &&
    Number.isInteger(envRunCount) &&
    (envRunCount as number) >= 1 &&
    (envRunCount as number) <= 50;

  const sourceOutlook = source.outlookPool ?? ({} as Partial<AppSettings['outlookPool']>);
  return {
    ...s,
    pythonPath:
      source.pythonPath === undefined
        ? env.PYTHON_PATH || s.pythonPath || (process.platform === 'win32' ? 'python' : '/usr/local/bin/python3')
        : s.pythonPath,
    registerDir: source.registerDir === undefined ? env.REGISTER_DIR || s.registerDir || '' : s.registerDir,
    runCount: useEnvRunCount ? (envRunCount as number) : s.runCount,
    mailProvider: source.mailProvider === undefined ? parseMailProvider(env.MAIL_PROVIDER, s.mailProvider) : s.mailProvider,
    proxy: source.proxy === undefined ? env.HTTP_PROXY || s.proxy : s.proxy,
    browserProxy: source.browserProxy === undefined ? env.BROWSER_PROXY || s.browserProxy : s.browserProxy,
    browserPath: source.browserPath === undefined ? env.BROWSER_PATH || s.browserPath : s.browserPath,
    mail: {
      ...s.mail,
      apiBase: source.mail?.apiBase === undefined ? env.MAIL_API_BASE || s.mail.apiBase : s.mail.apiBase,
      adminAuth: source.mail?.adminAuth === undefined ? env.MAIL_ADMIN_AUTH || s.mail.adminAuth : s.mail.adminAuth,
      domain: source.mail?.domain === undefined ? env.MAIL_DOMAIN || s.mail.domain : s.mail.domain
    },
    outlookPool: {
      ...s.outlookPool,
      poolPath: sourceOutlook.poolPath === undefined ? env.OUTLOOK_POOL_PATH || s.outlookPool.poolPath : s.outlookPool.poolPath,
      pollTimeoutSec:
        sourceOutlook.pollTimeoutSec === undefined
          ? parseIntegerEnv(env.OUTLOOK_POLL_TIMEOUT_SEC, s.outlookPool.pollTimeoutSec, 30, 300)
          : s.outlookPool.pollTimeoutSec,
      pollIntervalSec:
        sourceOutlook.pollIntervalSec === undefined
          ? parseIntegerEnv(env.OUTLOOK_POLL_INTERVAL_SEC, s.outlookPool.pollIntervalSec, 1, 15)
          : s.outlookPool.pollIntervalSec,
      markUsedOnAllocate:
        sourceOutlook.markUsedOnAllocate === undefined
          ? parseBooleanEnv(env.OUTLOOK_MARK_USED_ON_ALLOCATE, s.outlookPool.markUsedOnAllocate)
          : s.outlookPool.markUsedOnAllocate
    }
  };
}

function isHttpUrl(value: string): boolean {
  try {
    const url = new URL(value);
    return url.protocol === 'http:' || url.protocol === 'https:';
  } catch {
    return false;
  }
}

function validateServerSettings(settings: AppSettings, strictMail = false): void {
  const errors: string[] = [];
  if (!Number.isInteger(settings.runCount) || settings.runCount < 1 || settings.runCount > 50) {
    errors.push('注册数量必须在 1 到 50 之间');
  }
  if (settings.mailProvider !== 'cloudflare' && settings.mailProvider !== 'outlook') {
    errors.push('验证码邮箱来源无效');
  }
  if (strictMail && settings.mailProvider === 'cloudflare') {
    if (!settings.mail.apiBase.trim()) errors.push('请填写邮件后端地址');
    if (settings.mail.apiBase.trim() && !isHttpUrl(settings.mail.apiBase)) errors.push('邮件后端地址必须是 http(s) URL');
    if (!settings.mail.adminAuth.trim()) errors.push('请填写邮件后端管理密码');
    if (!settings.mail.domain.trim()) errors.push('请填写邮件域名');
  }
  if (
    !Number.isInteger(settings.outlookPool.pollTimeoutSec) ||
    settings.outlookPool.pollTimeoutSec < 30 ||
    settings.outlookPool.pollTimeoutSec > 300
  ) {
    errors.push('Outlook 轮询超时必须在 30 到 300 秒之间');
  }
  if (
    !Number.isInteger(settings.outlookPool.pollIntervalSec) ||
    settings.outlookPool.pollIntervalSec < 1 ||
    settings.outlookPool.pollIntervalSec > 15
  ) {
    errors.push('Outlook 轮询间隔必须在 1 到 15 秒之间');
  }
  if (errors.length > 0) throw new Error(errors.join('；'));
}

function normalizeSettings(partial: unknown, strictMail = false): AppSettings {
  const p = (partial ?? {}) as Partial<AppSettings>;
  const merged: AppSettings = {
    ...DEFAULT_SETTINGS,
    ...p,
    mail: { ...DEFAULT_SETTINGS.mail, ...(p.mail ?? {}) },
    outlookPool: { ...DEFAULT_SETTINGS.outlookPool, ...(p.outlookPool ?? {}) }
  };
  const withEnv = applyEnvDefaults(merged, p);
  const normalized: AppSettings = {
    ...withEnv,
    outlookPool: {
      ...withEnv.outlookPool,
      poolPath: withEnv.outlookPool.poolPath ? resolveDataDirPath(withEnv.outlookPool.poolPath) : ''
    }
  };
  validateServerSettings(normalized, strictMail);
  return normalized;
}

export async function loadSettings(): Promise<AppSettings> {
  if (cache) return cache;
  await fsp.mkdir(DATA_DIR, { recursive: true });
  if (existsSync(CONFIG_PATH)) {
    try {
      const raw = await fsp.readFile(CONFIG_PATH, 'utf-8');
      cache = normalizeSettings(JSON.parse(raw));
      return cache;
    } catch (err) {
      console.error('[settingsStore] read failed, using defaults', err);
    }
  }
  cache = normalizeSettings({});
  return cache;
}

export async function saveSettings(next: AppSettings): Promise<void> {
  cache = normalizeSettings(next, true);
  await fsp.mkdir(DATA_DIR, { recursive: true });
  const tmp = `${CONFIG_PATH}.tmp`;
  await fsp.writeFile(tmp, JSON.stringify(cache, null, 2), { encoding: 'utf-8', mode: 0o600 });
  await fsp.rename(tmp, CONFIG_PATH);
  await fsp.chmod(CONFIG_PATH, 0o600).catch(() => undefined);
}

export function dataDir(): string {
  return DATA_DIR;
}

export function isEncryptionAvailable(): boolean {
  // 服务端永远是明文（落到挂载卷里），UI 上据此提示 Linux 用户
  return false;
}
