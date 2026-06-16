import { randomUUID } from 'node:crypto';
import { constants, existsSync, promises as fsp } from 'node:fs';
import { dirname, isAbsolute, join, relative, resolve } from 'node:path';
import type {
  OutlookAccountInput,
  OutlookAccountPatchInput,
  OutlookAccountSafe,
  OutlookAccountStatus,
  OutlookDeleteMode,
  OutlookImportResult,
  OutlookPoolListResult,
  OutlookPoolSummary
} from '@shared/ipc';
import { dataDir } from './settingsStore.js';

export interface OutlookAccountSecret extends OutlookAccountSafe {
  refreshToken: string;
}

interface OutlookPoolFile {
  version: 1;
  updatedAt: string;
  accounts: OutlookAccountSecret[];
}

interface ImportStats {
  imported: number;
  updated: number;
  skipped: number;
  errors: string[];
}

const MAX_IMPORT_LINES = 5000;
const MAX_ERROR_LINES = 50;
const LOCK_TIMEOUT_MS = 8000;
const LOCK_RETRY_MS = 80;
const LOCK_STALE_MS = 60_000;
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
const VALID_STATUSES = new Set<OutlookAccountStatus>(['pending', 'authorized', 'error']);

function nowIso(): string {
  return new Date().toISOString();
}

function sleep(ms: number): Promise<void> {
  return new Promise((resolveSleep) => setTimeout(resolveSleep, ms));
}

function normalizeDate(value: unknown): string | null {
  const raw = String(value || '').trim();
  if (!raw) return null;
  const ms = Date.parse(raw);
  if (!Number.isFinite(ms)) return null;
  return new Date(ms).toISOString();
}

function normalizeStatus(value: unknown): OutlookAccountStatus {
  const raw = String(value || '').trim().toLowerCase();
  return VALID_STATUSES.has(raw as OutlookAccountStatus) ? (raw as OutlookAccountStatus) : 'pending';
}

function normalizeEmail(value: unknown): string {
  return String(value || '').trim().toLowerCase();
}

function normalizeText(value: unknown): string {
  return String(value || '').trim();
}

function normalizeSecret(value: unknown): string {
  return String(value || '').trim();
}

function assertInsideDataDir(pathname: string): string {
  const base = dataDir();
  const rel = relative(base, pathname);
  if (rel.startsWith('..') || isAbsolute(rel)) {
    throw new Error('Outlook 账号池路径必须位于 DATA_DIR 目录内');
  }
  return pathname;
}

export function resolveOutlookPoolPath(configured?: string): string {
  const raw = String(configured || process.env.OUTLOOK_POOL_PATH || '').trim();
  if (!raw) return join(dataDir(), 'outlook_mail_pool.json');
  return assertInsideDataDir(resolve(dataDir(), raw));
}

function emptyPool(): OutlookPoolFile {
  return { version: 1, updatedAt: nowIso(), accounts: [] };
}

function safeAccount(account: OutlookAccountSecret): OutlookAccountSafe {
  return {
    id: account.id,
    email: account.email,
    clientId: account.clientId,
    status: account.status,
    enabled: account.enabled,
    used: account.used,
    hasRefreshToken: !!account.refreshToken,
    reservedAt: account.reservedAt,
    lastUsedAt: account.lastUsedAt,
    lastAuthAt: account.lastAuthAt,
    lastError: account.lastError,
    createdAt: account.createdAt,
    updatedAt: account.updatedAt
  };
}

function summarize(accounts: OutlookAccountSecret[]): OutlookPoolSummary {
  return accounts.reduce<OutlookPoolSummary>(
    (acc, account) => ({
      total: acc.total + 1,
      available:
        acc.available +
        (account.enabled && !account.used && !!account.refreshToken && account.status !== 'error' ? 1 : 0),
      used: acc.used + (account.used ? 1 : 0),
      disabled: acc.disabled + (!account.enabled ? 1 : 0),
      error: acc.error + (account.status === 'error' ? 1 : 0),
      authorized: acc.authorized + (account.status === 'authorized' ? 1 : 0),
      pending: acc.pending + (account.status === 'pending' ? 1 : 0)
    }),
    { total: 0, available: 0, used: 0, disabled: 0, error: 0, authorized: 0, pending: 0 }
  );
}

function normalizeAccount(raw: unknown, fallback?: Partial<OutlookAccountSecret>): OutlookAccountSecret | null {
  const input = (raw || {}) as Partial<OutlookAccountSecret>;
  const email = normalizeEmail(input.email ?? fallback?.email);
  const clientId = normalizeText(input.clientId ?? fallback?.clientId);
  const refreshToken = normalizeSecret(input.refreshToken ?? fallback?.refreshToken);
  if (!email || !clientId) return null;

  const createdAt = normalizeDate(input.createdAt) || fallback?.createdAt || nowIso();
  const updatedAt = normalizeDate(input.updatedAt) || nowIso();
  return {
    id: normalizeText(input.id ?? fallback?.id) || randomUUID(),
    email,
    clientId,
    refreshToken,
    status: normalizeStatus(input.status ?? fallback?.status),
    enabled: typeof input.enabled === 'boolean' ? input.enabled : fallback?.enabled ?? true,
    used: typeof input.used === 'boolean' ? input.used : fallback?.used ?? false,
    hasRefreshToken: !!refreshToken,
    reservedAt: normalizeDate(input.reservedAt) ?? fallback?.reservedAt ?? null,
    lastUsedAt: normalizeDate(input.lastUsedAt) ?? fallback?.lastUsedAt ?? null,
    lastAuthAt: normalizeDate(input.lastAuthAt) ?? fallback?.lastAuthAt ?? null,
    lastError: normalizeText(input.lastError ?? fallback?.lastError),
    createdAt,
    updatedAt
  };
}

function toListResult(poolPath: string, pool: OutlookPoolFile): OutlookPoolListResult {
  const accounts = pool.accounts.map(safeAccount).sort((a, b) => a.email.localeCompare(b.email));
  return {
    poolPath,
    summary: summarize(pool.accounts),
    accounts
  };
}

async function readPoolFile(poolPath: string): Promise<OutlookPoolFile> {
  if (!existsSync(poolPath)) return emptyPool();
  const raw = await fsp.readFile(poolPath, 'utf-8');
  const parsed = JSON.parse(raw) as Partial<OutlookPoolFile>;
  const accounts = Array.isArray(parsed.accounts)
    ? parsed.accounts.map((item) => normalizeAccount(item)).filter((item): item is OutlookAccountSecret => !!item)
    : [];
  return {
    version: 1,
    updatedAt: normalizeDate(parsed.updatedAt) || nowIso(),
    accounts
  };
}

async function writePoolFile(poolPath: string, pool: OutlookPoolFile): Promise<void> {
  await fsp.mkdir(dirname(poolPath), { recursive: true });
  const next: OutlookPoolFile = {
    version: 1,
    updatedAt: nowIso(),
    accounts: pool.accounts.map((account) => ({
      ...account,
      hasRefreshToken: !!account.refreshToken
    }))
  };
  const tmp = `${poolPath}.tmp`;
  await fsp.writeFile(tmp, JSON.stringify(next, null, 2), { encoding: 'utf-8', mode: 0o600 });
  await fsp.rename(tmp, poolPath);
  try {
    await fsp.chmod(poolPath, 0o600);
  } catch {
    // Windows/local filesystems may ignore POSIX modes.
  }
}

async function removeStaleLock(lockPath: string): Promise<void> {
  try {
    const raw = await fsp.readFile(lockPath, 'utf-8').catch(() => '');
    const timestamp = raw.split(/\r?\n/)[1] || '';
    const parsedMs = Date.parse(timestamp);
    const fallbackMs = (await fsp.stat(lockPath)).mtimeMs;
    const lockMs = Number.isFinite(parsedMs) ? parsedMs : fallbackMs;
    if (Date.now() - lockMs > LOCK_STALE_MS) {
      await fsp.unlink(lockPath).catch(() => undefined);
    }
  } catch {
    // If the lock cannot be inspected, keep waiting until normal timeout.
  }
}

async function acquireLock(lockPath: string): Promise<() => Promise<void>> {
  const started = Date.now();
  await fsp.mkdir(dirname(lockPath), { recursive: true });
  while (Date.now() - started < LOCK_TIMEOUT_MS) {
    try {
      const handle = await fsp.open(lockPath, constants.O_CREAT | constants.O_EXCL | constants.O_WRONLY, 0o600);
      await handle.writeFile(`${process.pid}\n${nowIso()}\n`, 'utf-8');
      await handle.close();
      return async () => {
        await fsp.unlink(lockPath).catch(() => undefined);
      };
    } catch (err) {
      const code = (err as NodeJS.ErrnoException).code;
      if (code !== 'EEXIST') throw err;
      await removeStaleLock(lockPath);
      await sleep(LOCK_RETRY_MS);
    }
  }
  throw new Error('Outlook 账号池正被其他任务写入，请稍后重试');
}

async function mutatePool<T>(configuredPath: string | undefined, mutate: (pool: OutlookPoolFile, poolPath: string) => T | Promise<T>): Promise<T> {
  const poolPath = resolveOutlookPoolPath(configuredPath);
  const release = await acquireLock(`${poolPath}.lock`);
  try {
    const pool = await readPoolFile(poolPath);
    const result = await mutate(pool, poolPath);
    await writePoolFile(poolPath, pool);
    return result;
  } finally {
    await release();
  }
}

export async function listOutlookAccounts(configuredPath?: string): Promise<OutlookPoolListResult> {
  const poolPath = resolveOutlookPoolPath(configuredPath);
  const pool = await readPoolFile(poolPath);
  return toListResult(poolPath, pool);
}

function parseImportText(text: string): { input: OutlookAccountInput; lineNumber: number }[] {
  const lines = String(text || '')
    .split(/\r?\n/)
    .map((line, index) => ({ line: line.trim(), lineNumber: index + 1 }))
    .filter((item) => item.line.length > 0)
    .slice(0, MAX_IMPORT_LINES);

  return lines
    .filter((item) => !/^(账号|email)----/i.test(item.line))
    .map((item) => {
      const parts = item.line.split('----').map((part) => part.trim());
      const [email, maybePassword, maybeClientId, maybeRefreshToken] = parts;
      const hasLegacyPasswordColumn = parts.length >= 4;
      return {
        lineNumber: item.lineNumber,
        input: {
          email: normalizeEmail(email),
          clientId: hasLegacyPasswordColumn ? maybeClientId : maybePassword,
          refreshToken: hasLegacyPasswordColumn ? maybeRefreshToken : maybeClientId
        }
      };
    });
}

function applyUpsert(pool: OutlookPoolFile, input: OutlookAccountInput, stats?: ImportStats, lineNumber?: number): void {
  const email = normalizeEmail(input.email);
  const clientId = normalizeText(input.clientId);
  const refreshToken = normalizeSecret(input.refreshToken);
  if (!EMAIL_RE.test(email) || !clientId || !refreshToken) {
    if (stats) {
      stats.skipped += 1;
      if (stats.errors.length < MAX_ERROR_LINES) {
        stats.errors.push(`第 ${lineNumber ?? '?'} 行格式无效：需要 email、client_id、refresh_token`);
      }
    }
    return;
  }

  const existingIndex = pool.accounts.findIndex((account) => account.email === email);
  const timestamp = nowIso();
  if (existingIndex >= 0) {
    const existing = pool.accounts[existingIndex];
    const credentialsChanged = existing.clientId !== clientId || existing.refreshToken !== refreshToken;
    pool.accounts = pool.accounts.map((account, index) =>
      index === existingIndex
        ? {
            ...account,
            clientId,
            refreshToken,
            hasRefreshToken: !!refreshToken,
            status: credentialsChanged ? 'pending' : account.status,
            lastError: credentialsChanged ? '' : account.lastError,
            enabled: true,
            updatedAt: timestamp
          }
        : account
    );
    if (stats) stats.updated += 1;
    return;
  }

  pool.accounts = [
    ...pool.accounts,
    {
      id: randomUUID(),
      email,
      clientId,
      refreshToken,
      status: 'pending',
      enabled: true,
      used: false,
      hasRefreshToken: !!refreshToken,
      reservedAt: null,
      lastUsedAt: null,
      lastAuthAt: null,
      lastError: '',
      createdAt: timestamp,
      updatedAt: timestamp
    }
  ];
  if (stats) stats.imported += 1;
}

export async function importOutlookAccounts(text: string, configuredPath?: string): Promise<OutlookImportResult> {
  const stats: ImportStats = { imported: 0, updated: 0, skipped: 0, errors: [] };
  return mutatePool(configuredPath, (pool, poolPath) => {
    const lines = String(text || '').split(/\r?\n/).filter((line) => line.trim()).length;
    if (lines > MAX_IMPORT_LINES) {
      stats.errors.push(`最多一次导入 ${MAX_IMPORT_LINES} 行，已忽略后续内容`);
      stats.skipped += lines - MAX_IMPORT_LINES;
    }
    for (const item of parseImportText(text)) {
      applyUpsert(pool, item.input, stats, item.lineNumber);
    }
    return { ...toListResult(poolPath, pool), ...stats };
  });
}

export async function upsertOutlookAccount(input: OutlookAccountInput, configuredPath?: string): Promise<OutlookPoolListResult> {
  return mutatePool(configuredPath, (pool, poolPath) => {
    applyUpsert(pool, input);
    return toListResult(poolPath, pool);
  });
}

export async function patchOutlookAccount(id: string, patch: OutlookAccountPatchInput, configuredPath?: string): Promise<OutlookPoolListResult> {
  return mutatePool(configuredPath, (pool, poolPath) => {
    const target = pool.accounts.find((account) => account.id === id);
    if (!target) throw new Error('Outlook 账号不存在');

    const nextEmail = patch.email !== undefined ? normalizeEmail(patch.email) : target.email;
    if (pool.accounts.some((account) => account.id !== id && account.email === nextEmail)) {
      throw new Error('邮箱已存在，不能重复');
    }

    const timestamp = nowIso();
    pool.accounts = pool.accounts.map((account) => {
      if (account.id !== id) return account;
      const nextClientId = patch.clientId !== undefined ? normalizeText(patch.clientId) : account.clientId;
      const nextRefreshToken = patch.refreshToken !== undefined ? normalizeSecret(patch.refreshToken) : account.refreshToken;
      const credentialsChanged = nextClientId !== account.clientId || nextRefreshToken !== account.refreshToken;
      return {
        ...account,
        email: nextEmail || account.email,
        clientId: nextClientId,
        refreshToken: nextRefreshToken,
        hasRefreshToken: !!nextRefreshToken,
        enabled: typeof patch.enabled === 'boolean' ? patch.enabled : account.enabled,
        used: typeof patch.used === 'boolean' ? patch.used : account.used,
        reservedAt: patch.used === false ? null : account.reservedAt,
        lastUsedAt: patch.used === true ? timestamp : patch.used === false ? null : account.lastUsedAt,
        status: patch.status ? normalizeStatus(patch.status) : credentialsChanged ? 'pending' : account.status,
        lastError: credentialsChanged ? '' : account.lastError,
        updatedAt: timestamp
      };
    });
    return toListResult(poolPath, pool);
  });
}

export async function deleteOutlookAccount(id: string, configuredPath?: string): Promise<OutlookPoolListResult> {
  return mutatePool(configuredPath, (pool, poolPath) => {
    pool.accounts = pool.accounts.filter((account) => account.id !== id);
    return toListResult(poolPath, pool);
  });
}

export async function deleteOutlookAccounts(
  mode: OutlookDeleteMode,
  ids: string[] = [],
  configuredPath?: string
): Promise<OutlookPoolListResult> {
  const idSet = new Set(ids);
  return mutatePool(configuredPath, (pool, poolPath) => {
    pool.accounts = pool.accounts.filter((account) => {
      if (mode === 'all') return false;
      if (mode === 'used') return !account.used;
      return !idSet.has(account.id);
    });
    return toListResult(poolPath, pool);
  });
}

export async function getOutlookAccountSecret(id: string, configuredPath?: string): Promise<OutlookAccountSecret | null> {
  const poolPath = resolveOutlookPoolPath(configuredPath);
  const pool = await readPoolFile(poolPath);
  return pool.accounts.find((account) => account.id === id) ?? null;
}

export async function updateOutlookAccountRuntime(
  id: string,
  updates: Partial<Pick<OutlookAccountSecret, 'refreshToken' | 'status' | 'lastAuthAt' | 'lastError' | 'used' | 'lastUsedAt' | 'reservedAt'>>,
  configuredPath?: string
): Promise<OutlookAccountSafe | null> {
  return mutatePool(configuredPath, (pool) => {
    let updated: OutlookAccountSecret | null = null;
    const timestamp = nowIso();
    pool.accounts = pool.accounts.map((account) => {
      if (account.id !== id) return account;
      const next: OutlookAccountSecret = {
        ...account,
        ...updates,
        hasRefreshToken: updates.refreshToken !== undefined ? !!updates.refreshToken : account.hasRefreshToken,
        updatedAt: timestamp
      };
      updated = next;
      return next;
    });
    return updated ? safeAccount(updated) : null;
  });
}

export function toSafeOutlookAccount(account: OutlookAccountSecret): OutlookAccountSafe {
  return safeAccount(account);
}
