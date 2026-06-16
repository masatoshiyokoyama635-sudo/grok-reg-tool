import type { OutlookAccountSecret } from '../outlookAccountStore.js';
import { proxiedRequest } from '../httpClient.js';
import { extractVerificationCode } from './emailApi.js';

const GRAPH_ORIGIN = 'https://graph.microsoft.com';
const OUTLOOK_ORIGIN = 'https://outlook.office.com';
const GRAPH_SCOPES = 'offline_access https://graph.microsoft.com/Mail.Read https://graph.microsoft.com/User.Read';
const GRAPH_DEFAULT_SCOPE = 'https://graph.microsoft.com/.default';

interface TokenEndpoint {
  name: string;
  url: string;
  extraData: Record<string, string>;
}

interface TokenPayload {
  accessToken: string;
  nextRefreshToken: string;
  tokenEndpoint: string;
}

export interface OutlookMessage {
  id: string;
  mailbox: string;
  subject: string;
  fromAddress: string;
  bodyPreview: string;
  bodyContent: string;
  receivedAt: string | null;
  receivedTimestamp: number;
}

export interface OutlookCollectResult {
  messages: OutlookMessage[];
  nextRefreshToken: string;
  tokenEndpoint: string;
  transport: string;
}

export interface OutlookLatestCodeLookup extends OutlookCollectResult {
  code: string | null;
  subject: string | null;
  receivedAt: string | null;
  mailbox: string | null;
}

const TOKEN_ENDPOINTS: TokenEndpoint[] = [
  {
    name: 'entra-consumers-delegated',
    url: 'https://login.microsoftonline.com/consumers/oauth2/v2.0/token',
    extraData: { scope: GRAPH_SCOPES }
  },
  {
    name: 'entra-common-delegated',
    url: 'https://login.microsoftonline.com/common/oauth2/v2.0/token',
    extraData: { scope: GRAPH_SCOPES }
  },
  {
    name: 'entra-common-default',
    url: 'https://login.microsoftonline.com/common/oauth2/v2.0/token',
    extraData: { scope: GRAPH_DEFAULT_SCOPE }
  },
  {
    name: 'entra-common-outlook',
    url: 'https://login.microsoftonline.com/common/oauth2/v2.0/token',
    extraData: {}
  },
  {
    name: 'live',
    url: 'https://login.live.com/oauth20_token.srf',
    extraData: {}
  }
];

function compactError(value: unknown): string {
  const text = value instanceof Error ? value.message : String(value || '');
  return text.replace(/\s+/g, ' ').trim().slice(0, 600);
}

function toTimestamp(value: unknown): number {
  const raw = String(value || '').trim();
  if (!raw) return 0;
  const ms = Date.parse(raw);
  return Number.isFinite(ms) ? ms : 0;
}

function normalizeMailbox(value: string): 'INBOX' | 'Junk' {
  return value.toLowerCase().includes('junk') ? 'Junk' : 'INBOX';
}

function mailboxId(mailbox: string): 'inbox' | 'junkemail' {
  return normalizeMailbox(mailbox) === 'Junk' ? 'junkemail' : 'inbox';
}

async function refreshAccessToken(
  account: Pick<OutlookAccountSecret, 'clientId' | 'refreshToken'>,
  endpoint: TokenEndpoint,
  proxy?: string
): Promise<TokenPayload> {
  const form = new URLSearchParams({
    client_id: account.clientId,
    refresh_token: account.refreshToken,
    grant_type: 'refresh_token',
    ...endpoint.extraData
  });

  const response = await proxiedRequest(endpoint.url, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: form.toString(),
    proxy,
    timeoutMs: 45000
  });

  const data = response.data as { access_token?: string; refresh_token?: string; error?: string; error_description?: string };
  if (response.status < 200 || response.status >= 300 || !data?.access_token) {
    throw new Error(`token ${endpoint.name} HTTP ${response.status}: ${data?.error_description || data?.error || 'missing access_token'}`);
  }

  return {
    accessToken: data.access_token,
    nextRefreshToken: String(data.refresh_token || '').trim(),
    tokenEndpoint: endpoint.name
  };
}

function asRecord(value: unknown): Record<string, unknown> {
  return value && typeof value === 'object' && !Array.isArray(value) ? (value as Record<string, unknown>) : {};
}

function stringField(record: Record<string, unknown>, key: string): string {
  const value = record[key];
  return typeof value === 'string' || typeof value === 'number' ? String(value).trim() : '';
}

function responseItems(value: unknown): Record<string, unknown>[] {
  const data = asRecord(value);
  const items = data.value;
  return Array.isArray(items) ? items.map(asRecord).filter((item) => Object.keys(item).length > 0) : [];
}

function normalizeGraphMessage(message: Record<string, unknown>, mailbox: string): OutlookMessage {
  const from = asRecord(message.from);
  const sender = asRecord(from.emailAddress);
  const receivedAt = stringField(message, 'receivedDateTime') || null;
  const body = asRecord(message.body);
  return {
    id: stringField(message, 'id') || stringField(message, 'internetMessageId'),
    mailbox: normalizeMailbox(mailbox),
    subject: stringField(message, 'subject'),
    fromAddress: stringField(sender, 'address'),
    bodyPreview: stringField(message, 'bodyPreview'),
    bodyContent: stringField(body, 'content'),
    receivedAt,
    receivedTimestamp: toTimestamp(receivedAt)
  };
}

function normalizeOutlookMessage(message: Record<string, unknown>, mailbox: string): OutlookMessage {
  const sender = asRecord(message.From ?? message.from);
  const emailAddress = asRecord(sender.EmailAddress ?? sender.emailAddress);
  const receivedAt = stringField(message, 'ReceivedDateTime') || stringField(message, 'receivedDateTime') || null;
  const body = asRecord(message.Body ?? message.body);
  return {
    id: stringField(message, 'Id') || stringField(message, 'id'),
    mailbox: normalizeMailbox(mailbox),
    subject: stringField(message, 'Subject') || stringField(message, 'subject'),
    fromAddress: stringField(emailAddress, 'Address') || stringField(emailAddress, 'address'),
    bodyPreview: stringField(message, 'BodyPreview') || stringField(message, 'bodyPreview'),
    bodyContent: stringField(body, 'Content') || stringField(body, 'content'),
    receivedAt,
    receivedTimestamp: toTimestamp(receivedAt)
  };
}

async function fetchGraphMessages(accessToken: string, mailbox: string, proxy?: string): Promise<OutlookMessage[]> {
  const query = new URLSearchParams({
    $top: '10',
    $select: 'id,internetMessageId,subject,from,bodyPreview,body,receivedDateTime',
    $orderby: 'receivedDateTime desc'
  });
  const response = await proxiedRequest(`${GRAPH_ORIGIN}/v1.0/me/mailFolders/${mailboxId(mailbox)}/messages?${query}`, {
    headers: {
      Accept: 'application/json',
      Authorization: `Bearer ${accessToken}`
    },
    proxy,
    timeoutMs: 30000
  });
  if (response.status < 200 || response.status >= 300) {
    throw new Error(`Graph HTTP ${response.status}: ${JSON.stringify(response.data).slice(0, 300)}`);
  }
  return responseItems(response.data).map((item) => normalizeGraphMessage(item, mailbox));
}

async function fetchOutlookMessages(accessToken: string, mailbox: string, proxy?: string): Promise<OutlookMessage[]> {
  const query = new URLSearchParams({
    $top: '10',
    $select: 'Id,Subject,From,BodyPreview,Body,ReceivedDateTime',
    $orderby: 'ReceivedDateTime desc'
  });
  const response = await proxiedRequest(`${OUTLOOK_ORIGIN}/api/v2.0/me/mailfolders/${mailboxId(mailbox)}/messages?${query}`, {
    headers: {
      Accept: 'application/json',
      Authorization: `Bearer ${accessToken}`
    },
    proxy,
    timeoutMs: 30000
  });
  if (response.status < 200 || response.status >= 300) {
    throw new Error(`Outlook API HTTP ${response.status}: ${JSON.stringify(response.data).slice(0, 300)}`);
  }
  return responseItems(response.data).map((item) => normalizeOutlookMessage(item, mailbox));
}

async function collectWithToken(
  token: TokenPayload,
  mailboxes: string[],
  proxy?: string
): Promise<OutlookCollectResult> {
  const transports = [
    { name: 'graph', fetcher: fetchGraphMessages },
    { name: 'outlook', fetcher: fetchOutlookMessages }
  ];
  const errors: string[] = [];

  for (const transport of transports) {
    try {
      const batches = await Promise.all(mailboxes.map((mailbox) => transport.fetcher(token.accessToken, mailbox, proxy)));
      const messages = batches.flat().sort((a, b) => b.receivedTimestamp - a.receivedTimestamp);
      return {
        messages,
        nextRefreshToken: token.nextRefreshToken,
        tokenEndpoint: token.tokenEndpoint,
        transport: transport.name
      };
    } catch (err) {
      errors.push(`${transport.name}: ${compactError(err)}`);
    }
  }

  throw new Error(errors.join(' | '));
}

export async function collectOutlookMessages(
  account: Pick<OutlookAccountSecret, 'clientId' | 'refreshToken'>,
  proxy?: string,
  mailboxes: string[] = ['INBOX', 'Junk']
): Promise<OutlookCollectResult> {
  const errors: string[] = [];
  for (const endpoint of TOKEN_ENDPOINTS) {
    try {
      const token = await refreshAccessToken(account, endpoint, proxy);
      return await collectWithToken(token, mailboxes, proxy);
    } catch (err) {
      errors.push(`${endpoint.name}: ${compactError(err)}`);
    }
  }
  throw new Error(`Outlook 邮箱读取失败：${errors.join(' | ')}`);
}

function messageText(message: OutlookMessage): string {
  return [message.subject ? `Subject: ${message.subject}` : '', message.fromAddress, message.bodyPreview, message.bodyContent]
    .filter(Boolean)
    .join('\n');
}

export async function findLatestOutlookCode(
  account: Pick<OutlookAccountSecret, 'clientId' | 'refreshToken'>,
  proxy?: string,
  options: { filterAfterTimestamp?: number } = {}
): Promise<OutlookLatestCodeLookup> {
  const result = await collectOutlookMessages(account, proxy, ['INBOX', 'Junk']);
  const filtered = result.messages.filter((message) => {
    if (!options.filterAfterTimestamp) return true;
    if (!message.receivedTimestamp) return true;
    return message.receivedTimestamp >= options.filterAfterTimestamp;
  });

  for (const message of filtered) {
    const code = extractVerificationCode(messageText(message));
    if (code) {
      return {
        ...result,
        code,
        subject: message.subject || null,
        receivedAt: message.receivedAt,
        mailbox: message.mailbox
      };
    }
  }

  const latest = filtered[0] ?? result.messages[0] ?? null;
  return {
    ...result,
    code: null,
    subject: latest?.subject || null,
    receivedAt: latest?.receivedAt || null,
    mailbox: latest?.mailbox || null
  };
}
