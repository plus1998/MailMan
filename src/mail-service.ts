import { getMailbox, saveTokens, setMailboxError, type MailboxRow } from "./db";
import {
  OutlookError,
  getMessage as msGetMessage,
  listMessages as msListMessages,
  refreshAccessToken,
  type MailApiType,
  type MailDetail,
  type MailSummary,
} from "./outlook";

export class MailboxNotFoundError extends Error {
  constructor(email: string) {
    super(`邮箱未导入：${email}`);
    this.name = "MailboxNotFoundError";
  }
}

export type ResolvedToken = {
  accessToken: string;
  apiType: MailApiType;
};

/** access token 提前 5 分钟视为过期，避免边界 401 */
const REFRESH_BUFFER_MS = 5 * 60 * 1000;

/** 同一邮箱并发请求时只刷新一次（refresh token 会被 MS 轮换，重复刷新会互相打废） */
const inflightRefresh = new Map<string, Promise<ResolvedToken>>();

export function requireMailbox(email: string): MailboxRow {
  const row = getMailbox(email);
  if (!row) throw new MailboxNotFoundError(email);
  return row;
}

async function doRefresh(row: MailboxRow): Promise<ResolvedToken> {
  try {
    const tokens = await refreshAccessToken({ clientId: row.client_id, refreshToken: row.refresh_token });
    saveTokens(row.email, {
      accessToken: tokens.accessToken,
      expiresAt: tokens.expiresAt,
      refreshToken: tokens.refreshToken,
      apiType: tokens.apiType,
    });
    return { accessToken: tokens.accessToken, apiType: tokens.apiType };
  } catch (e) {
    const message = e instanceof OutlookError ? e.message : `未知错误：${(e as Error).message}`;
    setMailboxError(row.email, message);
    throw e;
  }
}

export async function getAccessToken(email: string): Promise<ResolvedToken> {
  const row = requireMailbox(email);
  if (
    row.access_token
    && row.api_type
    && row.access_token_expires_at
    && row.access_token_expires_at - Date.now() > REFRESH_BUFFER_MS
  ) {
    return { accessToken: row.access_token, apiType: row.api_type };
  }
  const pending = inflightRefresh.get(row.email);
  if (pending) return pending;
  const p = doRefresh(row).finally(() => inflightRefresh.delete(row.email));
  inflightRefresh.set(row.email, p);
  return p;
}

export async function forceRefresh(email: string): Promise<{ expiresAt: number; apiType: MailApiType }> {
  const row = requireMailbox(email);
  const pending = inflightRefresh.get(row.email);
  if (pending) {
    const resolved = await pending;
    const after = getMailbox(row.email);
    return { expiresAt: after?.access_token_expires_at ?? Date.now(), apiType: resolved.apiType };
  }
  const p = doRefresh(row).finally(() => inflightRefresh.delete(row.email));
  inflightRefresh.set(row.email, p);
  const resolved = await p;
  return { expiresAt: getMailbox(row.email)?.access_token_expires_at ?? Date.now(), apiType: resolved.apiType };
}

export type MessageListResult = {
  messages: MailSummary[];
  nextLink: string | null;
  folder: string;
  top: number;
  skip: number;
};

export async function fetchMessages(
  email: string,
  opts: { folder?: string; top?: number; skip?: number } = {},
): Promise<MessageListResult> {
  const { accessToken, apiType } = await getAccessToken(email);
  const res = await msListMessages(accessToken, apiType, opts);
  return {
    messages: res.messages,
    nextLink: res.nextLink,
    folder: opts.folder ?? "Inbox",
    top: opts.top ?? 20,
    skip: opts.skip ?? 0,
  };
}

export async function fetchMessage(email: string, id: string): Promise<MailDetail> {
  const { accessToken, apiType } = await getAccessToken(email);
  return msGetMessage(accessToken, apiType, id);
}
