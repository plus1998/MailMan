import { Database } from "bun:sqlite";
import { mkdirSync } from "node:fs";
import { dirname, resolve } from "node:path";
import type { MailApiType } from "./outlook";

export type Provider = "outlook";
export type MailboxStatus = "active" | "error";

export type MailboxRow = {
  id: number;
  email: string;
  provider: Provider;
  api_type: MailApiType | null;
  password: string | null;
  client_id: string;
  refresh_token: string;
  access_token: string | null;
  access_token_expires_at: number | null; // epoch ms
  status: MailboxStatus;
  last_error: string | null;
  note: string | null;
  created_at: number;
  updated_at: number;
};

export type PublicMailbox = {
  email: string;
  provider: Provider;
  apiType: MailApiType | null;
  clientId: string;
  hasPassword: boolean;
  hasRefreshToken: boolean;
  hasAccessToken: boolean;
  accessTokenExpiresAt: number | null;
  status: MailboxStatus;
  lastError: string | null;
  note: string | null;
  createdAt: number;
  updatedAt: number;
};

const DB_PATH = resolve(process.env.MAILMAN_DB ?? "data/mailman.sqlite");
mkdirSync(dirname(DB_PATH), { recursive: true });

export const db = new Database(DB_PATH, { create: true });
db.exec("PRAGMA journal_mode = WAL;");
db.exec(`
  CREATE TABLE IF NOT EXISTS mailboxes (
    id                     INTEGER PRIMARY KEY AUTOINCREMENT,
    email                  TEXT    NOT NULL UNIQUE,
    provider               TEXT    NOT NULL DEFAULT 'outlook',
    api_type               TEXT,
    password               TEXT,
    client_id              TEXT    NOT NULL,
    refresh_token          TEXT    NOT NULL,
    access_token           TEXT,
    access_token_expires_at INTEGER,
    status                 TEXT    NOT NULL DEFAULT 'active',
    last_error             TEXT,
    note                   TEXT,
    created_at             INTEGER NOT NULL,
    updated_at             INTEGER NOT NULL
  );
`);

db.transaction(() => {
  const { user_version } = db.query<{ user_version: number }, []>("PRAGMA user_version").get()!;
  if (user_version < 1) {
    // 旧缓存没有记录令牌的资源。下次读信时用现有 refresh token 获取 Graph 令牌。
    db.exec("UPDATE mailboxes SET access_token = NULL, access_token_expires_at = NULL");
    db.exec("PRAGMA user_version = 1");
  }
  if (user_version < 2) {
    const cols = db.query<{ name: string }, []>("PRAGMA table_info(mailboxes)").all().map((c) => c.name);
    if (!cols.includes("note")) {
      db.exec("ALTER TABLE mailboxes ADD COLUMN note TEXT");
    }
    db.exec("PRAGMA user_version = 2");
  }
  if (user_version < 4) {
    const cols = db.query<{ name: string }, []>("PRAGMA table_info(mailboxes)").all().map((c) => c.name);
    if (!cols.includes("api_type")) {
      db.exec("ALTER TABLE mailboxes ADD COLUMN api_type TEXT");
    }
    // 清除尚未标记 api_type 的旧缓存，下次读信时重新刷新并由微软返回的 scope 确定性识别接口版本。
    db.exec("UPDATE mailboxes SET access_token = NULL, access_token_expires_at = NULL WHERE api_type IS NULL");
    db.exec("PRAGMA user_version = 4");
  }
}).immediate();

const now = () => Date.now();

type Named = Record<string, string | number | null>;

const qInsert = db.query<unknown, [Named]>(
  `INSERT INTO mailboxes (email, provider, password, client_id, refresh_token, status, last_error, created_at, updated_at)
   VALUES ($email, $provider, $password, $client_id, $refresh_token, 'active', NULL, $now, $now)
   ON CONFLICT(email) DO UPDATE SET
     provider     = excluded.provider,
     api_type     = NULL,
     password     = excluded.password,
     client_id    = excluded.client_id,
     refresh_token = excluded.refresh_token,
     access_token = NULL,
     access_token_expires_at = NULL,
     status       = 'active',
     last_error   = NULL,
     updated_at   = excluded.updated_at`,
);

const qSelectByEmail = db.query<MailboxRow, [Named]>(
  "SELECT * FROM mailboxes WHERE email = $email",
);
const qSelectAll = db.query<MailboxRow, []>(
  "SELECT * FROM mailboxes ORDER BY created_at DESC, id DESC",
);
const qDeleteByEmail = db.query<unknown, [string]>(
  "DELETE FROM mailboxes WHERE email = $email",
);
const qSaveTokens = db.query<unknown, [Named]>(
  `UPDATE mailboxes
     SET api_type = $api_type,
         access_token = $access_token,
         access_token_expires_at = $expires_at,
         refresh_token = $refresh_token,
         status = 'active',
         last_error = NULL,
         updated_at = $now
   WHERE email = $email`,
);
const qSetError = db.query<unknown, [Named]>(
  `UPDATE mailboxes SET status = 'error', last_error = $last_error, updated_at = $now WHERE email = $email`,
);
const qSetNote = db.query<unknown, [Named]>(
  `UPDATE mailboxes SET note = $note, updated_at = $now WHERE email = $email`,
);
const qCount = db.query<{ n: number }, []>("SELECT COUNT(*) AS n FROM mailboxes");

/** 备注最长字符数（按 JS 字符串长度计） */
export const NOTE_MAX_LENGTH = 200;

export function listMailboxes(): MailboxRow[] {
  return qSelectAll.all();
}

export function getMailbox(email: string): MailboxRow | null {
  return qSelectByEmail.get({ $email: email.toLowerCase() }) ?? null;
}

export function countMailboxes(): number {
  return qCount.get()?.n ?? 0;
}

/** 返回 "created" | "updated" */
export function upsertMailbox(input: {
  email: string;
  provider: Provider;
  password: string | null;
  clientId: string;
  refreshToken: string;
}): "created" | "updated" {
  const email = input.email.toLowerCase();
  const existed = getMailbox(email) !== null;
  qInsert.run({
    $email: email,
    $provider: input.provider,
    $password: input.password,
    $client_id: input.clientId,
    $refresh_token: input.refreshToken,
    $now: now(),
  });
  return existed ? "updated" : "created";
}

export function saveTokens(
  email: string,
  tokens: { accessToken: string; expiresAt: number; refreshToken: string; apiType: MailApiType },
): void {
  qSaveTokens.run({
    $email: email.toLowerCase(),
    $api_type: tokens.apiType,
    $access_token: tokens.accessToken,
    $expires_at: tokens.expiresAt,
    $refresh_token: tokens.refreshToken,
    $now: now(),
  });
}

export function setMailboxError(email: string, message: string): void {
  qSetError.run({ $email: email.toLowerCase(), $last_error: message, $now: now() });
}

/** 写入备注；空字符串存为 null。邮箱不存在返回 false。 */
export function setMailboxNote(email: string, note: string | null): boolean {
  const normalized = note === null || !note.trim() ? null : note.trim();
  return (
    qSetNote.run({
      $email: email.toLowerCase(),
      $note: normalized,
      $now: now(),
    }).changes > 0
  );
}

export function deleteMailbox(email: string): boolean {
  return qDeleteByEmail.run(email.toLowerCase()).changes > 0;
}

export function toPublicMailbox(row: MailboxRow): PublicMailbox {
  return {
    email: row.email,
    provider: row.provider,
    apiType: row.api_type,
    clientId: row.client_id,
    hasPassword: !!row.password,
    hasRefreshToken: !!row.refresh_token,
    hasAccessToken: !!row.access_token,
    accessTokenExpiresAt: row.access_token_expires_at,
    status: row.status,
    lastError: row.last_error,
    note: row.note,
    createdAt: row.created_at,
    updatedAt: row.updated_at,
  };
}
