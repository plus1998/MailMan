/**
 * Microsoft Graph v1.0 / Outlook REST v2.0 Mail API + Microsoft identity v2.0 token endpoint.
 * 错误一律抛出 OutlookError（带 MS 返回的 error / error_description），不做兜底。
 */

const TOKEN_URL = "https://login.microsoftonline.com/common/oauth2/v2.0/token";

export type MailApiType = "graph" | "outlook_v2";

const API_BASES: Record<MailApiType, string> = {
  graph: "https://graph.microsoft.com/v1.0",
  outlook_v2: "https://outlook.office.com/api/v2.0",
};

const API_LABELS: Record<MailApiType, string> = {
  graph: "Microsoft Graph",
  outlook_v2: "Outlook REST v2.0",
};

const OIDC_SCOPES = new Set(["openid", "profile", "email", "offline_access"]);

export const DEFAULT_REDIRECT_URI = "https://login.microsoftonline.com/common/oauth2/token";

export class OutlookError extends Error {
  readonly status: number;
  readonly code?: string;
  readonly detail?: string;
  /** 针对常见 AADSTS 错误的可操作提示（仅追加，不掩盖原始错误） */
  readonly hint?: string;

  constructor(
    message: string,
    opts: { status?: number; code?: string; detail?: string; hint?: string } = {},
  ) {
    super(message);
    this.name = "OutlookError";
    this.status = opts.status ?? 0;
    this.code = opts.code;
    this.detail = opts.detail;
    this.hint = opts.hint;
  }
}

export type TokenSet = {
  accessToken: string;
  /** epoch ms */
  expiresAt: number;
  /** MS 会轮换 refresh token，必须回写 */
  refreshToken: string;
  scope: string;
  apiType: MailApiType;
  expiresIn: number;
};

/**
 * 根据微软 /token 响应中的 scope 确定性识别令牌归属的邮件 API 版本，不做猜想或兜底。
 * - https://outlook.office.com/... 或 https://outlook.office365.com/... -> outlook_v2
 * - https://graph.microsoft.com/... 或无 URI 前缀短名（Microsoft identity v2.0 规范固定指 Graph）-> graph
 */
export function resolveMailApiType(scope: string): MailApiType {
  const scopes = scope
    .split(/\s+/)
    .map((s) => s.trim())
    .filter((s) => s.length > 0 && !OIDC_SCOPES.has(s.toLowerCase()));

  let hasGraph = false;
  let hasOutlook = false;
  const unknown: string[] = [];

  for (const s of scopes) {
    const lower = s.toLowerCase();
    if (lower.startsWith("https://outlook.office.com/") || lower.startsWith("https://outlook.office365.com/")) {
      hasOutlook = true;
    } else if (lower.startsWith("https://graph.microsoft.com/") || !lower.includes("://")) {
      hasGraph = true;
    } else {
      unknown.push(s);
    }
  }

  if (hasGraph && hasOutlook) {
    throw new OutlookError(`token scope 同时包含 Graph 与 Outlook 资源，无法确定接口类型：${scope}`);
  }
  if (hasOutlook) return "outlook_v2";
  if (hasGraph) return "graph";

  const detail = unknown.length ? `未支持的资源 scope：${unknown.join(" ")}` : `scope 为空或仅包含基础 OIDC scope：${scope || "(空)"}`;
  throw new OutlookError(`无法根据 token scope 识别邮件接口类型（${detail}）`);
}

/**
 * 常见 AADSTS 错误的可操作提示。原始 error_description 始绫完整保留，
 * 这里只追加一句建议，不做任何兜底。
 */
export function hintFor(detail: string | undefined): string | undefined {
  if (!detail) return undefined;
  if (detail.includes("AADSTS70043")) {
    return "提示：refresh token 已过期，请重新登录取 token 后再导入。";
  }
  // 注意：AADSTS9002313 包含 AADSTS90023 前缀，必须先判 9002313
  if (detail.includes("AADSTS70000") && /scope/i.test(detail)) {
    return "提示：当前 OAuth 客户端的授权不包含请求的 scope。读取邮件需要为该客户端授予 Microsoft Graph 邮件读取权限。";
  }
  if (detail.includes("AADSTS70000") || detail.includes("AADSTS9002313")) {
    return "提示：refresh token 无效 / 已被轮换，或与 client_id 不匹配。MS 每次刷新都会换新的 RT，请确认导入的 client_id 与取 token 时是同一个。";
  }
  if (detail.includes("AADSTS90023") && /no applicable permissions/i.test(detail)) {
    return "提示：此邮箱尚未为当前 OAuth 客户端授予适用的 Microsoft Graph 权限，请重新授权邮件读取权限后导入。";
  }
  if (detail.includes("AADSTS90023")) {
    return "提示：该 client_id 是 SPA / 第一方应用（如 outlook.live.com 自己的 9199bf20-…），它的 token 不能在服务端兑换。请改用 native 公共客户端取 token，例如 Thunderbird 的 9e5f94bc-e8a4-4e73-b8be-63364c29d753（redirect_uri=https://login.microsoftonline.com/common/oauth2/nativeclient，scope 带 offline_access）。";
  }
  return undefined;
}

function describeMsError(status: number, body: unknown): OutlookError {
  const b = (body ?? {}) as {
    error?: string | { code?: string; message?: string };
    "odata.error"?: { code?: string; message?: { value?: string } | string };
    error_description?: string;
    error_codes?: number[];
    timestamp?: string;
    message?: string;
  };
  const graphError = typeof b.error === "object" ? b.error : undefined;
  const odataError = b["odata.error"];
  const odataMsg = typeof odataError?.message === "string" ? odataError.message : odataError?.message?.value;
  const code = (typeof b.error === "string" ? b.error : graphError?.code)
    ?? odataError?.code
    ?? (b.error_codes?.length ? String(b.error_codes[0]) : undefined);
  const detail = b.error_description ?? graphError?.message ?? odataMsg ?? b.message;
  const msg = detail ?? `HTTP ${status}`;
  const hint = hintFor(detail);
  return new OutlookError(
    (code ? `${code}: ${msg}` : msg) + (hint ? ` ${hint}` : ""),
    { status, code, detail, hint },
  );
}

export async function refreshAccessToken(input: {
  clientId: string;
  refreshToken: string;
  scope?: string;
  redirectUri?: string;
}): Promise<TokenSet> {
  const form = new URLSearchParams({
    grant_type: "refresh_token",
    refresh_token: input.refreshToken,
    client_id: input.clientId,
    redirect_uri: input.redirectUri ?? DEFAULT_REDIRECT_URI,
  });
  // Reuse the delegated permissions granted with this refresh token. They vary
  // by client and account; forcing Graph /.default can fail for public clients.
  if (input.scope) form.set("scope", input.scope);

  let res: Response;
  try {
    res = await fetch(TOKEN_URL, {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded", Accept: "application/json" },
      body: form.toString(),
    });
  } catch (e) {
    throw new OutlookError(`无法连接 token 端点：${(e as Error).message}`);
  }

  const text = await res.text();
  let body: unknown = null;
  try {
    body = text ? JSON.parse(text) : null;
  } catch {
    /* 非 JSON 响应，保留原文 */
  }

  if (!res.ok) {
    if (body) throw describeMsError(res.status, body);
    throw new OutlookError(`HTTP ${res.status}: ${text.slice(0, 300)}`, { status: res.status });
  }

  const data = body as {
    access_token?: string;
    refresh_token?: string;
    expires_in?: number;
    scope?: string;
  } | null;

  if (!data?.access_token) {
    throw new OutlookError(`token 响应缺少 access_token：${text.slice(0, 300)}`, { status: res.status });
  }
  if (!data.refresh_token) {
    throw new OutlookError(`token 响应缺少 refresh_token（scope 未包含 offline_access？）：${text.slice(0, 300)}`, {
      status: res.status,
    });
  }

  const scope = data.scope ?? "";
  const apiType = resolveMailApiType(scope);
  const expiresIn = Number(data.expires_in ?? 3599);
  return {
    accessToken: data.access_token,
    expiresAt: Date.now() + expiresIn * 1000,
    refreshToken: data.refresh_token,
    scope,
    apiType,
    expiresIn,
  };
}

async function apiGet<T>(accessToken: string, apiType: MailApiType, url: string): Promise<T> {
  const label = API_LABELS[apiType];
  let res: Response;
  try {
    res = await fetch(url, {
      headers: { Authorization: `Bearer ${accessToken}`, Accept: "application/json" },
    });
  } catch (e) {
    throw new OutlookError(`无法连接 ${label}：${(e as Error).message}`);
  }

  const text = await res.text();
  let body: unknown = null;
  try {
    body = text ? JSON.parse(text) : null;
  } catch {
    /* ignore */
  }

  if (!res.ok) {
    if (body) throw describeMsError(res.status, body);
    throw new OutlookError(`HTTP ${res.status}: ${text.slice(0, 300)}`, { status: res.status });
  }
  if (!body) throw new OutlookError(`${label} 返回空响应（HTTP ${res.status}）`, { status: res.status });
  return body as T;
}

/* ---------- 响应归一化 ---------- */

type RawGraphFrom = { emailAddress?: { name?: string; address?: string } };
type RawGraphMessage = {
  id?: string;
  receivedDateTime?: string;
  subject?: string;
  bodyPreview?: string;
  isRead?: boolean;
  from?: RawGraphFrom;
  body?: { contentType?: string; content?: string };
};

type RawOutlookFrom = { EmailAddress?: { Name?: string; Address?: string } };
type RawOutlookMessage = {
  Id?: string;
  ReceivedDateTime?: string;
  Subject?: string;
  BodyPreview?: string;
  IsRead?: boolean;
  From?: RawOutlookFrom;
  Body?: { ContentType?: string; Content?: string };
};

export type MailAddress = { name: string; address: string };
export type MailSummary = {
  id: string;
  subject: string;
  from: MailAddress;
  receivedAt: string; // ISO
  bodyPreview: string;
  isRead: boolean;
};
export type MailDetail = MailSummary & {
  bodyContentType: string;
  bodyContent: string;
};

function summaryGraph(raw: RawGraphMessage): MailSummary {
  if (!raw.id) throw new OutlookError("邮件响应缺少 id");
  const a = raw.from?.emailAddress;
  return {
    id: raw.id,
    subject: raw.subject ?? "(无主题)",
    from: { name: a?.name ?? "", address: a?.address ?? "" },
    receivedAt: raw.receivedDateTime ?? "",
    bodyPreview: raw.bodyPreview ?? "",
    isRead: raw.isRead ?? false,
  };
}

function summaryOutlook(raw: RawOutlookMessage): MailSummary {
  if (!raw.Id) throw new OutlookError("邮件响应缺少 Id");
  const a = raw.From?.EmailAddress;
  return {
    id: raw.Id,
    subject: raw.Subject ?? "(无主题)",
    from: { name: a?.Name ?? "", address: a?.Address ?? "" },
    receivedAt: raw.ReceivedDateTime ?? "",
    bodyPreview: raw.BodyPreview ?? "",
    isRead: raw.IsRead ?? false,
  };
}

export async function listMessages(
  accessToken: string,
  apiType: MailApiType,
  opts: { folder?: string; top?: number; skip?: number } = {},
): Promise<{ messages: MailSummary[]; nextLink: string | null; total: number | null }> {
  const base = API_BASES[apiType];
  const name = opts.folder ?? "Inbox";
  const folder = encodeURIComponent(apiType === "graph" && name.toLowerCase() === "junk" ? "junkemail" : name);
  const params = new URLSearchParams({
    $select:
      apiType === "graph"
        ? "id,subject,from,receivedDateTime,bodyPreview,isRead"
        : "Id,Subject,From,ReceivedDateTime,BodyPreview,IsRead",
    $top: String(Math.min(Math.max(opts.top ?? 20, 1), 100)),
    $orderby: apiType === "graph" ? "receivedDateTime desc" : "ReceivedDateTime desc",
  });
  if (opts.skip && opts.skip > 0) params.set("$skip", String(opts.skip));

  const url = `${base}/me/mailFolders/${folder}/messages?${params.toString()}`;
  const body = await apiGet<{ value?: unknown[]; "@odata.nextLink"?: string; "@odata.count"?: number }>(
    accessToken,
    apiType,
    url,
  );
  const value = body.value;
  if (!Array.isArray(value)) throw new OutlookError("邮件列表响应缺少 value 数组");
  return {
    messages:
      apiType === "graph"
        ? (value as RawGraphMessage[]).map(summaryGraph)
        : (value as RawOutlookMessage[]).map(summaryOutlook),
    nextLink: body["@odata.nextLink"] ?? null,
    total: body["@odata.count"] ?? null,
  };
}

export async function getMessage(accessToken: string, apiType: MailApiType, id: string): Promise<MailDetail> {
  const base = API_BASES[apiType];
  const params = new URLSearchParams({
    $select:
      apiType === "graph"
        ? "id,subject,from,receivedDateTime,bodyPreview,isRead,body"
        : "Id,Subject,From,ReceivedDateTime,BodyPreview,IsRead,Body",
  });
  const url = `${base}/me/messages/${encodeURIComponent(id)}?${params.toString()}`;
  if (apiType === "graph") {
    const raw = await apiGet<RawGraphMessage>(accessToken, apiType, url);
    return {
      ...summaryGraph(raw),
      bodyContentType: raw.body?.contentType ?? "text",
      bodyContent: raw.body?.content ?? "",
    };
  }
  const raw = await apiGet<RawOutlookMessage>(accessToken, apiType, url);
  return {
    ...summaryOutlook(raw),
    bodyContentType: raw.Body?.ContentType ?? "text",
    bodyContent: raw.Body?.Content ?? "",
  };
}
