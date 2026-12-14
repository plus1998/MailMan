import { afterEach, beforeEach, describe, expect, test } from "bun:test";
import { OutlookError, getMessage, hintFor, listMessages, refreshAccessToken, resolveMailApiType } from "./outlook";

const realFetch = globalThis.fetch;
let calls: { url: string; init: RequestInit }[] = [];

const mockFetch = (handler: (url: string, init: RequestInit) => Response | Promise<Response>) => {
  globalThis.fetch = ((url: string | URL, init?: RequestInit) =>
    Promise.resolve(handler(String(url), init ?? {}))) as unknown as typeof fetch;
};

beforeEach(() => {
  calls = [];
  mockFetch((url, init) => {
    calls.push({ url, init });
    throw new Error("test 未 mock fetch");
  });
});

afterEach(() => {
  globalThis.fetch = realFetch;
});

const jsonResponse = (body: unknown, status = 200) =>
  new Response(JSON.stringify(body), { status, headers: { "Content-Type": "application/json" } });

const TOKEN_OK = {
  token_type: "Bearer",
  scope: "https://graph.microsoft.com/Mail.Read",
  expires_in: 3599,
  ext_expires_in: 3599,
  access_token: "FAKE-ACCESS-TOKEN-000000",
  refresh_token: "FAKE-REFRESH-TOKEN-ROTATED-000000",
};

describe("resolveMailApiType", () => {
  test("识别 Graph 完整 URI 与无前缀短名", () => {
    expect(resolveMailApiType("https://graph.microsoft.com/Mail.Read offline_access")).toBe("graph");
    expect(resolveMailApiType("https://graph.microsoft.com/Mail.ReadWrite openid profile")).toBe("graph");
    expect(resolveMailApiType("Mail.Read Mail.ReadWrite offline_access")).toBe("graph");
  });

  test("识别 Outlook REST v2.0 scope", () => {
    expect(resolveMailApiType("https://outlook.office.com/Mail.ReadWrite offline_access")).toBe("outlook_v2");
    expect(resolveMailApiType("https://outlook.office365.com/mail.read openid profile")).toBe("outlook_v2");
  });

  test("空 scope、未知资源或同时混用时直接报错，不兜底", () => {
    expect(() => resolveMailApiType("")).toThrow(OutlookError);
    expect(() => resolveMailApiType("openid profile offline_access")).toThrow(OutlookError);
    expect(() => resolveMailApiType("https://vault.azure.net/user_impersonation")).toThrow(OutlookError);
    expect(() => resolveMailApiType("https://graph.microsoft.com/Mail.Read https://outlook.office.com/Mail.Read")).toThrow(
      OutlookError,
    );
  });
});

describe("refreshAccessToken", () => {
  test("成功：解析 access token、过期时间、接口类型、轮换后的 refresh token", async () => {
    mockFetch(() => jsonResponse(TOKEN_OK));
    const before = Date.now();
    const t = await refreshAccessToken({ clientId: "cid", refreshToken: "rt" });
    expect(t.accessToken).toBe(TOKEN_OK.access_token);
    expect(t.refreshToken).toBe(TOKEN_OK.refresh_token);
    expect(t.apiType).toBe("graph");
    expect(t.expiresIn).toBe(3599);
    expect(t.expiresAt).toBeGreaterThanOrEqual(before + 3599 * 1000);
  });

  test("成功：返回 outlook.office.com scope 时识别为 outlook_v2", async () => {
    mockFetch(() =>
      jsonResponse({
        ...TOKEN_OK,
        scope: "https://outlook.office.com/Mail.ReadWrite offline_access",
      }),
    );
    const t = await refreshAccessToken({ clientId: "cid", refreshToken: "rt" });
    expect(t.apiType).toBe("outlook_v2");
  });

  test("默认刷新不指定 scope，沿用原授权", async () => {
    mockFetch((url, init) => {
      calls.push({ url: String(url), init: init ?? {} });
      return jsonResponse(TOKEN_OK);
    });
    await refreshAccessToken({ clientId: "9e5f94bc-e8a4-4e73-b8be-63364c29d753", refreshToken: "FAKE-RT-1" });
    const c = calls[0]!;
    expect(c.url).toBe("https://login.microsoftonline.com/common/oauth2/v2.0/token");
    const form = new URLSearchParams(String(c.init.body));
    expect(form.get("grant_type")).toBe("refresh_token");
    expect(form.get("client_id")).toBe("9e5f94bc-e8a4-4e73-b8be-63364c29d753");
    expect(form.get("refresh_token")).toBe("FAKE-RT-1");
    expect(form.get("redirect_uri")).toBe("https://login.microsoftonline.com/common/oauth2/token");
    expect(form.has("scope")).toBe(false);
  });

  test("显式传 scope 时提交该授权范围", async () => {
    mockFetch((url, init) => {
      calls.push({ url: String(url), init: init ?? {} });
      return jsonResponse(TOKEN_OK);
    });
    await refreshAccessToken({ clientId: "cid", refreshToken: "rt", scope: "https://graph.microsoft.com/Mail.ReadWrite" });
    const form = new URLSearchParams(String(calls[0]!.init.body));
    expect(form.get("scope")).toBe("https://graph.microsoft.com/Mail.ReadWrite");
  });

  test("失败：抛出微软的 error + error_description，不兜底", async () => {
    mockFetch(() =>
      jsonResponse(
        { error: "invalid_grant", error_description: "AADSTS70043: The refresh token has expired.", error_codes: [70043] },
        400,
      ),
    );
    let err: unknown;
    try {
      await refreshAccessToken({ clientId: "cid", refreshToken: "rt" });
    } catch (e) {
      err = e;
    }
    expect(err).toBeInstanceOf(OutlookError);
    const oe = err as OutlookError;
    expect(oe.code).toBe("invalid_grant");
    expect(oe.message).toContain("AADSTS70043");
    expect(oe.status).toBe(400);
  });

  test("失败：响应缺少 refresh_token 时报错（scope 漏了 offline_access）", async () => {
    mockFetch(() => jsonResponse({ access_token: "x", expires_in: 3599 }));
    let msg = "";
    try {
      await refreshAccessToken({ clientId: "cid", refreshToken: "rt" });
    } catch (e) {
      msg = (e as Error).message;
    }
    expect(msg).toContain("refresh_token");
  });
});

const LIST_OK = {
  value: [
    {
      id: "AQMkADAwATNiZmYAZS1iNzU1AC04MGJjLTAwAi0wMAoA1",
      receivedDateTime: "2026-09-30T15:35:07Z",
      subject: "Get real help, not just answers",
      bodyPreview: "Study, explore, and grow with ChatGPT.",
      from: { emailAddress: { name: "ChatGPT", address: "noreply@email.openai.com" } },
      isRead: true,
    },
    {
      id: "AQMkADAwATNiZmYAZS1iNzU1AC04MGJjLTAwAi0wMAoA2",
      receivedDateTime: "2026-09-20T17:17:02Z",
      subject: "你的临时 ChatGPT 登录代码",
      bodyPreview: "输入此临时验证码以继续：\r\n\r\n302505",
      from: { emailAddress: { name: "ChatGPT", address: "noreply@tm.openai.com" } },
    },
  ],
  "@odata.nextLink": "https://graph.microsoft.com/v1.0/me/mailFolders/Inbox/messages?$skip=10",
};

const OUTLOOK_V2_LIST_OK = {
  "@odata.context": "https://outlook.office.com/api/v2.0/$metadata#Me/MailFolders('Inbox')/Messages",
  value: [
    {
      Id: "AQMkADAwATNiZmYAZS1iNzU1AC04MGJjLTAwAi0wMAoA1",
      ReceivedDateTime: "2026-09-30T15:35:07Z",
      Subject: "Get real help, not just answers",
      BodyPreview: "Study, explore, and grow with ChatGPT.",
      From: { EmailAddress: { Name: "ChatGPT", Address: "noreply@email.openai.com" } },
      IsRead: true,
    },
  ],
  "@odata.nextLink": "https://outlook.office.com/api/v2.0/me/mailFolders/Inbox/messages?$skip=10",
};

describe("listMessages", () => {
  test("Graph：归一化字段 + nextLink", async () => {
    mockFetch(() => jsonResponse(LIST_OK));
    const r = await listMessages("token", "graph", { top: 10, skip: 20 });
    expect(r.messages.length).toBe(2);
    expect(r.messages[0]).toEqual({
      id: "AQMkADAwATNiZmYAZS1iNzU1AC04MGJjLTAwAi0wMAoA1",
      subject: "Get real help, not just answers",
      from: { name: "ChatGPT", address: "noreply@email.openai.com" },
      receivedAt: "2026-09-30T15:35:07Z",
      bodyPreview: "Study, explore, and grow with ChatGPT.",
      isRead: true,
    });
    expect(r.messages[1]!.subject).toBe("你的临时 ChatGPT 登录代码");
    expect(r.nextLink).toContain("$skip=10");
  });

  test("Graph：URL（folder Junk -> junkemail / $select / $top / $skip / $orderby）", async () => {
    mockFetch((url) => {
      calls.push({ url: String(url), init: {} });
      return jsonResponse(LIST_OK);
    });
    await listMessages("token", "graph", { folder: "Junk", top: 50, skip: 30 });
    const u = new URL(calls[0]!.url);
    expect(u.origin).toBe("https://graph.microsoft.com");
    expect(u.pathname).toBe("/v1.0/me/mailFolders/junkemail/messages");
    expect(u.searchParams.get("$top")).toBe("50");
    expect(u.searchParams.get("$skip")).toBe("30");
    expect(u.searchParams.get("$orderby")).toBe("receivedDateTime desc");
    expect(u.searchParams.get("$select")).toContain("bodyPreview");
  });

  test("Outlook v2：URL 与 PascalCase 响应归一化", async () => {
    mockFetch((url) => {
      calls.push({ url: String(url), init: {} });
      return jsonResponse(OUTLOOK_V2_LIST_OK);
    });
    const r = await listMessages("token", "outlook_v2", { folder: "Junk", top: 15, skip: 5 });
    const u = new URL(calls[0]!.url);
    expect(u.origin).toBe("https://outlook.office.com");
    expect(u.pathname).toBe("/api/v2.0/me/mailFolders/Junk/messages");
    expect(u.searchParams.get("$top")).toBe("15");
    expect(u.searchParams.get("$skip")).toBe("5");
    expect(u.searchParams.get("$orderby")).toBe("ReceivedDateTime desc");
    expect(u.searchParams.get("$select")).toContain("BodyPreview");
    expect(r.messages[0]).toEqual({
      id: "AQMkADAwATNiZmYAZS1iNzU1AC04MGJjLTAwAi0wMAoA1",
      subject: "Get real help, not just answers",
      from: { name: "ChatGPT", address: "noreply@email.openai.com" },
      receivedAt: "2026-09-30T15:35:07Z",
      bodyPreview: "Study, explore, and grow with ChatGPT.",
      isRead: true,
    });
  });

  test("401 时抛出上游错误（Graph 与 Outlook v2 OData 错误格式）", async () => {
    mockFetch(() => jsonResponse({ error: { code: "InvalidAuthenticationToken", message: "Invalid security token." } }, 401));
    let err: unknown;
    try {
      await listMessages("bad", "graph", {});
    } catch (e) {
      err = e;
    }
    expect(err).toBeInstanceOf(OutlookError);
    expect((err as OutlookError).status).toBe(401);
    expect((err as OutlookError).code).toBe("InvalidAuthenticationToken");
    expect((err as OutlookError).detail).toBe("Invalid security token.");

    mockFetch(() => jsonResponse({ "odata.error": { code: "ErrorInvalidUser", message: { value: "Invalid security token." } } }, 401));
    err = undefined;
    try {
      await listMessages("bad", "outlook_v2", {});
    } catch (e) {
      err = e;
    }
    expect(err).toBeInstanceOf(OutlookError);
    expect((err as OutlookError).code).toBe("ErrorInvalidUser");
    expect((err as OutlookError).detail).toBe("Invalid security token.");
  });
});

describe("getMessage", () => {
  test("Graph：取回 HTML 正文，id 做 URL 编码", async () => {
    mockFetch((url) => {
      calls.push({ url: String(url), init: {} });
      return jsonResponse({
        id: "AQMk ADw/x+=",
        subject: "你的临时 ChatGPT 登录代码",
        receivedDateTime: "2026-09-20T17:17:02Z",
        from: { emailAddress: { name: "ChatGPT", address: "noreply@tm.openai.com" } },
        body: { contentType: "html", content: "<html><body>302505</body></html>" },
      });
    });
    const d = await getMessage("token", "graph", "AQMk ADw/x+=");
    expect(d.bodyContentType).toBe("html");
    expect(d.bodyContent).toContain("302505");
    expect(d.subject).toBe("你的临时 ChatGPT 登录代码");
    expect(calls[0]!.url).toContain("https://graph.microsoft.com/v1.0/me/messages/AQMk%20ADw%2Fx%2B%3D?");
  });

  test("Outlook v2：取回 HTML 正文，id 做 URL 编码", async () => {
    mockFetch((url) => {
      calls.push({ url: String(url), init: {} });
      return jsonResponse({
        Id: "AQMk ADw/x+=",
        Subject: "你的临时 ChatGPT 登录代码",
        ReceivedDateTime: "2026-09-20T17:17:02Z",
        From: { EmailAddress: { Name: "ChatGPT", Address: "noreply@tm.openai.com" } },
        Body: { ContentType: "HTML", Content: "<html><body>302505</body></html>" },
      });
    });
    const d = await getMessage("token", "outlook_v2", "AQMk ADw/x+=");
    expect(d.bodyContentType).toBe("HTML");
    expect(d.bodyContent).toContain("302505");
    expect(d.subject).toBe("你的临时 ChatGPT 登录代码");
    expect(calls[0]!.url).toContain("https://outlook.office.com/api/v2.0/me/messages/AQMk%20ADw%2Fx%2B%3D?");
  });
});

describe("hintFor", () => {
  test("AADSTS90023（SPA / 第一方客户端）给出换 native client 的提示", () => {
    const h = hintFor("AADSTS90023: Tokens issued for the 'Single-Page Application' client-type should only be redeemed via cross-origin requests.");
    expect(h).toContain("9e5f94bc-e8a4-4e73-b8be-63364c29d753");
    expect(h).toContain("nativeclient");
  });

  test("AADSTS90023 权限不足时提示重新授权 Graph 邮件读取", () => {
    expect(hintFor("AADSTS90023: No applicable permissions were found for this user."))
      .toContain("重新授权邮件读取权限");
  });

  test("AADSTS70043 / 70000 / 9002313 分别给提示，未知错误不给", () => {
    expect(hintFor("AADSTS70043: The refresh token has expired")).toContain("已过期");
    expect(hintFor("AADSTS70000: Refresh token failed to parse")).toContain("不匹配");
    expect(hintFor("AADSTS9002313: Invalid request")).toContain("不匹配");
    expect(hintFor("AADSTS50076: 别的东西")).toBeUndefined();
    expect(hintFor(undefined)).toBeUndefined();
  });

  test("提示只追加，原始 error_description 完整保留在 message 与 detail", async () => {
    mockFetch(() => Response.json({ error: "invalid_request", error_description: "AADSTS90023: SPA client-type" }, { status: 400 }));
    let err: unknown;
    try {
      await refreshAccessToken({ clientId: "9199bf20-a13f-4107-85dc-02114787ef48", refreshToken: "RT" });
    } catch (e) {
      err = e;
    }
    expect(err).toBeInstanceOf(OutlookError);
    const oe = err as OutlookError;
    expect(oe.message).toContain("AADSTS90023: SPA client-type");
    expect(oe.message).toContain("提示：");
    expect(oe.detail).toBe("AADSTS90023: SPA client-type");
    expect(oe.code).toBe("invalid_request");
  });
});
