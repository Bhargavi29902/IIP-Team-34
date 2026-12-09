import "dotenv/config";
import crypto from "node:crypto";
import fs from "node:fs";
import path from "node:path";
import express from "express";
import type { Request, Response, NextFunction } from "express";

interface PendingOAuthState {
  createdAt: number;
  codeVerifier: string;
  redirectUri: string;
  authority: "common" | "consumers" | "organizations";
}

interface OutlookUserProfile {
  name: string;
  email: string;
}

interface OutlookSession {
  accessToken: string;
  refreshToken?: string;
  expiresAt: number;
  authority: "common" | "consumers" | "organizations";
  user: OutlookUserProfile;
}

const PORT = Number(process.env.PORT) || 3000;
const STATE_TTL_MS = 10 * 60 * 1000;
const OUTLOOK_SCOPES = [
  "openid",
  "profile",
  "email",
  "offline_access",
  "User.Read",
  "Mail.Read",
  "Calendars.Read",
].join(" ");

const pendingStates = new Map<string, PendingOAuthState>();
const sessions = new Map<string, OutlookSession>();

function getOAuthConfig() {
  const clientId = (process.env.MICROSOFT_CLIENT_ID || "").trim();
  const clientSecret = (process.env.MICROSOFT_CLIENT_SECRET || "").trim();
  const rawTenant = (process.env.MICROSOFT_TENANT_ID || "common").trim().toLowerCase();
  const tenantId =
    rawTenant === "common" ||
    rawTenant === "organizations" ||
    rawTenant === "consumers"
      ? rawTenant
      : "common";

  const rawAppUrl = (process.env.APP_URL || "").trim().replace(/\/+$/, "");
  const baseUrl =
    rawAppUrl && rawAppUrl !== "MY_APP_URL"
      ? rawAppUrl
      : `http://localhost:${PORT}`;
  const redirectUri = `${baseUrl}/auth/callback`;

  return {
    clientId,
    clientSecret,
    tenantId,
    redirectUri,
    configured: Boolean(clientId && clientSecret),
  };
}

function purgeExpiredStates() {
  const now = Date.now();
  for (const [key, entry] of pendingStates.entries()) {
    if (now - entry.createdAt > STATE_TTL_MS) {
      pendingStates.delete(key);
    }
  }
}

function safeJsonForScript(payload: unknown): string {
  return JSON.stringify(payload)
    .replace(/</g, "\\u003c")
    .replace(/>/g, "\\u003e")
    .replace(/&/g, "\\u0026")
    .replace(/\u2028/g, "\\u2028")
    .replace(/\u2029/g, "\\u2029");
}

function escapeHtml(value: string): string {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function renderPopupCallbackHtml(
  messagePayload: Record<string, unknown>,
  heading: string,
  detail: string,
): string {
  const serialized = safeJsonForScript(messagePayload);
  const autoClose = messagePayload.type === "OAUTH_AUTH_SUCCESS";
  return `<!doctype html>
<html lang="en">
  <head>
    <meta charset="UTF-8" />
    <title>Outlook Authorization</title>
    <style>
      body { font-family: Inter, system-ui, sans-serif; background: #fff7fa; color: #3b0a24; display: grid; place-items: center; min-height: 100vh; margin: 0; padding: 24px; }
      .box { max-width: 440px; background: white; border: 1px solid #fbcfe8; border-radius: 12px; padding: 24px; text-align: center; box-shadow: 0 12px 30px rgba(59, 10, 36, 0.12); }
      h1 { font-size: 18px; margin: 0 0 8px; }
      p { font-size: 13px; color: #7a4b61; margin: 0 0 14px; line-height: 20px; word-break: break-word; }
      button { background: #831843; color: #fff; border: 0; border-radius: 8px; padding: 8px 14px; font-size: 13px; cursor: pointer; }
    </style>
  </head>
  <body>
    <div class="box">
      <h1>${escapeHtml(heading)}</h1>
      <p>${escapeHtml(detail)}</p>
      ${autoClose ? "" : '<button type="button" onclick="window.close()">Close window</button>'}
    </div>
    <script>
      (function () {
        var payload = ${serialized};
        if (window.opener) {
          window.opener.postMessage(payload, '*');
          ${autoClose ? "setTimeout(function () { window.close(); }, 350);" : ""}
        } else if (${autoClose ? "true" : "false"}) {
          setTimeout(function () { window.location.href = '/'; }, 1200);
        }
      })();
    </script>
  </body>
</html>`;
}

const OUTLOOK_SESSION_COOKIE = "followup_outlook_session";

function parseCookies(cookieHeader: string | undefined): Record<string, string> {
  if (!cookieHeader) return {};
  const result: Record<string, string> = {};
  for (const part of cookieHeader.split(";")) {
    const idx = part.indexOf("=");
    if (idx <= 0) continue;
    const key = part.slice(0, idx).trim();
    const val = part.slice(idx + 1).trim();
    if (key) result[key] = decodeURIComponent(val);
  }
  return result;
}

function setSessionCookie(req: Request, res: Response, token: string): void {
  const isHttps =
    req.secure ||
    req.headers["x-forwarded-proto"] === "https" ||
    getOAuthConfig().redirectUri.startsWith("https://");
  const attrs = [
    `${OUTLOOK_SESSION_COOKIE}=${encodeURIComponent(token)}`,
    "Path=/",
    "HttpOnly",
    `Max-Age=${30 * 24 * 60 * 60}`,
    isHttps ? "SameSite=None; Secure" : "SameSite=Lax",
  ];
  res.setHeader("Set-Cookie", attrs.join("; "));
}

function clearSessionCookie(req: Request, res: Response): void {
  const isHttps =
    req.secure ||
    req.headers["x-forwarded-proto"] === "https" ||
    getOAuthConfig().redirectUri.startsWith("https://");
  const attrs = [
    `${OUTLOOK_SESSION_COOKIE}=`,
    "Path=/",
    "HttpOnly",
    "Max-Age=0",
    isHttps ? "SameSite=None; Secure" : "SameSite=Lax",
  ];
  res.setHeader("Set-Cookie", attrs.join("; "));
}

function extractBearerToken(req: Request): string | null {
  const header = req.headers.authorization;
  if (header && typeof header === "string") {
    const match = /^Bearer\s+([a-fA-F0-9]{32,128})$/.exec(header.trim());
    if (match) return match[1];
  }
  const cookies = parseCookies(req.headers.cookie);
  const cookieToken = cookies[OUTLOOK_SESSION_COOKIE];
  if (cookieToken && /^[a-fA-F0-9]{32,128}$/.test(cookieToken)) {
    return cookieToken;
  }
  return null;
}

async function getValidSession(req: Request): Promise<OutlookSession | null> {
  const token = extractBearerToken(req);
  if (!token) return null;
  const session = sessions.get(token);
  if (!session) return null;

  if (Date.now() < session.expiresAt - 60_000) {
    return session;
  }

  if (!session.refreshToken) {
    sessions.delete(token);
    return null;
  }

  const { clientId, clientSecret } = getOAuthConfig();
  if (!clientId || !clientSecret) return null;

  try {
    const body = new URLSearchParams({
      client_id: clientId,
      client_secret: clientSecret,
      grant_type: "refresh_token",
      refresh_token: session.refreshToken,
      scope: OUTLOOK_SCOPES,
    });
    const tokenRes = await fetch(
      `https://login.microsoftonline.com/${session.authority}/oauth2/v2.0/token`,
      {
        method: "POST",
        headers: { "Content-Type": "application/x-www-form-urlencoded" },
        body,
      },
    );
    if (!tokenRes.ok) {
      sessions.delete(token);
      return null;
    }
    const tokenJson = (await tokenRes.json()) as {
      access_token: string;
      refresh_token?: string;
      expires_in?: number;
    };
    session.accessToken = tokenJson.access_token;
    if (tokenJson.refresh_token) {
      session.refreshToken = tokenJson.refresh_token;
    }
    session.expiresAt = Date.now() + (tokenJson.expires_in ?? 3600) * 1000;
    return session;
  } catch {
    return null;
  }
}

function requireOutlookSession(
  req: Request,
  res: Response,
  next: NextFunction,
): void {
  getValidSession(req)
    .then((session) => {
      if (!session) {
        res.status(401).json({ error: "Outlook session missing or expired." });
        return;
      }
      (req as Request & { outlookSession: OutlookSession }).outlookSession = session;
      next();
    })
    .catch(() => {
      res.status(401).json({ error: "Unable to verify Outlook session." });
    });
}

async function startServer() {
  const app = express();
  app.use(express.json({ limit: "64kb" }));

  // 1. Construct real Microsoft OAuth authorization URL
  app.get("/api/auth/outlook/url", (req: Request, res: Response) => {
    purgeExpiredStates();
    const { clientId, tenantId, redirectUri, configured } = getOAuthConfig();
    const requestedAuthority =
      typeof req.query.authority === "string"
        ? req.query.authority.trim().toLowerCase()
        : "";
    const authority: "common" | "consumers" | "organizations" =
      requestedAuthority === "consumers" ||
      requestedAuthority === "organizations" ||
      requestedAuthority === "common"
        ? requestedAuthority
        : (tenantId as "common" | "consumers" | "organizations");

    if (!configured) {
      res.json({
        configured: false,
        redirectUri,
        message:
          "Microsoft OAuth credentials are not configured yet. Add MICROSOFT_CLIENT_ID and MICROSOFT_CLIENT_SECRET in AI Studio Secrets.",
      });
      return;
    }

    const state = crypto.randomBytes(24).toString("hex");
    const codeVerifier = crypto.randomBytes(32).toString("base64url");
    const codeChallenge = crypto
      .createHash("sha256")
      .update(codeVerifier)
      .digest("base64url");

    pendingStates.set(state, {
      createdAt: Date.now(),
      codeVerifier,
      redirectUri,
      authority,
    });

    const params = new URLSearchParams({
      client_id: clientId,
      response_type: "code",
      redirect_uri: redirectUri,
      response_mode: "query",
      scope: OUTLOOK_SCOPES,
      state,
      prompt: "select_account",
      code_challenge: codeChallenge,
      code_challenge_method: "S256",
    });

    const authUrl = `https://login.microsoftonline.com/${authority}/oauth2/v2.0/authorize?${params.toString()}`;
    res.json({
      configured: true,
      url: authUrl,
      redirectUri,
      authority,
    });
  });

  // 2. Microsoft OAuth callback route (handles trailing slash variations)
  const callbackHandler = async (req: Request, res: Response) => {
    purgeExpiredStates();
    const errorParam = typeof req.query.error === "string" ? req.query.error : "";
    const errorDesc =
      typeof req.query.error_description === "string"
        ? req.query.error_description
        : "";
    const code = typeof req.query.code === "string" ? req.query.code : "";
    const state = typeof req.query.state === "string" ? req.query.state : "";

    if (errorParam) {
      console.error("[Outlook OAuth callback]", {
        stage: "authorize",
        error: errorParam,
        errorDesc,
      });
      const friendlyDetail =
        errorDesc ||
        (errorParam === "server_error"
          ? "Microsoft returned server_error. Try signing in with Personal Outlook (/consumers) or in a fresh private window."
          : "No permissions were granted.");
      res
        .status(400)
        .send(
          renderPopupCallbackHtml(
            {
              type: "OAUTH_AUTH_ERROR",
              errorCode: errorParam,
              error: errorDesc || errorParam,
            },
            "Outlook authorization cancelled",
            friendlyDetail,
          ),
        );
      return;
    }

    const pending = state ? pendingStates.get(state) : undefined;
    if (!code || !pending) {
      res
        .status(400)
        .send(
          renderPopupCallbackHtml(
            {
              type: "OAUTH_AUTH_ERROR",
              error: "Invalid or expired authorization state. Please try again.",
            },
            "Authorization could not be verified",
            "The OAuth state expired or did not match. Close this window and try again.",
          ),
        );
      return;
    }

    pendingStates.delete(state);
    const { clientId, clientSecret } = getOAuthConfig();

    if (!clientId || !clientSecret) {
      res
        .status(500)
        .send(
          renderPopupCallbackHtml(
            {
              type: "OAUTH_AUTH_ERROR",
              error: "Server OAuth credentials are not configured.",
            },
            "Configuration incomplete",
            "Missing MICROSOFT_CLIENT_ID or MICROSOFT_CLIENT_SECRET on the server.",
          ),
        );
      return;
    }

    try {
      const tokenBody = new URLSearchParams({
        client_id: clientId,
        client_secret: clientSecret,
        grant_type: "authorization_code",
        code,
        redirect_uri: pending.redirectUri,
        code_verifier: pending.codeVerifier,
      });

      const tokenRes = await fetch(
        `https://login.microsoftonline.com/${pending.authority}/oauth2/v2.0/token`,
        {
          method: "POST",
          headers: { "Content-Type": "application/x-www-form-urlencoded" },
          body: tokenBody,
        },
      );

      if (!tokenRes.ok) {
        const errPayload = (await tokenRes.json().catch(() => ({}))) as {
          error_description?: string;
          error?: string;
        };
        console.error("[Outlook OAuth callback]", {
          stage: "token",
          status: tokenRes.status,
          error: errPayload.error,
          errorDesc: errPayload.error_description,
        });
        res
          .status(400)
          .send(
            renderPopupCallbackHtml(
              {
                type: "OAUTH_AUTH_ERROR",
                errorCode: errPayload.error,
                error:
                  errPayload.error_description ||
                  errPayload.error ||
                  "Token exchange failed with Microsoft.",
              },
              "Outlook sign-in failed",
              errPayload.error_description ||
                errPayload.error ||
                "Unable to complete token exchange.",
            ),
          );
        return;
      }

      const tokenData = (await tokenRes.json()) as {
        access_token: string;
        refresh_token?: string;
        expires_in?: number;
      };

      let userProfile: OutlookUserProfile = {
        name: "Microsoft User",
        email: "Signed in with Outlook",
      };

      const meRes = await fetch(
        "https://graph.microsoft.com/v1.0/me?$select=displayName,mail,userPrincipalName",
        {
          headers: { Authorization: `Bearer ${tokenData.access_token}` },
        },
      );

      if (meRes.ok) {
        const me = (await meRes.json()) as {
          displayName?: string;
          mail?: string;
          userPrincipalName?: string;
        };
        userProfile = {
          name: me.displayName || "Microsoft User",
          email: me.mail || me.userPrincipalName || "Signed in with Outlook",
        };
      }

      const sessionToken = crypto.randomBytes(32).toString("hex");
      sessions.set(sessionToken, {
        accessToken: tokenData.access_token,
        refreshToken: tokenData.refresh_token,
        expiresAt: Date.now() + (tokenData.expires_in ?? 3600) * 1000,
        authority: pending.authority,
        user: userProfile,
      });

      setSessionCookie(req, res, sessionToken);
      res.send(
        renderPopupCallbackHtml(
          {
            type: "OAUTH_AUTH_SUCCESS",
            sessionToken,
            user: userProfile,
          },
          "Outlook authorized",
          "Authentication successful. Returning to FollowUp AI...",
        ),
      );
    } catch {
      res
        .status(500)
        .send(
          renderPopupCallbackHtml(
            {
              type: "OAUTH_AUTH_ERROR",
              error: "Network error while contacting Microsoft Graph.",
            },
            "Connection failed",
            "Unable to reach Microsoft authorization endpoint.",
          ),
        );
    }
  };

  app.get(["/auth/callback", "/auth/callback/"], callbackHandler);

  // 3. Authenticated Outlook status, session cookie binding, messages, calendar, and disconnect routes
  app.post("/api/outlook/session", (req: Request, res: Response) => {
    const token = extractBearerToken(req);
    if (!token || !sessions.has(token)) {
      res.status(401).json({ error: "Outlook session missing or expired." });
      return;
    }
    setSessionCookie(req, res, token);
    const session = sessions.get(token)!;
    res.json({ connected: true, user: session.user });
  });

  app.get("/api/outlook/status", (req: Request, res: Response) => {
    getValidSession(req)
      .then((session) => {
        if (!session) {
          res.json({ connected: false });
          return;
        }
        res.json({ connected: true, user: session.user });
      })
      .catch(() => res.json({ connected: false }));
  });

  app.get(
    "/api/outlook/messages",
    requireOutlookSession,
    async (req: Request, res: Response) => {
      const session = (req as Request & { outlookSession: OutlookSession })
        .outlookSession;
      try {
        const graphRes = await fetch(
          "https://graph.microsoft.com/v1.0/me/messages?$top=15&$orderby=receivedDateTime desc&$select=id,subject,from,toRecipients,receivedDateTime,bodyPreview,body,hasAttachments,isRead",
          {
            headers: {
              Authorization: `Bearer ${session.accessToken}`,
              Prefer: 'outlook.body-content-type="text"',
            },
          },
        );
        if (!graphRes.ok) {
          res.status(graphRes.status).json({
            error: "Microsoft Graph refused message read request.",
          });
          return;
        }
        const data = (await graphRes.json()) as {
          value?: Array<{
            id: string;
            subject?: string;
            isRead?: boolean;
            from?: { emailAddress?: { name?: string; address?: string } };
            toRecipients?: Array<{
              emailAddress?: { name?: string; address?: string };
            }>;
            receivedDateTime?: string;
            bodyPreview?: string;
            body?: { contentType?: string; content?: string };
            hasAttachments?: boolean;
          }>;
        };
        const normalizeText = (raw: string): string =>
          raw
            .replace(/\r\n/g, "\n")
            .replace(/[ \t]+\n/g, "\n")
            .replace(/\n{3,}/g, "\n\n")
            .trim();

        const messages = (data.value ?? []).map((msg) => {
          const rawBody =
            msg.body?.contentType === "text" && msg.body?.content
              ? msg.body.content
              : msg.bodyPreview || "";
          return {
            id: msg.id,
            sender: msg.from?.emailAddress?.name || msg.from?.emailAddress?.address || "Unknown sender",
            address: msg.from?.emailAddress?.address || "",
            toRecipients: (msg.toRecipients ?? [])
              .map((r) => r.emailAddress?.name || r.emailAddress?.address || "")
              .filter(Boolean),
            subject: msg.subject || "(No subject)",
            receivedAt: msg.receivedDateTime || "",
            bodyPreview: normalizeText(msg.bodyPreview || ""),
            bodyText: normalizeText(rawBody),
            isRead: typeof msg.isRead === "boolean" ? msg.isRead : true,
            hasAttachments: Boolean(msg.hasAttachments),
          };
        });
        res.json({ messages });
      } catch {
        res
          .status(502)
          .json({ error: "Unable to fetch messages from Microsoft Graph." });
      }
    },
  );

  app.get(
    "/api/outlook/calendar",
    requireOutlookSession,
    async (req: Request, res: Response) => {
      const session = (req as Request & { outlookSession: OutlookSession })
        .outlookSession;
      try {
        const now = new Date();
        const start = new Date(now);
        start.setHours(0, 0, 0, 0);
        const end = new Date(now);
        end.setHours(23, 59, 59, 999);

        const params = new URLSearchParams({
          startDateTime: start.toISOString(),
          endDateTime: end.toISOString(),
          $select: "id,subject,start,end,location,organizer",
          $orderby: "start/dateTime",
          $top: "10",
        });

        const graphRes = await fetch(
          `https://graph.microsoft.com/v1.0/me/calendarView?${params.toString()}`,
          {
            headers: { Authorization: `Bearer ${session.accessToken}` },
          },
        );
        if (!graphRes.ok) {
          res.status(graphRes.status).json({
            error: "Microsoft Graph refused calendar read request.",
          });
          return;
        }
        const data = (await graphRes.json()) as {
          value?: Array<{
            id: string;
            subject?: string;
            start?: { dateTime?: string };
            end?: { dateTime?: string };
            location?: { displayName?: string };
            organizer?: { emailAddress?: { name?: string; address?: string } };
          }>;
        };
        const events = (data.value ?? []).map((evt) => ({
          id: evt.id,
          title: evt.subject || "Calendar Event",
          start: evt.start?.dateTime || "",
          end: evt.end?.dateTime || "",
          location: evt.location?.displayName || "Outlook Calendar",
          organizer:
            evt.organizer?.emailAddress?.name ||
            evt.organizer?.emailAddress?.address ||
            session.user.name,
        }));
        res.json({ events });
      } catch {
        res
          .status(502)
          .json({ error: "Unable to fetch calendar from Microsoft Graph." });
      }
    },
  );

  app.post("/api/outlook/disconnect", (req: Request, res: Response) => {
    const token = extractBearerToken(req);
    if (token) {
      sessions.delete(token);
    }
    clearSessionCookie(req, res);
    res.json({ disconnected: true });
  });

  // Vite dev middleware or static dist serving
  const isProd = process.env.NODE_ENV === "production";
  if (!isProd) {
    const { createServer: createViteServer } = await import("vite");
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(process.cwd(), "dist");
    app.use(express.static(distDir));
    app.get("*", (_req: Request, res: Response) => {
      const indexFile = path.join(distDir, "index.html");
      if (fs.existsSync(indexFile)) {
        res.sendFile(indexFile);
      } else {
        res.status(404).send("Build artifacts not found.");
      }
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`FollowUp AI server listening on http://0.0.0.0:${PORT}`);
  });
}

startServer();
