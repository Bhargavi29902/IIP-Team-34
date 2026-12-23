import crypto from "node:crypto";
import fs from "node:fs";
import path from "node:path";
import dotenv from "dotenv";
import express from "express";
import type { Request, Response, NextFunction } from "express";
import {
  AccountStore,
  isValidAccountRole,
  normalizeGraphEmail,
  toPublicAccount,
  type AccountRecord,
  type OAuthAuthority,
} from "./server/accountStore.ts";
import {
  decideReviewSuggestion,
  getAuthorizedReviewQueue,
  getRankedTodayView,
  readStore,
  resetDemoStore,
  respondToReminderPrompt,
  runReminderSchedulerTick,
  runSampleExtraction,
  updateCadenceSettings,
  writeStore,
  type StoredTask,
} from "./server/workflowStore.ts";
import type { AuthorityRole } from "./src/shared/followUpEngine.ts";

dotenv.config({ path: [".env.local", ".env"], quiet: true });

interface PendingOAuthState {
  createdAt: number;
  codeVerifier: string;
  redirectUri: string;
  authority: OAuthAuthority;
}

interface OutlookUserProfile {
  name: string;
  email: string;
}

interface AuthenticatedRequest extends Request {
  authToken: string;
  account: AccountRecord;
  outlookAccessToken?: string;
}

const PORT = Number(process.env.PORT) || 3000;
const DEMO_MFA_CODE = "246810";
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

const OUTLOOK_SESSION_COOKIE = "followup_outlook_session";

function getOAuthConfig(req: Request) {
  const clientId = (process.env.MICROSOFT_CLIENT_ID || "").trim();
  const clientSecret = (process.env.MICROSOFT_CLIENT_SECRET || "").trim();
  const rawTenant = (process.env.MICROSOFT_TENANT_ID || "common")
    .trim()
    .toLowerCase();
  const tenantId: OAuthAuthority =
    rawTenant === "common" ||
    rawTenant === "organizations" ||
    rawTenant === "consumers"
      ? rawTenant
      : "common";

  const rawAppUrl = (process.env.APP_URL || "").trim().replace(/\/+$/, "");
  const forwardedHost = req.get("x-forwarded-host")?.split(",")[0].trim();
  const requestHost = forwardedHost || req.get("host");
  const baseUrl =
    rawAppUrl && rawAppUrl !== "MY_APP_URL"
      ? rawAppUrl
      : requestHost
        ? `${req.protocol}://${requestHost}`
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
    getOAuthConfig(req).redirectUri.startsWith("https://");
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
    getOAuthConfig(req).redirectUri.startsWith("https://");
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

function decodeIdTokenClaims(idToken?: string): {
  email?: string;
  name?: string;
  oid?: string;
} {
  if (!idToken) return {};
  try {
    const parts = idToken.split(".");
    if (parts.length < 2) return {};
    const payload = JSON.parse(
      Buffer.from(parts[1], "base64url").toString("utf8"),
    ) as {
      email?: string;
      preferred_username?: string;
      upn?: string;
      name?: string;
      oid?: string;
      sub?: string;
    };
    const normalizedEmail = normalizeGraphEmail({
      mail: payload.email,
      userPrincipalName: payload.preferred_username || payload.upn,
    });
    return {
      email: normalizedEmail || undefined,
      name: typeof payload.name === "string" ? payload.name : undefined,
      oid:
        typeof payload.oid === "string"
          ? payload.oid
          : typeof payload.sub === "string"
            ? payload.sub
            : undefined,
    };
  } catch {
    return {};
  }
}

export function createApiRouter(accountStore: AccountStore) {
  const router = express.Router();
  const pendingStates = new Map<string, PendingOAuthState>();

  function purgeExpiredStates() {
    const now = Date.now();
    for (const [key, entry] of pendingStates.entries()) {
      if (now - entry.createdAt > STATE_TTL_MS) {
        pendingStates.delete(key);
      }
    }
  }

  function resolveSessionAccount(req: Request): {
    token: string;
    account: AccountRecord;
  } | null {
    const token = extractBearerToken(req);
    if (!token) return null;
    const found = accountStore.getSessionByToken(token);
    if (!found) return null;
    return { token, account: found.account };
  }

  async function ensureValidOutlookAccessToken(
    account: AccountRecord,
    req: Request,
  ): Promise<{ account: AccountRecord; accessToken: string | null }> {
    if (
      account.outlookAccessToken &&
      account.outlookTokenExpiresAt &&
      Date.now() < account.outlookTokenExpiresAt - 60_000
    ) {
      return { account, accessToken: account.outlookAccessToken };
    }

    if (!account.outlookRefreshToken) {
      if (account.outlookAccessToken) {
        const cleared =
          accountStore.updateOutlookTokens(account.id, {
            accessToken: null,
            tokenExpiresAt: null,
          }) || account;
        return { account: cleared, accessToken: null };
      }
      return { account, accessToken: null };
    }

    const { clientId, clientSecret } = getOAuthConfig(req);
    if (!clientId || !clientSecret) {
      return { account, accessToken: null };
    }

    try {
      const body = new URLSearchParams({
        client_id: clientId,
        client_secret: clientSecret,
        grant_type: "refresh_token",
        refresh_token: account.outlookRefreshToken,
        scope: OUTLOOK_SCOPES,
      });
      const tokenRes = await fetch(
        `https://login.microsoftonline.com/${account.authority}/oauth2/v2.0/token`,
        {
          method: "POST",
          headers: { "Content-Type": "application/x-www-form-urlencoded" },
          body,
        },
      );
      if (!tokenRes.ok) {
        const cleared =
          accountStore.updateOutlookTokens(account.id, {
            accessToken: null,
            tokenExpiresAt: null,
          }) || account;
        return { account: cleared, accessToken: null };
      }
      const tokenJson = (await tokenRes.json()) as {
        access_token: string;
        refresh_token?: string;
        expires_in?: number;
      };
      const expiresAt = Date.now() + (tokenJson.expires_in ?? 3600) * 1000;
      const updated =
        accountStore.updateOutlookTokens(account.id, {
          accessToken: tokenJson.access_token,
          refreshToken: tokenJson.refresh_token,
          tokenExpiresAt: expiresAt,
        }) || account;
      return { account: updated, accessToken: tokenJson.access_token };
    } catch {
      return { account, accessToken: null };
    }
  }

  function requireAccountSession(
    req: Request,
    res: Response,
    next: NextFunction,
  ): void {
    const resolved = resolveSessionAccount(req);
    if (!resolved) {
      res.status(401).json({ error: "Account session missing or expired." });
      return;
    }
    const authReq = req as AuthenticatedRequest;
    authReq.authToken = resolved.token;
    authReq.account = resolved.account;
    next();
  }

  function requireOutlookSession(
    req: Request,
    res: Response,
    next: NextFunction,
  ): void {
    const resolved = resolveSessionAccount(req);
    if (!resolved) {
      res.status(401).json({ error: "Outlook session missing or expired." });
      return;
    }
    ensureValidOutlookAccessToken(resolved.account, req)
      .then(({ account, accessToken }) => {
        if (!accessToken) {
          res
            .status(401)
            .json({ error: "Outlook authorization missing or expired." });
          return;
        }
        const authReq = req as AuthenticatedRequest;
        authReq.authToken = resolved.token;
        authReq.account = account;
        authReq.outlookAccessToken = accessToken;
        next();
      })
      .catch(() => {
        res.status(401).json({ error: "Unable to verify Outlook session." });
      });
  }

  // 1. Construct real Microsoft OAuth authorization URL
  router.get("/api/auth/outlook/url", (req: Request, res: Response) => {
    purgeExpiredStates();
    const { clientId, tenantId, redirectUri, configured } = getOAuthConfig(req);
    const requestedAuthority =
      typeof req.query.authority === "string"
        ? req.query.authority.trim().toLowerCase()
        : "";
    const authority: OAuthAuthority =
      requestedAuthority === "consumers" ||
      requestedAuthority === "organizations" ||
      requestedAuthority === "common"
        ? requestedAuthority
        : tenantId;

    if (!configured) {
      res.json({
        configured: false,
        redirectUri,
        message:
          "Microsoft OAuth credentials are not configured yet. Add MICROSOFT_CLIENT_ID and MICROSOFT_CLIENT_SECRET in .env.local (or AI Studio Secrets).",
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

  // 2. Microsoft OAuth callback route -> bridges Outlook OAuth into persistent email-linked Account
  const callbackHandler = async (req: Request, res: Response) => {
    purgeExpiredStates();
    const errorParam =
      typeof req.query.error === "string" ? req.query.error : "";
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
    const { clientId, clientSecret } = getOAuthConfig(req);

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
        id_token?: string;
        expires_in?: number;
      };

      const idClaims = decodeIdTokenClaims(tokenData.id_token);
      let resolvedEmail: string | null = idClaims.email || null;
      let displayName: string | null = idClaims.name || null;
      let microsoftId: string | null = idClaims.oid || null;
      let jobTitle: string | null = null;

      const meRes = await fetch(
        "https://graph.microsoft.com/v1.0/me?$select=id,displayName,mail,otherMails,userPrincipalName,jobTitle",
        {
          headers: { Authorization: `Bearer ${tokenData.access_token}` },
        },
      );

      if (meRes.ok) {
        const me = (await meRes.json()) as {
          id?: string;
          displayName?: string;
          mail?: string;
          otherMails?: string[];
          userPrincipalName?: string;
          jobTitle?: string;
        };
        const graphEmail = normalizeGraphEmail({
          mail: me.mail,
          otherMails: me.otherMails,
          userPrincipalName: me.userPrincipalName,
        });
        if (graphEmail) resolvedEmail = graphEmail;
        if (me.displayName && me.displayName.trim()) {
          displayName = me.displayName.trim();
        }
        if (me.id) microsoftId = me.id;
        if (me.jobTitle) jobTitle = me.jobTitle;
      }

      if (!resolvedEmail) {
        res
          .status(400)
          .send(
            renderPopupCallbackHtml(
              {
                type: "OAUTH_AUTH_ERROR",
                error:
                  "Microsoft did not return an email address for this account.",
              },
              "Email address unavailable",
              "FollowUp AI requires an email-linked Microsoft/Outlook account to create your workspace.",
            ),
          );
        return;
      }

      const tokenExpiresAt = Date.now() + (tokenData.expires_in ?? 3600) * 1000;
      const { account, isNewAccount } = accountStore.upsertOutlookAccount({
        email: resolvedEmail,
        displayName,
        microsoftId,
        jobTitle,
        authority: pending.authority,
        accessToken: tokenData.access_token,
        refreshToken: tokenData.refresh_token,
        tokenExpiresAt,
      });

      const sessionToken = accountStore.createSession(account.id);
      const userProfile: OutlookUserProfile = {
        name: account.displayName,
        email: account.email,
      };
      const publicAccount = toPublicAccount(account);

      setSessionCookie(req, res, sessionToken);
      res.send(
        renderPopupCallbackHtml(
          {
            type: "OAUTH_AUTH_SUCCESS",
            sessionToken,
            user: userProfile,
            account: publicAccount,
            isNewAccount,
          },
          isNewAccount ? "FollowUp AI account created" : "Signed in with Outlook",
          `Signed in as ${account.displayName} (${account.email}). Returning to FollowUp AI...`,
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

  router.get(["/auth/callback", "/auth/callback/"], callbackHandler);

  // 3. Account Auth & Profile API
  router.get("/api/auth/me", async (req: Request, res: Response) => {
    const { configured: oauthConfigured } = getOAuthConfig(req);
    const resolved = resolveSessionAccount(req);
    if (!resolved) {
      res.json({
        authenticated: false,
        outlookConnected: false,
        oauthConfigured,
      });
      return;
    }

    const { account, accessToken } = await ensureValidOutlookAccessToken(
      resolved.account,
      req,
    );
    res.json({
      authenticated: true,
      outlookConnected: Boolean(accessToken),
      oauthConfigured,
      account: toPublicAccount(account),
      user: {
        name: account.displayName,
        email: account.email,
      },
    });
  });

  router.post("/api/auth/demo-login", async (req: Request, res: Response) => {
    const code = typeof req.body?.code === "string" ? req.body.code.trim() : "";
    const requestedEmail =
      typeof req.body?.email === "string" && req.body.email.includes("@")
        ? req.body.email.trim().toLowerCase()
        : "priya.n.cla@outlook.com";

    if (code !== DEMO_MFA_CODE) {
      res.status(401).json({
        error: "Incorrect verification code. Try again (demo code: 246810).",
      });
      return;
    }

    const { account: initialAccount, isNewAccount } =
      accountStore.upsertDemoAccount(requestedEmail);
    const sessionToken = accountStore.createSession(initialAccount.id);
    const { account, accessToken } =
      await ensureValidOutlookAccessToken(initialAccount, req);

    setSessionCookie(req, res, sessionToken);
    res.json({
      authenticated: true,
      sessionToken,
      isNewAccount,
      outlookConnected: Boolean(accessToken),
      account: toPublicAccount(account),
      user: {
        name: account.displayName,
        email: account.email,
      },
    });
  });

  router.post("/api/auth/logout", (req: Request, res: Response) => {
    const token = extractBearerToken(req);
    if (token) {
      accountStore.deleteSessionByToken(token);
    }
    clearSessionCookie(req, res);
    res.json({ loggedOut: true });
  });

  router.patch(
    "/api/account/profile",
    requireAccountSession,
    (req: Request, res: Response) => {
      const authReq = req as AuthenticatedRequest;
      const displayName =
        typeof req.body?.name === "string" ? req.body.name : undefined;
      const role = isValidAccountRole(req.body?.role)
        ? req.body.role
        : undefined;

      const updated = accountStore.updateAccountProfile(authReq.account.id, {
        displayName,
        role,
      });
      if (!updated) {
        res.status(404).json({ error: "Account not found." });
        return;
      }
      res.json({
        account: toPublicAccount(updated),
        user: {
          name: updated.displayName,
          email: updated.email,
        },
      });
    },
  );

  router.get(
    "/api/account/workspace",
    requireAccountSession,
    (req: Request, res: Response) => {
      const authReq = req as AuthenticatedRequest;
      const workspace = accountStore.getWorkspaceState(authReq.account.id);
      res.json({
        email: authReq.account.email,
        accountId: authReq.account.id,
        workspace,
      });
    },
  );

  router.put(
    "/api/account/workspace",
    requireAccountSession,
    (req: Request, res: Response) => {
      const authReq = req as AuthenticatedRequest;
      const workspace = req.body?.workspace;
      if (!workspace || typeof workspace !== "object" || Array.isArray(workspace)) {
        res.status(400).json({ error: "Invalid workspace state payload." });
        return;
      }
      accountStore.saveWorkspaceState(
        authReq.account.id,
        workspace as Record<string, unknown>,
      );
      res.json({ saved: true, email: authReq.account.email });
    },
  );

  // 4. Existing Outlook session, status, live mail, calendar, and disconnect routes
  router.post("/api/outlook/session", async (req: Request, res: Response) => {
    const resolved = resolveSessionAccount(req);
    if (!resolved) {
      res.status(401).json({ error: "Outlook session missing or expired." });
      return;
    }
    setSessionCookie(req, res, resolved.token);
    const { account, accessToken } = await ensureValidOutlookAccessToken(
      resolved.account,
      req,
    );
    res.json({
      connected: Boolean(accessToken),
      authenticated: true,
      user: {
        name: account.displayName,
        email: account.email,
      },
      account: toPublicAccount(account),
    });
  });

  router.get("/api/outlook/status", (req: Request, res: Response) => {
    const resolved = resolveSessionAccount(req);
    if (!resolved) {
      res.json({ connected: false, authenticated: false });
      return;
    }
    ensureValidOutlookAccessToken(resolved.account, req)
      .then(({ account, accessToken }) => {
        res.json({
          connected: Boolean(accessToken),
          authenticated: true,
          user: {
            name: account.displayName,
            email: account.email,
          },
          account: toPublicAccount(account),
        });
      })
      .catch(() => res.json({ connected: false, authenticated: false }));
  });

  router.get(
    "/api/outlook/messages",
    requireOutlookSession,
    async (req: Request, res: Response) => {
      const { outlookAccessToken } = req as AuthenticatedRequest;
      try {
        type GraphMessage = {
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
        };
        const params = new URLSearchParams({
          $top: "100",
          $orderby: "receivedDateTime desc",
          $select:
            "id,subject,from,toRecipients,receivedDateTime,bodyPreview,body,hasAttachments,isRead",
        });
        let nextUrl: string | undefined =
          `https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages?${params.toString()}`;
        const graphMessages: GraphMessage[] = [];
        while (nextUrl) {
          const graphRes = await fetch(nextUrl, {
            headers: {
              Authorization: `Bearer ${outlookAccessToken}`,
              Prefer: 'outlook.body-content-type="text"',
            },
          });
          if (!graphRes.ok) {
            res.status(graphRes.status).json({
              error: "Microsoft Graph refused message read request.",
            });
            return;
          }
          const data = (await graphRes.json()) as {
            value?: GraphMessage[];
            "@odata.nextLink"?: string;
          };
          graphMessages.push(...(data.value ?? []));
          nextUrl = data["@odata.nextLink"];
        }
        const normalizeText = (raw: string): string =>
          raw
            .replace(/\r\n/g, "\n")
            .replace(/[ \t]+\n/g, "\n")
            .replace(/\n{3,}/g, "\n\n")
            .trim();

        const messages = graphMessages.map((msg) => {
          const rawBody =
            msg.body?.contentType === "text" && msg.body?.content
              ? msg.body.content
              : msg.bodyPreview || "";
          return {
            id: msg.id,
            sender:
              msg.from?.emailAddress?.name ||
              msg.from?.emailAddress?.address ||
              "Unknown sender",
            address: msg.from?.emailAddress?.address || "",
            toRecipients: (msg.toRecipients ?? [])
              .map(
                (r) => r.emailAddress?.name || r.emailAddress?.address || "",
              )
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

  router.get(
    "/api/outlook/calendar",
    requireOutlookSession,
    async (req: Request, res: Response) => {
      const { account, outlookAccessToken } = req as AuthenticatedRequest;
      try {
        const singaporeParts = new Intl.DateTimeFormat("en-US", {
          timeZone: "Asia/Singapore",
          year: "numeric",
          month: "numeric",
        }).formatToParts(new Date());
        const year = Number(
          singaporeParts.find((part) => part.type === "year")?.value,
        );
        const month =
          Number(
            singaporeParts.find((part) => part.type === "month")?.value,
          ) - 1;
        const start = new Date(Date.UTC(year, month, -6, -8));
        const end = new Date(Date.UTC(year, month + 1, 8, -8));

        const params = new URLSearchParams({
          startDateTime: start.toISOString(),
          endDateTime: end.toISOString(),
          $select: "id,subject,start,end,location,organizer",
          $orderby: "start/dateTime",
          $top: "100",
        });

        type GraphEvent = {
          id: string;
          subject?: string;
          start?: { dateTime?: string };
          end?: { dateTime?: string };
          location?: { displayName?: string };
          organizer?: { emailAddress?: { name?: string; address?: string } };
        };
        let nextUrl: string | undefined =
          `https://graph.microsoft.com/v1.0/me/calendarView?${params.toString()}`;
        const graphEvents: GraphEvent[] = [];
        while (nextUrl) {
          const graphRes = await fetch(nextUrl, {
            headers: {
              Authorization: `Bearer ${outlookAccessToken}`,
              Prefer: 'outlook.timezone="Singapore Standard Time"',
            },
          });
          if (!graphRes.ok) {
            res.status(graphRes.status).json({
              error: "Microsoft Graph refused calendar read request.",
            });
            return;
          }
          const data = (await graphRes.json()) as {
            value?: GraphEvent[];
            "@odata.nextLink"?: string;
          };
          graphEvents.push(...(data.value ?? []));
          nextUrl = data["@odata.nextLink"];
        }
        const events = graphEvents.map((evt) => ({
          id: evt.id,
          title: evt.subject || "Calendar Event",
          start: evt.start?.dateTime || "",
          end: evt.end?.dateTime || "",
          location: evt.location?.displayName || "Outlook Calendar",
          organizer:
            evt.organizer?.emailAddress?.name ||
            evt.organizer?.emailAddress?.address ||
            account.displayName,
        }));
        res.json({ events });
      } catch {
        res
          .status(502)
          .json({ error: "Unable to fetch calendar from Microsoft Graph." });
      }
    },
  );

  router.post("/api/outlook/disconnect", (req: Request, res: Response) => {
    const resolved = resolveSessionAccount(req);
    const fullLogout = req.query.logout === "true";

    if (resolved) {
      accountStore.updateOutlookTokens(resolved.account.id, {
        accessToken: null,
        tokenExpiresAt: null,
      });
      if (fullLogout) {
        accountStore.deleteSessionByToken(resolved.token);
        clearSessionCookie(req, res);
      }
    } else {
      clearSessionCookie(req, res);
    }

    res.json({ disconnected: true });
  });

  // 5. Objective priority ranking, 2-day cadence reminder scheduler & human-in-the-loop review APIs
  const parseAuthorityRole = (raw: unknown): AuthorityRole => {
    if (
      raw === "Director / Associate Director" ||
      raw === "Manager" ||
      raw === "Staff" ||
      raw === "Admin / IT"
    ) {
      return raw;
    }
    return "Manager";
  };

  router.get("/api/tasks", (_req: Request, res: Response) => {
    const store = readStore();
    res.json({ tasks: store.tasks, emails: store.emails });
  });

  router.post("/api/tasks/sync", (req: Request, res: Response) => {
    const tasks = Array.isArray(req.body?.tasks)
      ? (req.body.tasks as StoredTask[])
      : null;
    if (!tasks) {
      res.status(400).json({ error: "Expected tasks array." });
      return;
    }
    const store = readStore();
    store.tasks = tasks;
    writeStore(store);
    res.json({ synced: tasks.length, ...runReminderSchedulerTick() });
  });

  router.get("/api/emails", (_req: Request, res: Response) => {
    const store = readStore();
    res.json({ emails: store.emails });
  });

  router.get("/api/priority/today", (req: Request, res: Response) => {
    const role = parseAuthorityRole(req.query.role);
    if (role === "Admin / IT") {
      res.status(403).json({ error: "Admin / IT cannot view task content." });
      return;
    }
    const actor =
      typeof req.query.actor === "string" && req.query.actor.trim()
        ? req.query.actor.trim()
        : "Priya Nair";
    res.json(getRankedTodayView(role, actor));
  });

  router.post("/api/priority/score", (req: Request, res: Response) => {
    const role = parseAuthorityRole(req.body?.role);
    if (role === "Admin / IT") {
      res.status(403).json({ error: "Admin / IT cannot view task content." });
      return;
    }
    const actor =
      typeof req.body?.actor === "string" && req.body.actor.trim()
        ? req.body.actor.trim()
        : "Priya Nair";
    const tasks = Array.isArray(req.body?.tasks)
      ? (req.body.tasks as StoredTask[])
      : undefined;
    res.json(getRankedTodayView(role, actor, tasks));
  });

  router.get("/api/settings/cadence", (_req: Request, res: Response) => {
    const store = readStore();
    res.json(store.cadence);
  });

  router.put("/api/settings/cadence", (req: Request, res: Response) => {
    updateCadenceSettings({
      cadenceDays: req.body?.cadenceDays,
      dueSoonEnabled: req.body?.dueSoonEnabled,
      overdueEnabled: req.body?.overdueEnabled,
    });
    res.json(runReminderSchedulerTick());
  });

  router.get("/api/reminders", (_req: Request, res: Response) => {
    res.json(runReminderSchedulerTick());
  });

  router.post("/api/reminders/check", (_req: Request, res: Response) => {
    res.json(runReminderSchedulerTick());
  });

  router.post("/api/reminders/:id/respond", (req: Request, res: Response) => {
    const action = req.body?.action;
    if (action !== "mark_updated" && action !== "snooze" && action !== "dismiss") {
      res.status(400).json({ error: "Invalid reminder action." });
      return;
    }
    const role = parseAuthorityRole(req.body?.role);
    const actor =
      typeof req.body?.actor === "string" && req.body.actor.trim()
        ? req.body.actor.trim()
        : "Priya Nair";
    const result = respondToReminderPrompt(String(req.params.id), {
      action,
      actor,
      role,
      note: typeof req.body?.note === "string" ? req.body.note : undefined,
    });
    if (!result.ok) {
      res.status(result.status).json({ error: result.error });
      return;
    }
    res.json(result);
  });

  router.post("/api/extraction/run", (req: Request, res: Response) => {
    const emails = Array.isArray(req.body?.emails) ? req.body.emails : undefined;
    res.json(runSampleExtraction(emails));
  });

  router.get("/api/review", (req: Request, res: Response) => {
    const role = parseAuthorityRole(req.query.role);
    const actor =
      typeof req.query.actor === "string" && req.query.actor.trim()
        ? req.query.actor.trim()
        : "Priya Nair";
    const ownedEngagements =
      typeof req.query.ownedEngagements === "string" && req.query.ownedEngagements
        ? req.query.ownedEngagements.split("|").filter(Boolean)
        : [];
    const actorTeams =
      typeof req.query.actorTeams === "string" && req.query.actorTeams
        ? req.query.actorTeams.split("|").filter(Boolean)
        : [];
    const data = getAuthorizedReviewQueue(role, actor, ownedEngagements, actorTeams);
    if (!data.authorized) {
      res.status(403).json({
        authorized: false,
        error: "Review queue is restricted to authorised Managers and Directors.",
        pending: [],
        feedbackLog: [],
      });
      return;
    }
    res.json(data);
  });

  router.post("/api/review/:id/decision", (req: Request, res: Response) => {
    const decision = req.body?.decision;
    if (decision !== "confirm" && decision !== "edit" && decision !== "dismiss") {
      res.status(400).json({ error: "Decision must be confirm, edit, or dismiss." });
      return;
    }
    const role = parseAuthorityRole(req.body?.role);
    const actor =
      typeof req.body?.actor === "string" && req.body.actor.trim()
        ? req.body.actor.trim()
        : "Priya Nair";
    const result = decideReviewSuggestion(String(req.params.id), {
      decision,
      actor,
      role,
      edits: req.body?.edits,
      reason: req.body?.reason,
    });
    if (!result.ok) {
      res.status(result.status).json({ error: result.error });
      return;
    }
    res.json(result);
  });

  router.get("/api/feedback", (req: Request, res: Response) => {
    const role = parseAuthorityRole(req.query.role);
    if (role !== "Manager" && role !== "Director / Associate Director") {
      res.status(403).json({ error: "Feedback log is restricted to Managers and Directors." });
      return;
    }
    const store = readStore();
    res.json({ feedbackLog: store.feedbackLog });
  });

  router.post("/api/workflow/reset", (_req: Request, res: Response) => {
    res.json(resetDemoStore());
  });

  return router;
}

async function startServer() {
  const accountStore = new AccountStore();
  const app = express();
  app.set("trust proxy", 1);
  app.use(express.json({ limit: "1mb" }));
  app.use(createApiRouter(accountStore));

  // Periodic in-dashboard reminder scheduler (no emails sent)
  const reminderTimer = setInterval(() => {
    runReminderSchedulerTick();
  }, 60_000);
  reminderTimer.unref();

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
    console.log(`FollowUp AI server listening on http://localhost:${PORT}`);
  });
}

const isDirectRun =
  process.argv[1] &&
  path.resolve(process.argv[1]).toLowerCase() ===
    path.resolve(process.cwd(), "server.ts").toLowerCase();

if (isDirectRun) {
  void startServer();
}
