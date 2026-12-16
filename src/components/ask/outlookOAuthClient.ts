export type AccountRole =
  | "Director / Associate Director"
  | "Manager"
  | "Staff"
  | "Admin / IT";

export interface OutlookAuthorizedUser {
  name: string;
  email: string;
}

export interface LinkedAccount {
  id: string;
  email: string;
  name: string;
  role: AccountRole;
  jobTitle: string | null;
  authority: "common" | "consumers" | "organizations";
  authProvider: "outlook" | "demo";
  outlookLinked: boolean;
  createdAt: string;
  lastLoginAt: string;
}

export interface AuthSessionStatus {
  authenticated: boolean;
  outlookConnected: boolean;
  oauthConfigured?: boolean;
  account?: LinkedAccount;
  user?: OutlookAuthorizedUser;
}

export interface LiveOutlookMessage {
  id: string;
  sender: string;
  address: string;
  toRecipients?: string[];
  subject: string;
  receivedAt: string;
  bodyPreview: string;
  bodyText?: string;
  isRead?: boolean;
  hasAttachments: boolean;
}

export interface LiveOutlookEvent {
  id: string;
  title: string;
  start: string;
  end: string;
  location: string;
  organizer: string;
}

export interface OutlookAuthStartResult {
  status: "opened" | "not_configured" | "popup_blocked" | "error";
  redirectUri?: string;
  message?: string;
}

// Held strictly in JS memory (never localStorage or sessionStorage)
let inMemorySessionToken: string | null = null;
let inMemoryUser: OutlookAuthorizedUser | null = null;
let inMemoryAccount: LinkedAccount | null = null;

export function getInMemoryOutlookSession(): {
  token: string | null;
  user: OutlookAuthorizedUser | null;
  account: LinkedAccount | null;
} {
  return {
    token: inMemorySessionToken,
    user: inMemoryUser,
    account: inMemoryAccount,
  };
}

export function clearInMemoryOutlookSession(): void {
  inMemorySessionToken = null;
  inMemoryUser = null;
  inMemoryAccount = null;
}

export function setInMemoryOutlookSession(
  token: string,
  user: OutlookAuthorizedUser,
  account?: LinkedAccount | null,
): void {
  inMemorySessionToken = token;
  inMemoryUser = user;
  if (account !== undefined) {
    inMemoryAccount = account;
  }
}

export async function startOutlookOAuthPopup(
  authority?: "common" | "consumers" | "organizations",
): Promise<OutlookAuthStartResult> {
  try {
    const query = authority ? `?authority=${encodeURIComponent(authority)}` : "";
    const res = await fetch(`/api/auth/outlook/url${query}`);
    if (!res.ok) {
      return {
        status: "error",
        message: "Unable to request Outlook authorization URL from server.",
      };
    }

    const data = (await res.json()) as {
      configured: boolean;
      url?: string;
      redirectUri?: string;
      message?: string;
    };

    if (!data.configured || !data.url) {
      return {
        status: "not_configured",
        redirectUri: data.redirectUri,
        message:
          data.message ||
          "Microsoft OAuth Client ID and Client Secret are required in .env.local.",
      };
    }

    const popup = window.open(
      data.url,
      "outlook_oauth_popup",
      "width=600,height=720",
    );

    if (!popup) {
      return {
        status: "popup_blocked",
        message:
          "Popup was blocked. Please allow popups for this site to sign in with Microsoft.",
      };
    }

    return {
      status: "opened",
      redirectUri: data.redirectUri,
    };
  } catch {
    return {
      status: "error",
      message: "Network error while starting Outlook authorization.",
    };
  }
}

function buildAuthHeaders(includeJson = false): HeadersInit {
  const headers: Record<string, string> = {};
  if (inMemorySessionToken) {
    headers.Authorization = `Bearer ${inMemorySessionToken}`;
  }
  if (includeJson) {
    headers["Content-Type"] = "application/json";
  }
  return headers;
}

export async function syncOutlookCookieSession(token: string): Promise<void> {
  if (!token) return;
  try {
    await fetch("/api/outlook/session", {
      method: "POST",
      credentials: "include",
      headers: { Authorization: `Bearer ${token}` },
    });
  } catch {
    // Best-effort cookie sync
  }
}

export async function fetchCurrentAccountSession(): Promise<AuthSessionStatus> {
  try {
    const res = await fetch("/api/auth/me", {
      credentials: "include",
      headers: buildAuthHeaders(),
    });
    if (!res.ok) {
      return { authenticated: false, outlookConnected: false };
    }
    const data = (await res.json()) as AuthSessionStatus;
    if (data.authenticated && data.user) {
      inMemoryUser = data.user;
    }
    if (data.authenticated && data.account) {
      inMemoryAccount = data.account;
    }
    return {
      authenticated: Boolean(data.authenticated),
      outlookConnected: Boolean(data.outlookConnected),
      oauthConfigured: data.oauthConfigured,
      account: data.account,
      user: data.user,
    };
  } catch {
    return { authenticated: false, outlookConnected: false };
  }
}

export async function loginWithDemoCode(
  code: string,
  email?: string,
): Promise<{
  ok: boolean;
  error?: string;
  sessionToken?: string;
  outlookConnected: boolean;
  account?: LinkedAccount;
  user?: OutlookAuthorizedUser;
  isNewAccount?: boolean;
}> {
  try {
    const res = await fetch("/api/auth/demo-login", {
      method: "POST",
      credentials: "include",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ code, email }),
    });
    const data = (await res.json().catch(() => ({}))) as {
      error?: string;
      sessionToken?: string;
      outlookConnected?: boolean;
      account?: LinkedAccount;
      user?: OutlookAuthorizedUser;
      isNewAccount?: boolean;
    };
    if (!res.ok || !data.account || !data.user) {
      return {
        ok: false,
        outlookConnected: false,
        error: data.error || "Unable to verify demo code.",
      };
    }
    if (data.sessionToken) {
      setInMemoryOutlookSession(data.sessionToken, data.user, data.account);
    }
    return {
      ok: true,
      sessionToken: data.sessionToken,
      outlookConnected: Boolean(data.outlookConnected),
      account: data.account,
      user: data.user,
      isNewAccount: data.isNewAccount,
    };
  } catch {
    return {
      ok: false,
      outlookConnected: false,
      error: "Network error while signing in.",
    };
  }
}

export async function logoutAccountSession(): Promise<void> {
  const headers = buildAuthHeaders();
  clearInMemoryOutlookSession();
  try {
    await fetch("/api/auth/logout", {
      method: "POST",
      credentials: "include",
      headers,
    });
  } catch {
    // Ignore cleanup network errors
  }
}

export async function updateAccountProfileOnServer(updates: {
  name?: string;
  role?: AccountRole;
}): Promise<LinkedAccount | null> {
  try {
    const res = await fetch("/api/account/profile", {
      method: "PATCH",
      credentials: "include",
      headers: buildAuthHeaders(true),
      body: JSON.stringify(updates),
    });
    if (!res.ok) return null;
    const data = (await res.json()) as {
      account?: LinkedAccount;
      user?: OutlookAuthorizedUser;
    };
    if (data.account) inMemoryAccount = data.account;
    if (data.user) inMemoryUser = data.user;
    return data.account ?? null;
  } catch {
    return null;
  }
}

export async function fetchAccountWorkspace(): Promise<Record<
  string,
  unknown
> | null> {
  try {
    const res = await fetch("/api/account/workspace", {
      credentials: "include",
      headers: buildAuthHeaders(),
    });
    if (!res.ok) return null;
    const data = (await res.json()) as {
      workspace?: Record<string, unknown> | null;
    };
    return data.workspace && typeof data.workspace === "object"
      ? data.workspace
      : null;
  } catch {
    return null;
  }
}

export async function saveAccountWorkspace(
  workspace: Record<string, unknown>,
): Promise<boolean> {
  try {
    const res = await fetch("/api/account/workspace", {
      method: "PUT",
      credentials: "include",
      headers: buildAuthHeaders(true),
      body: JSON.stringify({ workspace }),
    });
    return res.ok;
  } catch {
    return false;
  }
}

export async function fetchOutlookConnectionStatus(): Promise<{
  connected: boolean;
  authenticated?: boolean;
  user?: OutlookAuthorizedUser;
  account?: LinkedAccount;
}> {
  try {
    const res = await fetch("/api/outlook/status", {
      credentials: "include",
      headers: buildAuthHeaders(),
    });
    if (!res.ok) return { connected: false };
    const data = (await res.json()) as {
      connected?: boolean;
      authenticated?: boolean;
      user?: OutlookAuthorizedUser;
      account?: LinkedAccount;
    };
    if (data.user) {
      inMemoryUser = data.user;
    }
    if (data.account) {
      inMemoryAccount = data.account;
    }
    return {
      connected: Boolean(data.connected),
      authenticated: data.authenticated,
      user: data.user,
      account: data.account,
    };
  } catch {
    return { connected: false };
  }
}

export async function fetchLiveOutlookMessagesWithStatus(): Promise<{
  messages: LiveOutlookMessage[];
  unauthorized: boolean;
}> {
  try {
    const res = await fetch("/api/outlook/messages", {
      credentials: "include",
      headers: buildAuthHeaders(),
    });
    if (res.status === 401) {
      return { messages: [], unauthorized: true };
    }
    if (!res.ok) return { messages: [], unauthorized: false };
    const data = (await res.json()) as { messages?: LiveOutlookMessage[] };
    return { messages: data.messages ?? [], unauthorized: false };
  } catch {
    return { messages: [], unauthorized: false };
  }
}

export async function fetchLiveOutlookMessages(): Promise<
  LiveOutlookMessage[]
> {
  const { messages } = await fetchLiveOutlookMessagesWithStatus();
  return messages;
}

export async function fetchLiveOutlookCalendar(): Promise<LiveOutlookEvent[]> {
  try {
    const res = await fetch("/api/outlook/calendar", {
      credentials: "include",
      headers: buildAuthHeaders(),
    });
    if (!res.ok) return [];
    const data = (await res.json()) as { events?: LiveOutlookEvent[] };
    return data.events ?? [];
  } catch {
    return [];
  }
}

export async function disconnectOutlookSession(): Promise<void> {
  const headers = buildAuthHeaders();
  try {
    await fetch("/api/outlook/disconnect", {
      method: "POST",
      credentials: "include",
      headers,
    });
  } catch {
    // Ignore cleanup network errors
  }
}
