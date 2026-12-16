export interface OutlookAuthorizedUser {
  name: string;
  email: string;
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

export function getInMemoryOutlookSession(): {
  token: string | null;
  user: OutlookAuthorizedUser | null;
} {
  return {
    token: inMemorySessionToken,
    user: inMemoryUser,
  };
}

export function clearInMemoryOutlookSession(): void {
  inMemorySessionToken = null;
  inMemoryUser = null;
}

export function setInMemoryOutlookSession(
  token: string,
  user: OutlookAuthorizedUser,
): void {
  inMemorySessionToken = token;
  inMemoryUser = user;
}

export async function startOutlookOAuthPopup(
  authority?: "common" | "consumers",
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
          "Microsoft OAuth Client ID and Client Secret are required in AI Studio Secrets.",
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
        message: "Popup was blocked. Please allow popups for this site to authorize in Outlook.",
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

function buildAuthHeaders(): HeadersInit {
  return inMemorySessionToken
    ? { Authorization: `Bearer ${inMemorySessionToken}` }
    : {};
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

export async function fetchOutlookConnectionStatus(): Promise<{
  connected: boolean;
  user?: OutlookAuthorizedUser;
}> {
  try {
    const res = await fetch("/api/outlook/status", {
      credentials: "include",
      headers: buildAuthHeaders(),
    });
    if (!res.ok) return { connected: false };
    const data = (await res.json()) as {
      connected?: boolean;
      user?: OutlookAuthorizedUser;
    };
    if (data.connected && data.user) {
      inMemoryUser = data.user;
    }
    return {
      connected: Boolean(data.connected),
      user: data.user,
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

export async function fetchLiveOutlookMessages(): Promise<LiveOutlookMessage[]> {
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
  clearInMemoryOutlookSession();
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
