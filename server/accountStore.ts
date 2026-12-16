import crypto from "node:crypto";
import fs from "node:fs";
import path from "node:path";
import { DatabaseSync } from "node:sqlite";

export type AccountRole =
  | "Director / Associate Director"
  | "Manager"
  | "Staff"
  | "Admin / IT";

export type OAuthAuthority = "common" | "consumers" | "organizations";
export type AuthProviderKind = "outlook" | "demo";

export interface AccountRecord {
  id: string;
  email: string;
  displayName: string;
  microsoftId: string | null;
  jobTitle: string | null;
  role: AccountRole;
  authority: OAuthAuthority;
  authProvider: AuthProviderKind;
  outlookAccessToken: string | null;
  outlookRefreshToken: string | null;
  outlookTokenExpiresAt: number | null;
  workspaceJson: string | null;
  createdAt: number;
  updatedAt: number;
  lastLoginAt: number;
}

export interface PublicAccount {
  id: string;
  email: string;
  name: string;
  role: AccountRole;
  jobTitle: string | null;
  authority: OAuthAuthority;
  authProvider: AuthProviderKind;
  outlookLinked: boolean;
  createdAt: string;
  lastLoginAt: string;
}

export interface SessionWithAccount {
  tokenHash: string;
  sessionExpiresAt: number;
  account: AccountRecord;
}

const SESSION_TTL_MS = 30 * 24 * 60 * 60 * 1000;

const KNOWN_DIRECTORY_ACCOUNTS: Record<
  string,
  { name: string; role: AccountRole }
> = {
  "david.ong@cla.com.sg": {
    name: "David Ong",
    role: "Director / Associate Director",
  },
  "david.ong@cla-demo.com": {
    name: "David Ong",
    role: "Director / Associate Director",
  },
  "priya.n.cla@outlook.com": {
    name: "Priya Nair",
    role: "Manager",
  },
  "priya.nair@cla.com.sg": {
    name: "Priya Nair",
    role: "Manager",
  },
  "priya.nair@cla-demo.com": {
    name: "Priya Nair",
    role: "Manager",
  },
  "jamie.tan@cla.com.sg": {
    name: "Jamie Tan",
    role: "Staff",
  },
  "mei.chen@cla.com.sg": {
    name: "Mei Chen",
    role: "Staff",
  },
  "mei.chen@cla-demo.com": {
    name: "Mei Chen",
    role: "Staff",
  },
  "arjun.rao@cla.com.sg": {
    name: "Arjun Rao",
    role: "Staff",
  },
  "arjun.rao@cla-demo.com": {
    name: "Arjun Rao",
    role: "Staff",
  },
  "sofia.lee@cla.com.sg": {
    name: "Sofia Lee",
    role: "Staff",
  },
  "marcus.wong@cla.com.sg": {
    name: "Marcus Wong",
    role: "Staff",
  },
  "emily.tan@cla.com.sg": {
    name: "Emily Tan",
    role: "Staff",
  },
  "rahul.menon@cla-demo.com": {
    name: "Rahul Menon",
    role: "Staff",
  },
  "ryan.koh@cla.com.sg": {
    name: "Ryan Koh",
    role: "Admin / IT",
  },
};

const VALID_ROLES = new Set<AccountRole>([
  "Director / Associate Director",
  "Manager",
  "Staff",
  "Admin / IT",
]);

export function isValidAccountRole(value: unknown): value is AccountRole {
  return typeof value === "string" && VALID_ROLES.has(value as AccountRole);
}

/**
 * Normalizes Microsoft Graph email / UPN values into a clean lowercase email address.
 * Handles guest `#EXT#` UPN formats like `alice_outlook.com#EXT#@tenant.onmicrosoft.com`.
 */
export function normalizeGraphEmail(input: {
  mail?: string | null;
  otherMails?: string[] | null;
  userPrincipalName?: string | null;
}): string | null {
  const candidates = [
    input.mail,
    ...(Array.isArray(input.otherMails) ? input.otherMails : []),
    input.userPrincipalName,
  ];

  for (const raw of candidates) {
    if (!raw || typeof raw !== "string") continue;
    const trimmed = raw.trim().toLowerCase();
    if (!trimmed) continue;

    if (trimmed.includes("#ext#@")) {
      const extLocal = trimmed.split("#ext#@")[0] || "";
      const lastUnderscore = extLocal.lastIndexOf("_");
      if (lastUnderscore > 0) {
        const reconstructed = `${extLocal.slice(0, lastUnderscore)}@${extLocal.slice(lastUnderscore + 1)}`;
        if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(reconstructed)) {
          return reconstructed;
        }
      }
    }

    if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(trimmed)) {
      return trimmed;
    }
  }

  return null;
}

export function deriveDisplayNameFromEmail(email: string): string {
  const known = KNOWN_DIRECTORY_ACCOUNTS[email.toLowerCase()];
  if (known) return known.name;

  const localPart = (email.split("@")[0] || "Outlook User")
    .replace(/[._-]+/g, " ")
    .replace(/\d+/g, " ")
    .trim();

  if (!localPart) return "Outlook User";

  return localPart
    .split(/\s+/)
    .filter(Boolean)
    .slice(0, 3)
    .map((word) => word.charAt(0).toUpperCase() + word.slice(1).toLowerCase())
    .join(" ");
}

export function inferDirectoryIdentity(
  email: string,
  graphDisplayName?: string | null,
): { displayName: string; role: AccountRole } {
  const normalizedEmail = email.trim().toLowerCase();
  const known = KNOWN_DIRECTORY_ACCOUNTS[normalizedEmail];
  const cleanedGraphName =
    graphDisplayName &&
    graphDisplayName.trim() &&
    graphDisplayName.trim().toLowerCase() !== "microsoft user"
      ? graphDisplayName.trim()
      : null;

  return {
    displayName:
      cleanedGraphName || known?.name || deriveDisplayNameFromEmail(normalizedEmail),
    role: known?.role || "Manager",
  };
}

export function toPublicAccount(account: AccountRecord): PublicAccount {
  return {
    id: account.id,
    email: account.email,
    name: account.displayName,
    role: account.role,
    jobTitle: account.jobTitle,
    authority: account.authority,
    authProvider: account.authProvider,
    outlookLinked: Boolean(
      account.outlookAccessToken || account.outlookRefreshToken,
    ),
    createdAt: new Date(account.createdAt).toISOString(),
    lastLoginAt: new Date(account.lastLoginAt).toISOString(),
  };
}

function hashSessionToken(rawToken: string): string {
  return crypto.createHash("sha256").update(rawToken).digest("hex");
}

interface RawAccountRow {
  id: string;
  email: string;
  display_name: string;
  microsoft_id: string | null;
  job_title: string | null;
  role: string;
  authority: string;
  auth_provider: string;
  outlook_access_token: string | null;
  outlook_refresh_token: string | null;
  outlook_token_expires_at: number | null;
  workspace_json: string | null;
  created_at: number;
  updated_at: number;
  last_login_at: number;
}

function mapRowToAccount(row: RawAccountRow): AccountRecord {
  const role: AccountRole = isValidAccountRole(row.role) ? row.role : "Manager";
  const authority: OAuthAuthority =
    row.authority === "consumers" ||
    row.authority === "organizations" ||
    row.authority === "common"
      ? row.authority
      : "common";
  const authProvider: AuthProviderKind =
    row.auth_provider === "demo" ? "demo" : "outlook";

  return {
    id: row.id,
    email: row.email,
    displayName: row.display_name,
    microsoftId: row.microsoft_id,
    jobTitle: row.job_title,
    role,
    authority,
    authProvider,
    outlookAccessToken: row.outlook_access_token,
    outlookRefreshToken: row.outlook_refresh_token,
    outlookTokenExpiresAt: row.outlook_token_expires_at,
    workspaceJson: row.workspace_json,
    createdAt: Number(row.created_at),
    updatedAt: Number(row.updated_at),
    lastLoginAt: Number(row.last_login_at),
  };
}

export class AccountStore {
  private readonly db: DatabaseSync;

  constructor(customDbPath?: string) {
    const resolvedPath =
      customDbPath ||
      process.env.ACCOUNTS_DB_PATH ||
      path.resolve(process.cwd(), "instance", "accounts.db");

    if (resolvedPath !== ":memory:") {
      fs.mkdirSync(path.dirname(resolvedPath), { recursive: true });
    }

    this.db = new DatabaseSync(resolvedPath);
    this.db.exec("PRAGMA journal_mode = WAL;");
    this.db.exec("PRAGMA foreign_keys = ON;");
    this.migrate();
  }

  private migrate(): void {
    this.db.exec(`
      CREATE TABLE IF NOT EXISTS accounts (
        id TEXT PRIMARY KEY,
        email TEXT NOT NULL UNIQUE,
        display_name TEXT NOT NULL,
        microsoft_id TEXT,
        job_title TEXT,
        role TEXT NOT NULL DEFAULT 'Manager',
        authority TEXT NOT NULL DEFAULT 'common',
        auth_provider TEXT NOT NULL DEFAULT 'outlook',
        outlook_access_token TEXT,
        outlook_refresh_token TEXT,
        outlook_token_expires_at INTEGER,
        workspace_json TEXT,
        created_at INTEGER NOT NULL,
        updated_at INTEGER NOT NULL,
        last_login_at INTEGER NOT NULL
      );

      CREATE INDEX IF NOT EXISTS idx_accounts_email ON accounts(email);
      CREATE INDEX IF NOT EXISTS idx_accounts_microsoft_id ON accounts(microsoft_id);

      CREATE TABLE IF NOT EXISTS auth_sessions (
        token_hash TEXT PRIMARY KEY,
        account_id TEXT NOT NULL REFERENCES accounts(id) ON DELETE CASCADE,
        session_expires_at INTEGER NOT NULL,
        created_at INTEGER NOT NULL,
        last_active_at INTEGER NOT NULL
      );

      CREATE INDEX IF NOT EXISTS idx_auth_sessions_account_id ON auth_sessions(account_id);
    `);
  }

  getAccountByEmail(email: string): AccountRecord | null {
    const normalized = email.trim().toLowerCase();
    const stmt = this.db.prepare("SELECT * FROM accounts WHERE email = ?");
    const row = stmt.get(normalized) as RawAccountRow | undefined;
    return row ? mapRowToAccount(row) : null;
  }

  getAccountById(id: string): AccountRecord | null {
    const stmt = this.db.prepare("SELECT * FROM accounts WHERE id = ?");
    const row = stmt.get(id) as RawAccountRow | undefined;
    return row ? mapRowToAccount(row) : null;
  }

  /**
   * Bridges a real Microsoft/Outlook OAuth login into a persistent email-linked Account.
   * Creates the account on first login (auto-matching known emails or defaulting to Manager),
   * or updates tokens & profile metadata on returning logins while preserving role and workspace data.
   */
  upsertOutlookAccount(params: {
    email: string;
    displayName?: string | null;
    microsoftId?: string | null;
    jobTitle?: string | null;
    authority: OAuthAuthority;
    accessToken: string;
    refreshToken?: string | null;
    tokenExpiresAt: number;
  }): { account: AccountRecord; isNewAccount: boolean } {
    const normalizedEmail = params.email.trim().toLowerCase();
    const now = Date.now();
    const inferred = inferDirectoryIdentity(normalizedEmail, params.displayName);
    const existing = this.getAccountByEmail(normalizedEmail);

    if (!existing) {
      const id = `acct_${crypto.randomBytes(12).toString("hex")}`;
      const insert = this.db.prepare(`
        INSERT INTO accounts (
          id, email, display_name, microsoft_id, job_title, role,
          authority, auth_provider, outlook_access_token, outlook_refresh_token,
          outlook_token_expires_at, workspace_json, created_at, updated_at, last_login_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, 'outlook', ?, ?, ?, NULL, ?, ?, ?)
      `);
      insert.run(
        id,
        normalizedEmail,
        inferred.displayName,
        params.microsoftId || null,
        params.jobTitle || null,
        inferred.role,
        params.authority,
        params.accessToken,
        params.refreshToken || null,
        params.tokenExpiresAt,
        now,
        now,
        now,
      );
      return {
        account: this.getAccountById(id)!,
        isNewAccount: true,
      };
    }

    const nextDisplayName =
      params.displayName &&
      params.displayName.trim() &&
      params.displayName.trim().toLowerCase() !== "microsoft user"
        ? params.displayName.trim()
        : existing.displayName || inferred.displayName;

    const update = this.db.prepare(`
      UPDATE accounts
      SET display_name = ?,
          microsoft_id = COALESCE(?, microsoft_id),
          job_title = COALESCE(?, job_title),
          authority = ?,
          auth_provider = 'outlook',
          outlook_access_token = ?,
          outlook_refresh_token = COALESCE(?, outlook_refresh_token),
          outlook_token_expires_at = ?,
          updated_at = ?,
          last_login_at = ?
      WHERE id = ?
    `);
    update.run(
      nextDisplayName,
      params.microsoftId || null,
      params.jobTitle || null,
      params.authority,
      params.accessToken,
      params.refreshToken || null,
      params.tokenExpiresAt,
      now,
      now,
      existing.id,
    );

    return {
      account: this.getAccountById(existing.id)!,
      isNewAccount: false,
    };
  }

  /**
   * Secondary offline Demo Login account initializer (does not overwrite existing Outlook OAuth tokens).
   */
  upsertDemoAccount(email = "priya.n.cla@outlook.com"): {
    account: AccountRecord;
    isNewAccount: boolean;
  } {
    const normalizedEmail = email.trim().toLowerCase();
    const now = Date.now();
    const inferred = inferDirectoryIdentity(normalizedEmail);
    const existing = this.getAccountByEmail(normalizedEmail);

    if (!existing) {
      const id = `acct_${crypto.randomBytes(12).toString("hex")}`;
      const insert = this.db.prepare(`
        INSERT INTO accounts (
          id, email, display_name, microsoft_id, job_title, role,
          authority, auth_provider, outlook_access_token, outlook_refresh_token,
          outlook_token_expires_at, workspace_json, created_at, updated_at, last_login_at
        ) VALUES (?, ?, ?, NULL, NULL, ?, 'common', 'demo', NULL, NULL, NULL, NULL, ?, ?, ?)
      `);
      insert.run(
        id,
        normalizedEmail,
        inferred.displayName,
        inferred.role,
        now,
        now,
        now,
      );
      return {
        account: this.getAccountById(id)!,
        isNewAccount: true,
      };
    }

    this.db
      .prepare("UPDATE accounts SET last_login_at = ?, updated_at = ? WHERE id = ?")
      .run(now, now, existing.id);

    return {
      account: this.getAccountById(existing.id)!,
      isNewAccount: false,
    };
  }

  createSession(accountId: string): string {
    this.purgeExpiredSessions();
    const rawToken = crypto.randomBytes(32).toString("hex");
    const tokenHash = hashSessionToken(rawToken);
    const now = Date.now();
    const expiresAt = now + SESSION_TTL_MS;

    this.db
      .prepare(`
        INSERT INTO auth_sessions (token_hash, account_id, session_expires_at, created_at, last_active_at)
        VALUES (?, ?, ?, ?, ?)
      `)
      .run(tokenHash, accountId, expiresAt, now, now);

    return rawToken;
  }

  getSessionByToken(rawToken: string): SessionWithAccount | null {
    const tokenHash = hashSessionToken(rawToken);
    const now = Date.now();
    const row = this.db
      .prepare(`
        SELECT s.token_hash, s.session_expires_at, a.*
        FROM auth_sessions s
        JOIN accounts a ON a.id = s.account_id
        WHERE s.token_hash = ?
      `)
      .get(tokenHash) as
      | (RawAccountRow & { token_hash: string; session_expires_at: number })
      | undefined;

    if (!row) return null;

    if (Number(row.session_expires_at) <= now) {
      this.deleteSessionByToken(rawToken);
      return null;
    }

    this.db
      .prepare("UPDATE auth_sessions SET last_active_at = ? WHERE token_hash = ?")
      .run(now, tokenHash);

    return {
      tokenHash: row.token_hash,
      sessionExpiresAt: Number(row.session_expires_at),
      account: mapRowToAccount(row),
    };
  }

  deleteSessionByToken(rawToken: string): void {
    const tokenHash = hashSessionToken(rawToken);
    this.db
      .prepare("DELETE FROM auth_sessions WHERE token_hash = ?")
      .run(tokenHash);
  }

  purgeExpiredSessions(): void {
    this.db
      .prepare("DELETE FROM auth_sessions WHERE session_expires_at <= ?")
      .run(Date.now());
  }

  updateOutlookTokens(
    accountId: string,
    tokens: {
      accessToken: string | null;
      refreshToken?: string | null;
      tokenExpiresAt: number | null;
    },
  ): AccountRecord | null {
    const now = Date.now();
    if (tokens.accessToken === null) {
      this.db
        .prepare(`
          UPDATE accounts
          SET outlook_access_token = NULL,
              outlook_refresh_token = NULL,
              outlook_token_expires_at = NULL,
              updated_at = ?
          WHERE id = ?
        `)
        .run(now, accountId);
    } else {
      this.db
        .prepare(`
          UPDATE accounts
          SET outlook_access_token = ?,
              outlook_refresh_token = COALESCE(?, outlook_refresh_token),
              outlook_token_expires_at = ?,
              updated_at = ?
          WHERE id = ?
        `)
        .run(
          tokens.accessToken,
          tokens.refreshToken || null,
          tokens.tokenExpiresAt,
          now,
          accountId,
        );
    }
    return this.getAccountById(accountId);
  }

  updateAccountProfile(
    accountId: string,
    updates: { displayName?: string; role?: AccountRole },
  ): AccountRecord | null {
    const existing = this.getAccountById(accountId);
    if (!existing) return null;

    const nextName =
      updates.displayName && updates.displayName.trim()
        ? updates.displayName.trim().slice(0, 120)
        : existing.displayName;
    const nextRole = isValidAccountRole(updates.role)
      ? updates.role
      : existing.role;

    this.db
      .prepare(`
        UPDATE accounts
        SET display_name = ?, role = ?, updated_at = ?
        WHERE id = ?
      `)
      .run(nextName, nextRole, Date.now(), accountId);

    return this.getAccountById(accountId);
  }

  getWorkspaceState(accountId: string): Record<string, unknown> | null {
    const account = this.getAccountById(accountId);
    if (!account || !account.workspaceJson) return null;
    try {
      const parsed = JSON.parse(account.workspaceJson);
      return parsed && typeof parsed === "object"
        ? (parsed as Record<string, unknown>)
        : null;
    } catch {
      return null;
    }
  }

  saveWorkspaceState(
    accountId: string,
    workspace: Record<string, unknown>,
  ): boolean {
    const serialized = JSON.stringify(workspace);
    const result = this.db
      .prepare(`
        UPDATE accounts
        SET workspace_json = ?, updated_at = ?
        WHERE id = ?
      `)
      .run(serialized, Date.now(), accountId);
    return Number(result.changes) > 0;
  }
}
