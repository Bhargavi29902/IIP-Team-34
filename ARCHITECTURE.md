# FollowUp AI — Target Azure Architecture

> **Demo Note:** The current interactive prototype runs exclusively in the browser using hardcoded mock data and simulated streams (`src/mockData.ts`, `src/mockStream.ts`). It does not make real network calls, does not authenticate with Entra ID, and is not a certified or compliant production deployment.

## 1. High-Level Request & Data Flow

```text
Browser (React SPA)
  │  • User asks a question on the Ask AI page
  │  • Sends only role context + question (no raw credentials)
  ▼
API Layer (Server-Side Backend-for-Frontend / Azure App Service)
  │  • Validates Entra ID session token & enforces RBAC (Manager vs Staff)
  │  • Retrieves delegated access tokens via OBO (On-Behalf-Of) flow
  │  • Reads configuration/secrets from Azure Key Vault
  ▼
Microsoft Entra ID Auth
  │  • Issues OIDC ID tokens & OAuth2 access tokens
  │  • Enforces MFA, Conditional Access, and group/engagement membership
  ▼
Microsoft Graph (Outlook & Teams)
  │  • Mail.Read (delegated) — message subject, sender, date, body text only
  │  • Calendars.Read (delegated) — today's meeting schedule
  │  • Teams scopes reviewed with IT (ChannelMessage.Read.All is NOT assumed;
  │    prefer least-privilege Chat.Read / delegated user-scoped permissions)
  │  • Attachments and personal/private messages are excluded
  ▼
PDPA Minimisation & Masking Boundary (Server-Side Pre-Processor)
  │  • Redacts emails (p***@client.com), phone numbers (****), NRIC/FIN (****)
  │  • Strips attachments and non-task personal chatter before LLM call
  ▼
Azure OpenAI (Southeast Asia — Singapore Region)
  │  • Endpoint, deployment, and API key loaded via server-side env / Key Vault
  │  • Enterprise tenant boundary: zero prompt retention, no training on firm data
  │  • Structured JSON response returned to API layer -> streamed to Browser
```

## 2. Secrets & Key Management

- **Zero Frontend Secrets:** `AZURE_OPENAI_API_KEY`, `AZURE_OPENAI_ENDPOINT`, `AZURE_OPENAI_DEPLOYMENT`, and Entra client secrets are never bundled into Vite client code (`VITE_*` variables are not used for secrets).
- **Azure Key Vault:** In production, the server-side API layer authenticates via Managed Identity to Azure Key Vault to fetch Azure OpenAI keys and OAuth client credentials.
- **Adapter Pattern in Prototype:**
  - `src/components/ask/aiProvider.ts`: `AiProvider` interface with `MockProvider` active and `AzureOpenAiProvider` stubbed (throws `"Azure OpenAI provider is not enabled"`).
  - `src/components/ask/graphAdapter.ts`: `MicrosoftGraphAdapter` interface with `MockGraphAdapter` active and `GraphApiAdapter` stubbed with delegated read-only scope notes for IT security review.

## 3. PDPA (Singapore) & Audit Logging Controls

- **Consent & Purpose Limitation:** First-use consent dialog explains Outlook/Teams message scanning for task/reminder suggestions and allows withdrawal at any time.
- **Role-Based Access Control (RBAC):**
  - **Staff** can view only tasks assigned to them; `"Show full"` unmasking is hidden.
  - **Manager** can view team tasks and toggle `"Show full"` when authorised (explicitly recorded in the Activity log).
- **Human-in-the-Loop:** Every AI-extracted task displays `"AI suggestion, please verify"` and requires explicit Confirm, Edit, or Dismiss before becoming final.
- **Content-Free Audit Logs:** Audit entries record timestamp, user, and action category (e.g. `"Asked: What's overdue?"`, `"Confirmed task"`, `"Viewed full email address"`). Raw message bodies, quotes, and personal identifiers are **never** written to logs.
- **Data Retention & Withdrawal:** Sample retention is 90 days; `"Disconnect Outlook and delete my data"` clears local session chat state and revokes the active connection flag.
