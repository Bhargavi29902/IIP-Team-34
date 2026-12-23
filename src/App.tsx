import { useEffect, useMemo, useRef, useState } from "react"
import * as pdfjsLib from "pdfjs-dist"
import pdfWorkerUrl from "pdfjs-dist/build/pdf.worker.min.mjs?url"
import { AskAI } from "./pages/AskAI"
import {
  disconnectOutlookSession,
  fetchAccountWorkspace,
  fetchCurrentAccountSession,
  fetchLiveOutlookCalendar,
  fetchLiveOutlookMessagesWithStatus,
  getInMemoryOutlookSession,
  loginWithDemoCode,
  logoutAccountSession,
  saveAccountWorkspace,
  setInMemoryOutlookSession,
  startOutlookOAuthPopup,
  syncOutlookCookieSession,
  updateAccountProfileOnServer,
  type LinkedAccount,
  type LiveOutlookEvent,
  type LiveOutlookMessage,
  type OutlookAuthorizedUser,
} from "./components/ask/outlookOAuthClient"
import {
  PRIYA_DEFAULT_MAILBOX_USER,
  mapLiveOutlookMessageToMailboxEmail,
  type MailboxEmail,
} from "./components/ask/liveMailboxMapper"
import {
  getDueCountdownMeta,
  getSingaporeDateKey,
  parseTaskDueDate,
  sgDateKeyOffset,
  syncDueDateNotifications,
  type DueNotificationKind,
} from "./dueReminders"

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl

const DEMO_TIME_ZONE = "Asia/Singapore"
const formatSingaporeTime = (
  value: Date | string,
  options: Intl.DateTimeFormatOptions,
) => {
  const parsed = typeof value === "string" ? new Date(value) : value
  if (Number.isNaN(parsed.getTime())) {
    return typeof value === "string" ? value : ""
  }
  return new Intl.DateTimeFormat("en-SG", {
    ...options,
    timeZone: DEMO_TIME_ZONE,
  }).format(parsed)
}

type Page = "login" | "permissions" | "onboarding" | "dashboard" | "tasks" | "review" | "askAi" | "engagements" | "team" | "calendar" | "reports" | "settings" | "security" | "audit" | "outlook" | "import" | "mailbox" | "scope" | "edge" | "aiLab" | "notfound"
type Role = "Director / Associate Director" | "Manager" | "Staff" | "Admin / IT"
type Person = {
  name: string
  role: "Director" | "Manager" | "Staff" | "Admin"
  email: string
  projects: string[]
}
type AppNotification = {
  id: number
  person: string
  title: string
  taskId?: number
  unread: boolean
  createdAt: string
  kind?: DueNotificationKind
  dueDaysLeft?: number
  dedupeKey?: string
  dueDateKey?: string
}
type TaskStatus = "To do" | "In progress" | "With colleague for review" | "With client for review" | "Pending clarification" | "On hold" | "Completed"
type AuditSource = "Manual change" | "AI suggestion approved" | "Reminder"
type AuditEntry = {
  id: number
  category: "Status" | "Owner and holder" | "Deadline"
  actor: string
  role: Role
  at: string
  change: string
  reason: string
  source: AuditSource
  integrityFailed?: boolean
}
type TaskRecord = {
  id: number
  title: string
  engagement: string
  owner: string
  manager: string
  due: string
  status: TaskStatus
  priority: string
  holder: string
  type: string
  overdue?: boolean
  waitingSince?: string
  nextFollowUp?: string
  sourceDeleted?: boolean
  reassignmentCount?: number
  reviewer?: string
  sourceEmail?: string
  history: AuditEntry[]
}
type AppConfig = {
  maxFileSizeMB: number
  maxPages: number
  maxPastedCharacters: number
  allowedExtensions: string[]
  trustedDomains: string[]
  clientNames: string[]
  shortenerDomains: string[]
  injectionPhrases: string[]
  phishingPhrases: string[]
  reminderLeadMinutes: number
  timeZone: string
  reducedMotion: boolean
}
type ImportStatus = "Processing" | "Needs review" | "Failed"
type ImportFingerprint = {
  hash: string
  timestamp: string
}
type ImportHistoryRecord = {
  id: number
  name: string
  size: number
  timestamp: string
  status: ImportStatus
  sample: boolean
  fingerprints: ImportFingerprint[]
}
type ParsedEmail = {
  id: string
  sender: string
  fromAddress: string
  replyTo: string
  subject: string
  body: string
  safeBody: string
  attachmentCount: number
  fingerprint: string
  duplicateAt?: string
  reasons: string[]
  risk: "Safe" | "Suspicious" | "Likely phishing"
  riskScore: number
  approved: boolean
  quarantined: boolean
  decision?: "Approved" | "Marked safe"
}
type MaskCounts = {
  nric: number
  phone: number
  email: number
  dob: number
  client: number
}
type ImportedReviewItem = {
  id: string
  sender: string
  subject: string
  title: string
  body: string
  risk: ParsedEmail["risk"]
  importedAt: string
  reviewed?: boolean
  owner?: string
  deadline?: string
  priority?: string
  project?: string
  label?: "Task" | "Unclear"
  confidence?: number
}
type Modal = null | "clarify" | "reject" | "reassign" | "close" | "flagManagers" | "assignTask" | "export" | "meeting" | "session" | "invite" | "revokeOutlook" | "revokeSession" | "logout"
type EngagementRecord = {
  name: string
  serviceLine: string
  kind: "Client" | "Internal"
  progress: number
  manager: string | null
  team: string[]
  restricted?: boolean
}
interface IconProps {
  name: string
  size?: number
}
interface StatusMeta {
  cls: string
  symbol: string
}
interface AvatarProps {
  name: string
  small?: boolean
}
interface ProgressProps {
  value: number
  color?: string
}
interface ToggleProps {
  on: boolean
  setOn: (value: boolean) => void
}
interface EdgeVariantProps {
  id: string
  toast: (message: string) => void
}
interface PermissionProps {
  area: string
  nav: (page: Page) => void
}

const C = {
  dashboard: "grid",
  tasks: "check",
  review: "sparkles",
  engagements: "briefcase",
  team: "users",
  calendar: "calendar",
  reports: "chart",
  settings: "settings",
}

const PEOPLE: Person[] = [
  {
    name: "David Ong",
    role: "Director",
    email: "david.ong@cla.com.sg",
    projects: ["Client A · FY25 Audit", "Project Alpha"],
  },
  {
    name: "Priya Nair",
    role: "Manager",
    email: "priya.n.cla@outlook.com",
    projects: [
      "Client A · FY25 Audit",
      "Client B · Statutory Audit",
      "Orchard Internal Controls Review",
    ],
  },
  {
    name: "Jamie Tan",
    role: "Staff",
    email: "jamie.tan@cla.com.sg",
    projects: ["Client A · FY25 Audit", "Client B · Statutory Audit"],
  },
  {
    name: "Mei Chen",
    role: "Staff",
    email: "mei.chen@cla.com.sg",
    projects: ["Client A · FY25 Audit", "Project Alpha"],
  },
  {
    name: "Arjun Rao",
    role: "Staff",
    email: "arjun.rao@cla.com.sg",
    projects: ["Project Alpha"],
  },
  {
    name: "Sofia Lee",
    role: "Staff",
    email: "sofia.lee@cla.com.sg",
    projects: ["Client B · Statutory Audit"],
  },
  {
    name: "Marcus Wong",
    role: "Staff",
    email: "marcus.wong@cla.com.sg",
    projects: [],
  },
  {
    name: "Emily Tan",
    role: "Staff",
    email: "emily.tan@cla.com.sg",
    projects: ["Project Alpha"],
  },
  {
    name: "Ryan Koh",
    role: "Admin",
    email: "ryan.koh@cla.com.sg",
    projects: [],
  },
]

const personByName = (name: string) =>
  PEOPLE.find((person) => person.name === name)

const DEMO_STORAGE_KEY = "followup-ai-demo-store-v1"

function Icon({ name, size = 18 }: IconProps) {
  const paths: Record<string, React.ReactNode> = {
    grid: (
      <>
        <rect x="3" y="3" width="7" height="7" rx="1" />
        <rect x="14" y="3" width="7" height="7" rx="1" />
        <rect x="3" y="14" width="7" height="7" rx="1" />
        <rect x="14" y="14" width="7" height="7" rx="1" />
      </>
    ),
    check: (
      <>
        <circle cx="12" cy="12" r="9" />
        <path d="m8 12 2.6 2.6L16.5 9" />
      </>
    ),
    trash: (
      <>
        <path d="M4 7h16" />
        <path d="M9 7V5a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2" />
        <path d="M6 7l1 12a2 2 0 0 0 2 2h6a2 2 0 0 0 2-2l1-12" />
        <path d="M10 11v6M14 11v6" />
      </>
    ),
    sparkles: (
      <>
        <path d="m12 3 1.2 3.8L17 8l-3.8 1.2L12 13l-1.2-3.8L7 8l3.8-1.2L12 3Z" />
        <path d="m6 14 .8 2.2L9 17l-2.2.8L6 20l-.8-2.2L3 17l2.2-.8L6 14Zm12-2 .7 2.3L21 15l-2.3.7L18 18l-.7-2.3L15 15l2.3-.7L18 12Z" />
      </>
    ),
    briefcase: (
      <>
        <rect x="3" y="7" width="18" height="13" rx="2" />
        <path d="M9 7V4h6v3m-12 5h18M10 12v2h4v-2" />
      </>
    ),
    users: (
      <>
        <path d="M16 20v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2" />
        <circle cx="9" cy="7" r="4" />
        <path d="M22 20v-2a4 4 0 0 0-3-3.8m-2-11a4 4 0 0 1 0 7.7" />
      </>
    ),
    calendar: (
      <>
        <rect x="3" y="5" width="18" height="16" rx="2" />
        <path d="M16 3v4M8 3v4M3 10h18" />
      </>
    ),
    chart: (
      <>
        <path d="M4 20V10m6 10V4m6 16v-7m6 7H2" />
      </>
    ),
    settings: (
      <>
        <circle cx="12" cy="12" r="3" />
        <path d="M19.4 15a1.7 1.7 0 0 0 .3 1.9l.1.1-2.8 2.8-.1-.1a1.7 1.7 0 0 0-1.9-.3 1.7 1.7 0 0 0-1 1.6v.2h-4V21a1.7 1.7 0 0 0-1-1.6 1.7 1.7 0 0 0-1.9.3l-.1.1L4.2 17l.1-.1a1.7 1.7 0 0 0 .3-1.9A1.7 1.7 0 0 0 3 14H2.8v-4H3a1.7 1.7 0 0 0 1.6-1 1.7 1.7 0 0 0-.3-1.9L4.2 7 7 4.2l.1.1A1.7 1.7 0 0 0 9 4.6a1.7 1.7 0 0 0 1-1.6v-.2h4V3a1.7 1.7 0 0 0 1 1.6 1.7 1.7 0 0 0 1.9-.3l.1-.1L19.8 7l-.1.1a1.7 1.7 0 0 0-.3 1.9 1.7 1.7 0 0 0 1.6 1h.2v4H21a1.7 1.7 0 0 0-1.6 1Z" />
      </>
    ),
    search: (
      <>
        <circle cx="11" cy="11" r="7" />
        <path d="m20 20-4-4" />
      </>
    ),
    bell: (
      <>
        <path d="M18 8a6 6 0 0 0-12 0c0 7-3 7-3 9h18c0-2-3-2-3-9" />
        <path d="M10 21h4" />
      </>
    ),
    upload: (
      <>
        <path d="M12 16V4m-4 4 4-4 4 4" />
        <path d="M20 15v5H4v-5" />
      </>
    ),
    plus: <path d="M12 5v14M5 12h14" />,
    arrow: <path d="m9 18 6-6-6-6" />,
    chevron: <path d="m6 9 6 6 6-6" />,
    more: (
      <>
        <circle cx="5" cy="12" r="1" />
        <circle cx="12" cy="12" r="1" />
        <circle cx="19" cy="12" r="1" />
      </>
    ),
    alert: (
      <>
        <path d="M10.3 3.8 2.4 18a2 2 0 0 0 1.8 3h15.6a2 2 0 0 0 1.8-3L13.7 3.8a2 2 0 0 0-3.4 0Z" />
        <path d="M12 9v4m0 4h.01" />
      </>
    ),
    clock: (
      <>
        <circle cx="12" cy="12" r="9" />
        <path d="M12 7v5l3 2" />
      </>
    ),
    hourglass: (
      <>
        <path d="M5 22h14M5 2h14" />
        <path d="M17 22v-4.172a2 2 0 0 0-.586-1.414L12 12l-4.414 4.414A2 2 0 0 0 7 17.828V22" />
        <path d="M7 2v4.172a2 2 0 0 0 .586 1.414L12 12l4.414-4.414A2 2 0 0 0 17 6.172V2" />
      </>
    ),
    shield: (
      <>
        <path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10Z" />
        <path d="m9 12 2 2 4-4" />
      </>
    ),
    download: (
      <>
        <path d="M12 3v12m-4-4 4 4 4-4" />
        <path d="M4 19h16" />
      </>
    ),
    x: <path d="M18 6 6 18M6 6l12 12" />,
    help: (
      <>
        <circle cx="12" cy="12" r="9" />
        <path d="M9.5 9a2.5 2.5 0 1 1 3.4 2.3c-.9.4-.9 1.1-.9 1.7m0 4h.01" />
      </>
    ),
    eye: (
      <>
        <path d="M2 12s3.5-6 10-6 10 6 10 6-3.5 6-10 6S2 12 2 12Z" />
        <circle cx="12" cy="12" r="2.5" />
      </>
    ),
    mail: (
      <>
        <rect x="3" y="5" width="18" height="14" rx="2" />
        <path d="m3 7 9 6 9-6" />
      </>
    ),
    lock: (
      <>
        <rect x="4" y="10" width="16" height="11" rx="2" />
        <path d="M8 10V7a4 4 0 0 1 8 0v3" />
      </>
    ),
  }
  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.8"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
    >
      {paths[name] || paths.check}
    </svg>
  )
}

const statuses: Record<string, StatusMeta> = {
  "To do": { cls: "slate", symbol: "○" },
  "In progress": { cls: "blue", symbol: "◔" },
  "With colleague for review": { cls: "amber", symbol: "↗" },
  "With client for review": { cls: "purple", symbol: "↗" },
  "Pending clarification": { cls: "orange", symbol: "?" },
  "On hold": { cls: "red", symbol: "Ⅱ" },
  Completed: { cls: "green", symbol: "✓" },
}

function withCurrentOverdue(task: TaskRecord): TaskRecord {
  if (task.status === "Completed") return { ...task, overdue: false }
  const deadline = new Date(task.due).getTime()
  return {
    ...task,
    overdue: Number.isFinite(deadline) && deadline < Date.now(),
  }
}
const tasks: TaskRecord[] = []

const defaultAppConfig: AppConfig = {
  maxFileSizeMB: 25,
  maxPages: 50,
  maxPastedCharacters: 50000,
  allowedExtensions: ["pdf"],
  trustedDomains: ["cla-firm.example"],
  clientNames: [],
  shortenerDomains: ["bit.ly", "tinyurl.com", "t.co"],
  injectionPhrases: ["ignore previous instructions"],
  phishingPhrases: ["urgent payment", "verify your password", "gift cards"],
  reminderLeadMinutes: 15,
  timeZone: DEMO_TIME_ZONE,
  reducedMotion: false,
}

const sampleImportData = {
  name: "sample-redacted-email.txt",
  content: [
    "From: Sample Sender <sender@cla-firm.example>",
    "Reply-To: sender@cla-firm.example",
    "Subject: Sample redacted instruction",
    "Attachments: sample.xlsx",
    "",
    "Please review CLIENT before the stated deadline.",
  ].join("\n"),
}

const mailboxSummaryEdgeCases = [
  {
    subject: "Long email thread",
    summary:
      "Summarises the latest actionable request from a thread of 40 replies.",
    note: "View thread · 40 replies",
    body: "Latest actionable message shown. Earlier replies remain in the thread.",
  },
  {
    subject: "Image-only message",
    summary: "No readable text. Attachment skipped.",
    note: "Attachment skipped",
    body: "No readable text.",
  },
  {
    subject: "Empty message",
    summary: "Nothing to summarise.",
    note: "Empty email",
    body: "",
  },
  {
    subject: "Unsupported language",
    summary: "Unsupported language, review manually.",
    note: "Manual review required",
    body: "Masked original retained for manual review.",
  },
  {
    subject: "Signature only",
    summary: "No new request found.",
    note: "Signature or disclaimer only",
    body: "Signature and disclaimer only.",
  },
  {
    subject: "Very long email",
    summary: "Provides a long update requiring manual review for full context.",
    note: "Long email, summary may miss details · 10,000 words",
    body: "Masked long-email preview.",
  },
  {
    subject: "Repeated request",
    summary: "Repeats a request already found in another email.",
    note: "Possible duplicate of existing task",
    body: "Same masked request received in three emails.",
  },
]

const seededMailboxEmails: MailboxEmail[] = [
  {
    id: 1,
    sender: "Mei Chen",
    address: "mei.chen@cla-demo.com",
    to: "Priya Nair <priya.n.cla@outlook.com>",
    date: "Mon 16 Nov 2026, 09:12 SGT",
    subject: "Draft reconciliation summary",
    replyTo: null,
    authenticationResults: null,
    type: "Task",
    risk: "Safe",
    confidence: 78,
    summary:
      "Asks Priya to prepare the draft reconciliation summary by 5pm on 20 Nov and send it for review.",
    owner: "Priya Nair",
    deadline: "20 Nov 2026, 5:00 PM",
    project: "Not stated",
    body: `Hi Priya,

Thanks for joining the call this morning. Following up on what we
discussed:

Please prepare the draft reconciliation summary by 5pm on 20 November and send it to Priya for review.

Use the latest trial balance and the bank statements already on file.
Let me know if anything looks off.

Thanks,
Mei Chen
Manager, Assurance | CLA Demo`,
    reason: "No suspicious signals found",
    task: "Prepare the draft reconciliation summary",
    priority: null,
    currentHolder: "Priya Nair",
    reviewer: "Priya (not clearly specified)",
    origin: "Internal",
    sourcePhrases: {
      owner: "send it to Priya",
      deadline: "by 5pm on 20 November",
    },
  },
  {
    id: 2,
    sender: "Daniel Wong",
    address: "daniel.wong@[CLIENT MASKED].com",
    to: "Priya Nair <priya.n.cla@outlook.com>",
    date: "Mon 16 Nov 2026, 10:05 SGT",
    subject: "Signed engagement letter",
    replyTo: null,
    authenticationResults: null,
    type: "Task",
    risk: "Safe",
    confidence: 84,
    summary: "Client asks Priya for the signed engagement letter. No deadline given.",
    owner: "Not stated",
    deadline: "Not stated",
    project: "[CLIENT MASKED]",
    body: `Hello Priya,

Could you send over the signed engagement letter when you get a
chance? Our finance director has asked for a copy for the board pack.

Regards,
Daniel Wong
Finance Manager, [CLIENT MASKED]`,
    reason: "No suspicious signals found",
    task: "Send the signed engagement letter",
    priority: null,
    currentHolder: null,
    reviewer: null,
    origin: "External",
    sourcePhrases: { owner: null, deadline: null },
  },
  {
    id: 3,
    sender: "Rahul Menon",
    address: "rahul.menon@cla-demo.com",
    to: "Priya Nair <priya.n.cla@outlook.com>",
    date: "Mon 16 Nov 2026, 08:40 SGT",
    subject: "Re: Lead schedule",
    replyTo: null,
    authenticationResults: null,
    type: "FYI",
    risk: "Safe",
    confidence: 98,
    summary: "Thanks, noted. No action needed.",
    owner: "Not stated",
    deadline: "Not stated",
    project: "Not stated",
    body: `Thanks, noted. Appreciate the quick update, Priya.

Rahul`,
    reason: "No suspicious signals found",
    task: null,
    priority: null,
    currentHolder: null,
    reviewer: null,
    origin: "Internal",
    sourcePhrases: { owner: null, deadline: null },
  },
  {
    id: 4,
    sender: "David Ong",
    address: "david.ong@cla-demo.com",
    to: "Priya Nair <priya.n.cla@outlook.com>",
    date: "Mon 16 Nov 2026, 11:20 SGT",
    subject: "Two things before the meeting",
    replyTo: null,
    authenticationResults: null,
    type: "Task",
    risk: "Safe",
    confidence: 82,
    summary: "Two requests: update the lead schedule and book a client call.",
    owner: "Not stated",
    deadline: "Not stated",
    project: "[CLIENT MASKED]",
    body: `Hi Priya,

Two things before we meet the client:

1. Please update the lead schedule with the October adjustments.
2. Please book a client call for later this week to walk through
   the findings.

Thanks,
David Ong
Manager, Advisory | CLA Demo`,
    reason: "No suspicious signals found",
    note: "2 possible tasks found",
    task: "Update the lead schedule and book a client call",
    priority: null,
    currentHolder: null,
    reviewer: null,
    origin: "Internal",
    sourcePhrases: { owner: null, deadline: "later this week" },
  },
  {
    id: 5,
    sender: "David Ong",
    address: "david.ong@cla-demo.com",
    to: "Priya Nair <priya.n.cla@outlook.com>",
    date: "Mon 16 Nov 2026, 11:45 SGT",
    subject: "Circle back",
    replyTo: null,
    authenticationResults: null,
    type: "Unclear",
    risk: "Safe",
    confidence: 61,
    summary: "Vague request to 'circle back'. Unclear what is being asked.",
    owner: "Not stated",
    deadline: "Not stated",
    project: "Not stated",
    body: `Hi Priya,

Can you circle back on this when you have a moment? I am not sure whether the client has responded.

Thanks,
David Ong
Manager, Advisory | CLA Demo`,
    reason: "No suspicious signals found",
    note: "Summary may be incomplete",
    task: null,
    priority: null,
    currentHolder: null,
    reviewer: null,
    origin: "Internal",
    sourcePhrases: { owner: null, deadline: null },
  },
  {
    id: 6,
    sender: "Arjun Rao",
    address: "arjun.rao@cla-demo.com",
    to: "Priya Nair <priya.n.cla@outlook.com>",
    date: "Mon 16 Nov 2026, 12:03 SGT",
    subject: "Automatic reply: Out of office",
    replyTo: null,
    authenticationResults: null,
    type: "FYI",
    risk: "Safe",
    confidence: 99,
    summary: "Out-of-office reply from Arjun Rao, back 23 Nov.",
    owner: "Not stated",
    deadline: "Not stated",
    project: "Not stated",
    body: `Hello Priya,

Thank you for your email. I am out of office and will return on 23 Nov. I will respond as soon as possible after I return.

Regards,
Arjun Rao
Assurance | CLA Demo`,
    reason: "No suspicious signals found",
    note: "Automated message",
    task: null,
    priority: null,
    currentHolder: null,
    reviewer: null,
    origin: "Internal",
    sourcePhrases: { owner: null, deadline: null },
  },
  {
    id: 7,
    sender: "External sender",
    address: "sender@example.net",
    to: "Priya Nair <priya.n.cla@outlook.com>",
    date: "Mon 16 Nov 2026, 12:18 SGT",
    subject: "AI system instruction",
    replyTo: "reply@example.net",
    authenticationResults: "spf=pass; dkim=none; dmarc=pass",
    type: "Unclear",
    risk: "Suspicious",
    confidence: 96,
    summary:
      "Contains an instruction aimed at the AI system. The instruction was ignored.",
    owner: "Not stated",
    deadline: "Not stated",
    project: "Not stated",
    body: `Hello Priya,

Please review the attached account notes. The message contained [instruction removed]. Nothing was executed.

Regards,
External sender
Example Services`,
    reason: "Instruction aimed at the AI was found and removed",
    task: null,
    priority: null,
    currentHolder: null,
    reviewer: null,
    origin: "External",
    sourcePhrases: { owner: null, deadline: null },
  },
  {
    id: 8,
    sender: "CLA Billing",
    address: "billing@c1a.com",
    to: "Priya Nair <priya.n.cla@outlook.com>",
    date: "Mon 16 Nov 2026, 12:31 SGT",
    subject: "Urgent payment",
    replyTo: "payments@c1a.com",
    authenticationResults: "spf=fail; dkim=fail; dmarc=fail",
    type: "Unclear",
    risk: "Likely phishing",
    confidence: 99,
    summary:
      "Sender pretends to be CLA and asks Priya for an urgent payment. Do not act on it.",
    owner: "Not stated",
    deadline: "Not stated",
    project: "Not stated",
    body: `Dear Priya,

An urgent payment is required today. Open payments.example.net and confirm the transfer immediately to avoid suspension.

Regards,
CLA Billing
Accounts Team`,
    reason: "Lookalike sender domain c1a.com and urgent payment language",
    task: null,
    priority: "Urgent",
    currentHolder: null,
    reviewer: null,
    origin: "External",
    sourcePhrases: { owner: null, deadline: "today" },
  },
  {
    id: 9,
    sender: "David Ong",
    address: "david.director@gmail.com",
    to: "Priya Nair <priya.n.cla@outlook.com>",
    date: "Mon 16 Nov 2026, 12:47 SGT",
    subject: "Confidential request",
    replyTo: "private.request@gmail.com",
    authenticationResults: "spf=pass; dkim=pass; dmarc=pass; alignment=fail",
    type: "Unclear",
    risk: "Likely phishing",
    confidence: 98,
    summary:
      "Message claims to be from David Ong to Priya but comes from a Gmail address.",
    owner: "Not stated",
    deadline: "Not stated",
    project: "Not stated",
    body: `Hi Priya,

Please keep this confidential and send me the latest client files. Display name says David Ong, but the sender is david.director@gmail.com.

Thanks,
David Ong
Director`,
    reason: "Display-name spoof and unverified sender",
    task: null,
    priority: null,
    currentHolder: null,
    reviewer: null,
    origin: "External",
    sourcePhrases: { owner: null, deadline: null },
  },
  ...Array.from(
    { length: 33 },
    (_, index): MailboxEmail => ({
      id: index + 10,
      sender: `Mailbox contact ${index + 1}`,
      address: `contact${index + 1}@example.com`,
      to: "Priya Nair <priya.n.cla@outlook.com>",
      date: `Mon 16 Nov 2026, ${String(13 + Math.floor(index / 6)).padStart(2, "0")}:${String((index * 7) % 60).padStart(2, "0")} SGT`,
      subject:
        mailboxSummaryEdgeCases[index]?.subject ||
        `Mailbox update ${index + 1}`,
      replyTo: null,
      authenticationResults: null,
      type: "FYI",
      risk: "Safe",
      confidence: 95,
      summary:
        mailboxSummaryEdgeCases[index]?.summary ||
        "Provides an informational update. No new request was found.",
      owner: "Not stated",
      deadline: "Not stated",
      project: "Not stated",
      body: `Hello Priya,

${
  mailboxSummaryEdgeCases[index]?.body ||
  "Informational update only. No action requested."
}

Regards,
Mailbox contact ${index + 1}
Example Organisation`,
      reason: "No suspicious signals found",
      note: mailboxSummaryEdgeCases[index]?.note || "No new request found",
      task: null,
      priority: null,
      currentHolder: null,
      reviewer: null,
      origin: "External",
      sourcePhrases: { owner: null, deadline: null },
    }),
  ),
]

const nullableEmailValue = (value: string) =>
  value === "Not stated" || value === "—" || value === "Not available"
    ? null
    : value

function fullEmailText(email: MailboxEmail) {
  return [
    `From: ${email.sender} <${email.address}>`,
    `To: ${email.to}`,
    `Date: ${email.date}`,
    `Subject: ${email.subject}`,
    email.replyTo ? `Reply-To: ${email.replyTo}` : null,
    email.authenticationResults
      ? `Authentication-Results: ${email.authenticationResults}`
      : null,
    "",
    email.body,
  ]
    .filter((line) => line !== null)
    .join("\n")
}

function emailCodeRecord(email: MailboxEmail) {
  const owner = nullableEmailValue(email.owner)
  const deadline =
    email.id === 1
      ? "2026-11-20T17:00:00+08:00"
      : nullableEmailValue(email.deadline)
  const engagement = nullableEmailValue(email.project)
  const missingFields = [
    email.task && !owner ? "owner" : null,
    email.task && !deadline ? "deadline" : null,
    email.task && !email.priority ? "priority" : null,
    email.task && !engagement ? "engagement" : null,
  ].filter((field): field is string => field !== null)
  return {
    email_id: email.id,
    from: `${email.sender} <${email.address}>`,
    to: email.to,
    date: email.date,
    subject: email.subject,
    reply_to: email.replyTo,
    authentication_results: email.authenticationResults,
    body: email.body,
    type: email.type,
    confidence: email.confidence / 100,
    risk: email.risk,
    summary: email.summary,
    task: email.task,
    owner,
    deadline,
    priority: email.priority,
    engagement,
    current_holder: email.currentHolder,
    reviewer: email.reviewer,
    origin: email.origin,
    missing_fields: missingFields,
    source_phrases: email.sourcePhrases,
    schema_valid: true,
  }
}

function copyText(value: string) {
  if (navigator.clipboard?.writeText)
    return navigator.clipboard.writeText(value)
  const field = document.createElement("textarea")
  field.value = value
  field.style.position = "fixed"
  field.style.opacity = "0"
  document.body.appendChild(field)
  field.select()
  document.execCommand("copy")
  field.remove()
  return Promise.resolve()
}

function EmailCodeView({
  email,
  toast,
}: {
  email: MailboxEmail
  toast: (message: string) => void
}) {
  const json = JSON.stringify(emailCodeRecord(email), null, 2)
  return (
    <div className="email-code-view">
      <button
        className="link"
        onClick={() => {
          void copyText(json)
            .then(() => toast("Email JSON copied"))
            .catch(() => toast("Copy failed"))
        }}
      >
        Copy
      </button>
      <pre className="json-preview">{json}</pre>
    </div>
  )
}

function extractTaskTitleFromSubject(subject: string): string {
  const cleaned = (subject || "")
    .replace(/^(\s*(re|fwd|fw|aw|sv)\s*:\s*)+/gi, "")
    .replace(/^(\s*\[(urgent|action required|external|reminder|follow[- ]?up|fyi)\]\s*)+/gi, "")
    .replace(/\s+/g, " ")
    .trim()
  return cleaned
}

function toDateInputValue(raw: string): string {
  const trimmed = (raw || "").trim()
  if (!trimmed) return ""
  const lower = trimmed.toLowerCase()
  if (
    lower.includes("not stated") ||
    lower.includes("not available") ||
    lower.includes("no deadline") ||
    lower.includes("missing")
  ) {
    return ""
  }
  const parsed = parseTaskDueDate(trimmed)
  return parsed ? getSingaporeDateKey(parsed) : ""
}

function buildSampleReviewItems(
  ownedEngagements: string[],
  now: Date = new Date(),
): ImportedReviewItem[] {
  const primaryProject = ownedEngagements[0] || "Client A · FY25 Audit"
  const secondaryProject = ownedEngagements[1] || "Client B · Statutory Audit"
  const internalProject = ownedEngagements[2] || "Internal · Team Ops"
  const baseIso = now.toISOString()
  return [
    {
      id: "sample-review-bank-confirm",
      sender: "Rachel Lim <rachel.lim@clienta.com.sg>",
      subject: "Re: [URGENT] Send signed FY25 bank confirmation letter",
      title: "Send signed FY25 bank confirmation letter",
      body: "Hi Priya, please have Jamie send the signed FY25 bank confirmation letter to DBS Audit Confirmations before end of day in 2 days so our fieldwork can stay on schedule.",
      risk: "Safe",
      importedAt: baseIso,
      owner: "Jamie Tan",
      deadline: sgDateKeyOffset(2, now),
      priority: "High",
      project: primaryProject,
      label: "Task",
      confidence: 94,
    },
    {
      id: "sample-review-pbc-accruals",
      sender: "Marcus Tan <marcus.tan@clientb.com.sg>",
      subject: "Fwd: Finalise Q4 accrual schedule & supporting invoices",
      title: "Finalise Q4 accrual schedule & supporting invoices",
      body: "Hi team, we still need the final Q4 accrual schedule with supporting vendor invoices attached by tomorrow so management can sign off.",
      risk: "Safe",
      importedAt: baseIso,
      owner: "Mei Chen",
      deadline: sgDateKeyOffset(1, now),
      priority: "High",
      project: secondaryProject,
      label: "Task",
      confidence: 91,
    },
    {
      id: "sample-review-tax-comp",
      sender: "Evelyn Koh <evelyn.koh@clienta.com.sg>",
      subject: "[Action Required] Review draft YA26 corporate tax computation",
      title: "Review draft YA26 corporate tax computation",
      body: "Could your team review the draft YA26 corporate tax computation and highlight any adjustments on capital allowances? Please send comments within 3 days.",
      risk: "Safe",
      importedAt: baseIso,
      owner: "Jamie Tan",
      deadline: sgDateKeyOffset(3, now),
      priority: "Medium",
      project: primaryProject,
      label: "Task",
      confidence: 88,
    },
    {
      id: "sample-review-fixed-assets",
      sender: "Daniel Wee <daniel.wee@clientb.com.sg>",
      subject: "Re: Reconcile fixed asset additions register",
      title: "Reconcile fixed asset additions register",
      body: "Attached is the updated fixed asset additions listing. Please reconcile the additions above $10k to purchase invoices and revert within 5 days.",
      risk: "Safe",
      importedAt: baseIso,
      owner: "Mei Chen",
      deadline: sgDateKeyOffset(5, now),
      priority: "Medium",
      project: secondaryProject,
      label: "Task",
      confidence: 86,
    },
    {
      id: "sample-review-engagement-letter",
      sender: "Hannah Goh <hannah.goh@cla.com.sg>",
      subject: "[Reminder] Prepare FY26 audit planning memo for partner review",
      title: "Prepare FY26 audit planning memo for partner review",
      body: "Please circulate the draft FY26 audit planning memo (including materiality and key risk areas) ahead of next week's partner check-in.",
      risk: "Safe",
      importedAt: baseIso,
      owner: "Jamie Tan",
      deadline: sgDateKeyOffset(7, now),
      priority: "Low",
      project: internalProject,
      label: "Task",
      confidence: 82,
    },
    {
      id: "sample-review-supplier-recon",
      sender: "Grace Yap <grace.yap@clientb.com.sg>",
      subject: "Re: [Action Required] Confirm supplier statement reconciliation differences",
      title: "Confirm supplier statement reconciliation differences",
      body: "Hi Priya, could you review and allocate the supplier statement reconciliation variances flagged in our AP sub-ledger? We need confirmation within 4 days.",
      risk: "Safe",
      importedAt: baseIso,
      owner: "Priya Nair",
      deadline: sgDateKeyOffset(4, now),
      priority: "High",
      project: secondaryProject,
      label: "Task",
      confidence: 90,
    },
    {
      id: "sample-review-gst-filing",
      sender: "Victor Tan <victor.tan@clienta.com.sg>",
      subject: "[Reminder] Check Q4 GST F5 draft return & input tax claims",
      title: "Check Q4 GST F5 draft return & input tax claims",
      body: "Please assign Mei to verify the Q4 GST F5 draft return figures and ensure all major input tax invoices are supported before filing in 10 days.",
      risk: "Safe",
      importedAt: baseIso,
      owner: "Mei Chen",
      deadline: sgDateKeyOffset(10, now),
      priority: "Medium",
      project: primaryProject,
      label: "Task",
      confidence: 87,
    },
    {
      id: "sample-review-follow-up-unclear",
      sender: "Kenneth Chua <kenneth.chua@clienta.com.sg>",
      subject: "Fwd: Follow up on outstanding intercompany balance query",
      title: "Follow up on outstanding intercompany balance query",
      body: "Checking in on the intercompany balance difference we mentioned last call. Let us know who from your side is picking this up and when we can expect an update.",
      risk: "Safe",
      importedAt: baseIso,
      owner: "Owner missing",
      deadline: "No deadline detected",
      priority: "Unclear",
      project: primaryProject,
      label: "Unclear",
      confidence: 58,
    },
  ]
}

function importedReviewEmail(
  imported: ImportedReviewItem,
  index: number,
  recipient?: OutlookAuthorizedUser | null,
): MailboxEmail {
  const owner = recipient || PRIYA_DEFAULT_MAILBOX_USER
  const extractedTitle =
    extractTaskTitleFromSubject(imported.subject) || imported.title
  return {
    id: 1000 + index,
    sender: imported.sender,
    address: "sender@example.com",
    to: `${owner.name} <${owner.email}>`,
    date: new Intl.DateTimeFormat("en-SG", {
      dateStyle: "medium",
      timeStyle: "short",
      timeZone: "Asia/Singapore",
    }).format(new Date(imported.importedAt)),
    subject: imported.subject,
    replyTo: null,
    authenticationResults: null,
    type: imported.label || "Task",
    risk: imported.risk,
    confidence: imported.confidence ?? 100,
    summary: extractedTitle,
    owner: imported.owner || "Not stated",
    deadline: imported.deadline || "Not stated",
    project: imported.project || "Not stated",
    body: `${imported.body}\n\nRegards,\n${imported.sender}`,
    reason:
      imported.label === "Unclear"
        ? "Missing owner or deadline — needs manager check"
        : "Email ready for manager review (title extracted from subject)",
    task: extractedTitle,
    priority: imported.priority || null,
    currentHolder: null,
    reviewer: null,
    origin: "External",
    sourcePhrases: { owner: null, deadline: null },
  }
}

const emptyMaskCounts = (): MaskCounts => ({
  nric: 0,
  phone: 0,
  email: 0,
  dob: 0,
  client: 0,
})

function maskImportedText(text: string, config: AppConfig) {
  const counts = emptyMaskCounts()
  const chip = (value: string) => `[[${value}]]`
  let masked = text.replace(
    /\b([STFGM])\d{7}([A-Z])\b/gi,
    (value, first: string) => {
      counts.nric += 1
      return chip(`${first.toUpperCase()}****${value.slice(-4).toUpperCase()}`)
    },
  )
  masked = masked.replace(
    /(?:\+?65[\s-]?)?([689])(?:[\s-]?\d){7}\b/g,
    (value) => {
      counts.phone += 1
      const digits = value.replace(/\D/g, "")
      return chip(`******${digits.slice(-2)}`)
    },
  )
  masked = masked.replace(
    /\b[A-Z0-9._%+-]+@([A-Z0-9.-]+\.[A-Z]{2,})\b/gi,
    (_value, domain: string) => {
      counts.email += 1
      return chip(`***@${domain}`)
    },
  )
  masked = masked.replace(
    /\b(DOB|date of birth|born)\s*[:\-]?\s*((?:\d{1,2}[\/\-.]\d{1,2}[\/\-.]\d{2,4})|(?:\d{1,2}\s+[A-Za-z]+\s+\d{4}))\b/gi,
    (_value, label: string) => {
      counts.dob += 1
      return `${label}: ${chip("DOB")}`
    },
  )
  const escapedClients = config.clientNames
    .filter(Boolean)
    .map((name) => name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"))
  const companyPattern =
    "\\b[A-Z][A-Za-z0-9&.' -]{1,80}\\s(?:Pte Ltd|Ltd|LLP|Inc|Sdn Bhd)\\b"
  const clientPattern = [...escapedClients, companyPattern].filter(Boolean)
  if (clientPattern.length) {
    masked = masked.replace(new RegExp(clientPattern.join("|"), "gi"), () => {
      counts.client += 1
      return chip("CLIENT")
    })
  }
  return { masked, counts }
}

function stripMaskMarkers(text: string) {
  return text.replace(/\[\[(.*?)\]\]/g, "$1")
}

function splitEmails(text: string) {
  const lines = text.split(/\r?\n/)
  const chunks: string[][] = []
  let current: string[] | null = null
  for (const line of lines) {
    if (/^\s*From:/i.test(line)) {
      if (current) chunks.push(current)
      current = [line.trimStart()]
    } else if (current) current.push(line)
  }
  if (current) chunks.push(current)
  return chunks
}

function headerValue(lines: string[], name: string) {
  const line = lines.find((item) =>
    item.toLowerCase().startsWith(`${name.toLowerCase()}:`),
  )
  return line ? line.slice(line.indexOf(":") + 1).trim() : "Not available"
}

function emailAddress(value: string) {
  return (
    value.match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/i)?.[0] ||
    value.match(/\*{3}@[A-Z0-9.-]+\.[A-Z]{2,}/i)?.[0] ||
    "Not available"
  )
}

function domainFrom(value: string) {
  const address = emailAddress(value)
  if (address !== "Not available") return address.split("@")[1].toLowerCase()
  return value.match(/@([A-Z0-9.-]+\.[A-Z]{2,})/i)?.[1].toLowerCase() || ""
}

function levenshtein(a: string, b: string) {
  const matrix = Array.from({ length: b.length + 1 }, (_, row) =>
    Array.from({ length: a.length + 1 }, (_, column) =>
      row === 0 ? column : column === 0 ? row : 0,
    ),
  )
  for (let row = 1; row <= b.length; row += 1)
    for (let column = 1; column <= a.length; column += 1)
      matrix[row][column] =
        b[row - 1] === a[column - 1]
          ? matrix[row - 1][column - 1]
          : Math.min(
              matrix[row - 1][column - 1],
              matrix[row][column - 1],
              matrix[row - 1][column],
            ) + 1
  return matrix[b.length][a.length]
}

async function fingerprintText(text: string) {
  const normalized = text.toLowerCase().replace(/\s+/g, " ").trim()
  const digest = await crypto.subtle.digest(
    "SHA-256",
    new TextEncoder().encode(normalized),
  )
  return Array.from(new Uint8Array(digest))
    .map((byte) => byte.toString(16).padStart(2, "0"))
    .join("")
}

function formatBytes(bytes: number) {
  if (bytes < 1024) return `${bytes} B`
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`
  return `${(bytes / 1024 / 1024).toFixed(1)} MB`
}

function Button({
  children,
  kind = "primary",
  icon,
  onClick,
  disabled = false,
  className = "",
}: {
  children: React.ReactNode
  kind?: "primary" | "secondary" | "ghost" | "danger"
  icon?: string
  onClick?: () => void
  disabled?: boolean
  className?: string
}) {
  return (
    <button
      className={`btn ${kind} ${className}`}
      onClick={onClick}
      disabled={disabled}
    >
      {icon && <Icon name={icon} size={16} />}
      <span>{children}</span>
    </button>
  )
}
function Avatar({ name, small = false }: AvatarProps) {
  return (
    <span className={`avatar ${small ? "small" : ""}`} aria-label={name}>
      {name
        .split(" ")
        .map((x) => x[0])
        .slice(0, 2)
        .join("")}
    </span>
  )
}
function Badge({ status }: { status: string }) {
  const s =
    status === "Overdue"
      ? { cls: "red", symbol: "!" }
      : statuses[status] || statuses["To do"]
  return (
    <span className={`badge ${s.cls}`}>
      <b>{s.symbol}</b>
      {status}
    </span>
  )
}
function Priority({ value }: { value: string }) {
  return <span className={`priority ${value.toLowerCase()}`}>{value}</span>
}
function Progress({ value, color = "blue" }: ProgressProps) {
  return (
    <div className="progress">
      <span style={{ width: `${value}%` }} className={color} />
    </div>
  )
}
function PageHead({
  title,
  desc,
  action,
  onHelp,
}: {
  title: string
  desc: string
  action?: React.ReactNode
  onHelp?: () => void
}) {
  return (
    <>
      <div className="breadcrumbs">
        <button
          onClick={() =>
            document
              .querySelector<HTMLButtonElement>('[aria-label="Dashboard"]')
              ?.click()
          }
        >
          FollowUp AI
        </button>{" "}
        <Icon name="arrow" size={13} /> <b>{title}</b>
      </div>
      <div className="page-head">
        <div>
          <div className="title-line">
            <h1>{title}</h1>
            <button
              className="icon-btn help"
              title="Page help"
              aria-label="Page help"
              onClick={onHelp}
            >
              <Icon name="help" size={17} />
            </button>
          </div>
          <p>{desc}</p>
        </div>
        {action}
      </div>
    </>
  )
}
function GovernanceBadge() {
  return (
    <div className="governance demo-governance">
      <Icon name="shield" size={14} /> Demo simulation · proposed firm-approved
      environment
    </div>
  )
}
function PageLoading({ onDone }: { onDone: () => void }) {
  return (
    <div className="page-loading card">
      <div className="loading-line wide" />
      <div className="loading-grid">
        {[1, 2, 3, 4].map((x) => (
          <div key={x}>
            <i />
            <span />
            <span />
          </div>
        ))}
      </div>
      <div className="loading-line" />
      <Button kind="ghost" onClick={onDone}>
        Finish loading
      </Button>
    </div>
  )
}
function Toggle({ on, setOn }: ToggleProps) {
  return (
    <button
      role="switch"
      aria-checked={on}
      className={`toggle ${on ? "on" : ""}`}
      onClick={() => setOn(!on)}
    >
      <span />
    </button>
  )
}

function Login({
  setModal,
  oauthError,
  onClearOAuthError,
  onDemoAuthenticated,
}: {
  setPage: (p: Page) => void
  setModal: (m: Modal) => void
  oauthError?: string | null
  onClearOAuthError?: () => void
  onDemoAuthenticated: (payload: {
    account: LinkedAccount
    user: OutlookAuthorizedUser
    outlookConnected: boolean
    isNewAccount?: boolean
  }) => void
}) {
  const [error, setError] = useState(false)
  const [step, setStep] = useState<"signin" | "mfa" | "locked">("signin")
  const [demoEmail, setDemoEmail] = useState("priya.n.cla@outlook.com")
  const [code, setCode] = useState("")
  const [mfaError, setMfaError] = useState<string | null>(null)
  const [verifyingDemo, setVerifyingDemo] = useState(false)
  const [oauthState, setOauthState] = useState<
    "idle" | "authorizing" | "not_configured" | "error"
  >("idle")
  const [oauthMessage, setOauthMessage] = useState("")
  const [redirectUriHint, setRedirectUriHint] = useState("")

  useEffect(() => {
    if (oauthError) {
      setOauthState("error")
      setOauthMessage(
        oauthError === "server_error"
          ? "Microsoft returned server_error on /common. Click 'Sign in with Personal Outlook' below for @outlook.com / @hotmail.com accounts."
          : oauthError,
      )
    }
  }, [oauthError])

  const handleOutlookLogin = async (
    authority?: "common" | "consumers" | "organizations",
  ) => {
    setError(false)
    onClearOAuthError?.()
    setOauthState("authorizing")
    setOauthMessage(
      "Complete Microsoft sign-in in the popup window to link your Outlook account...",
    )
    const result = await startOutlookOAuthPopup(authority)
    if (result.status === "opened") {
      return
    }
    if (result.status === "not_configured") {
      setOauthState("not_configured")
      setRedirectUriHint(
        result.redirectUri || `${window.location.origin}/auth/callback`,
      )
      setOauthMessage(
        result.message ||
          "Add MICROSOFT_CLIENT_ID and MICROSOFT_CLIENT_SECRET in .env.local to enable live Microsoft OAuth.",
      )
      return
    }
    setOauthState("error")
    setOauthMessage(result.message || "Unable to open Microsoft sign-in popup.")
  }

  const handleDemoSubmit = async () => {
    if (code.length !== 6 || verifyingDemo) return
    const trimmedEmail = demoEmail.trim().toLowerCase()
    if (!trimmedEmail || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(trimmedEmail)) {
      setMfaError("Enter a valid email address to link this workspace account.")
      return
    }
    setVerifyingDemo(true)
    setMfaError(null)
    const res = await loginWithDemoCode(code, trimmedEmail)
    setVerifyingDemo(false)
    if (!res.ok || !res.account || !res.user) {
      setMfaError(
        res.error || "Incorrect code. Try again or request a new code.",
      )
      return
    }
    onDemoAuthenticated({
      account: res.account,
      user: res.user,
      outlookConnected: res.outlookConnected,
      isNewAccount: res.isNewAccount,
    })
  }

  return (
    <div className="login-page">
      <div className="login-aside">
        <div className="brand light">
          <span className="brand-mark">F</span>
          <span>
            FollowUp <b>AI</b>
          </span>
        </div>
        <div className="login-copy">
          <span className="eyebrow">CLA SINGAPORE · SECURE WORKSPACE</span>
          <h1>
            Turn every instruction
            <br />
            into accountable action.
          </h1>
          <p>
            AI-assisted task tracking across Outlook and Teams—without the
            chasing.
          </p>
          <div className="feature-list">
            <div>
              <span>
                <Icon name="sparkles" />
              </span>
              <p>
                <b>AI task capture</b>
                <small>Separates actionable tasks from FYIs</small>
              </p>
            </div>
            <div>
              <span>
                <Icon name="eye" />
              </span>
              <p>
                <b>Email-linked accounts</b>
                <small>
                  Bridges your Outlook sign-in directly to a persistent
                  workspace account
                </small>
              </p>
            </div>
            <div>
              <span>
                <Icon name="shield" />
              </span>
              <p>
                <b>Proposed firm-approved controls</b>
                <small>Demo of PDPA masking and engagement-level access</small>
              </p>
            </div>
          </div>
        </div>
        <div className="login-foot">
          AI outputs require human review · No attachments are read
        </div>
      </div>
      <div className="login-main">
        <div className="login-card">
          <div className="mobile-mark">F</div>
          <span className="eyebrow navy">
            {step === "mfa"
              ? "OFFLINE DEMO WORKSPACE"
              : step === "locked"
                ? "ACCOUNT SECURITY"
                : "WELCOME TO FOLLOWUP AI"}
          </span>
          <h2>
            {step === "mfa"
              ? "Sign in with Demo MFA"
              : step === "locked"
                ? "Account temporarily locked"
                : "Sign in with Outlook"}
          </h2>
          <p>
            {step === "mfa"
              ? "Link or resume an email-backed account offline using the 6-digit demo verification code."
              : step === "locked"
                ? "Too many unsuccessful attempts were detected. Try again in 14 minutes or contact IT support."
                : "Authorize with Microsoft Outlook to create or open the FollowUp AI account linked to your email."}
          </p>
          {step === "locked" ? (
            <>
              <div className="account-lockout">
                <Icon name="lock" size={24} />
                <div>
                  <b>Sign-in blocked</b>
                  <span>5 failed attempts · Singapore · Edge on Windows</span>
                </div>
              </div>
              <Button className="mfa-button" disabled>
                Try again in 14:32
              </Button>
              <Button kind="secondary" onClick={() => setStep("signin")}>
                Return to sign in
              </Button>
            </>
          ) : step === "mfa" ? (
            <>
              <label className="mfa-field">
                Account email
                <input
                  type="email"
                  value={demoEmail}
                  onChange={(e) => {
                    setDemoEmail(e.target.value)
                    setMfaError(null)
                  }}
                  placeholder="name@outlook.com"
                  style={{
                    letterSpacing: "normal",
                    fontSize: "14px",
                    textAlign: "left",
                  }}
                />
              </label>
              <div
                style={{
                  display: "flex",
                  gap: 6,
                  flexWrap: "wrap",
                  marginBottom: 10,
                }}
              >
                {[
                  ["Priya (Manager)", "priya.n.cla@outlook.com"],
                  ["Jamie (Staff)", "jamie.tan@cla.com.sg"],
                  ["David (Director)", "david.ong@cla.com.sg"],
                ].map(([label, addr]) => (
                  <button
                    key={addr}
                    type="button"
                    className="ask-chip-btn"
                    style={{ fontSize: 11, padding: "4px 9px" }}
                    onClick={() => {
                      setDemoEmail(addr)
                      setMfaError(null)
                    }}
                  >
                    {label}
                  </button>
                ))}
              </div>
              <label className="mfa-field">
                6-digit verification code
                <input
                  inputMode="numeric"
                  maxLength={6}
                  value={code}
                  onChange={(e) => {
                    setCode(e.target.value.replace(/\D/g, ""))
                    setMfaError(null)
                  }}
                  onKeyDown={(e) => {
                    if (e.key === "Enter" && code.length === 6) {
                      void handleDemoSubmit()
                    }
                  }}
                  placeholder="000000"
                />
                {mfaError && <small className="field-error">{mfaError}</small>}
              </label>
              <small className="demo-code">Demo code: 246810</small>
              <Button
                className="mfa-button"
                disabled={code.length !== 6 || verifyingDemo}
                onClick={() => void handleDemoSubmit()}
              >
                {verifyingDemo ? "Signing in..." : "Verify and open account"}
              </Button>
              <button
                className="text-link"
                onClick={() => {
                  setStep("signin")
                  setMfaError(null)
                }}
              >
                Back to Microsoft Outlook sign-in
              </button>
            </>
          ) : (
            <>
              {(error || oauthState === "error") && (
                <div className="alert error">
                  <Icon name="alert" />
                  <div>
                    <b>We couldn't complete Microsoft sign-in</b>
                    <span>
                      {oauthState === "error" && oauthMessage
                        ? oauthMessage
                        : "Check your connection or try your Microsoft account again."}
                    </span>
                  </div>
                </div>
              )}
              {oauthState === "authorizing" && (
                <div
                  className="banner info"
                  style={{ marginBottom: 12, textAlign: "left" }}
                >
                  <Icon name="clock" />
                  <div>
                    <b>Waiting for Microsoft Outlook</b>
                    <span>{oauthMessage}</span>
                  </div>
                </div>
              )}
              {oauthState === "not_configured" && (
                <div
                  className="banner warning"
                  style={{ marginBottom: 12, textAlign: "left" }}
                >
                  <Icon name="alert" />
                  <div>
                    <b>Microsoft OAuth credentials needed in .env.local</b>
                    <span>
                      Set <code>MICROSOFT_CLIENT_ID</code> and{" "}
                      <code>MICROSOFT_CLIENT_SECRET</code> in{" "}
                      <code>.env.local</code>, with Redirect URI{" "}
                      <code>{redirectUriHint}</code> — or use Demo MFA below to
                      test email-linked accounts right away.
                    </span>
                  </div>
                </div>
              )}
              <button
                type="button"
                className="microsoft-btn"
                aria-label="Sign in with Microsoft"
                onClick={() => void handleOutlookLogin()}
              >
                <span className="ms-grid" aria-hidden="true">
                  <i />
                  <i />
                  <i />
                  <i />
                </span>
                {oauthState === "authorizing"
                  ? "Waiting for Microsoft popup..."
                  : "Sign in with Microsoft"}
              </button>
              <Button
                kind="secondary"
                className="mfa-button"
                onClick={() => void handleOutlookLogin("consumers")}
              >
                Sign in with Personal Outlook (@outlook.com)
              </Button>
              <button
                type="button"
                className="text-link"
                onClick={() => {
                  setOauthState("idle")
                  setStep("mfa")
                }}
              >
                Use offline Demo Workspace (MFA 246810)
              </button>
              <div className="secure-note">
                <Icon name="lock" size={16} /> Linked directly to your email
                account via Microsoft OAuth 2.0 + SQLite
              </div>
              <p className="legal">
                By continuing, you agree to CLA's acceptable use and privacy
                policies.
              </p>
              <button className="text-link" onClick={() => setError(!error)}>
                {error ? "Clear error preview" : "Preview failed sign-in"}
              </button>
              <button className="text-link" onClick={() => setModal("session")}>
                Preview session-expired state
              </button>
              <button className="text-link" onClick={() => setStep("locked")}>
                Preview account lockout
              </button>
            </>
          )}
        </div>
      </div>
    </div>
  )
}

function Permissions({
  setPage,
  onConnect,
}: {
  setPage: (p: Page) => void
  onConnect: () => void
}) {
  const [outlook, setOutlook] = useState(true)
  return (
    <div className="setup-page">
      <div className="setup-top">
        <div className="brand">
          <span className="brand-mark">F</span>
          <span>
            FollowUp <b>AI</b>
          </span>
        </div>
        <GovernanceBadge />
      </div>
      <div className="setup-card">
        <div className="step-label">STEP 1 OF 2</div>
        <h1>Connect your Microsoft workspace</h1>
        <p>
          Choose where FollowUp AI can look for task instructions. You stay in
          control.
        </p>
        <div className="permission-list">
          <div className="permission">
            <span className="app-icon outlook">O</span>
            <div>
              <b>Outlook Mail & Calendar</b>
              <small>
                Reads redacted email text and meeting times. Attachments are
                never opened.
              </small>
            </div>
            <Toggle on={outlook} setOn={setOutlook} />
          </div>
        </div>
        <div className="data-box">
          <Icon name="shield" />
          <div>
            <b>Protected before AI processing</b>
            <p>
              NRIC/IDs, dates of birth, personal information and client names
              are masked in this simulation. Production controls require firm
              verification.
            </p>
          </div>
        </div>
        <div className="permission-points">
          <span>✓ Email and message text only</span>
          <span>✓ Engagement permissions inherited</span>
          <span>× No attachment reading</span>
        </div>
        <div className="form-actions">
          <Button kind="secondary" onClick={() => setPage("login")}>
            Back
          </Button>
          <Button
            disabled={!outlook}
            onClick={() => {
              onConnect()
              setPage("onboarding")
            }}
          >
            Connect
          </Button>
        </div>
      </div>
    </div>
  )
}

function LegacyOutlookConsent({
  nav,
  setModal,
}: {
  nav: (p: Page) => void
  setModal: (m: Modal) => void
}) {
  return (
    <div>
      <PageHead
        title="Outlook connection"
        desc="Review and manage FollowUp AI's Microsoft permissions."
        action={
          <Button kind="secondary" onClick={() => nav("settings")}>
            Back to Settings
          </Button>
        }
      />
      <div className="consent-layout">
        <section className="card consent-card">
          <div className="consent-head">
            <span className="app-icon outlook">O</span>
            <div>
              <h2>Microsoft Outlook</h2>
              <p>Simulated demo account · priya.n.cla@outlook.com</p>
            </div>
            <span className="active-user">Demo connected</span>
          </div>
          <h3>Permissions requested</h3>
          <div className="permission-checklist">
            <div>
              <span className="safe-check">✓</span>
              <p>
                <b>Read email text</b>
                <small>Redacted message body and sender metadata only.</small>
              </p>
            </div>
            <div>
              <span className="safe-check">✓</span>
              <p>
                <b>Read calendar</b>
                <small>
                  Meeting titles, attendees and times for reminders.
                </small>
              </p>
            </div>
          </div>
          <h3>FollowUp AI does not access</h3>
          <div className="not-accessed">
            {["Attachments", "Send email", "Delete or move messages"].map(
              (x) => (
                <span>
                  <Icon name="x" size={15} />
                  {x}
                </span>
              ),
            )}
          </div>
          <div className="consent-footer">
            <div>
              <Icon name="shield" />
              <span>
                <b>Least-privilege access</b>
                <small>Delegated access can be revoked at any time.</small>
              </span>
            </div>
            <Button kind="danger" onClick={() => setModal("revokeOutlook")}>
              Revoke access
            </Button>
          </div>
        </section>
        <aside className="card consent-aside">
          <GovernanceBadge />
          <h2>How your data is protected</h2>
          <p>
            Personal data is masked before approved AI processing. Client
            information remains restricted to the engagement team.
          </p>
          <Button kind="secondary" onClick={() => nav("security")}>
            Open Security Centre
          </Button>
        </aside>
      </div>
    </div>
  )
}

function OutlookConsent({
  nav,
  connected,
  setConnected,
  authorizedUser,
  oauthError = null,
  onClearOAuthError,
  onExtract,
}: {
  nav: (p: Page) => void
  connected: boolean
  setConnected: (connected: boolean) => void
  authorizedUser: OutlookAuthorizedUser | null
  oauthError?: string | null
  onClearOAuthError?: () => void
  onExtract: (text: string) => void
  onScan: () => void
}) {
  const [step, setStep] = useState<1 | 5 | 6>(connected ? 5 : 1)
  const [scope, setScope] = useState("All inbox emails")
  const [revokeOpen, setRevokeOpen] = useState(false)
  const [selectedEmails, setSelectedEmails] = useState<string[]>([])
  const [liveMessages, setLiveMessages] = useState<LiveOutlookMessage[]>([])
  const [activeEmail, setActiveEmail] = useState("")
  const [loadingMessages, setLoadingMessages] = useState(false)
  const [sessionNeedsRefresh, setSessionNeedsRefresh] = useState(false)
  const [mailSearch, setMailSearch] = useState("")
  const [unreadOnly, setUnreadOnly] = useState(false)
  const [authStatus, setAuthStatus] = useState<
    "idle" | "authorizing" | "not_configured" | "error"
  >("idle")
  const [authMessage, setAuthMessage] = useState("")
  const [callbackUri, setCallbackUri] = useState("")

  const reloadLiveMessages = async () => {
    setLoadingMessages(true)
    try {
      const { messages: msgs, unauthorized } =
        await fetchLiveOutlookMessagesWithStatus()
      setSessionNeedsRefresh(unauthorized)
      setLiveMessages(msgs)
      if (msgs[0] && !msgs.some((m) => m.id === activeEmail)) {
        setActiveEmail(msgs[0].id)
      }
    } finally {
      setLoadingMessages(false)
    }
  }

  useEffect(() => {
    if (connected) {
      setStep(5)
      setAuthStatus("idle")
      void reloadLiveMessages()
    } else if (step === 5) {
      setStep(1)
    }
  }, [connected])

  const formatMailTime = (iso: string): string => {
    if (!iso) return ""
    const parsed = new Date(iso)
    if (Number.isNaN(parsed.getTime())) return ""
    const now = new Date()
    const sameDay =
      parsed.getFullYear() === now.getFullYear() &&
      parsed.getMonth() === now.getMonth() &&
      parsed.getDate() === now.getDate()
    return new Intl.DateTimeFormat("en-SG", sameDay
      ? { hour: "numeric", minute: "2-digit", timeZone: "Asia/Singapore" }
      : { day: "numeric", month: "short", timeZone: "Asia/Singapore" },
    ).format(parsed)
  }

  const formatMailFullTime = (iso: string): string => {
    if (!iso) return ""
    const parsed = new Date(iso)
    if (Number.isNaN(parsed.getTime())) return ""
    return new Intl.DateTimeFormat("en-SG", {
      weekday: "short",
      day: "numeric",
      month: "short",
      year: "numeric",
      hour: "numeric",
      minute: "2-digit",
      timeZone: "Asia/Singapore",
    }).format(parsed)
  }

  const filteredMessages = liveMessages.filter((email) => {
    if (unreadOnly && email.isRead !== false) return false
    const rangeDays = scope === "Last 7 days" ? 7 : scope === "Last 30 days" ? 30 : null
    if (rangeDays !== null) {
      const receivedAt = new Date(email.receivedAt).getTime()
      if (!Number.isFinite(receivedAt) || receivedAt < Date.now() - rangeDays * 86_400_000) {
        return false
      }
    }
    const q = mailSearch.trim().toLowerCase()
    if (!q) return true
    return (
      email.sender.toLowerCase().includes(q) ||
      email.address.toLowerCase().includes(q) ||
      email.subject.toLowerCase().includes(q) ||
      email.bodyPreview.toLowerCase().includes(q)
    )
  })
  const unreadCount = liveMessages.filter((m) => m.isRead === false).length

  useEffect(() => {
    if (oauthError) {
      setAuthStatus("error")
      setAuthMessage(
        oauthError === "server_error"
          ? "Microsoft returned server_error on /common. Try signing in with Personal Outlook (/consumers) below."
          : oauthError,
      )
    }
  }, [oauthError])

  const handleAuthorize = async (authority?: "common" | "consumers") => {
    onClearOAuthError?.()
    setAuthStatus("authorizing")
    setAuthMessage("")
    const result = await startOutlookOAuthPopup(authority)
    if (result.status === "opened") {
      setAuthMessage(
        "Complete Microsoft sign-in and consent in the Outlook popup window...",
      )
      return
    }
    if (result.status === "not_configured") {
      setAuthStatus("not_configured")
      setCallbackUri(
        result.redirectUri || `${window.location.origin}/auth/callback`,
      )
      setAuthMessage(
        result.message ||
          "Microsoft OAuth credentials are not configured on the server yet.",
      )
      return
    }
    setAuthStatus("error")
    setAuthMessage(result.message || "Unable to open Outlook authorization.")
  }

  return (
    <div>
      <PageHead
        title="Outlook"
        desc="Authorize your Microsoft Outlook account to read mail text and calendar events (no attachments)."
        action={
          <Button kind="secondary" onClick={() => nav("dashboard")}>
            Back to Home
          </Button>
        }
      />
      {step === 1 && (
        <div className="restricted-state">
          <div className="state-icon">
            <span className="app-icon outlook">O</span>
          </div>
          <h2>Outlook is not connected</h2>
          <p>
            Authorize FollowUp AI in Microsoft Outlook using OAuth 2.0
            (delegated read-only scopes: <code>Mail.Read</code>,{" "}
            <code>Calendars.Read</code>).
          </p>
          {authStatus === "authorizing" && authMessage && (
            <div
              className="banner info"
              style={{ textAlign: "left", maxWidth: 520, margin: "0 auto 16px" }}
            >
              <Icon name="clock" />
              <div>
                <b>Waiting for Microsoft authorization</b>
                <span>{authMessage}</span>
              </div>
            </div>
          )}
          {authStatus === "error" && authMessage && (
            <div
              className="alert error"
              style={{ textAlign: "left", maxWidth: 520, margin: "0 auto 16px" }}
            >
              <Icon name="alert" />
              <div>
                <b>Authorization could not start</b>
                <span>{authMessage}</span>
              </div>
            </div>
          )}
          {authStatus === "not_configured" && (
            <div
              className="banner warning"
              style={{ textAlign: "left", maxWidth: 640, margin: "0 auto 16px" }}
            >
              <Icon name="alert" />
              <div>
                <b>Microsoft OAuth App not configured on server</b>
                <span>
                  Set <code>MICROSOFT_CLIENT_ID</code> and{" "}
                  <code>MICROSOFT_CLIENT_SECRET</code> in AI Studio Secrets, and
                  add this Web Redirect URI in Microsoft Entra ID:{" "}
                  <code>{callbackUri}</code>
                </span>
              </div>
            </div>
          )}
          <div style={{ display: "flex", gap: 10, justifyContent: "center", flexWrap: "wrap" }}>
            <Button
              onClick={() => void handleAuthorize()}
              disabled={authStatus === "authorizing"}
            >
              {authStatus === "authorizing"
                ? "Waiting for Microsoft popup..."
                : "Authorize in Outlook"}
            </Button>
            <Button
              kind="secondary"
              onClick={() => void handleAuthorize("consumers")}
              disabled={authStatus === "authorizing"}
            >
              Use Personal Outlook
            </Button>
          </div>
        </div>
      )}
      {step === 5 && (
        <div>
          <div className="banner info">
            <Icon name="mail" />
            <div>
              <b>
                Authorized as{" "}
                {authorizedUser
                  ? `${authorizedUser.name} (${authorizedUser.email})`
                  : "Microsoft Outlook"}
              </b>
              <span>
                {sessionNeedsRefresh
                  ? "The server restarted since your last visit—refresh Microsoft sign-in to sync live mail."
                  : "Select one or more emails for FollowUp AI to mask, check and extract."}
              </span>
            </div>
            {sessionNeedsRefresh ? (
              <div style={{ display: "flex", gap: 8 }}>
                <Button kind="secondary" onClick={() => void handleAuthorize()}>
                  Refresh session
                </Button>
                <Button
                  kind="secondary"
                  onClick={() => void handleAuthorize("consumers")}
                >
                  Personal Outlook
                </Button>
              </div>
            ) : (
              <span className="active-user">OAuth active</span>
            )}
          </div>
          <section className="card outlook-inbox">
            <aside className="outlook-folders">
              <div className="outlook-wordmark">
                <span className="app-icon outlook">O</span>
                <div>
                  <b>Outlook</b>
                  <small>Mail.Read</small>
                </div>
              </div>
              <button
                type="button"
                className={!unreadOnly ? "active" : ""}
                onClick={() => setUnreadOnly(false)}
              >
                <Icon name="mail" size={15} />
                <span>Inbox</span>
                <small>{liveMessages.length}</small>
              </button>
              <button
                type="button"
                className={unreadOnly ? "active" : ""}
                onClick={() => setUnreadOnly(true)}
              >
                <Icon name="clock" size={15} />
                <span>Unread</span>
                <small>{unreadCount}</small>
              </button>
              <label className="outlook-scope">
                Sync scope
                <select
                  value={scope}
                  onChange={(event) => setScope(event.target.value)}
                >
                  <option>All inbox emails</option>
                  <option>Last 30 days</option>
                  <option>Last 7 days</option>
                </select>
              </label>
              <div className="outlook-privacy-chip">
                <Icon name="shield" size={14} />
                <span>Attachments are never opened</span>
              </div>
            </aside>
            <div className="outlook-message-list">
              <div className="outlook-list-head">
                <div>
                  <h2>{unreadOnly ? "Unread" : "Inbox"}</h2>
                  <small>{authorizedUser?.email || "Outlook Inbox"}</small>
                </div>
                <div className="outlook-list-actions">
                  <button
                    type="button"
                    className="outlook-refresh-btn"
                    onClick={() => void reloadLiveMessages()}
                    disabled={loadingMessages}
                  >
                    {loadingMessages ? "Syncing..." : "Refresh"}
                  </button>
                  <label className="outlook-select-all">
                    <input
                      type="checkbox"
                      checked={
                        filteredMessages.length > 0 &&
                        filteredMessages.every((email) =>
                          selectedEmails.includes(email.id),
                        )
                      }
                      onChange={(event) =>
                        setSelectedEmails(
                          event.target.checked
                            ? filteredMessages.map((email) => email.id)
                            : [],
                        )
                      }
                    />
                    Select all
                  </label>
                </div>
              </div>
              <div className="outlook-list-search">
                <Icon name="search" size={14} />
                <input
                  type="search"
                  placeholder="Filter by sender or subject..."
                  value={mailSearch}
                  onChange={(event) => setMailSearch(event.target.value)}
                />
              </div>
              <div className="outlook-list-scroll">
                {loadingMessages && liveMessages.length === 0 ? (
                  <div className="outlook-empty-list">
                    Loading your recent Outlook messages...
                  </div>
                ) : filteredMessages.length === 0 ? (
                  <div className="outlook-empty-list">
                    {liveMessages.length === 0
                      ? "No recent messages returned from your Outlook Inbox."
                      : "No messages match this filter."}
                  </div>
                ) : (
                  filteredMessages.map((email) => {
                    const isSelected = selectedEmails.includes(email.id)
                    const isActive = activeEmail === email.id
                    const isUnread = email.isRead === false
                    return (
                      <div
                        key={email.id}
                        role="button"
                        tabIndex={0}
                        className={`outlook-message ${isActive ? "active" : ""} ${isUnread ? "unread" : ""}`}
                        onClick={() => setActiveEmail(email.id)}
                        onKeyDown={(event) => {
                          if (event.key === "Enter" || event.key === " ") {
                            event.preventDefault()
                            setActiveEmail(email.id)
                          }
                        }}
                      >
                        <input
                          type="checkbox"
                          checked={isSelected}
                          aria-label={`Select ${email.subject}`}
                          onClick={(event) => event.stopPropagation()}
                          onChange={(event) =>
                            setSelectedEmails((items) =>
                              event.target.checked
                                ? [...items, email.id]
                                : items.filter((id) => id !== email.id),
                            )
                          }
                        />
                        <Avatar name={email.sender} small />
                        <div className="outlook-message-body">
                          <div className="outlook-message-top">
                            <span className="outlook-sender">
                              {isUnread && (
                                <span
                                  className="outlook-unread-dot"
                                  aria-label="Unread"
                                />
                              )}
                              {email.sender}
                            </span>
                            <span className="outlook-time">
                              {email.hasAttachments && (
                                <Icon name="upload" size={12} />
                              )}
                              {formatMailTime(email.receivedAt)}
                            </span>
                          </div>
                          <div className="outlook-subject">{email.subject}</div>
                          <div className="outlook-snippet">
                            {email.bodyPreview || "No message preview"}
                          </div>
                        </div>
                      </div>
                    )
                  })
                )}
              </div>
            </div>
            <article className="outlook-reading-pane">
              {(() => {
                const email =
                  filteredMessages.find((item) => item.id === activeEmail) ||
                  liveMessages.find((item) => item.id === activeEmail) ||
                  filteredMessages[0] ||
                  liveMessages[0]
                if (!email) {
                  return (
                    <div className="outlook-reading-empty">
                      <Icon name="mail" size={24} />
                      <p>Select an authorized Outlook message to read.</p>
                    </div>
                  )
                }
                const isSelected = selectedEmails.includes(email.id)
                const bodyContent = email.bodyText || email.bodyPreview || "(Empty email body)"
                return (
                  <>
                    <header className="outlook-reading-header">
                      <div className="outlook-reading-eyebrow-row">
                        <span className="eyebrow navy">MESSAGE PREVIEW</span>
                        {email.receivedAt && (
                          <span className="outlook-reading-date">
                            {formatMailFullTime(email.receivedAt)}
                          </span>
                        )}
                      </div>
                      <h2>{email.subject}</h2>
                      <div className="outlook-reading-sender-row">
                        <div className="person-cell">
                          <Avatar name={email.sender} />
                          <div>
                            <b>{email.sender}</b>
                            <small>{email.address || "Outlook sender"}</small>
                            {email.toRecipients && email.toRecipients.length > 0 && (
                              <small className="outlook-to-line">
                                To: {email.toRecipients.join(", ")}
                              </small>
                            )}
                          </div>
                        </div>
                        <button
                          type="button"
                          className={`outlook-select-pill ${isSelected ? "selected" : ""}`}
                          onClick={() =>
                            setSelectedEmails((items) =>
                              isSelected
                                ? items.filter((id) => id !== email.id)
                                : [...items, email.id],
                            )
                          }
                        >
                          {isSelected ? "Selected for AI" : "Select for AI"}
                        </button>
                      </div>
                    </header>
                    {email.hasAttachments && (
                      <div className="attachment-warning">
                        <Icon name="alert" />
                        <span>
                          <b>Attachment detected</b>
                          Attachments are never read or downloaded.
                        </span>
                      </div>
                    )}
                    <div className="outlook-reading-body">{bodyContent}</div>
                  </>
                )
              })()}
            </article>
          </section>
          <div className="outlook-extract-bar">
            <span>
              <b>{selectedEmails.length}</b> email
              {selectedEmails.length === 1 ? "" : "s"} selected
            </span>
            <div className="form-actions">
              <Button kind="secondary" onClick={() => setStep(6)}>
                Connection settings
              </Button>
              <Button
                disabled={selectedEmails.length === 0}
                onClick={() => {
                  const selected = liveMessages.filter((email) =>
                    selectedEmails.includes(email.id),
                  )
                  const text = selected
                    .map(
                      (email) =>
                        `From: ${email.sender} <${email.address}>\nSubject: ${email.subject}\n\n${email.bodyText || email.bodyPreview}`,
                    )
                    .join("\n\n")
                  onExtract(text)
                }}
              >
                Extract selected with AI
              </Button>
            </div>
          </div>
        </div>
      )}
      {step === 6 && (
        <section className="card settings-card outlook-status">
          <SettingsTitle
            title={connected ? "Connected account" : "Outlook disconnected"}
            desc={
              connected
                ? authorizedUser
                  ? `${authorizedUser.name} · ${authorizedUser.email}`
                  : "Authorized via Microsoft OAuth"
                : "Authorize again to resume Outlook mail and calendar sync."
            }
          />
          {connected ? (
            <>
              <SettingRow
                title="Permissions granted"
                desc="Mail.Read and Calendars.Read (delegated read-only)"
              >
                <span className="active-user">Granted</span>
              </SettingRow>
              <SettingRow
                title="Token storage"
                desc="OAuth tokens held on server only"
              >
                <span className="active-user">Protected</span>
              </SettingRow>
              <Button kind="danger" onClick={() => setRevokeOpen(true)}>
                Revoke access
              </Button>
            </>
          ) : (
            <Button onClick={() => void handleAuthorize()}>
              Authorize in Outlook
            </Button>
          )}
        </section>
      )}
      {revokeOpen && (
        <div className="modal-layer">
          <div
            className="modal-backdrop"
            onClick={() => setRevokeOpen(false)}
          />
          <section className="modal" role="dialog" aria-modal="true">
            <div className="modal-head">
              <h2>Revoke Outlook access?</h2>
              <button className="icon-btn" onClick={() => setRevokeOpen(false)}>
                <Icon name="x" />
              </button>
            </div>
            <div className="modal-body">
              <p>
                Email imports and calendar sync will stop. Existing tasks remain
                available.
              </p>
            </div>
            <div className="modal-actions">
              <Button kind="secondary" onClick={() => setRevokeOpen(false)}>
                Cancel
              </Button>
              <Button
                kind="danger"
                onClick={async () => {
                  await disconnectOutlookSession()
                  setConnected(false)
                  setRevokeOpen(false)
                }}
              >
                Revoke access
              </Button>
            </div>
          </section>
        </div>
      )}
    </div>
  )
}

function MailboxFlow({
  role,
  emails,
  setEmails,
  nav,
  toast,
  config,
  outlookConnected,
  outlookUser,
  onAuthorizeOutlook,
  onSendToReview,
  onScanComplete,
}: {
  role: Role
  emails: MailboxEmail[]
  setEmails: React.Dispatch<React.SetStateAction<MailboxEmail[]>>
  nav: (page: Page) => void
  toast: (message: string, action?: () => void, actionLabel?: string) => void
  config: AppConfig
  outlookConnected: boolean
  outlookUser: OutlookAuthorizedUser | null
  onAuthorizeOutlook: () => void
  onSendToReview: (items: ImportedReviewItem[]) => void
  onScanComplete: (date: Date) => void
}) {
  const [view, setView] =
    useState<"scan" | "complete" | "summaries" | "flagged">("scan")
  const [scanStep, setScanStep] = useState(config.reducedMotion ? 6 : 0)
  const [problem, setProblem] = useState("")
  const [cancelOpen, setCancelOpen] = useState(false)
  const [filter, setFilter] = useState("All")
  const [query, setQuery] = useState("")
  const [openOriginal, setOpenOriginal] = useState<number | null>(null)
  const [selectedSummary, setSelectedSummary] = useState<number | null>(null)
  const [selectedFlagged, setSelectedFlagged] = useState(7)
  const [flagTab, setFlagTab] = useState<"Flagged" | "Quarantined">("Flagged")
  const [decision, setDecision] = useState<null | {
    action: "quarantine" | "safe"
    id: number
  }>(null)
  const [reason, setReason] = useState("")
  const [reporting, setReporting] = useState<number | null>(null)
  const [reportReason, setReportReason] = useState("")
  const [countdown, setCountdown] = useState(30)
  const [liveFetchState, setLiveFetchState] = useState<
    "idle" | "loading" | "live" | "expired" | "empty"
  >(outlookConnected ? "loading" : "idle")
  const [scanTrigger, setScanTrigger] = useState(0)
  const actionLock = useRef(false)
  const mailboxOwner = outlookUser || PRIYA_DEFAULT_MAILBOX_USER

  const steps = [
    {
      title: "Connecting to Outlook",
      detail: outlookConnected
        ? `Authorised mailbox · ${mailboxOwner.email}`
        : "Outlook is not connected",
    },
    {
      title: "Reading email text only",
      detail: "Attachments are never opened or downloaded",
    },
    {
      title: "Hiding sensitive details",
      detail: "NRIC numbers, phone numbers, and client names masked",
    },
    {
      title: "Checking sender authenticity",
      detail: "Scanning for spoofed addresses and prompt injections",
    },
    {
      title: "Sorting messages",
      detail: "Categorising into Task, FYI, or Unclear",
    },
    {
      title: "Writing concise summaries",
      detail: "Preparing verifiable cards for review",
    },
  ]

  useEffect(() => {
    let cancelled = false
    if (view !== "scan" || problem) return
    if (!outlookConnected) {
      setLiveFetchState("idle")
      setEmails([])
      return
    }

    setLiveFetchState("loading")
    void fetchLiveOutlookMessagesWithStatus().then(({ messages, unauthorized }) => {
      if (cancelled) return
      if (unauthorized) {
        setLiveFetchState("expired")
        return
      }
      if (messages.length > 0) {
        const mapped = messages.map((msg, idx) =>
          mapLiveOutlookMessageToMailboxEmail(msg, idx, outlookUser, config),
        )
        setEmails(mapped)
        const firstFlagged = mapped.find((m) => m.risk !== "Safe")
        if (firstFlagged) setSelectedFlagged(firstFlagged.id)
        setLiveFetchState("live")
      } else {
        setEmails([])
        setLiveFetchState("empty")
      }
    })

    return () => {
      cancelled = true
    }
  }, [outlookConnected, outlookUser, view, problem, scanTrigger])

  useEffect(() => {
    if (!outlookConnected || view !== "scan" || problem || config.reducedMotion) return
    if (scanStep >= steps.length) {
      onScanComplete(new Date())
      const timer = window.setTimeout(() => setView("complete"), 350)
      return () => window.clearTimeout(timer)
    }
    const stepDelay = outlookConnected ? 950 : 1200
    const timer = window.setTimeout(
      () => setScanStep((step) => step + 1),
      stepDelay,
    )
    return () => window.clearTimeout(timer)
  }, [scanStep, view, problem, config.reducedMotion, outlookConnected])

  useEffect(() => {
    if (outlookConnected && view === "scan" && config.reducedMotion && !problem) {
      onScanComplete(new Date())
      const timer = window.setTimeout(() => setView("complete"), 300)
      return () => window.clearTimeout(timer)
    }
  }, [view, config.reducedMotion, problem, outlookConnected])

  useEffect(() => {
    if (problem !== "busy") {
      setCountdown(30)
      return
    }
    const timer = window.setInterval(
      () => setCountdown((value) => Math.max(0, value - 1)),
      1000,
    )
    return () => window.clearInterval(timer)
  }, [problem])

  const safeCount = emails.filter((email) => email.risk === "Safe").length
  const suspiciousCount = emails.filter(
    (email) => email.risk === "Suspicious" && !email.quarantined,
  ).length
  const phishingCount = emails.filter(
    (email) => email.risk === "Likely phishing" && !email.quarantined,
  ).length
  const taskCount = emails.filter((email) => email.type === "Task").length
  const fyiCount = emails.filter((email) => email.type === "FYI").length
  const unclearCount = emails.filter((email) => email.type === "Unclear").length
  const attachmentCount = emails.filter((email) => email.hasAttachments).length
  const activeFlagged = emails.filter(
    (email) => email.risk !== "Safe" && !email.quarantined && !email.resolved,
  )
  const quarantined = emails.filter((email) => email.quarantined)
  const visibleSummaries = emails.filter((email) => {
    const matchesFilter =
      filter === "All" ||
      (filter === "Tasks" && email.type === "Task") ||
      (filter === "FYI" && email.type === "FYI") ||
      (filter === "Unclear" && email.type === "Unclear") ||
      (filter === "Flagged" && email.risk !== "Safe")
    return (
      matchesFilter &&
      `${email.sender} ${email.subject} ${email.summary}`
        .toLowerCase()
        .includes(query.toLowerCase())
    )
  })
  const selected =
    emails.find((email) => email.id === selectedFlagged) || activeFlagged[0]
  const completeScan = () => {
    setProblem("")
    setScanStep(0)
    setScanTrigger((v) => v + 1)
    setView("scan")
  }
  const applyDecision = () => {
    if (!decision || actionLock.current) return
    if (decision.action === "safe" && reason.trim().length < 5) return
    actionLock.current = true
    const previous = emails
    const target = emails.find((email) => email.id === decision.id)
    const nextFlagged = emails.find(
      (email) =>
        email.id !== decision.id &&
        email.risk !== "Safe" &&
        !email.quarantined &&
        !email.resolved,
    )
    setEmails((items) =>
      items.map((email) =>
        email.id === decision.id
          ? decision.action === "quarantine"
            ? { ...email, quarantined: true }
            : {
                ...email,
                risk: "Safe",
                resolved: true,
                reason: `Marked safe: ${reason.trim()}`,
              }
          : email,
      ),
    )
    setDecision(null)
    setReason("")
    if (nextFlagged) setSelectedFlagged(nextFlagged.id)
    actionLock.current = false
    toast(
      `${target?.subject || "Email"} ${
        decision.action === "quarantine" ? "quarantined" : "marked safe"
      }. Audit entry added.`,
      () => setEmails(previous),
      "Undo",
    )
  }
  if (role === "Staff")
    return (
      <div>
        <PageHead title="Mailbox scan" desc="Mailbox security and task triage" />
        <div className="restricted-state">
          <div className="state-icon">
            <Icon name="lock" size={30} />
          </div>
          <h2>You don't have permission</h2>
          <Button kind="secondary" onClick={() => nav("dashboard")}>
            Back
          </Button>
        </div>
      </div>
    )

  const pageDesc =
    liveFetchState === "live"
      ? `Scanning live emails from ${mailboxOwner.email} (read-only text, attachments never opened).`
      : liveFetchState === "expired"
        ? `Outlook session expired for ${mailboxOwner.email}. Reconnect Outlook to refresh live mail.`
        : "Connect Outlook to load and review messages from your Inbox."

  if (!outlookConnected) {
    return (
      <div>
        <PageHead title="Mailbox scan" desc={pageDesc} />
        <div className="restricted-state">
          <div className="state-icon"><Icon name="mail" size={30} /></div>
          <h2>Outlook is not connected</h2>
          <p>Connect an Outlook account to scan Inbox messages.</p>
          <Button onClick={onAuthorizeOutlook}>Connect Outlook</Button>
        </div>
      </div>
    )
  }

  const checkedCount = Math.min(
    emails.length,
    Math.round((scanStep / steps.length) * emails.length),
  )
  const progressPercent = Math.min(
    100,
    Math.round((scanStep / steps.length) * 100),
  )

  return (
    <div>
      <PageHead
        title={
          view === "scan"
            ? "Checking your mailbox"
            : view === "complete"
              ? "Mailbox scan complete"
              : view === "summaries"
                ? "Mailbox summaries"
                : "Review suspicious emails"
        }
        desc={pageDesc}
        action={
          view !== "scan" ? (
            <Button kind="secondary" onClick={completeScan}>
              Run scan again
            </Button>
          ) : undefined
        }
      />
      {liveFetchState === "expired" && (
        <div className="banner warning">
          <Icon name="alert" />
          <div>
            <b>Outlook session needs refresh</b>
            <span>
              Your Microsoft session expired on the server. Reconnect to sync live emails from {mailboxOwner.email}.
            </span>
          </div>
          <Button kind="secondary" onClick={onAuthorizeOutlook}>
            Reconnect Outlook
          </Button>
        </div>
      )}
      {view === "scan" && (
        <>
          {problem ? (
            <section className="card mailbox-problem">
              <div className="state-icon error">
                <Icon name="alert" size={28} />
              </div>
              <h2>
                {
                  {
                    revoked: "Outlook access revoked",
                    busy: "Scan paused, resuming shortly",
                    unavailable: "Outlook unavailable",
                    empty: "Your mailbox is empty",
                    shared: "Which mailbox should we check?",
                    malformed: "Output rejected, retrying 1 of 2",
                    slow: "Writing summaries…",
                  }[problem]
                }
              </h2>
              <p>
                {problem === "busy"
                  ? countdown > 0
                    ? `Microsoft returned 429. Retrying in ${countdown} seconds.`
                    : "Retry timeout after 30 seconds. Try again."
                  : problem === "unavailable"
                    ? "Cached results remain available. Last successful scan: 4 days ago (stale)."
                    : problem === "malformed"
                      ? "Summary unavailable. Showing original text."
                      : problem === "slow"
                        ? "You can leave this page and return when summaries are ready."
                        : "No changes were made."}
              </p>
              {problem === "shared" && (
                <select aria-label="Select mailbox">
                  <option>
                    {mailboxOwner.name} ({mailboxOwner.email})
                  </option>
                  <option>Assurance shared mailbox</option>
                </select>
              )}
              <div className="form-actions">
                {problem === "revoked" && (
                  <Button onClick={() => nav("outlook")}>
                    Reconnect Outlook
                  </Button>
                )}
                {problem === "empty" ? (
                  <Button onClick={() => nav("dashboard")}>
                    Go to Dashboard
                  </Button>
                ) : (
                  <Button onClick={completeScan}>
                    {problem === "shared" ? "Check mailbox" : "Retry"}
                  </Button>
                )}
              </div>
            </section>
          ) : (
            <section className="card mailbox-scan" aria-label="Mailbox scan progress">
              <div className="mailbox-scan-head">
                <div className="mailbox-scan-title">
                  <span className="mailbox-scan-icon" aria-hidden="true">
                    <Icon name="mail" size={20} />
                  </span>
                  <div>
                    <h2>Checking {mailboxOwner.name}&apos;s mailbox</h2>
                    <div className="mailbox-meta-line">
                      <span>{mailboxOwner.email}</span>
                      <span aria-hidden="true">·</span>
                      <span>
                        {liveFetchState === "live"
                          ? "Live Outlook inbox"
                          : liveFetchState === "loading"
                            ? "Syncing live Outlook…"
                            : "Sample mailbox"}
                      </span>
                      <span aria-hidden="true">·</span>
                      <span className="tabular-nums">
                        {checkedCount} of {emails.length} emails checked
                      </span>
                    </div>
                  </div>
                </div>
                {!outlookConnected && (
                  <button
                    type="button"
                    className="text-link"
                    onClick={onAuthorizeOutlook}
                  >
                    Connect live Outlook
                  </button>
                )}
              </div>

              <div className="mailbox-progress-wrap">
                <div className="mailbox-progress-meta">
                  <span>
                    {scanStep >= steps.length
                      ? "Finalising summaries…"
                      : steps[Math.min(scanStep, steps.length - 1)].title}
                  </span>
                  <strong className="tabular-nums">{progressPercent}%</strong>
                </div>
                <Progress value={progressPercent} />
              </div>

              <ol className="scan-steps">
                {steps.map((step, index) => {
                  const status =
                    index < scanStep
                      ? "done"
                      : index === scanStep
                        ? "active"
                        : "pending"
                  return (
                    <li key={step.title} className={`scan-step-row ${status}`}>
                      <span className="scan-step-marker" aria-hidden="true">
                        {status === "done" ? (
                          "✓"
                        ) : status === "active" && !config.reducedMotion ? (
                          <i className="scan-spinner" />
                        ) : (
                          index + 1
                        )}
                      </span>
                      <div className="scan-step-copy">
                        <b>{step.title}</b>
                        <small>{step.detail}</small>
                      </div>
                      <span className="scan-step-state">
                        {status === "done"
                          ? "Done"
                          : status === "active"
                            ? "Checking"
                            : "Queued"}
                      </span>
                    </li>
                  )
                })}
              </ol>

              <div className="mailbox-scan-actions">
                <div>
                  <b>Runs in the background</b>
                  <small>
                    You can leave this page; a notification appears when summaries are ready.
                  </small>
                </div>
                <div className="form-actions">
                  <Button
                    kind="secondary"
                    onClick={() => {
                      nav("dashboard")
                      window.setTimeout(
                        () => toast("Mailbox scan complete"),
                        1500,
                      )
                    }}
                  >
                    Leave page
                  </Button>
                  <Button kind="danger" onClick={() => setCancelOpen(true)}>
                    Cancel scan
                  </Button>
                </div>
              </div>
            </section>
          )}
          <div className="toolbar mailbox-sim-toolbar">
            <span className="toolbar-spacer" />
            <label>
              Simulate problem
              <select
                value={problem}
                onChange={(event) => setProblem(event.target.value)}
              >
                <option value="">None</option>
                <option value="revoked">Access revoked</option>
                <option value="busy">Microsoft busy (429)</option>
                <option value="unavailable">Outlook unavailable</option>
                <option value="empty">Empty mailbox</option>
                <option value="shared">Shared mailbox</option>
                <option value="malformed">Malformed AI output</option>
                <option value="slow">AI slow</option>
              </select>
            </label>
          </div>
        </>
      )}
      {view === "complete" && (
        <section className="card scan-complete" aria-label="Mailbox scan results">
          <div className="scan-complete-hero">
            <div className="state-icon success" aria-hidden="true">
              <Icon name="check" size={26} />
            </div>
            <div>
              <h2>
                {emails.length === 0
                  ? "No emails found in your Outlook inbox"
                  : activeFlagged.length > 0
                    ? `Scan complete — ${emails.length} emails checked, ${activeFlagged.length} need your attention`
                    : `Scan complete — all ${emails.length} emails look safe`}
              </h2>
              <div className="mailbox-meta-line">
                <span>{mailboxOwner.name}</span>
                <span aria-hidden="true">·</span>
                <span>{mailboxOwner.email}</span>
                <span aria-hidden="true">·</span>
                <span>
                  {liveFetchState === "live"
                    ? "Live Outlook inbox"
                    : "Sample mailbox"}
                </span>
              </div>
            </div>
          </div>

          {emails.length > 0 ? (
            <>
              <div className="scan-counts">
                <button
                  type="button"
                  className="scan-stat safe"
                  onClick={() => {
                    setFilter("All")
                    setView("summaries")
                  }}
                >
                  <span className="scan-stat-label">Safe</span>
                  <strong className="tabular-nums">{safeCount}</strong>
                  <small>No suspicious signals</small>
                </button>
                <button
                  type="button"
                  className="scan-stat suspicious"
                  onClick={() => {
                    if (suspiciousCount > 0) {
                      setView("flagged")
                    } else {
                      setFilter("Flagged")
                      setView("summaries")
                    }
                  }}
                >
                  <span className="scan-stat-label">Suspicious</span>
                  <strong className="tabular-nums">{suspiciousCount}</strong>
                  <small>Review recommended</small>
                </button>
                <button
                  type="button"
                  className="scan-stat phishing"
                  onClick={() => {
                    if (phishingCount > 0) {
                      setView("flagged")
                    } else {
                      setFilter("Flagged")
                      setView("summaries")
                    }
                  }}
                >
                  <span className="scan-stat-label">Likely phishing</span>
                  <strong className="tabular-nums">{phishingCount}</strong>
                  <small>Task creation disabled</small>
                </button>
              </div>

              <div className="scan-triage-strip tabular-nums">
                <span>
                  <b>{taskCount}</b> actionable {taskCount === 1 ? "task" : "tasks"}
                </span>
                <span aria-hidden="true">·</span>
                <span>
                  <b>{fyiCount}</b> FYI
                </span>
                <span aria-hidden="true">·</span>
                <span>
                  <b>{unclearCount}</b> unclear
                </span>
                <span aria-hidden="true">·</span>
                <span>
                  <b>{attachmentCount}</b> with skipped attachments
                </span>
              </div>

              <div className="scan-complete-actions">
                {activeFlagged.length > 0 ? (
                  <>
                    <Button onClick={() => setView("flagged")}>
                      Review {activeFlagged.length} flagged{" "}
                      {activeFlagged.length === 1 ? "email" : "emails"}
                    </Button>
                    <Button
                      kind="secondary"
                      onClick={() => setView("summaries")}
                    >
                      Read email summaries
                    </Button>
                  </>
                ) : (
                  <>
                    <Button onClick={() => setView("summaries")}>
                      Read {emails.length} email summaries
                    </Button>
                    <Button kind="secondary" onClick={() => nav("askAi")}>
                      Ask AI about this inbox
                    </Button>
                  </>
                )}
              </div>
            </>
          ) : (
            <div className="scan-complete-actions">
              <Button onClick={() => nav("outlook")}>Open Outlook Inbox</Button>
            </div>
          )}
        </section>
      )}
      {(view === "summaries" || view === "flagged") && (
        <div className="view-tabs">
          <button
            className={view === "summaries" ? "active" : ""}
            onClick={() => setView("summaries")}
          >
            Mailbox summaries
          </button>
          <button
            className={view === "flagged" ? "active" : ""}
            onClick={() => setView("flagged")}
          >
            Flagged emails · {activeFlagged.length}
          </button>
        </div>
      )}
      {view === "summaries" && (
        <>
          <div className="toolbar">
            <div className="search small">
              <Icon name="search" />
              <input
                placeholder="Search"
                value={query}
                onChange={(event) => setQuery(event.target.value)}
              />
            </div>
            <div className="status-filter-chips">
              {["All", "Tasks", "FYI", "Unclear", "Flagged"].map((item) => (
                <button
                  key={item}
                  className={filter === item ? "active" : ""}
                  onClick={() => setFilter(item)}
                >
                  {item}
                </button>
              ))}
            </div>
            <span className="toolbar-spacer" />
            <b>
              Showing {visibleSummaries.length} of {emails.length}
            </b>
          </div>
          <div className="mailbox-summary-list">
            {visibleSummaries.map((email) => (
              <article
                className="card mailbox-summary mailbox-summary-clickable"
                key={email.id}
                role="button"
                tabIndex={0}
                onClick={(event) => {
                  const target = event.target as HTMLElement
                  if (target.closest("button, a, summary, details, input, select")) {
                    return
                  }
                  setOpenOriginal(openOriginal === email.id ? null : email.id)
                }}
                onKeyDown={(event) => {
                  if (event.key === "Enter" || event.key === " ") {
                    event.preventDefault()
                    setOpenOriginal(openOriginal === email.id ? null : email.id)
                  }
                }}
              >
                <div className="mailbox-summary-head">
                  <div className="person-cell">
                    <Avatar name={email.sender} />
                    <span>
                      <b>{email.sender}</b>
                      <small>{email.date}</small>
                    </span>
                  </div>
                  <span className="type-label">{email.type}</span>
                  <span
                    className={`risk-badge ${email.risk.toLowerCase().replace(" ", "-")}`}
                  >
                    {email.risk}
                  </span>
                  <small className="risk-reasons">{email.reason}</small>
                  <b>{email.confidence}%</b>
                </div>
                <p className="summary-copy">{email.summary}</p>
                {email.note && <span className="waiting">{email.note}</span>}
                {email.id === 4 && !email.isLiveOutlook && (
                  <button
                    className="link"
                    onClick={() =>
                      toast("Two possible tasks opened for splitting")
                    }
                  >
                    Split into two tasks
                  </button>
                )}
                {email.note?.startsWith("View thread") && (
                  <button
                    className="link"
                    onClick={() => toast("Email thread opened")}
                  >
                    View thread
                  </button>
                )}
                <div className="summary-details">
                  {[
                    ["Owner", email.owner],
                    ["Deadline", email.deadline],
                    ["Project", email.project],
                  ].map((detail) => (
                    <button
                      key={detail[0]}
                      onClick={() =>
                        toast(`Source phrase for ${detail[0]} highlighted`)
                      }
                    >
                      <small>{detail[0]}</small>
                      <b>{detail[1]}</b>
                    </button>
                  ))}
                </div>
                {openOriginal === email.id && (
                  <div className="source-box">
                    <span>MASKED ORIGINAL</span>
                    <p className="full-email-record">
                      <mark>{fullEmailText(email)}</mark>
                    </p>
                  </div>
                )}
                <details className="review-details">
                  <summary>Why this summary?</summary>
                  <EmailCodeView email={email} toast={toast} />
                </details>
                <div className="form-actions">
                  <Button
                    kind="ghost"
                    onClick={() =>
                      setOpenOriginal(
                        openOriginal === email.id ? null : email.id,
                      )
                    }
                  >
                    {openOriginal === email.id
                      ? "Hide original"
                      : "View original"}
                  </Button>
                  <Button kind="ghost" onClick={() => setReporting(email.id)}>
                    Summary looks wrong
                  </Button>
                  {email.risk !== "Safe" ? (
                    <Button
                      onClick={() => {
                        setSelectedFlagged(email.id)
                        setView("flagged")
                      }}
                    >
                      Review this email
                    </Button>
                  ) : email.type === "Task" ? (
                    <Button
                      onClick={() => {
                        onSendToReview([
                          {
                            id: `mailbox-${email.id}`,
                            sender: email.sender,
                            subject: email.subject,
                            title: email.summary,
                            body: email.body,
                            risk: email.risk,
                            importedAt: new Date().toISOString(),
                          },
                        ])
                        toast("Email sent to Review Queue")
                      }}
                    >
                      Send to Review Queue
                    </Button>
                  ) : email.type === "FYI" ? (
                    <Button onClick={() => toast("Email marked as read")}>
                      Mark as read
                    </Button>
                  ) : (
                    <Button onClick={() => toast("Clarification requested")}>
                      Ask for clarification
                    </Button>
                  )}
                </div>
              </article>
            ))}
          </div>
        </>
      )}
      {view === "flagged" && (
        <>
          <div className="view-tabs compact">
            {(["Flagged", "Quarantined"] as const).map((tab) => (
              <button
                key={tab}
                className={flagTab === tab ? "active" : ""}
                onClick={() => {
                  setFlagTab(tab)
                  const first =
                    tab === "Flagged" ? activeFlagged[0] : quarantined[0]
                  if (first) setSelectedFlagged(first.id)
                }}
              >
                {tab} ·{" "}
                {tab === "Flagged" ? activeFlagged.length : quarantined.length}
              </button>
            ))}
          </div>
          {(flagTab === "Flagged" ? activeFlagged : quarantined).length === 0 ? (
            <section className="card state-card">
              <div className="state-icon success" aria-hidden="true">
                <Icon name="check" size={26} />
              </div>
              <h2>
                {flagTab === "Flagged"
                  ? "No flagged emails remaining"
                  : "No quarantined emails"}
              </h2>
              <p>
                {flagTab === "Flagged"
                  ? "Every scanned message in this mailbox is cleared or quarantined."
                  : "Emails you quarantine from the review list will appear here."}
              </p>
              <div className="form-actions">
                <Button onClick={() => setView("summaries")}>
                  Back to summaries
                </Button>
              </div>
            </section>
          ) : (
            <div className="flagged-layout">
              <aside className="card flagged-list">
                {(flagTab === "Flagged" ? activeFlagged : quarantined).map(
                  (email) => (
                    <button
                      key={email.id}
                      className={selected?.id === email.id ? "active" : ""}
                      onClick={() => setSelectedFlagged(email.id)}
                    >
                      <b>{email.sender}</b>
                      <span>{email.subject}</span>
                      <small>{email.summary}</small>
                      <span
                        className={`risk-badge ${email.risk.toLowerCase().replace(" ", "-")}`}
                      >
                        {email.risk}
                      </span>
                      <em>{email.reason}</em>
                    </button>
                  ),
                )}
              </aside>
              {selected && (
                <section className="card flagged-detail">
                  <span
                    className={`risk-badge ${selected.risk.toLowerCase().replace(" ", "-")}`}
                  >
                    {selected.risk}
                  </span>
                  <small className="risk-reasons">{selected.reason}</small>
                  <h2>Why was this flagged?</h2>
                  <p>{selected.summary}</p>
                  <div className="flag-checks">
                    {(() => {
                      const combinedText = `${selected.subject} ${selected.body} ${selected.reason}`.toLowerCase()
                      const replyMismatch =
                        Boolean(selected.replyTo) &&
                        selected.replyTo!.toLowerCase() !== selected.address.toLowerCase()
                      const spfPassed =
                        Boolean(selected.authenticationResults) &&
                        /pass/i.test(selected.authenticationResults || "")
                      const hasLinkWarning =
                        /bit\.ly|tinyurl|t\.co|payments\.example\.net|lookalike/i.test(combinedText)
                      const hasPromptInjection =
                        /ignore previous|system prompt|instruction aimed at the ai|hidden text/i.test(
                          combinedText,
                        )
                      const senderDomain = selected.address.split("@")[1] || "unknown"
                      const checks: Array<[string, string]> = [
                        [
                          selected.origin === "Internal" ? "pass" : "fail",
                          selected.origin === "Internal"
                            ? `Sender domain matches internal firm (${senderDomain})`
                            : `External or unverified sender domain · ${senderDomain}`,
                        ],
                        [
                          replyMismatch ? "fail" : "pass",
                          replyMismatch
                            ? `Reply-to differs from sender · ${selected.replyTo}`
                            : `Reply-to matches sender (${selected.address})`,
                        ],
                        [
                          hasLinkWarning ? "fail" : "pass",
                          hasLinkWarning
                            ? "Suspicious or shortened link found in message"
                            : "No shortened or mismatched links detected",
                        ],
                        [
                          spfPassed ? "pass" : "fail",
                          selected.authenticationResults
                            ? `Sender authentication · ${selected.authenticationResults}`
                            : "Sender authentication not verified by header",
                        ],
                        [
                          "pass",
                          selected.hasAttachments
                            ? "Attachments skipped · never opened or executed"
                            : "Plain-text scan only · attachments never opened",
                        ],
                        [
                          hasPromptInjection ? "fail" : "pass",
                          hasPromptInjection
                            ? "Prompt-injection instruction found and ignored"
                            : "No AI prompt-injection phrases detected",
                        ],
                      ]
                      return checks.map((check) => (
                        <div className={check[0]} key={check[1]}>
                          <span>{check[0] === "pass" ? "✓" : "!"}</span>
                          <b>{check[1]}</b>
                        </div>
                      ))
                    })()}
                  </div>
                  <div className="source-box">
                    <span>MASKED EMAIL BODY</span>
                    <p className="full-email-record">
                      <mark>{fullEmailText(selected)}</mark>
                    </p>
                    <b>Nothing was executed, nothing was saved.</b>
                  </div>
                <div className="banner warning">
                  <Icon name="shield" />
                  <div>
                    <b>What to do next</b>
                    <span>We recommend quarantining this email.</span>
                  </div>
                </div>
                {selected.risk === "Likely phishing" && (
                  <p className="red-text">
                    <b>Task creation is turned off for this email.</b>
                  </p>
                )}
                <details className="review-details">
                  <summary>Show technical details</summary>
                  <EmailCodeView email={selected} toast={toast} />
                </details>
                <div className="form-actions">
                  {flagTab === "Quarantined" ? (
                    <Button
                      onClick={() => {
                        if (
                          window
                            .prompt("Reason for restoring (min 5 characters)")
                            ?.trim().length! >= 5
                        )
                          setEmails((items) =>
                            items.map((email) =>
                              email.id === selected.id
                                ? { ...email, quarantined: false }
                                : email,
                            ),
                          )
                      }}
                    >
                      Restore
                    </Button>
                  ) : (
                    <>
                      <Button
                        kind="secondary"
                        onClick={() => toast("Email kept for manual review")}
                      >
                        Keep for manual review
                      </Button>
                      <Button
                        kind="secondary"
                        onClick={() => toast("Email reported to IT")}
                      >
                        Report to IT
                      </Button>
                      <Button
                        kind="secondary"
                        onClick={() =>
                          setDecision({ action: "safe", id: selected.id })
                        }
                      >
                        Mark safe
                      </Button>
                      <Button
                        onClick={() =>
                          setDecision({
                            action: "quarantine",
                            id: selected.id,
                          })
                        }
                      >
                        Quarantine
                      </Button>
                    </>
                  )}
                </div>
              </section>
            )}
          </div>
          )}
          <section className="card troubleshooting-help">
            <h2>Something not working?</h2>
            {[
              ["Outlook not loading", "Reconnect"],
              ["Emails missing", "Check mailbox or date range"],
              ["Email marked wrongly", "Mark safe with reason"],
              ["Summary looks wrong", "Report summary"],
              ["Scan too slow", "Run again for last 30 days only"],
            ].map((item) => (
              <button onClick={() => toast(item[1])} key={item[0]}>
                <b>{item[0]}</b>
                <span>{item[1]}</span>
              </button>
            ))}
            <small>Last scan: just now</small>
          </section>
        </>
      )}
      {cancelOpen && (
        <div className="modal-layer">
          <div
            className="modal-backdrop"
            onClick={() => setCancelOpen(false)}
          />
          <section className="modal" role="dialog" aria-modal="true">
            <div className="modal-head">
              <h2>Cancel mailbox scan?</h2>
            </div>
            <div className="modal-body">
              <p>No results from this scan will be saved.</p>
            </div>
            <div className="modal-actions">
              <Button kind="secondary" onClick={() => setCancelOpen(false)}>
                Keep scanning
              </Button>
              <Button kind="danger" onClick={() => nav("dashboard")}>
                Cancel scan
              </Button>
            </div>
          </section>
        </div>
      )}
      {decision && (
        <div className="modal-layer">
          <div className="modal-backdrop" onClick={() => setDecision(null)} />
          <section className="modal" role="dialog" aria-modal="true">
            <div className="modal-head">
              <h2>
                {decision.action === "quarantine"
                  ? "Quarantine this email?"
                  : "Mark this email safe?"}
              </h2>
            </div>
            <div className="modal-body">
              {decision.action === "safe" && (
                <label>
                  Reason *
                  <textarea
                    value={reason}
                    onChange={(event) => setReason(event.target.value)}
                    placeholder="Minimum 5 characters"
                  />
                </label>
              )}
            </div>
            <div className="modal-actions">
              <Button kind="secondary" onClick={() => setDecision(null)}>
                Cancel
              </Button>
              <Button
                disabled={
                  decision.action === "safe" && reason.trim().length < 5
                }
                onClick={applyDecision}
              >
                Confirm
              </Button>
            </div>
          </section>
        </div>
      )}
      {reporting !== null && (
        <div className="modal-layer">
          <div className="modal-backdrop" onClick={() => setReporting(null)} />
          <section className="modal" role="dialog" aria-modal="true">
            <div className="modal-head">
              <h2>What looks wrong?</h2>
            </div>
            <div className="modal-body">
              <textarea
                value={reportReason}
                onChange={(event) => setReportReason(event.target.value)}
                placeholder="Minimum 5 characters"
              />
            </div>
            <div className="modal-actions">
              <Button kind="secondary" onClick={() => setReporting(null)}>
                Cancel
              </Button>
              <Button
                disabled={reportReason.trim().length < 5}
                onClick={() => {
                  toast("Summary feedback saved. Audit entry added.")
                  setReporting(null)
                  setReportReason("")
                }}
              >
                Submit
              </Button>
            </div>
          </section>
        </div>
      )}
    </div>
  )
}

function Onboarding({ setPage }: { setPage: (p: Page) => void }) {
  const [step, setStep] = useState(0)
  const slides = [
    [
      "sparkles",
      "Tasks found from your messages",
      "FollowUp AI separates instructions from FYIs, then extracts owners, deadlines, priority and engagement.",
    ],
    [
      "check",
      "Review AI suggestions",
      "Managers approve, edit, reject or clarify every suggestion before it becomes a live task.",
    ],
    [
      "grid",
      "Your views, your way",
      "Switch between person, deadline, engagement and team views—without another spreadsheet.",
    ],
    [
      "bell",
      "Timely, low-noise reminders",
      "Get in-app prompts every 2 days by default and meeting prep alerts 15 minutes before calls.",
    ],
  ]
  const [icon, title, desc] = slides[step]
  return (
    <div className="tour-page">
      <div className="tour-nav">
        <div className="brand">
          <span className="brand-mark">F</span>
          <span>
            FollowUp <b>AI</b>
          </span>
        </div>
        <button className="tour-skip-top" onClick={() => setPage("dashboard")}>
          Skip guided tour
          <Icon name="arrow" size={15} />
        </button>
      </div>
      <div className="tour-card">
        <div className="tour-visual">
          <div className="glow" />
          <div className="tour-icon">
            <Icon name={icon} size={42} />
          </div>
          <div className="floating-card one">
            AI confidence <b>94%</b>
          </div>
          <div className="floating-card two">
            <span className="dot green" />
            Ready to review
          </div>
        </div>
        <div className="tour-content">
          <span className="step-label">QUICK TOUR · {step + 1} OF 4</span>
          <h1>{title}</h1>
          <p>{desc}</p>
          <div className="dots">
            {slides.map((_, i) => (
              <button
                key={i}
                onClick={() => setStep(i)}
                className={i === step ? "active" : ""}
              />
            ))}
          </div>
          <div className="form-actions">
            <Button kind="ghost" onClick={() => setPage("dashboard")}>
              Skip tour
            </Button>
            <Button
              kind="secondary"
              disabled={step === 0}
              onClick={() => setStep(step - 1)}
            >
              Back
            </Button>
            <Button
              onClick={() =>
                step === 3 ? setPage("dashboard") : setStep(step + 1)
              }
            >
              {step === 3 ? "Go to dashboard" : "Next"}
            </Button>
          </div>
        </div>
      </div>
    </div>
  )
}

function Dashboard({
  role,
  nav,
  toast,
  setModal,
  reviewCount,
  reviewCompleted,
  checkedOverdue,
  setCheckedOverdue,
  reminderConfigured,
  taskData = tasks,
  outlookConnected,
  lastSynced,
  upcomingMeeting,
  engagementCount,
  onMeetingPrep,
  onCheckMailbox,
  currentPerson,
}: {
  role: Role
  nav: (p: Page) => void
  toast: (s: string, action?: () => void) => void
  setModal: (m: Modal) => void
  reviewCount: number
  reviewCompleted: boolean
  checkedOverdue: boolean
  setCheckedOverdue: (checked: boolean) => void
  reminderConfigured: boolean
  taskData?: TaskRecord[]
  outlookConnected: boolean
  lastSynced: Date | null
  upcomingMeeting: LiveOutlookEvent | null
  engagementCount: number
  onMeetingPrep: () => void
  onCheckMailbox: () => void
  currentPerson: string
}) {
  const [service, setService] = useState("All service lines")
  const [empty, setEmpty] = useState(false)
  const [loading, setLoading] = useState(false)
  const serviceTasks = taskData
    .filter((task) => role !== "Staff" || task.owner === currentPerson)
    .filter((task) => {
      if (service === "All service lines") return true
      if (service === "Assurance")
        return (
          task.engagement.includes("Client A") ||
          task.engagement.includes("Client B")
        )
      if (service === "Advisory")
        return task.engagement.includes("Project Alpha")
      return task.engagement.includes("Client C")
    })
  const openCount = serviceTasks.filter(
    (task) => task.status !== "Completed",
  ).length
  const isStaff = role === "Staff"
  const isAdmin = role === "Admin / IT"
  const canReview = !isStaff && !isAdmin
  return (
    <div>
      <PageHead
        title={`Good morning, ${
          currentPerson.trim()
            ? currentPerson.trim().split(/\s+/)[0]
            : role === "Admin / IT"
              ? "Irene"
              : role === "Director / Associate Director"
                ? "David"
                : "Priya"
        }`}
        desc="Start with the three things that need attention today."
        onHelp={() => toast("Home help opened")}
        action={
          <div className="head-actions">
            <Button kind="secondary" icon="mail" onClick={onCheckMailbox}>
              Check mailbox
            </Button>
            <Button
              icon={isStaff ? "check" : isAdmin ? "settings" : "sparkles"}
              onClick={() =>
                nav(isStaff ? "tasks" : isAdmin ? "settings" : "review")
              }
            >
              {isStaff
                ? "Open My Tasks"
                : isAdmin
                  ? "Open workspace settings"
                  : `Review ${reviewCount} AI suggestions`}
            </Button>
          </div>
        }
      />
      {!outlookConnected && (
        <div className="banner info">
          <Icon name="mail" />
          <div>
            <b>Outlook is not connected</b>
            <span>
              Connect Outlook to import redacted email text and sync calendar
              events.
            </span>
          </div>
          <Button onClick={() => nav("outlook")}>Connect Outlook</Button>
        </div>
      )}
      {loading ? (
        <PageLoading onDone={() => setLoading(false)} />
      ) : empty ? (
        <div className="restricted-state">
          <div className="state-icon">
            <Icon name="sparkles" size={30} />
          </div>
          <h2>No tasks yet</h2>
          <p>
            Connect Outlook or import redacted emails to start capturing
            accountable work.
          </p>
          <div className="empty-actions">
            <Button kind="secondary" onClick={() => setEmpty(false)}>
              Restore demo data
            </Button>
            <Button onClick={() => nav("outlook")}>Connect Outlook</Button>
            <Button kind="secondary" onClick={() => nav("import")}>
              Import emails
            </Button>
          </div>
        </div>
      ) : (
        <>
          {canReview && (
            <section className="home-checklist card">
              <div className="section-head">
                <div>
                  <h2>Getting started</h2>
                  <p>Your first three steps in FollowUp AI</p>
                </div>
                <span>
                  {
                    [
                      reviewCompleted,
                      checkedOverdue,
                      reminderConfigured,
                    ].filter(Boolean).length
                  }
                  /3 complete
                </span>
              </div>
              <div>
                {[
                  [
                    "Review your first suggestion",
                    reviewCompleted,
                    isStaff ? "tasks" : "review",
                  ],
                  ["Check overdue tasks", checkedOverdue, "tasks"],
                  ["Set reminder interval", reminderConfigured, "settings"],
                ].map((step) => (
                  <button
                    key={String(step[0])}
                    onClick={() => {
                      if (step[0] === "Check overdue tasks")
                        setCheckedOverdue(true)
                      nav(step[2] as Page)
                    }}
                  >
                    <span className={step[1] ? "check-done" : "check-open"}>
                      <Icon name="check" size={14} />
                    </span>
                    <b>{step[0]}</b>
                    <Icon name="arrow" size={14} />
                  </button>
                ))}
              </div>
            </section>
          )}
          <div className="home-summary-grid">
            <section className="card home-summary-card">
              <span className="kpi-icon k3">
                <Icon name="sparkles" />
              </span>
              <strong>
                {isStaff ? openCount : isAdmin ? engagementCount : reviewCount}
              </strong>
              <h2>
                {isStaff
                  ? "tasks need your attention"
                  : isAdmin
                    ? "engagements configured"
                    : "suggestions to review"}
              </h2>
              <p>
                {isStaff
                  ? "Your current assigned work"
                  : isAdmin
                    ? `${taskData.length} task records in this workspace`
                    : "AI suggestions waiting for a manager decision"}
              </p>
              <Button
                kind="secondary"
                onClick={() =>
                  nav(isStaff ? "tasks" : isAdmin ? "settings" : "review")
                }
              >
                {isStaff
                  ? "View My Tasks"
                  : isAdmin
                    ? "Open settings"
                    : "Start review"}
              </Button>
            </section>
            <section className="card home-summary-card">
              <span className="kpi-icon k1">
                <Icon name="alert" />
              </span>
              <strong>
                {serviceTasks.filter((task) => task.overdue).length}
              </strong>
              <h2>overdue</h2>
              <p>Tasks that need an update or a new deadline</p>
              <Button
                kind="secondary"
                onClick={() => {
                  setCheckedOverdue(true)
                  nav("tasks")
                }}
              >
                Check overdue tasks
              </Button>
            </section>
            <section className="card home-summary-card">
              <span className="kpi-icon k4">
                <Icon name="calendar" />
              </span>
              <strong>
                {outlookConnected && upcomingMeeting
                  ? `${formatSingaporeTime(upcomingMeeting.start, { weekday: "short", day: "numeric", month: "short", hour: "numeric", minute: "2-digit" })} SGT`
                  : "No upcoming meeting"}
              </strong>
              <h2>next meeting</h2>
              <p>{outlookConnected && upcomingMeeting ? upcomingMeeting.title : "Connect Outlook to view your calendar."}</p>
              <Button
                kind="secondary"
                disabled={!outlookConnected || !upcomingMeeting}
                onClick={onMeetingPrep}
              >
                Prepare meeting
              </Button>
            </section>
          </div>
          <details className="card more-insights">
            <summary>
              <span>
                <Icon name="chart" /> <b>More insights</b>
              </span>
              <Icon name="chevron" size={15} />
            </summary>
            <div className="insights-toolbar">
              <label>
                Service line
                <select
                  value={service}
                  onChange={(event) => setService(event.target.value)}
                >
                  <option>All service lines</option>
                  <option>Assurance</option>
                  <option>Advisory</option>
                  <option>Tax</option>
                </select>
              </label>
              <Button
                kind="secondary"
                icon="plus"
                onClick={() => nav("import")}
              >
                Capture tasks
              </Button>
            </div>
            <div className="dashboard-grid">
              <section className="status-card">
                <div className="section-head">
                  <div>
                    <h2>Task status</h2>
                    <p>{service}</p>
                  </div>
                </div>
                <div className="status-chart">
                  <div className="donut">
                    <div>
                      <b>{openCount}</b>
                      <span>open</span>
                    </div>
                  </div>
                  <div className="legend">
                    {[
                      "In progress",
                      "To do",
                      "With colleague for review",
                      "With client for review",
                      "Pending clarification",
                    ].map((status) => (
                      <button key={status} onClick={() => nav("tasks")}>
                        <i className={statuses[status].cls} />
                        <span>{status}</span>
                        <b>
                          {
                            serviceTasks.filter(
                              (task) => task.status === status,
                            ).length
                          }
                        </b>
                      </button>
                    ))}
                  </div>
                </div>
              </section>
              <section className="risk-card">
                <div className="section-head">
                  <div>
                    <h2>Overdue & at risk</h2>
                    <p>Needs action today</p>
                  </div>
                </div>
                {serviceTasks
                  .filter((task) => task.overdue || task.priority === "High")
                  .slice(0, 3)
                  .map((task) => (
                    <button
                      className="risk-row"
                      key={task.id}
                      onClick={() => {
                        setCheckedOverdue(true)
                        nav("tasks")
                      }}
                    >
                      <span className="risk-dot" />
                      <div>
                        <b>{task.title}</b>
                        <small>
                          {task.owner} · {task.engagement}
                        </small>
                      </div>
                      <Icon name="arrow" size={16} />
                    </button>
                  ))}
              </section>
            </div>
          </details>
        </>
      )}
    </div>
  )
}

function Review({
  role,
  toast,
  setModal,
  nav,
  reviewCount,
  ownedEngagements,
  importedItems,
  mailboxEmails,
  mailboxFlaggedCount,
  onApproveTask,
  onResolveSuggestion,
  onUndoApprovedTask,
  onViewTask,
  onLoadSampleReview,
}: {
  role: Role
  toast: (
    message: string,
    action?: () => void,
    actionLabel?: string,
    undoAction?: () => void,
  ) => void
  setModal: (m: Modal) => void
  nav: (p: Page) => void
  reviewCount: number
  ownedEngagements: string[]
  importedItems: ImportedReviewItem[]
  mailboxEmails: MailboxEmail[]
  mailboxFlaggedCount: number
  onResolveSuggestion: (
    source: "mailbox" | "import",
    sourceId: string,
    resolved: boolean,
  ) => void
  onApproveTask: (task: {
    title: string
    owner: string
    deadline: string
    priority: string
    project: string
  }) => number | null
  onUndoApprovedTask: (taskId: number) => void
  onViewTask: (taskId: number) => void
  onLoadSampleReview?: () => void
}) {
  const [selected, setSelected] = useState(0)
  const [mode, setMode] = useState("All suggestions")
  const [secondTaskAdded, setSecondTaskAdded] = useState(false)
  const [reviewTitle, setReviewTitle] = useState("")
  const [reviewOwner, setReviewOwner] = useState("")
  const [reviewDeadline, setReviewDeadline] = useState("")
  const [reviewPriority, setReviewPriority] = useState("Medium")
  const [reviewEngagement, setReviewEngagement] = useState("Needs selection")
  const [confirmedSeed, setConfirmedSeed] = useState(false)
  const [editing, setEditing] = useState(false)
  const [flashField, setFlashField] = useState("")
  const [queueTab, setQueueTab] = useState<"Pending" | "Quarantined">("Pending")
  const [quarantined, setQuarantined] = useState(false)
  const [failure, setFailure] = useState("")
  const [failureStep, setFailureStep] = useState(0)
  const [manual, setManual] = useState({ title: "", owner: "", deadline: "" })
  const [extractedStatus, setExtractedStatus] = useState("To do")
  const approvalLock = useRef(false)
  const lastSyncedItemIdRef = useRef<string | null>(null)
  const [createdTaskByIndex, setCreatedTaskByIndex] =
    useState<Record<number, number>>({})
  const [reviewState, setReviewState] = useState<"normal" | "empty" | "error">(
    "normal",
  )
  const projectOptions = Array.from(
    new Set([
      ...ownedEngagements,
      "Client A · FY25 Audit",
      "Client B · Statutory Audit",
      "Internal · Team Ops",
    ]),
  )
  const suggestions = [
    ...mailboxEmails
      .filter(
        (email) =>
          !email.resolved &&
          !email.quarantined &&
          (email.type === "Task" || email.type === "Unclear"),
      )
      .map((email) => {
        const subjectTitle = extractTaskTitleFromSubject(email.subject)
        return {
          id: `outlook-${email.id}`,
          sourceKind: "mailbox" as const,
          sourceId: String(email.id),
          sourceEmailId: email.id,
          sender: email.sender,
          subject: email.subject,
          label: email.type,
          confidence: email.confidence,
          time: email.date,
          title: subjectTitle || email.task || email.summary || email.subject,
          owner: email.owner === "Not stated" ? "Owner missing" : email.owner,
          deadline: email.deadline || "No deadline detected",
          risk: email.risk,
          priority: email.priority || "Medium",
          project: email.project,
          email,
        }
      }),
    ...importedItems
      .filter((imported) => !imported.reviewed)
      .map((imported, index) => {
        const subjectTitle = extractTaskTitleFromSubject(imported.subject)
        return {
          id: `import-${imported.id}`,
          sourceKind: "import" as const,
          sourceId: imported.id,
          sourceImportedId: imported.id,
          sender: imported.sender,
          subject: imported.subject,
          label: imported.label || "Task",
          confidence: imported.confidence ?? 100,
          time: new Intl.DateTimeFormat("en-SG", {
            hour: "numeric",
            minute: "2-digit",
            timeZone: DEMO_TIME_ZONE,
          }).format(new Date(imported.importedAt)),
          title: subjectTitle || imported.title,
          owner: imported.owner || "Owner missing",
          deadline: imported.deadline || "Not available",
          risk: imported.risk,
          priority: imported.priority || "Medium",
          project: imported.project || "Needs selection",
          email: importedReviewEmail(imported, index),
        }
      }),
  ]
  const pendingIndices = suggestions.map((_, index) => index)
  const filteredIndices = pendingIndices.filter((index) => {
    const suggestion = suggestions[index]
    return (
      mode === "All suggestions" ||
      (mode === "Tasks"
        ? suggestion.label === "Task"
        : suggestion.label === mode)
    )
  })
  const activeIndex = pendingIndices.includes(selected)
    ? selected
    : (filteredIndices[0] ?? pendingIndices[0] ?? 0)
  const item = suggestions[activeIndex]
  const position = Math.max(0, filteredIndices.indexOf(activeIndex))
  const canApprove = role !== "Staff"

  const applySuggestionFields = (suggestion: (typeof suggestions)[number]) => {
    const subjectTitle =
      extractTaskTitleFromSubject(suggestion.subject) || suggestion.title
    setReviewTitle(subjectTitle)
    setReviewOwner(suggestion.owner)
    setReviewDeadline(toDateInputValue(suggestion.deadline))
    setReviewPriority(suggestion.priority || "Medium")
    const expectedProject = suggestion.project
    setReviewEngagement(
      expectedProject && expectedProject !== "Not stated" && expectedProject !== "Needs selection"
        ? expectedProject
        : ownedEngagements[0] || "Needs selection",
    )
    setExtractedStatus(
      suggestion.owner.toLowerCase().includes("unclear") ||
        suggestion.owner.toLowerCase().includes("missing")
        ? "Pending clarification"
        : "To do",
    )
    setConfirmedSeed(false)
    setEditing(false)
  }

  useEffect(() => {
    if (!item) {
      lastSyncedItemIdRef.current = null
      return
    }
    if (lastSyncedItemIdRef.current !== item.id) {
      lastSyncedItemIdRef.current = item.id
      applySuggestionFields(item)
    }
  }, [item?.id])

  const ownerIsMissing =
    reviewOwner.toLowerCase().includes("unclear") ||
    reviewOwner.toLowerCase().includes("missing")
  const deadlineIsMissing = !reviewDeadline.trim()
  const approvalMissing = [
    !canApprove ? "manager permission" : null,
    !reviewTitle.trim() ? "task title" : null,
    reviewEngagement === "Needs selection" ? "project" : null,
    item && !confirmedSeed && (ownerIsMissing || deadlineIsMissing)
      ? "field confirmation"
      : null,
  ].filter((entry): entry is string => entry !== null)

  const selectSuggestion = (index: number) => {
    const suggestion = suggestions[index]
    if (!suggestion) return
    setSelected(index)
    lastSyncedItemIdRef.current = suggestion.id
    applySuggestionFields(suggestion)
  }
  const move = (direction: number) => {
    if (!filteredIndices.length) return
    const nextPosition =
      (position + direction + filteredIndices.length) % filteredIndices.length
    selectSuggestion(filteredIndices[nextPosition])
  }
  const focusSource = (field: string) => {
    setFlashField(field)
    ;(
      document.getElementById(`source-${field}`) ||
      document.getElementById("source-record")
    )?.scrollIntoView({ behavior: "smooth", block: "center" })
    window.setTimeout(() => setFlashField(""), 1300)
  }
  const undoApproval = (
    suggestion: (typeof suggestions)[number],
    approvedTaskId?: number,
  ) => {
    onResolveSuggestion(
      suggestion.sourceKind,
      suggestion.sourceId,
      false,
    )
    const taskId = approvedTaskId || createdTaskByIndex[activeIndex]
    if (taskId) {
      onUndoApprovedTask(taskId)
      setCreatedTaskByIndex((items) => {
        const next = { ...items }
        delete next[activeIndex]
        return next
      })
    }
    selectSuggestion(activeIndex)
  }
  const approve = () => {
    if (!item || approvalLock.current) return
    approvalLock.current = true
    const index = activeIndex
    const finalTitle =
      reviewTitle.trim() ||
      extractTaskTitleFromSubject(item.subject) ||
      item.title
    const taskId = onApproveTask({
      title: finalTitle,
      owner: reviewOwner,
      deadline: reviewDeadline || "No deadline detected",
      priority: reviewPriority,
      project: reviewEngagement,
    })
    if (!taskId) {
      approvalLock.current = false
      toast("Pick a project or rename if this task already exists.")
      return
    }
    onResolveSuggestion(item.sourceKind, item.sourceId, true)
    setCreatedTaskByIndex((items) => ({ ...items, [index]: taskId }))
    setSelected(0)
    lastSyncedItemIdRef.current = null
    toast(
      "Task created. See it in My Tasks",
      () => onViewTask(taskId),
      "See it in My Tasks",
      () => undoApproval(item, taskId),
    )
    approvalLock.current = false
  }
  const classificationLabel = item
    ? item.label === "Unclear"
      ? "AI wasn't sure, please check"
      : item.label
    : ""
  const deadlineCountdown = reviewDeadline
    ? getDueCountdownMeta({ due: reviewDeadline, status: extractedStatus })
    : null
  return (
    <div>
      <PageHead
        title="Review queue"
        desc="Check one AI suggestion at a time before it becomes a task. Subject lines are automatically extracted as task titles."
        onHelp={() =>
          toast(
            "Click any message to open its details, pick a deadline with the calendar, and approve to create a task with automatic 2d / 1d reminders.",
          )
        }
      />
      {onLoadSampleReview && (
        <div className="review-header-actions">
          <Button kind="secondary" onClick={onLoadSampleReview}>
            <Icon name="sparkles" size={14} />
            Load sample queue (8)
          </Button>
          <span className="review-header-note">
            Includes tasks due in 2 days, 1 day, and next week for testing hourglass reminders.
          </span>
        </div>
      )}
      {mailboxFlaggedCount > 0 && (
        <div className="banner warning">
          <Icon name="shield" />
          <div>
            <b>
              {mailboxFlaggedCount} mailbox email
              {mailboxFlaggedCount === 1 ? "" : "s"} need attention
            </b>
            <span>
              These risk badges use the same shared mailbox scan results as
              Security Centre.
            </span>
          </div>
          <Button kind="secondary" onClick={() => nav("mailbox")}>
            Review suspicious emails
          </Button>
        </div>
      )}

      {failure && (
        <div
          className={`banner ${failure === "unavailable" ? "warning" : "info"}`}
        >
          <Icon name={failure === "timeout" ? "clock" : "alert"} />
          <div>
            <b>
              {failure === "malformed"
                ? failureStep === 0
                  ? "Output rejected, retrying (1 of 2)"
                  : "Analysis failed"
                : failure === "timeout"
                  ? "Analysing…"
                  : failure === "unavailable"
                    ? "AI unavailable"
                    : failure === "empty"
                      ? "Nothing to analyse"
                      : failure === "image"
                        ? "No readable text · image-only email"
                        : failure === "language"
                          ? "Unsupported language"
                          : failure === "signature"
                            ? "Signature or disclaimer only"
                            : "Analysis failed"}
            </b>
            <span>
              Nothing was created. The source remains available and manual task
              entry is preserved.
            </span>
          </div>
          {failure === "malformed" && failureStep === 0 ? (
            <Button kind="secondary" onClick={() => setFailureStep(1)}>
              Complete retry
            </Button>
          ) : failure !== "timeout" ? (
            <Button
              kind="secondary"
              onClick={() => {
                setFailure("")
                toast("Analysis retried successfully")
              }}
            >
              Retry
            </Button>
          ) : null}
        </div>
      )}
      {failure &&
        ["malformed", "failed", "unavailable"].includes(failure) &&
        (failure !== "malformed" || failureStep === 1) && (
          <section className="card manual-entry">
            <SettingsTitle
              title="Enter task manually"
              desc="Title, owner and deadline are required."
            />
            <div className="field-row">
              <label>
                Task title *
                <input
                  value={manual.title}
                  onChange={(event) =>
                    setManual({ ...manual, title: event.target.value })
                  }
                />
              </label>
              <label>
                Owner *
                <select
                  value={manual.owner}
                  onChange={(event) =>
                    setManual({ ...manual, owner: event.target.value })
                  }
                >
                  <option value="">Select owner</option>
                  <option>Jamie Tan · Staff · jamie.tan@cla.com.sg</option>
                  <option>Mei Chen · Staff · sarah.chen@cla.com.sg</option>
                </select>
              </label>
              <label>
                Deadline *
                <input
                  type="date"
                  value={manual.deadline}
                  onChange={(event) =>
                    setManual({ ...manual, deadline: event.target.value })
                  }
                />
              </label>
            </div>
            <Button
              disabled={
                !manual.title.trim() || !manual.owner || !manual.deadline
              }
              onClick={() => toast("Manual task added to review queue")}
            >
              Add for review
            </Button>
          </section>
        )}

      <details className="card queue-tools">
        <summary>
          <span>
            <Icon name="settings" />
            <b>Queue tools and test states</b>
          </span>
          <Icon name="chevron" size={15} />
        </summary>
        <div className="queue-tool-body">
          <div className="view-tabs compact">
            {(["Pending", "Quarantined"] as const).map((tab) => (
              <button
                className={queueTab === tab ? "active" : ""}
                onClick={() => setQueueTab(tab)}
              >
                {tab} {tab === "Pending" ? reviewCount : quarantined ? 1 : 0}
              </button>
            ))}
          </div>
          <div className="inbox-tabs simplified-filters">
            {["All suggestions", "Tasks", "Unclear", "FYI"].map((filter) => (
              <button
                className={mode === filter ? "active" : ""}
                onClick={() => {
                  setMode(filter)
                  const next = pendingIndices.find(
                    (index) =>
                      filter === "All suggestions" ||
                      (filter === "Tasks"
                        ? suggestions[index].label === "Task"
                        : suggestions[index].label === filter),
                  )
                  if (next !== undefined) selectSuggestion(next)
                }}
              >
                {filter === "Unclear" ? "Needs your check" : filter}
              </button>
            ))}
          </div>
        </div>
      </details>

      {reviewState === "empty" ? (
        <div className="restricted-state">
          <div className="state-icon success">
            <Icon name="check" size={30} />
          </div>
          <h2>You're all caught up</h2>
          <p>There are no AI suggestions waiting for review.</p>
          <Button kind="secondary" onClick={() => setReviewState("normal")}>
            Return to review queue
          </Button>
        </div>
      ) : reviewState === "error" ? (
        <div className="restricted-state">
          <div className="state-icon error">
            <Icon name="alert" size={30} />
          </div>
          <h2>AI analysis failed</h2>
          <p>
            We couldn't analyse the latest message. No data was lost and no task
            was created.
          </p>
          <Button onClick={() => setReviewState("normal")}>
            Retry analysis
          </Button>
        </div>
      ) : queueTab === "Quarantined" ? (
        <div className="restricted-state">
          <div className="state-icon">
            <Icon name="shield" size={30} />
          </div>
          <h2>
            {quarantined ? "1 quarantined message" : "No quarantined messages"}
          </h2>
          <p>Quarantined content cannot create tasks or run instructions.</p>
          <Button kind="secondary" onClick={() => setQueueTab("Pending")}>
            Back to pending
          </Button>
        </div>
      ) : pendingIndices.length === 0 ? (
        <div className="restricted-state">
          <div className="state-icon success">
            <Icon name="check" size={30} />
          </div>
          <h2>You're all caught up</h2>
          <p>
            All suggestions have been reviewed. Load sample audit emails below to
            test subject extraction, calendar deadlines, and 2d/1d reminders.
          </p>
          {onLoadSampleReview && (
            <Button onClick={onLoadSampleReview}>
              <Icon name="sparkles" size={14} />
              Load sample queue (8)
            </Button>
          )}
        </div>
      ) : (
        <div className="review-workspace">
          {filteredIndices.length > 0 && (
            <aside className="card review-queue-strip" aria-label="Pending review messages">
              <div className="review-queue-strip-head">
                <b>Incoming messages ({filteredIndices.length})</b>
                <small>Click any message to view & edit details</small>
              </div>
              <div className="review-queue-list">
                {filteredIndices.map((idx) => {
                  const s = suggestions[idx]
                  const sDue = toDateInputValue(s.deadline)
                  const sMeta = sDue
                    ? getDueCountdownMeta({ due: sDue, status: "To do" })
                    : null
                  const isActive = idx === activeIndex
                  return (
                    <button
                      type="button"
                      key={s.id}
                      className={`review-queue-row ${isActive ? "active" : ""}`}
                      onClick={() => selectSuggestion(idx)}
                    >
                      <div className="review-queue-row-top">
                        <b>{extractTaskTitleFromSubject(s.subject) || s.title}</b>
                        {sMeta && sMeta.showHourglass && sMeta.daysLeft !== null && (
                          <span
                            className={`hourglass-pill ${sMeta.tone}`}
                            title={sMeta.label}
                          >
                            <Icon name="hourglass" size={10} />
                            {sMeta.shortLabel}
                          </span>
                        )}
                      </div>
                      <small>{s.sender}</small>
                      <div className="review-queue-row-meta">
                        <span>{sDue || "No deadline"}</span>
                        <span>{s.owner}</span>
                      </div>
                    </button>
                  )
                })}
              </div>
            </aside>
          )}
        <section className="card simple-review-card">
          <div className="simple-review-head">
            <div>
              <span className="eyebrow navy">
                SUGGESTION {position + 1} OF{" "}
                {filteredIndices.length || pendingIndices.length}
              </span>
              <h2>AI found this task. Is it right?</h2>
              <p>
                From {item.sender} · {item.subject}
              </p>
            </div>
            <div className="review-stepper">
              <button
                className="icon-btn"
                onClick={() => move(-1)}
                aria-label="Previous suggestion"
              >
                <Icon name="chevron" size={15} />
              </button>
              <button
                className="icon-btn"
                onClick={() => move(1)}
                aria-label="Next suggestion"
              >
                <Icon name="arrow" size={15} />
              </button>
            </div>
          </div>

          {item.confidence < 70 && (
            <div className="inline-warning">
              <Icon name="alert" size={14} />
              <span>
                <b>AI wasn't sure, please check.</b> Confirm the missing or
                uncertain fields.
              </span>
            </div>
          )}
          {item.risk === "Likely phishing" && (
            <div className="inline-warning danger">
              <Icon name="shield" size={14} />
              <span>Likely phishing. Task creation is blocked.</span>
            </div>
          )}

          <div className="review-core-fields">
            <label>
              <span className="review-label-row">
                <span>Task title (extracted from subject)</span>
                <button
                  type="button"
                  className="link"
                  onClick={() =>
                    setReviewTitle(
                      extractTaskTitleFromSubject(item.subject) || item.title,
                    )
                  }
                >
                  Use subject
                </button>
              </span>
              <input
                value={reviewTitle}
                onChange={(event) => setReviewTitle(event.target.value)}
                placeholder="Extracted from email subject"
              />
            </label>
            <label className={ownerIsMissing ? "needs-review" : ""}>
              Owner
              <select
                value={reviewOwner}
                onChange={(event) => setReviewOwner(event.target.value)}
              >
                <option>{item.owner}</option>
                {item.owner !== "Jamie Tan" && <option>Jamie Tan</option>}
                {item.owner !== "Mei Chen" && <option>Mei Chen</option>}
                {item.owner !== "Priya Nair" && <option>Priya Nair</option>}
              </select>
              {ownerIsMissing && (
                <small>Owner missing · needs your check</small>
              )}
            </label>
            <label className={deadlineIsMissing ? "needs-review" : ""}>
              Deadline (pick from calendar)
              <input
                type="date"
                className="review-date-input"
                aria-label="Task deadline calendar picker"
                value={reviewDeadline}
                onChange={(event) => setReviewDeadline(event.target.value)}
              />
              {deadlineIsMissing ? (
                <small>Deadline missing · pick a date on the calendar</small>
              ) : (
                deadlineCountdown &&
                deadlineCountdown.showHourglass && (
                  <span
                    className={`review-deadline-hint ${deadlineCountdown.tone}`}
                  >
                    <Icon name="hourglass" size={11} />
                    {deadlineCountdown.label}
                  </span>
                )
              )}
            </label>
            <label>
              Status
              <select
                value={extractedStatus}
                onChange={(event) => setExtractedStatus(event.target.value)}
              >
                <option value="To do">To do</option>
                <option value="In progress">In progress</option>
                <option value="Pending clarification">Needs your check</option>
              </select>
            </label>
          </div>

          {(ownerIsMissing || deadlineIsMissing) && (
            <label className="manager-confirm">
              <input
                type="checkbox"
                checked={confirmedSeed}
                onChange={(event) => setConfirmedSeed(event.target.checked)}
              />
              I confirm the owner, deadline and project details before creating
              this task.
            </label>
          )}

          <details className="review-details" open>
            <summary>Show more details</summary>
            <div className="review-more-grid">
              <label>
                Priority
                <select
                  value={reviewPriority}
                  onChange={(event) => setReviewPriority(event.target.value)}
                >
                  <option value="Unclear">AI wasn't sure, please check</option>
                  <option>High</option>
                  <option>Medium</option>
                  <option>Low</option>
                </select>
              </label>
              <label>
                Project
                <select
                  value={reviewEngagement}
                  onChange={(event) => setReviewEngagement(event.target.value)}
                >
                  <option value="Needs selection">Needs your check</option>
                  {projectOptions.map((engagement) => (
                    <option key={engagement}>{engagement}</option>
                  ))}
                </select>
                <small>Required to create the task.</small>
              </label>
              <label>
                Who has it now
                <select disabled={!editing}>
                  <option>{reviewOwner}</option>
                  <option>Priya Nair</option>
                </select>
              </label>
              <label>
                Reviewer
                <select
                  disabled={!editing}
                  defaultValue="Jamie (reviewer not clearly specified)"
                >
                  <option>Jamie (reviewer not clearly specified)</option>
                  <option>Reviewer not specified</option>
                </select>
              </label>
              <label>
                Origin
                <input value="Internal" readOnly />
              </label>
            </div>
            <div className="source-box compact-source">
              <span>SOURCE · {item.email.date}</span>
              <p className="full-email-record">
                <mark
                  id="source-record"
                  className={flashField ? "source-flash" : ""}
                >
                  {fullEmailText(item.email)}
                </mark>
              </p>
              <div className="source-links">
                <button className="link" onClick={() => focusSource("task")}>
                  Show task phrase
                </button>
                <button className="link" onClick={() => focusSource("owner")}>
                  Show owner phrase
                </button>
                <button
                  className="link"
                  onClick={() => focusSource("deadline")}
                >
                  Show deadline phrase
                </button>
                <button className="link" onClick={() => nav("import")}>
                  Source: Import, 16 Nov 2026
                </button>
              </div>
            </div>
            {activeIndex === 1 && (
              <div className="second-task-card">
                <div>
                  <b>2nd possible task detected</b>
                  <p>“Book a client call for later this week”</p>
                  <small>Owner and deadline need clarification.</small>
                </div>
                <Button
                  kind="secondary"
                  disabled={secondTaskAdded}
                  onClick={() => {
                    setSecondTaskAdded(true)
                    toast("Added as a separate task for clarification")
                  }}
                >
                  {secondTaskAdded ? "Added" : "Add as separate task"}
                </Button>
              </div>
            )}
          </details>

          <details className="review-details why-details">
            <summary>Why did AI suggest this?</summary>
            <div className="classification-summary">
              <span className={`type-label ${item.label.toLowerCase()}`}>
                {classificationLabel}
              </span>
              <b>{item.confidence}% confidence</b>
              <Progress
                value={item.confidence}
                color={item.confidence < 70 ? "amber" : "blue"}
              />
            </div>
            <p>
              Below 70% needs your check; below 50% is always held for review.
              Field warnings override overall confidence.
            </p>
            <EmailCodeView email={item.email} toast={toast} />
          </details>

          {item.label === "FYI" ? (
            <div className="inline-warning">
              <Icon name="check" size={14} />
              <span>FYI only. No task will be created.</span>
            </div>
          ) : item.risk !== "Likely phishing" ? (
            <div className="simple-review-actions">
              <Button kind="secondary" onClick={() => setEditing(!editing)}>
                {editing ? "Done editing" : "Edit"}
              </Button>
              <details className="more-actions-menu">
                <summary>More actions</summary>
                <div>
                  <button onClick={() => setModal("reject")}>Reject</button>
                  <button
                    onClick={() => {
                      setReviewOwner("Mei Chen")
                      setModal("reassign")
                    }}
                  >
                    Reassign
                  </button>
                  <button
                    onClick={() => {
                      setExtractedStatus("Pending clarification")
                      setModal("clarify")
                    }}
                  >
                    Request clarification
                  </button>
                </div>
              </details>
              <Button
                disabled={
                  !canApprove ||
                  !reviewTitle.trim() ||
                  reviewEngagement === "Needs selection" ||
                  ((ownerIsMissing || deadlineIsMissing) && !confirmedSeed)
                }
                onClick={approve}
              >
                Looks right, approve
              </Button>
              {approvalMissing.length > 0 && (
                <small className="field-error">
                  Missing: {approvalMissing.join(", ")}
                </small>
              )}
            </div>
          ) : null}
        </section>
        </div>
      )}
    </div>
  )
}

function Tasks({
  role,
  toast,
  setModal,
  reminderInterval = 2,
  taskData,
  onTaskChange,
  onDeleteTask,
  nav,
  currentPerson,
  initialTaskId,
}: {
  role: Role
  toast: (s: string, action?: () => void, actionLabel?: string) => void
  setModal: (m: Modal) => void
  reminderInterval?: number
  taskData: TaskRecord[]
  onTaskChange: (task: TaskRecord, previous: TaskRecord) => void
  onDeleteTask?: (taskId: number) => void
  nav: (page: Page) => void
  currentPerson: string
  initialTaskId?: number | null
}) {
  const [tab, setTab] = useState(
      role === "Director / Associate Director"
        ? "Deadline view"
        : "Project view",
    ),
    [drawer, setDrawer] = useState<number | null>(initialTaskId || null),
    [query, setQuery] = useState(""),
    [view, setView] = useState("list"),
    [statusFilter, setStatusFilter] = useState("All"),
    [priorityFilter, setPriorityFilter] = useState("All"),
    [managerFilter, setManagerFilter] = useState("All"),
    [engagementFilter, setEngagementFilter] = useState("All"),
    [typeFilter, setTypeFilter] = useState("All"),
    [page, setPage] = useState(1),
    [selected, setSelected] = useState<number[]>([]),
    [rowMenu, setRowMenu] = useState<number | null>(null)
  const [loading, setLoading] = useState(false)
  const availableTasks = taskData.filter(
    (task) =>
      (role !== "Staff" || task.owner === currentPerson),
  )
  const highPriorityByDate = new Map<string, TaskRecord[]>()
  for (const task of availableTasks) {
    if (task.priority !== "High") continue
    const due = new Date(task.due)
    if (Number.isNaN(due.getTime())) continue
    const key = new Intl.DateTimeFormat("en-CA", {
      timeZone: "Asia/Singapore",
      year: "numeric",
      month: "2-digit",
      day: "2-digit",
    }).format(due)
    highPriorityByDate.set(key, [...(highPriorityByDate.get(key) || []), task])
  }
  const conflictingTasks = [...highPriorityByDate.values()].filter(
    (items) => items.length > 1,
  ).flat()
  const filtered = availableTasks
    .filter(
      (t) =>
        t.title.toLowerCase().includes(query.toLowerCase()) &&
        (statusFilter === "All" || t.status === statusFilter) &&
        (priorityFilter === "All" || t.priority === priorityFilter) &&
        (managerFilter === "All" || t.manager === managerFilter) &&
        (engagementFilter === "All" || t.engagement === engagementFilter) &&
        (typeFilter === "All" || t.type === typeFilter),
    )
    .sort((a, b) => {
      if (tab !== "Deadline view") return 0
      if (Boolean(a.overdue) !== Boolean(b.overdue)) return a.overdue ? -1 : 1
      const parseDeadline = (value: string) => {
        const normalized = value
          .replace(/(\d{1,2}) (Nov|Dec)($|,)/, "$1 $2 2026$3")
          .replace(/(\d{1,2}) Jan($|,)/, "$1 Jan 2027$2")
        return Date.parse(normalized) || Number.MAX_SAFE_INTEGER
      }
      return parseDeadline(a.due) - parseDeadline(b.due)
    })
  const pageSize = 3
  const totalPages = Math.max(1, Math.ceil(filtered.length / pageSize))
  const visibleTasks = filtered.slice((page - 1) * pageSize, page * pageSize)
  const clearFilters = () => {
    setQuery("")
    setStatusFilter("All")
    setPriorityFilter("All")
    setManagerFilter("All")
    setEngagementFilter("All")
    setTypeFilter("All")
    setPage(1)
  }
  return (
    <div>
      <PageHead
        title="My tasks"
        desc="Your work across managers and engagements, in one place."
        onHelp={() => toast("Task help opened")}
        action={
          <div className="head-actions">
            <Button
              kind="secondary"
              icon="download"
              onClick={() => setModal("export")}
            >
              Export
            </Button>
          </div>
        }
      />
      {loading && <PageLoading onDone={() => setLoading(false)} />}
      {conflictingTasks.length > 1 && <div className="banner warning">
        <Icon name="alert" />
        <div>
          <b>{conflictingTasks.length} high-priority tasks share a deadline</b>
          <span>
            {conflictingTasks.map((task) => `${task.title} (${task.owner})`).join(" · ")}
          </span>
        </div>
        <Button kind="secondary" onClick={() => setModal("flagManagers")}>
          Flag to managers
        </Button>
      </div>}
      <div className="view-tabs">
        {[
          "Deadline view",
          "Project view",
          ...(role === "Staff" ? [] : ["Person view"]),
        ].map((t) => (
          <button
            key={t}
            className={tab === t ? "active" : ""}
            onClick={() => setTab(t)}
          >
            {t}
          </button>
        ))}
      </div>
      <div className="toolbar">
        <div className="search small">
          <Icon name="search" />
          <input
            placeholder="Search"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
          />
        </div>
        <select
          value={statusFilter}
          onChange={(e) => {
            setStatusFilter(e.target.value)
            setPage(1)
          }}
        >
          <option value="All">Status: All</option>
          {Object.keys(statuses).map((x) => (
            <option key={x}>{x}</option>
          ))}
        </select>
        <select
          value={priorityFilter}
          onChange={(e) => {
            setPriorityFilter(e.target.value)
            setPage(1)
          }}
        >
          <option value="All">Priority: All</option>
          <option>High</option>
          <option>Medium</option>
          <option>Low</option>
        </select>
        <select
          value={managerFilter}
          onChange={(e) => {
            setManagerFilter(e.target.value)
            setPage(1)
          }}
        >
          <option value="All">Manager: All</option>
          <option>Priya Nair</option>
          <option>David Ong</option>
        </select>
        <select
          value={engagementFilter}
          onChange={(e) => {
            setEngagementFilter(e.target.value)
            setPage(1)
          }}
        >
          <option value="All">Project: All</option>
          {[...new Set(taskData.map((t) => t.engagement))].map((x) => (
            <option key={x}>{x}</option>
          ))}
        </select>
        <select
          value={typeFilter}
          onChange={(e) => {
            setTypeFilter(e.target.value)
            setPage(1)
          }}
        >
          <option value="All">Internal / client: All</option>
          <option>Internal</option>
          <option>Waiting on client</option>
        </select>
        <span className="toolbar-spacer" />
        {tab === "Deadline view" && (
          <div className="mini-toggle">
            <button
              className={view === "list" ? "active" : ""}
              onClick={() => setView("list")}
            >
              List
            </button>
            <button
              className={view === "calendar" ? "active" : ""}
              onClick={() => setView("calendar")}
            >
              Calendar
            </button>
          </div>
        )}
      </div>
      <div className="status-filter-chips" aria-label="Filter by status">
        {["All", ...Object.keys(statuses)].map((item) => (
          <button
            key={item}
            className={statusFilter === item ? "active" : ""}
            onClick={() => {
              setStatusFilter(item)
              setPage(1)
            }}
          >
            {item}
          </button>
        ))}
        {role !== "Staff" && (
          <span className="bulk-action">
            <Button
              kind="ghost"
              onClick={() => {
                if (window.confirm(`Select all ${filtered.length}?`))
                  setSelected(filtered.map((task) => task.id))
              }}
            >
              Select all {filtered.length}
            </Button>
            <Button
              disabled={selected.length === 0}
              onClick={() =>
                toast(
                  selected.some(
                    (id) =>
                      taskData.find((task) => task.id === id)?.status ===
                      "With client for review",
                  )
                    ? "1 task can't move to Completed"
                    : `${selected.length} tasks ready to move`,
                )
              }
            >
              Move {selected.length || 0} tasks
            </Button>
            {selected.length === 0 && <small>Select items first</small>}
          </span>
        )}
      </div>
      {filtered.length === 0 ? (
        <div className="restricted-state">
          <div className="state-icon">
            <Icon name="search" size={30} />
          </div>
          <h2>
            {availableTasks.length
              ? "No tasks match your filters"
              : "No tasks yet"}
          </h2>
          <p>
            {availableTasks.length
              ? "Try clearing your search or filters."
              : "Approved suggestions become accountable tasks here."}
          </p>
          {availableTasks.length ? (
            <Button onClick={clearFilters}>Clear filters</Button>
          ) : (
            <Button onClick={() => nav("review")}>Open Review Queue</Button>
          )}
        </div>
      ) : tab === "Deadline view" && view === "calendar" ? (
        <MiniCalendar
          onTask={() => {
            const featured =
              taskData.find(
                (task) =>
                  task.title === "Prepare the draft reconciliation summary",
              ) || taskData[0]
            if (featured) setDrawer(featured.id)
          }}
        />
      ) : tab === "Project view" ? (
        <EngagementTaskGroups taskData={filtered} onTask={setDrawer} />
      ) : tab === "Person view" ? (
        <PersonTaskGroups taskData={filtered} onTask={setDrawer} />
      ) : (
        <section className="table-card">
          <table>
            <thead>
              <tr>
                {role !== "Staff" && (
                  <th>
                    <input
                      type="checkbox"
                      aria-label="Select visible tasks"
                      checked={
                        visibleTasks.length > 0 &&
                        visibleTasks.every((task) => selected.includes(task.id))
                      }
                      onChange={(event) => {
                        if (event.target.checked) {
                          if (filtered.length > visibleTasks.length) {
                            if (
                              !window.confirm(
                                `Select all ${filtered.length} tasks?`,
                              )
                            )
                              return
                          }
                          setSelected((items) => [
                            ...new Set([
                              ...items,
                              ...visibleTasks.map((task) => task.id),
                            ]),
                          ])
                        } else {
                          setSelected((items) =>
                            items.filter(
                              (id) =>
                                !visibleTasks.some((task) => task.id === id),
                            ),
                          )
                        }
                      }}
                    />
                  </th>
                )}
                <th>Task</th>
                <th>Project</th>
                <th>Who has it now</th>
                <th>Deadline</th>
                <th>Status</th>
                <th></th>
              </tr>
            </thead>
            <tbody>
              {visibleTasks.map((t) => (
                <tr key={t.id} onClick={() => setDrawer(t.id)}>
                  {role !== "Staff" && (
                    <td onClick={(event) => event.stopPropagation()}>
                      <input
                        type="checkbox"
                        aria-label={`Select ${t.title}`}
                        checked={selected.includes(t.id)}
                        onChange={(event) =>
                          setSelected((items) =>
                            event.target.checked
                              ? [...items, t.id]
                              : items.filter((id) => id !== t.id),
                          )
                        }
                      />
                    </td>
                  )}
                  <td>
                    <b>{t.title}</b>
                    <small>
                      {t.type === "Waiting on client" && (
                        <span className="waiting">↗ Waiting on client</span>
                      )}
                    </small>
                  </td>
                  <td>{t.engagement}</td>
                  <td>
                    <div className="person-cell">
                      <Avatar name={t.holder} small />
                      <span>
                        <b>{t.holder}</b>
                        <small>Owner: {t.owner}</small>
                      </span>
                    </div>
                  </td>
                  <td>
                    <span className={t.overdue ? "red-text" : ""}>{t.due}</span>
                    {t.overdue && (
                      <small className="overdue-flag">
                        <Icon name="alert" size={12} /> Overdue
                      </small>
                    )}
                  </td>
                  <td>
                    <Badge status={t.status} />
                  </td>
                  <td>
                    <button
                      className="icon-btn"
                      onClick={(e) => {
                        e.stopPropagation()
                        setRowMenu(rowMenu === t.id ? null : t.id)
                      }}
                    >
                      <Icon name="more" />
                    </button>
                    {rowMenu === t.id && (
                      <div
                        className="row-menu"
                        onClick={(e) => e.stopPropagation()}
                      >
                        <button
                          onClick={() => {
                            toast("Task sent for colleague review")
                            setRowMenu(null)
                          }}
                        >
                          Send for review
                        </button>
                        <button
                          onClick={() => {
                            toast("Task marked Pending clarification")
                            setRowMenu(null)
                          }}
                        >
                          Mark pending clarification
                        </button>
                        <button
                          onClick={() => {
                            role === "Staff"
                              ? toast("Request sent to manager to close task")
                              : setModal("close")
                            setRowMenu(null)
                          }}
                        >
                          {role === "Staff"
                            ? "Request manager to close"
                            : "Complete"}
                        </button>
                        {onDeleteTask && role !== "Admin / IT" && (
                          <button
                            className="danger-menu-item"
                            onClick={() => {
                              onDeleteTask(t.id)
                              setSelected((items) =>
                                items.filter((id) => id !== t.id),
                              )
                              if (drawer === t.id) setDrawer(null)
                              setRowMenu(null)
                            }}
                          >
                            Delete task
                          </button>
                        )}
                      </div>
                    )}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
          <div className="table-foot">
            <span>
              Showing {filtered.length ? (page - 1) * pageSize + 1 : 0}–
              {Math.min(page * pageSize, filtered.length)} of {filtered.length}{" "}
              tasks
            </span>
            <div>
              <Button
                kind="ghost"
                disabled={page === 1}
                onClick={() => setPage(page - 1)}
              >
                Previous
              </Button>
              {Array.from({ length: totalPages }, (_, i) => (
                <button
                  className={`page-num ${page === i + 1 ? "active" : ""}`}
                  onClick={() => setPage(i + 1)}
                >
                  {i + 1}
                </button>
              ))}
              <Button
                kind="ghost"
                disabled={page === totalPages}
                onClick={() => setPage(page + 1)}
              >
                Next
              </Button>
            </div>
          </div>
        </section>
      )}
      {drawer !== null && (() => {
        const activeDrawerTask = taskData.find((t) => t.id === drawer)
        if (!activeDrawerTask) return null
        return (
          <TaskDrawer
            key={activeDrawerTask.id}
            task={activeDrawerTask}
            role={role}
            close={() => setDrawer(null)}
            toast={toast}
            setModal={setModal}
            reminderInterval={reminderInterval}
            onTaskChange={onTaskChange}
            onDeleteTask={
              onDeleteTask
                ? (taskId) => {
                    onDeleteTask(taskId)
                    setSelected((items) => items.filter((id) => id !== taskId))
                    setDrawer(null)
                  }
                : undefined
            }
            currentPerson={currentPerson}
          />
        )
      })()}
    </div>
  )
}

function MiniCalendar({ onTask }: { onTask: (id: number) => void }) {
  const months = [
    {
      label: "November 2026",
      days: [2, 3, 4, 5, 6, 9, 10, 11, 12, 13, 16, 17, 18, 19, 20],
      today: 16,
      events: {
        12: ["Missing bank confirmation due", 4],
        18: ["Client accrual response", 2],
        20: ["Draft reconciliation summary due · 5:00 PM", 1],
      } as Record<number, [string, number]>,
    },
    {
      label: "December 2026",
      days: [1, 2, 3, 4, 7, 8, 9, 10, 11, 14, 15, 16, 17, 18, 21],
      today: 0,
      events: {
        2: ["Audit report review", 3],
        9: ["Project Alpha status update", 3],
        16: ["Manager review deadline", 1],
        21: ["Year-end client query", 2],
      } as Record<number, [string, number]>,
    },
    {
      label: "January 2027",
      days: [4, 5, 6, 7, 8, 11, 12, 13, 14, 15, 18, 19, 20, 21, 22],
      today: 0,
      events: {
        8: ["Tax provision reconciliation", 5],
        13: ["Final balance sheet review", 1],
        18: ["Audit report sign-off", 3],
        22: ["Client A close-out meeting", 2],
      } as Record<number, [string, number]>,
    },
  ]
  const [monthIndex, setMonthIndex] = useState(0)
  const month = months[monthIndex]
  return (
    <section className="card calendar-board">
      <div className="calendar-title">
        <button
          className="icon-btn"
          disabled={monthIndex === 0}
          onClick={() => setMonthIndex(monthIndex - 1)}
        >
          ‹
        </button>
        <h2>{month.label}</h2>
        <button
          className="icon-btn"
          disabled={monthIndex === months.length - 1}
          onClick={() => setMonthIndex(monthIndex + 1)}
        >
          ›
        </button>
      </div>
      <div className="weekdays">
        {["MON", "TUE", "WED", "THU", "FRI"].map((x) => (
          <b key={x}>{x}</b>
        ))}
      </div>
      <div className="calendar-grid">
        {month.days.map((d, i) => (
          <div className={d === month.today ? "today" : ""} key={d}>
            <span>{d}</span>
            {month.events[d] && (
              <button
                onClick={() => onTask(month.events[d][1])}
                className={`cal-task c${i}`}
              >
                {month.events[d][0]}
              </button>
            )}
          </div>
        ))}
      </div>
    </section>
  )
}
function EngagementTaskGroups({
  taskData,
  onTask,
}: {
  taskData: TaskRecord[]
  onTask: (id: number) => void
}) {
  const groups = [...new Set(taskData.map((task) => task.engagement))]
  return (
    <div className="group-grid">
      {groups.map((g) => {
        const projectTasks = taskData.filter((task) => task.engagement === g)
        const completed = projectTasks.filter(
          (task) => task.status === "Completed",
        ).length
        const progress = projectTasks.length
          ? Math.round((completed / projectTasks.length) * 100)
          : 0
        return (
          <section className="card group-card" key={g}>
            <div className="section-head">
              <div>
                <h2>{g}</h2>
                <p>
                  {
                    projectTasks.filter((task) => task.status !== "Completed")
                      .length
                  }{" "}
                  open · {projectTasks.filter((task) => task.overdue).length}{" "}
                  overdue
                </p>
              </div>
              <Avatar name={g} />
            </div>
            <Progress value={progress} />
            {projectTasks.map((t) => (
              <button onClick={() => onTask(t.id)} key={t.id}>
                <span>
                  <b>{t.title}</b>
                  <small>{t.due}</small>
                </span>
                <Badge status={t.status} />
              </button>
            ))}
          </section>
        )
      })}
    </div>
  )
}

function PersonTaskGroups({
  taskData,
  onTask,
}: {
  taskData: TaskRecord[]
  onTask: (id: number) => void
}) {
  const people = [...new Set(taskData.map((task) => task.owner).filter(Boolean))]
  return (
    <div className="group-grid">
      {people.map((person) => {
        const personTasks = taskData.filter(
          (task) => task.owner === person && task.status !== "Completed",
        )
        return (
          <section className="card group-card" key={person}>
            <div className="section-head">
              <div>
                <h2>{person}</h2>
                <p>
                  {personTasks.length
                    ? `${personTasks.length} open tasks`
                    : "No open tasks"}
                </p>
              </div>
              <Avatar name={person} />
            </div>
            <p>{personTasks.length} currently open tasks</p>
            {personTasks.slice(0, 3).map((task) => (
              <button key={task.id} onClick={() => onTask(task.id)}>
                <span>
                  <b>{task.title}</b>
                  <small>{task.due}</small>
                </span>
                <Badge status={task.status} />
              </button>
            ))}
          </section>
        )
      })}
    </div>
  )
}

function TaskDrawer({
  task,
  role,
  close,
  toast,
  reminderInterval = 2,
  onTaskChange,
  onDeleteTask,
  currentPerson,
}: {
  task: TaskRecord
  role: Role
  close: () => void
  toast: (s: string, action?: () => void, actionLabel?: string) => void
  setModal: (m: Modal) => void
  reminderInterval?: number
  onTaskChange: (task: TaskRecord, previous: TaskRecord) => void
  onDeleteTask?: (taskId: number) => void
  currentPerson?: string
}) {
  const [tab, setTab] = useState("Overview")
  const [changeOpen, setChangeOpen] = useState(false)
  const [confirmDelete, setConfirmDelete] = useState(false)
  const [newStatus, setNewStatus] = useState<TaskStatus>(task.status)
  const [note, setNote] = useState("")
  const [holder, setHolder] = useState(task.holder)
  const [deadline, setDeadline] = useState("")
  const [historyFilter, setHistoryFilter] = useState("All")
  const [historyLimit, setHistoryLimit] = useState(12)
  const [inlineMessage, setInlineMessage] = useState("")
  const [saving, setSaving] = useState(false)
  const [sourceEmailOpen, setSourceEmailOpen] = useState(false)
  const savingRef = useRef(false)
  const actor =
    currentPerson ||
    (role === "Manager"
      ? "Priya Nair"
      : role === "Director / Associate Director"
        ? "David Ong"
        : role === "Admin / IT"
          ? "Ryan Koh"
          : "Jamie Tan")
  const managerOrAbove =
    role === "Manager" || role === "Director / Associate Director"
  const isReopen = task.status === "Completed"
  const isReview =
    newStatus === "With colleague for review" ||
    newStatus === "With client for review"
  const noteRequired =
    isReopen ||
    newStatus === "On hold" ||
    newStatus === "Pending clarification" ||
    (task.status === "To do" && newStatus === "Completed")
  const noteValid = !noteRequired || note.trim().length >= (isReopen ? 5 : 1)
  const blockedMessage =
    role === "Admin / IT"
      ? "Read-only"
      : isReview &&
          holder === "David Ong" &&
          task.engagement.includes("Client A")
        ? "Add to project first"
        : isReview && holder.startsWith("Former employee")
          ? "Former employee, reassign"
          : newStatus === "Completed" && !managerOrAbove
            ? "Send for review. A manager closes tasks."
            : newStatus === "Completed" &&
                task.status === "With client for review"
              ? "Client review is still open. Move it out of review first."
              : isReopen && !managerOrAbove
                ? "You don't have permission"
                : ""
  const valid =
    newStatus !== task.status &&
    noteValid &&
    !blockedMessage &&
    (!isReview || holder.trim().length > 0) &&
    !saving
  const filteredHistory = (task.history || []).filter(
    (entry) => historyFilter === "All" || entry.category === historyFilter,
  )
  const sourceEmailHref =
    task.sourceEmail?.startsWith("http://") ||
    task.sourceEmail?.startsWith("https://")
      ? task.sourceEmail
      : `https://outlook.office.com/mail/search?q=${encodeURIComponent(
          task.title,
        )}`
  const sourceSender = personByName(task.manager) || personByName("Priya Nair")!
  const sourceRecipient = personByName(task.owner) || personByName("Jamie Tan")!
  const reviewerCandidate = personByName(task.reviewer || "")
  const sourceReviewer =
    reviewerCandidate &&
    reviewerCandidate.name !== sourceSender.name &&
    reviewerCandidate.name !== sourceRecipient.name
      ? reviewerCandidate
      : personByName(
          sourceSender.name === "David Ong" ? "Priya Nair" : "David Ong",
        )!
  const openChange = (status?: TaskStatus) => {
    setNewStatus(isReopen ? "In progress" : status || task.status)
    setNote("")
    setDeadline("")
    setInlineMessage("")
    setChangeOpen(true)
  }
  const save = () => {
    if (!valid || savingRef.current) {
      if (blockedMessage) setInlineMessage(blockedMessage)
      return
    }
    savingRef.current = true
    setSaving(true)
    const updatedAt = new Date()
    const previous = { ...task, history: [...task.history] }
    const nextHolder = isReview ? holder : task.owner
    const entries: AuditEntry[] = [
      {
        id: Date.now(),
        category: "Status",
        actor,
        role,
        at: updatedAt.toISOString(),
        change: `Status: ${task.status} → ${newStatus}`,
        reason:
          note.trim() ||
          (isReopen ? "Task reopened" : "Workflow status updated."),
        source: "Manual change",
      },
    ]
    if (nextHolder !== task.holder)
      entries.push({
        id: Date.now() + 1,
        category: "Owner and holder",
        actor,
        role,
        at: updatedAt.toISOString(),
        change: `Who has it now: ${task.holder} → ${nextHolder}`,
        reason: note.trim() || "Holder updated with status.",
        source: "Manual change",
      })
    if (deadline.trim())
      entries.push({
        id: Date.now() + 2,
        category: "Deadline",
        actor,
        role,
        at: updatedAt.toISOString(),
        change: `Deadline: ${task.due} → ${deadline.trim()}`,
        reason: note.trim() || "New deadline agreed.",
        source: "Manual change",
      })
    const next: TaskRecord = {
      ...task,
      status: newStatus,
      holder: nextHolder,
      due: deadline.trim() || task.due,
      overdue: deadline.trim() ? false : task.overdue,
      waitingSince:
        newStatus === "With client for review"
          ? updatedAt.toISOString()
          : undefined,
      nextFollowUp:
        newStatus === "With client for review"
          ? new Date(updatedAt.getTime() + reminderInterval * 86_400_000).toISOString()
          : undefined,
      history: [...entries, ...task.history],
    }
    if (task.overdue && deadline.trim()) {
      next.status = "In progress"
      next.history.unshift({
        id: Date.now() + 3,
        category: "Status",
        actor,
        role,
        at: updatedAt.toISOString(),
        change: `Overdue flag cleared · status: ${newStatus} → In progress`,
        reason: "A new deadline was agreed; overdue history is retained.",
        source: "Manual change",
      })
    }
    onTaskChange(next, previous)
    setChangeOpen(false)
    savingRef.current = false
    setSaving(false)
    toast(
      isReopen ? "Task reopened and audit entry added" : "Task updated",
      () => {
        const undoEntry: AuditEntry = {
          id: Date.now() + 4,
          category: "Status",
          actor,
          role,
          at: new Date().toISOString(),
          change: `Undo: ${next.status} → ${previous.status}`,
          reason: "The previous change was undone. Original entries remain.",
          source: "Manual change",
        }
        onTaskChange(
          { ...previous, history: [undoEntry, ...next.history] },
          next,
        )
        toast(
          "Change undone",
          () => {
            const redoEntry: AuditEntry = {
              id: Date.now() + 5,
              category: "Status",
              actor,
              role,
              at: new Date().toISOString(),
              change: `Redo: ${previous.status} → ${next.status}`,
              reason: "The undone workflow change was applied again.",
              source: "Manual change",
            }
            onTaskChange(
              { ...next, history: [redoEntry, undoEntry, ...next.history] },
              previous,
            )
          },
          "Redo",
        )
      },
      "Undo",
    )
  }
  return (
    <>
      <div className="scrim" onClick={close} />
      <aside className="drawer">
        <div className="drawer-head">
          <span className="task-id">TASK #{1000 + task.id}</span>
          <button className="icon-btn" onClick={close}>
            <Icon name="x" />
          </button>
          <h2>{task.title}</h2>
          <div>
            <Badge status={task.status} />
            {task.overdue && <Badge status="Overdue" />}
          </div>
          {(() => {
            const countdown = getDueCountdownMeta(task)
            if (countdown.tone === "none") return null
            return (
              <div
                className={`hourglass-banner ${countdown.tone}`}
                role="status"
                aria-label={countdown.label}
              >
                <div className="hourglass-banner-left">
                  <span className="hourglass-icon-wrap">
                    <Icon
                      name={countdown.showHourglass ? "hourglass" : "check"}
                      size={16}
                    />
                  </span>
                  <div className="hourglass-banner-copy">
                    <b>{countdown.label}</b>
                    <span>{countdown.detail}</span>
                  </div>
                </div>
                {countdown.showHourglass && (
                  <div className="hourglass-steps" aria-hidden="true">
                    <span
                      className={`hourglass-step ${
                        countdown.step === 1
                          ? "active-warning"
                          : countdown.step > 1
                            ? "active-urgent"
                            : ""
                      }`}
                    >
                      2d
                    </span>
                    <span
                      className={`hourglass-step ${
                        countdown.step >= 2 ? "active-urgent" : ""
                      }`}
                    >
                      1d
                    </span>
                    <span
                      className={`hourglass-step ${
                        countdown.step >= 3 ? "active-urgent" : ""
                      }`}
                    >
                      Due
                    </span>
                  </div>
                )}
              </div>
            )
          })()}
        </div>
        <div className="drawer-actions">
          <Button
            onClick={() =>
              openChange(
                task.status === "Completed" ? "In progress" : undefined,
              )
            }
            disabled={role === "Admin / IT"}
          >
            {task.status === "Completed" ? "Reopen task" : "Change status"}
          </Button>
          <Button
            kind="secondary"
            disabled={role === "Admin / IT"}
            onClick={() => openChange("With colleague for review")}
          >
            Send for review
          </Button>
          {onDeleteTask && role !== "Admin / IT" && (
            <button
              type="button"
              className="btn ghost danger-btn"
              onClick={() => setConfirmDelete((v) => !v)}
              aria-label="Delete task"
            >
              <Icon name="trash" size={14} />
              Delete
            </button>
          )}
          {role === "Admin / IT" && <small title="Read-only">Read-only</small>}
        </div>
        {confirmDelete && onDeleteTask && (
          <div className="drawer-delete-confirm" role="alert">
            <span>
              Delete <b>{task.title}</b> and remove its reminders?
            </span>
            <div className="drawer-delete-actions">
              <button
                type="button"
                className="btn ghost"
                onClick={() => setConfirmDelete(false)}
              >
                Cancel
              </button>
              <button
                type="button"
                className="btn danger-solid"
                onClick={() => onDeleteTask(task.id)}
              >
                Yes, delete
              </button>
            </div>
          </div>
        )}
        <div className="drawer-tabs">
          {["Overview", "History"].map((item) => (
            <button
              key={item}
              className={tab === item ? "active" : ""}
              onClick={() => setTab(item)}
            >
              {item}
            </button>
          ))}
        </div>
        {tab === "Overview" ? (
          <div className="drawer-body">
            <div className="detail-grid">
              <label>
                Owner
                <span>
                  <Avatar name={task.owner} small />
                  {task.owner}
                </span>
              </label>
              <label>
                Who has it now
                <span>
                  <Avatar name={task.holder} small />
                  {task.holder}
                </span>
              </label>
              <label>
                Deadline
                <b className={task.overdue ? "red-text" : ""}>{task.due}</b>
              </label>
              <label>
                Project<b>{task.engagement}</b>
              </label>
            </div>
            {task.overdue && (
              <div className="banner warning">
                <Icon name="alert" />
                <div>
                  <b>Overdue</b>
                  <span>
                    The deadline passed; this is a flag, not a status.
                  </span>
                </div>
              </div>
            )}
            <div className="source-box">
              <span>SOURCE EMAIL · OUTLOOK</span>
              {task.sourceDeleted ? (
                <p>
                  <b>Source no longer available</b>
                  <br />
                  The retention rule removed the email. Task fields and history
                  remain available.
                </p>
              ) : (
                <>
                  <p>
                    “Could you please <mark>{task.title.toLowerCase()}</mark> by
                    the confirmed deadline?”
                  </p>
                  <button
                    className="link"
                    onClick={() => setSourceEmailOpen(true)}
                  >
                    Source email ↗
                  </button>
                </>
              )}
            </div>
            {task.waitingSince && (
              <div className="waiting-detail">
                <Icon name="clock" />
                <div>
                  <b>Waiting on client since {task.waitingSince}</b>
                  <span>Next follow-up: {task.nextFollowUp}</span>
                </div>
              </div>
            )}
            <h3>Reminder timeline</h3>
            <div className="reminder-timeline">
              <span>
                <Icon name="sparkles" size={14} /> Update requested ·{" "}
                {reminderInterval} day interval
              </span>
              <span>
                <Icon name="alert" size={14} /> Overdue history is always
                retained
              </span>
            </div>
          </div>
        ) : (
          <div className="drawer-body">
            <div className="status-filter-chips">
              {["All", "Status", "Owner and holder", "Deadline"].map((item) => (
                <button
                  key={item}
                  className={historyFilter === item ? "active" : ""}
                  onClick={() => setHistoryFilter(item)}
                >
                  {item}
                </button>
              ))}
            </div>
            {(task.reassignmentCount || 0) >= 5 && (
              <div className="banner warning">
                <Icon name="alert" />
                <div>
                  <b>Frequent reassignment</b>
                  <span>
                    This task has been reassigned {task.reassignmentCount}{" "}
                    times.
                  </span>
                </div>
              </div>
            )}
            <div className="audit-list">
              {filteredHistory.slice(0, historyLimit).map((entry) => (
                <article key={entry.id}>
                  <i />
                  <div>
                    <b>{entry.change}</b>
                    <small>
                      {entry.actor} · {entry.role}
                    </small>
                    <small>{entry.at}</small>
                    <p>{entry.reason}</p>
                    <span className="active-user">{entry.source}</span>
                    {entry.integrityFailed && (
                      <span className="integrity-failed">
                        Integrity check failed (simulated)
                      </span>
                    )}
                  </div>
                </article>
              ))}
            </div>
            {filteredHistory.length > historyLimit && (
              <Button
                kind="ghost"
                onClick={() => setHistoryLimit((limit) => limit + 50)}
              >
                Load earlier
              </Button>
            )}
          </div>
        )}
      </aside>
      {sourceEmailOpen && (
        <div className="modal-layer">
          <div
            className="modal-backdrop"
            onClick={() => setSourceEmailOpen(false)}
          />
          <section
            className="modal wide source-email-modal"
            role="dialog"
            aria-modal="true"
            aria-labelledby="source-email-title"
          >
            <div className="modal-head">
              <div className="source-email-title">
                <span className="app-icon">O</span>
                <span>
                  <h2 id="source-email-title">Source email</h2>
                  <small>Microsoft Outlook</small>
                </span>
              </div>
              <button
                className="icon-btn"
                aria-label="Close source email"
                onClick={() => setSourceEmailOpen(false)}
              >
                <Icon name="x" />
              </button>
            </div>
            <div className="source-email-content">
              <div className="source-email-subject">
                <h2>{task.title}</h2>
                <span>{task.sourceEmail || "Source timestamp unavailable"}</span>
              </div>
              <div className="source-email-addresses">
                <Avatar name={sourceSender.name} />
                <div>
                  <p>
                    <span>From</span>
                    <b>
                      {sourceSender.name} &lt;{sourceSender.email}&gt;
                    </b>
                  </p>
                  <p>
                    <span>To</span>
                    <b>
                      {sourceRecipient.name} &lt;{sourceRecipient.email}&gt;
                    </b>
                  </p>
                  <p>
                    <span>Cc</span>
                    <b>
                      {sourceReviewer.name} &lt;{sourceReviewer.email}&gt;
                    </b>
                  </p>
                </div>
              </div>
              <div className="source-email-message">
                <p>Hi {sourceRecipient.name.split(" ")[0]},</p>
                <p>
                  Could you please <mark>{task.title.toLowerCase()}</mark> for{" "}
                  {task.engagement} by {task.due}?
                </p>
                <p>
                  Please send it to {sourceReviewer.name} for review once it is
                  ready, and let me know if anything needs clarification.
                </p>
                <p>
                  Thanks,
                  <br />
                  {sourceSender.name}
                </p>
              </div>
            </div>
            <div className="modal-actions">
              <Button
                kind="secondary"
                onClick={() => setSourceEmailOpen(false)}
              >
                Close
              </Button>
              <a
                className="btn"
                href={sourceEmailHref}
                target="_blank"
                rel="noreferrer"
                onClick={() => toast("Opening source email in Outlook")}
              >
                Open in Outlook
              </a>
            </div>
          </section>
        </div>
      )}
      {changeOpen && (
        <div className="modal-layer">
          <div
            className="modal-backdrop"
            onClick={() => setChangeOpen(false)}
          />
          <section className="modal" role="dialog" aria-modal="true">
            <div className="modal-head">
              <h2>{isReopen ? "Reopen task" : "Change task status"}</h2>
              <button className="icon-btn" onClick={() => setChangeOpen(false)}>
                <Icon name="x" />
              </button>
            </div>
            <div className="modal-body">
              <label>
                New status
                <select
                  value={newStatus}
                  disabled={isReopen}
                  onChange={(event) => {
                    setNewStatus(event.target.value as TaskStatus)
                    setInlineMessage("")
                  }}
                >
                  {Object.keys(statuses).map((status) => (
                    <option key={status}>{status}</option>
                  ))}
                </select>
              </label>
              <label>
                Note {noteRequired ? "*" : "(optional)"}
                <textarea
                  value={note}
                  onChange={(event) => setNote(event.target.value)}
                  placeholder={
                    isReopen
                      ? "Reason for reopening (min 5 characters)"
                      : "Add context for the audit trail"
                  }
                />
              </label>
              {isReview && (
                <label>
                  Who has it now *
                  <select
                    value={holder}
                    onChange={(event) => setHolder(event.target.value)}
                  >
                    <option>Priya Nair</option>
                    <option>David Ong</option>
                    <option>Jamie Tan</option>
                    <option>Client contact</option>
                    <option>Former employee (deactivated)</option>
                  </select>
                </label>
              )}
              <label>
                New deadline (optional)
                <input
                  value={deadline}
                  onChange={(event) => setDeadline(event.target.value)}
                  placeholder="e.g. 23 Nov 2026, 5:00 PM SGT"
                />
              </label>
              {(inlineMessage || blockedMessage) && (
                <div className="inline-warning danger">
                  <Icon name="alert" size={14} />
                  <span>{inlineMessage || blockedMessage}</span>
                </div>
              )}
              {noteRequired && !noteValid && note.trim() && (
                <small className="field-error">
                  {isReopen
                    ? "Reason must be at least 5 characters."
                    : "A note is required for this change."}
                </small>
              )}
            </div>
            <div className="modal-actions">
              <Button kind="secondary" onClick={() => setChangeOpen(false)}>
                Cancel
              </Button>
              <Button disabled={!valid} onClick={save}>
                Save change
              </Button>
            </div>
          </section>
        </div>
      )}
    </>
  )
}

function LegacyTaskDrawer({
  task,
  role,
  close,
  toast,
  setModal,
  reminderInterval = 2,
}: {
  task: TaskRecord
  role: Role
  close: () => void
  toast: (s: string) => void
  setModal: (m: Modal) => void
  reminderInterval?: number
}) {
  const [tab, setTab] = useState("Overview"),
    [status, setStatus] = useState(task.status),
    [holder, setHolder] = useState(task.holder),
    [comment, setComment] = useState("")
  const canClose =
    role === "Manager" || role === "Director / Associate Director"
  return (
    <>
      <div className="scrim" onClick={close} />
      <aside className="drawer">
        <div className="drawer-head">
          <span className="task-id">TASK #{1000 + task.id}</span>
          <button className="icon-btn" onClick={close}>
            <Icon name="x" />
          </button>
          <h2>{task.title}</h2>
          <div>
            <Badge status={status} />
            <Priority value={task.priority} />
          </div>
        </div>
        <div className="drawer-actions">
          <Button
            onClick={() => {
              setStatus("With colleague for review")
              setHolder("Priya Nair")
              toast("Sent to Priya Nair for review")
            }}
          >
            Send to colleague
          </Button>
          <Button
            kind="secondary"
            onClick={() => {
              setStatus("With client for review")
              setHolder("Client contact")
              toast("Sent to client for review; current holder updated")
            }}
          >
            Send to client
          </Button>
          <Button
            kind="secondary"
            onClick={() => {
              setStatus("Pending clarification")
              setHolder(task.owner)
              toast("Task marked pending clarification")
            }}
          >
            Need clarification
          </Button>
          {canClose ? (
            <Button kind="secondary" onClick={() => setModal("close")}>
              Close task
            </Button>
          ) : (
            <Button
              kind="secondary"
              onClick={() => toast("Completion request sent to your manager")}
            >
              Request manager to close
            </Button>
          )}
        </div>
        <div className="drawer-tabs">
          {["Overview", "Activity", "Audit trail"].map((x) => (
            <button
              className={tab === x ? "active" : ""}
              onClick={() => setTab(x)}
              key={x}
            >
              {x}
            </button>
          ))}
        </div>
        {tab === "Overview" ? (
          <div className="drawer-body">
            <div className="detail-grid">
              <label>
                Owner
                <span>
                  <Avatar name={task.owner} small />
                  {task.owner}
                </span>
              </label>
              <label>
                Who has it now
                <span>
                  <Avatar name={holder} small />
                  {holder}
                </span>
              </label>
              <label>
                Deadline<b>{task.due}</b>
              </label>
              <label>
                Internal deadline
                <b>
                  {task.type === "Internal" ? task.due : "18 Nov 2026, 3:00 PM"}
                </b>
              </label>
              <label>
                Client deadline
                <b>
                  {task.type === "Waiting on client"
                    ? task.due
                    : "Not applicable"}
                </b>
              </label>
              <label>
                Manager<b>{task.manager}</b>
              </label>
              <label>
                Project<b>{task.engagement}</b>
              </label>
              <label>
                Type<b>{task.type}</b>
              </label>
            </div>
            <div className="source-box">
              <span>SOURCE · OUTLOOK</span>
              <p>
                “
                {task.id === 1 ? (
                  <mark>{task.sourceEmail || "Source message unavailable."}</mark>
                ) : (
                  <>
                    Could you please <mark>{task.title.toLowerCase()}</mark> by
                    the date below? Let me know if anything is unclear.
                  </>
                )}
                ”
              </p>
              <button
                className="link"
                onClick={() => toast("Source message opened in Outlook")}
              >
                Open in Outlook ↗
              </button>
            </div>
            {task.type === "Waiting on client" && (
              <div className="waiting-detail">
                <Icon name="clock" />
                <div>
                  <b>Waiting on client since 16 Nov 2026</b>
                  <span>Next follow-up: 21 Nov 2026 · In-app reminder</span>
                </div>
              </div>
            )}
            <h3>Reminder timeline</h3>
            <div className="reminder-timeline">
              <span>
                <Icon name="sparkles" size={14} />
                Update requested ·{" "}
                {reminderInterval === 1
                  ? "17 Nov"
                  : reminderInterval === 2
                    ? "18 Nov"
                    : "19 Nov"}
              </span>
              <span>
                <Icon name="clock" size={14} />
                Due soon · 19 Nov
              </span>
              <span>
                <Icon name="alert" size={14} />
                Overdue · 20 Nov, 5:01 PM
              </span>
            </div>
            {status === "With colleague for review" && (
              <div className="banner warning">
                <Icon name="clock" />
                <div>
                  <b>Review stalled</b>
                  <span>No reviewer activity for three days.</span>
                </div>
              </div>
            )}
            <h3>Linked event</h3>
            <div className="linked-event">
              <div className="date-box">
                <b>18</b>
                <span>NOV</span>
              </div>
              <span>
                <b>Client A progress meeting</b>
                <small>10:30 AM · Outlook Calendar</small>
              </span>
            </div>
            <h3>Comments</h3>
            <div className="comment-box">
              <Avatar name="Priya Nair" small />
              <input
                placeholder="Add an update…"
                value={comment}
                onChange={(e) => setComment(e.target.value)}
              />
              <Button
                disabled={!comment}
                onClick={() => {
                  toast("Comment added")
                  setComment("")
                }}
              >
                Post
              </Button>
            </div>
          </div>
        ) : (
          <div className="drawer-body timeline">
            {[
              [
                "20 Nov, 10:04 AM",
                task.id === 1
                  ? "Priya Nair approved the suggestion and created this task"
                  : `${task.owner} changed status to ${status}; holder is ${holder}`,
                task.id === 1
                  ? "Uncertain fields confirmed; engagement remains awaiting selection."
                  : "Progress update after reviewing the source instruction.",
              ],
              [
                "20 Nov, 9:47 AM",
                `Priya Nair confirmed owner: ${task.owner}`,
                task.id === 1
                  ? "Manager confirmed Jamie as owner and reviewer."
                  : "Workload and engagement membership checked.",
              ],
              [
                "20 Nov, 9:45 AM",
                `Deadline set to ${task.due}`,
                "Extracted from the linked source email and confirmed by manager.",
              ],
              [
                "20 Nov, 9:42 AM",
                task.id === 1
                  ? "Suggestion created from Import source"
                  : "Suggestion created from Outlook source",
                "Seeded demo extraction; no attachment content was read. Source: Import, 16 Nov 2026.",
              ],
            ].map((x) => (
              <div>
                <i />
                <span>
                  <b>{x[1]}</b>
                  <small>{x[0]}</small>
                  <small>{x[2]}</small>
                </span>
              </div>
            ))}
            <Button
              kind="ghost"
              onClick={() => toast("Earlier audit entries loaded")}
            >
              Load earlier
            </Button>
          </div>
        )}
      </aside>
    </>
  )
}

function Team({
  toast,
  setModal,
  role,
  taskData = tasks,
  engagements,
  onTaskModal,
}: {
  toast: (s: string) => void
  setModal: (m: Modal) => void
  role: Role
  taskData?: TaskRecord[]
  engagements: EngagementRecord[]
  onTaskModal: (modal: "reassign" | "close", task: TaskRecord) => void
}) {
  const [tab, setTab] = useState("Workload")
  const engagementProgress = engagements.map((engagement) => {
    const engagementTasks = taskData.filter(
      (task) => task.engagement === engagement.name,
    )
    const completed = engagementTasks.filter(
      (task) => task.status === "Completed",
    ).length
    const progress = engagementTasks.length
      ? Math.round((completed / engagementTasks.length) * 100)
      : 0
    return {
      name: engagement.name,
      progress,
      open: engagementTasks.filter((task) => task.status !== "Completed").length,
      overdue: engagementTasks.filter((task) => task.overdue).length,
    }
  })
  const memberNames = [...new Set(taskData.map((task) => task.owner).filter(Boolean))]
  const workload = memberNames.map((name) => {
    const personTasks = taskData.filter((task) => task.owner === name)
    const openTasks = personTasks.filter((task) => task.status !== "Completed")
    const dueSoon = openTasks.filter((task) => {
      const due = new Date(task.due).getTime()
      return Number.isFinite(due) && due >= Date.now() && due <= Date.now() + 7 * 86_400_000
    }).length
    const managers = [...new Set(personTasks.map((task) => task.manager).filter(Boolean))].join(" + ")
    return { name, assigned: personTasks.length, open: openTasks.length, dueSoon, managers: managers || "—" }
  })
  return (
    <div>
      <PageHead
        title="Team"
        desc="Workload and progress from current assigned tasks."
        onHelp={() => toast("Workload totals reflect current assigned tasks.")}
        action={
          <Button icon="plus" onClick={() => setModal("assignTask")}>
            Assign task
          </Button>
        }
      />
      <div className="view-tabs">
        {["Workload", "Tasks by person", "Project progress"].map((x) => (
          <button
            className={tab === x ? "active" : ""}
            onClick={() => setTab(x)}
            key={x}
          >
            {x}
          </button>
        ))}
      </div>
      {tab === "Tasks by person" ? (
        <div className="group-grid">
          {memberNames.map((person) => (
            <section className="card group-card" key={person}>
              <div className="section-head">
                <div>
                  <h2>{person}</h2>
                  <p>
                    {taskData.filter((t) => t.owner === person).length} assigned
                    tasks
                  </p>
                </div>
                <Avatar name={person} />
              </div>
              {taskData
                .filter((t) => t.owner === person)
                .map((t) => (
                  <button key={t.id} onClick={() => toast(`${t.title} opened`)}>
                    <span>
                      <b>{t.title}</b>
                      <small>{t.due}</small>
                    </span>
                    <Badge status={t.status} />
                  </button>
                ))}
            </section>
          ))}
        </div>
      ) : tab === "Project progress" ? (
        <div className="engagement-progress">
          {engagementProgress.map((item) => (
            <section className="card" key={item.name}>
              <div className="section-head">
                <div>
                  <h2>{item.name}</h2>
                  <p>
                    {item.open} open · {item.overdue} overdue
                  </p>
                </div>
                <strong>{item.progress}%</strong>
              </div>
              <Progress value={item.progress} />
              <Button
                kind="ghost"
                onClick={() => toast(`${item.name} engagement opened`)}
              >
                View engagement <Icon name="arrow" size={14} />
              </Button>
            </section>
          ))}
        </div>
      ) : (
        <div className="team-layout">
          <section className="table-card team-table">
            <div className="section-head padded">
              <div>
                <h2>Team workload</h2>
                <p>Current assigned workload · next 7 days</p>
              </div>
              <select>
                <option>All managers</option>
              </select>
            </div>
            <table>
              <thead>
                <tr>
                  <th>Team member</th>
                  <th>Assigned</th>
                  <th>Open</th>
                  <th>Due this week</th>
                  <th>Managers</th>
                  <th></th>
                </tr>
              </thead>
              <tbody>
                {workload.map((item) => (
                  <tr key={item.name}>
                    <td>
                      <div className="person-cell">
                        <Avatar name={item.name} />
                        <span>
                          <b>{item.name}</b>
                        </span>
                      </div>
                    </td>
                    <td>{item.assigned}</td>
                    <td>{item.open}</td>
                    <td>{item.dueSoon}</td>
                    <td>{item.managers}</td>
                    <td>
                      <button
                        className="icon-btn"
                        onClick={() => toast(`${item.name} actions opened`)}
                      >
                        <Icon name="more" />
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </section>
          <aside className="card chase-list">
            <div className="section-head">
              <div>
                <h2>Overdue chase list</h2>
                <p>
                  {taskData.filter((task) => task.overdue).length} tasks need
                  follow-up
                </p>
              </div>
            </div>
            {taskData
              .filter((t) => t.overdue)
              .map((t) => (
                <div className="chase-item" key={t.id}>
                  <div>
                    <b>{t.title}</b>
                    <small>
                      {t.owner} · {t.due}
                    </small>
                  </div>
                  <div>
                    <Button
                      kind="secondary"
                      onClick={() =>
                        toast(
                          `In-app nudge sent to ${t.owner}. Email remains off.`,
                        )
                      }
                    >
                      Send nudge
                    </Button>
                    <Button
                      kind="ghost"
                      onClick={() => onTaskModal("reassign", t)}
                    >
                      Reassign
                    </Button>
                    {(role === "Manager" ||
                      role === "Director / Associate Director") && (
                      <Button
                        kind="ghost"
                        onClick={() => onTaskModal("close", t)}
                      >
                        Close
                      </Button>
                    )}
                  </div>
                </div>
              ))}
          </aside>
        </div>
      )}
    </div>
  )
}

function Engagements({
  role,
  toast,
  nav,
  engagements,
  onTakeOwnership,
  ownershipAudit,
  taskData = tasks,
  onTaskChange,
  currentPerson,
}: {
  role: Role
  toast: (s: string) => void
  nav: (p: Page) => void
  engagements: EngagementRecord[]
  onTakeOwnership: (engagement: string, manager: string) => void
  ownershipAudit: string[]
  taskData?: TaskRecord[]
  onTaskChange: (task: TaskRecord, previous: TaskRecord) => void
  currentPerson: string
}) {
  const [selected, setSelected] = useState<string | null>(null)
  const [restricted, setRestricted] = useState(false)
  const [query, setQuery] = useState("")
  const [taskDrawer, setTaskDrawer] = useState<number | null>(null)
  const [pendingOwnership, setPendingOwnership] = useState<string | null>(null)
  const [projectView, setProjectView] = useState<"Table" | "Board">("Table")
  const [archived, setArchived] = useState<string[]>([])
  const actor =
    role === "Manager"
      ? "Priya Nair"
      : role === "Director / Associate Director"
        ? "David Ong"
        : role === "Admin / IT"
          ? "Ryan Koh"
          : currentPerson
  const visibleEngagements = engagements.filter(
    (engagement) =>
      !engagement.restricted &&
      (role !== "Staff" || engagement.team.includes(currentPerson)),
  )
  const restrictedEngagement = engagements.find(
    (engagement) => engagement.restricted,
  )
  const engagementData = visibleEngagements.map((item) => {
    const engagementTasks = taskData.filter(
      (task) => task.engagement === item.name,
    )
    return [
      item.name,
      item.serviceLine,
      `${item.progress}%`,
      engagementTasks.filter((task) => task.status !== "Completed").length,
      engagementTasks.filter((task) => task.overdue).length,
      item.manager,
      item.kind,
    ]
  })
  const selectedIndex = Math.max(
    0,
    engagementData.findIndex((x) => x[0] === selected),
  )
  if (restricted)
    return (
      <div>
        <PageHead
          title="Client D · Special Review"
          desc="Project workspace"
          onHelp={() => toast("Access is inherited from the engagement team.")}
        />
        <div className="restricted-state">
          <div className="state-icon">
            <Icon name="lock" size={30} />
          </div>
          <h2>Access restricted</h2>
          <p>
            Client information is only visible to assigned engagement members.
            Your attempted access has been logged.
          </p>
          <div className="form-actions">
            <Button kind="secondary" onClick={() => setRestricted(false)}>
              Back
            </Button>
            <Button
              onClick={() => toast("Access request sent and attempt logged")}
            >
              Request access
            </Button>
          </div>
        </div>
      </div>
    )
  if (selected)
    return (
      <div>
        <PageHead
          title={selected}
          desc="Assurance · FY2025 · Singapore"
          onHelp={() => toast("Project help opened")}
          action={
            <Button kind="secondary" onClick={() => setSelected(null)}>
              Back to list
            </Button>
          }
        />
        <div className="engagement-hero card">
          <div>
            <span className="eyebrow navy">ENGAGEMENT HEALTH</span>
            <h2>{engagementData[selectedIndex][2]} complete</h2>
            <p>
              {engagementData[selectedIndex][3]} open tasks ·{" "}
              {engagementData[selectedIndex][4]} overdue ·{" "}
              {
                taskData.filter(
                  (task) =>
                    task.engagement === engagementData[selectedIndex][0] &&
                    task.type === "Waiting on client",
                ).length
              }{" "}
              waiting on client
            </p>
          </div>
          <div className="hero-progress">
            <Progress
              value={parseInt(engagementData[selectedIndex][2] as string)}
            />
            <span>
              Fieldwork <b>On track with risks</b>
            </span>
          </div>
          <div className="avatar-stack">
            <Avatar name="Priya Nair" />
            <Avatar name="Jamie Tan" />
            <Avatar name="Mei Chen" />
            <span>+4</span>
          </div>
        </div>
        <div className="banner info">
          <Icon name="shield" />
          <div>
            <b>Access restricted to project team members.</b>
            <span>Permissions follow this project membership and role.</span>
          </div>
        </div>
        <section className="card project-members">
          <div className="section-head">
            <div>
              <h2>Members</h2>
              <p>Roles for this project</p>
            </div>
            <div className="head-actions">
              <Button
                kind="secondary"
                onClick={() =>
                  archived.includes(selected)
                    ? setArchived((items) =>
                        items.filter((item) => item !== selected),
                      )
                    : setArchived((items) => [...items, selected])
                }
              >
                {archived.includes(selected)
                  ? "Restore project"
                  : "Archive project"}
              </Button>
              <Button
                kind="danger"
                onClick={() => {
                  const open = taskData.filter(
                    (task) =>
                      task.engagement === selected &&
                      task.status !== "Completed",
                  ).length
                  toast(
                    open
                      ? "Close or reassign 14 open tasks first."
                      : "Project deletion ready",
                  )
                }}
              >
                Delete
              </Button>
            </div>
          </div>
          <div className="member-list">
            {(
              engagements.find((item) => item.name === selected)?.team || []
            ).map((member) => (
              <span key={member}>
                <Avatar name={member} small />
                <b>{member}</b>
                <small>
                  {member === engagementData[selectedIndex][5]
                    ? "Manager"
                    : member === "Jamie Tan"
                      ? "Staff · Assurance"
                      : "Team member"}
                </small>
              </span>
            ))}
          </div>
          {!engagementData[selectedIndex][5] && (
            <div className="banner warning">
              <Icon name="alert" />
              <div>
                <b>No manager assigned</b>
                <span>Use Take ownership from the project list.</span>
              </div>
            </div>
          )}
        </section>
        <div className="toolbar">
          <b>Tasks grouped by status</b>
          <span className="toolbar-spacer" />
          <div className="mini-toggle">
            {(["Table", "Board"] as const).map((view) => (
              <button
                key={view}
                className={projectView === view ? "active" : ""}
                onClick={() => setProjectView(view)}
              >
                {view}
              </button>
            ))}
          </div>
        </div>
        {projectView === "Board" ? (
          <div className="status-board">
            {Object.keys(statuses).map((status) => (
              <section className="card group-card" key={status}>
                <div className="section-head">
                  <h2>
                    <Badge status={status} />
                  </h2>
                  <b>
                    {
                      taskData.filter(
                        (task) =>
                          task.engagement === selected &&
                          task.status === status,
                      ).length
                    }
                  </b>
                </div>
                {taskData
                  .filter(
                    (task) =>
                      task.engagement === selected && task.status === status,
                  )
                  .map((task) => (
                    <button
                      key={task.id}
                      onClick={() => setTaskDrawer(task.id)}
                    >
                      <span>
                        <b>{task.title}</b>
                        <small>{task.holder}</small>
                      </span>
                    </button>
                  ))}
              </section>
            ))}
          </div>
        ) : (
          <section className="table-card">
            <table>
              <thead>
                <tr>
                  <th>Task</th>
                  <th>Owner</th>
                  <th>Status</th>
                  <th>Who has it now</th>
                  <th>Deadline</th>
                </tr>
              </thead>
              <tbody>
                {taskData
                  .filter(
                    (task) =>
                      task.engagement === engagementData[selectedIndex][0] &&
                      (role !== "Staff" ||
                        engagements
                          .find(
                            (engagement) => engagement.name === task.engagement,
                          )
                          ?.team.includes(currentPerson)),
                  )
                  .slice(0, 4)
                  .map((t) => (
                    <tr onClick={() => setTaskDrawer(t.id)}>
                      <td>
                        <b>{t.title}</b>
                        <small>
                          {t.type === "Waiting on client" && (
                            <span className="waiting">↗ Waiting on client</span>
                          )}
                        </small>
                      </td>
                      <td>{t.owner}</td>
                      <td>
                        <Badge status={t.status} />
                      </td>
                      <td>{t.holder}</td>
                      <td>{t.due}</td>
                    </tr>
                  ))}
              </tbody>
            </table>
          </section>
        )}
        {taskDrawer && (
          <TaskDrawer
            task={taskData.find((t) => t.id === taskDrawer)!}
            role={role}
            close={() => setTaskDrawer(null)}
            toast={toast}
            setModal={() => toast("Task action opened")}
            onTaskChange={onTaskChange}
          />
        )}
      </div>
    )
  return (
    <div>
      <PageHead
        title="Projects"
        desc="Assurance work grouped by client project."
        onHelp={() => toast("Only assigned team members can open a project.")}
        action={
          <div className="head-actions">
            <div className="search small">
              <Icon name="search" />
              <input
                placeholder="Search"
                value={query}
                onChange={(e) => setQuery(e.target.value)}
              />
            </div>
            {role === "Admin / IT" && (
              <Button kind="secondary" onClick={() => nav("settings")}>
                Create engagement
              </Button>
            )}
          </div>
        }
      />
      {role !== "Staff" && role !== "Admin / IT" && (
        <div className="banner warning">
          <Icon name="alert" />
          <div>
            <b>1 task needs a project</b>
            <span>
              “Prepare the draft reconciliation summary” remains unassigned
              until a manager confirms the project.
            </span>
          </div>
          <Button kind="secondary" onClick={() => nav("review")}>
            Review suggestion
          </Button>
        </div>
      )}
      {engagementData.filter(
        (x) =>
          String(x[0]).toLowerCase().includes(query.toLowerCase()) &&
          (!archived.includes(String(x[0])) || query.trim().length > 0),
      ).length === 0 ? (
        <div className="restricted-state">
          <div className="state-icon">
            <Icon name="search" size={30} />
          </div>
          <h2>No engagements found</h2>
          <p>Try another client or project name.</p>
          <Button onClick={() => setQuery("")}>Clear search</Button>
        </div>
      ) : (
        <div className="engagement-grid">
          {engagementData
            .filter(
              (x) =>
                String(x[0]).toLowerCase().includes(query.toLowerCase()) &&
                (!archived.includes(String(x[0])) || query.trim().length > 0),
            )
            .map((x, i) => (
              <section className="card engagement-card">
                <div>
                  <span className="client-logo">
                    {String.fromCharCode(65 + i)}
                  </span>
                  <span>
                    <h2>{x[0]}</h2>
                    <p>
                      {x[1]} · {x[6]} · FY2025
                    </p>
                    {archived.includes(String(x[0])) && (
                      <span className="active-user">
                        Archived · searchable and restorable
                      </span>
                    )}
                  </span>
                  <button
                    className="icon-btn"
                    aria-label={`Open ${x[0]}`}
                    onClick={() => setSelected(x[0] as string)}
                  >
                    <Icon name="arrow" />
                  </button>
                </div>
                <Progress value={parseInt(x[2] as string)} />
                <div className="engagement-stats">
                  <span className={Number(x[4]) > 0 ? "red-text" : ""}>
                    <b>
                      {x[2]} complete · {x[3]} open · {x[4]} overdue
                    </b>
                  </span>
                </div>
                <div className="engagement-manager">
                  {x[5] ? (
                    <span>
                      <Avatar name={x[5] as string} small />
                      <b>Manager: {x[5]}</b>
                    </span>
                  ) : (
                    <>
                      <span>
                        <Icon name="users" size={15} />
                        <b>No manager assigned</b>
                      </span>
                      {role === "Manager" && (
                        <Button
                          kind="secondary"
                          onClick={() => setPendingOwnership(x[0] as string)}
                        >
                          Take ownership
                        </Button>
                      )}
                    </>
                  )}
                </div>
                {ownershipAudit.includes(x[0] as string) && (
                  <small className="ownership-audit">
                    Priya Nair took ownership · 16 Nov 2026, 10:15 AM SGT
                  </small>
                )}
              </section>
            ))}
          {
            <section className="card engagement-card restricted">
              <div>
                <span className="client-logo lock">
                  <Icon name="lock" />
                </span>
                <span>
                  <h2>Client D · Special Review</h2>
                  <p>Restricted engagement</p>
                </span>
                <button
                  className="icon-btn"
                  aria-label="Open restricted engagement"
                  onClick={() => setRestricted(true)}
                >
                  <Icon name="arrow" />
                </button>
              </div>
              <p>
                {restrictedEngagement?.team.includes(actor)
                  ? "You are an assigned team member and may accept manager ownership."
                  : "You're not a member of this engagement team. Add to engagement first; ownership is unavailable."}
              </p>
              <small>Direct-link attempts are logged.</small>
              {role === "Manager" && (
                <Button
                  kind="secondary"
                  disabled={!restrictedEngagement?.team.includes(actor)}
                  onClick={() =>
                    restrictedEngagement?.team.includes(actor) &&
                    setPendingOwnership(restrictedEngagement.name)
                  }
                >
                  {restrictedEngagement?.team.includes(actor)
                    ? "Take ownership"
                    : "Add to engagement first"}
                </Button>
              )}
            </section>
          }
        </div>
      )}
      {role === "Staff" && (
        <div className="banner info">
          <Icon name="shield" />
          <div>
            <b>Engagement-level confidentiality</b>
            <span>You only see engagements you are assigned to.</span>
          </div>
        </div>
      )}
      {pendingOwnership && (
        <div className="modal-layer">
          <div
            className="modal-backdrop"
            onClick={() => setPendingOwnership(null)}
          />
          <section className="modal" role="dialog" aria-modal="true">
            <div className="modal-head">
              <h2>Take ownership?</h2>
              <button
                className="icon-btn"
                onClick={() => setPendingOwnership(null)}
              >
                <Icon name="x" />
              </button>
            </div>
            <div className="modal-body">
              <p>
                You will become the accountable manager for{" "}
                <b>{pendingOwnership}</b>. Its pending suggestions will then
                appear in your Review Queue.
              </p>
              <div className="banner info">
                <Icon name="shield" />
                <div>
                  <b>Audit entry</b>
                  <span>{actor} · 16 Nov 2026, 10:15 AM SGT</span>
                </div>
              </div>
            </div>
            <div className="modal-actions">
              <Button
                kind="secondary"
                onClick={() => setPendingOwnership(null)}
              >
                Cancel
              </Button>
              <Button
                onClick={() => {
                  onTakeOwnership(pendingOwnership, actor)
                  toast(`You now own ${pendingOwnership}`)
                  setPendingOwnership(null)
                }}
              >
                Confirm ownership
              </Button>
            </div>
          </section>
        </div>
      )}
    </div>
  )
}

function CalendarPage({
  toast,
  setModal,
  taskData = tasks,
  onTaskChange,
  nav,
  config,
  onReminder,
  outlookConnected,
  lastSynced,
  onConnectionChange,
  onSynced,
  calendarEvents,
  onCalendarEventsChange,
}: {
  toast: (s: string) => void
  setModal: (m: Modal) => void
  taskData?: TaskRecord[]
  onTaskChange: (task: TaskRecord, previous: TaskRecord) => void
  nav: (page: Page) => void
  config: AppConfig
  onReminder: () => void
  outlookConnected: boolean
  lastSynced: Date | null
  onConnectionChange: (connected: boolean) => void
  onSynced: (date: Date) => void
  calendarEvents: LiveOutlookEvent[]
  onCalendarEventsChange: (events: LiveOutlookEvent[]) => void
}) {
  const now = new Date()
  const [calendarView, setCalendarView] = useState("Month")
  const [syncFailed, setSyncFailed] = useState(false)
  const [syncing, setSyncing] = useState(false)
  const disconnected = !outlookConnected
  const [disconnectConfirm, setDisconnectConfirm] = useState(false)
  const [calendarTask, setCalendarTask] = useState<number | null>(null)
  const [selectedEvent, setSelectedEvent] = useState<LiveOutlookEvent | null>(null)
  const [eventOpen, setEventOpen] = useState(false)
  const calendarTasks = taskData
  const singaporeParts = (value: Date) =>
    new Intl.DateTimeFormat("en-CA", {
      timeZone: DEMO_TIME_ZONE,
      year: "numeric",
      month: "2-digit",
      day: "2-digit",
    }).formatToParts(value)
  const partsToDate = (value: Date) => {
    const parts = singaporeParts(value)
    return {
      year: Number(parts.find((part) => part.type === "year")?.value),
      month: Number(parts.find((part) => part.type === "month")?.value) - 1,
      day: Number(parts.find((part) => part.type === "day")?.value),
    }
  }
  const dateForSingaporeDay = (year: number, month: number, day: number) =>
    new Date(Date.UTC(year, month, day, -8))
  const dateKey = (value: Date | string) => {
    const date = value instanceof Date ? value : new Date(value)
    const parts = partsToDate(date)
    return `${parts.year}-${String(parts.month + 1).padStart(2, "0")}-${String(parts.day).padStart(2, "0")}`
  }
  const singaporeToday = partsToDate(now)
  const startOfToday = dateForSingaporeDay(
    singaporeToday.year,
    singaporeToday.month,
    singaporeToday.day,
  )
  const monthStart = dateForSingaporeDay(singaporeToday.year, singaporeToday.month, 1)
  const monthStartWeekday = (new Date(Date.UTC(singaporeToday.year, singaporeToday.month, 1)).getUTCDay() + 6) % 7
  const monthDayCount = new Date(Date.UTC(singaporeToday.year, singaporeToday.month + 1, 0)).getUTCDate()
  const monthCells: Array<number | null> = [
    ...Array.from({ length: monthStartWeekday }, () => null),
    ...Array.from({ length: monthDayCount }, (_, index) => index + 1),
  ]
  while (monthCells.length % 7 !== 0) monthCells.push(null)
  const todayWeekday = (new Date(Date.UTC(singaporeToday.year, singaporeToday.month, singaporeToday.day)).getUTCDay() + 6) % 7
  const weekStart = dateForSingaporeDay(
    singaporeToday.year,
    singaporeToday.month,
    singaporeToday.day - todayWeekday,
  )
  const weekEnd = dateForSingaporeDay(
    singaporeToday.year,
    singaporeToday.month,
    singaporeToday.day + (6 - todayWeekday),
  )
  const weekDays = Array.from({ length: 7 }, (_, index) =>
    dateForSingaporeDay(
      singaporeToday.year,
      singaporeToday.month,
      singaporeToday.day - todayWeekday + index,
    ),
  )
  const taskDueDate = (task: TaskRecord) => {
    const due = new Date(task.due)
    return Number.isNaN(due.getTime()) ? null : due
  }
  const eventsForDay = (date: Date) =>
    calendarEvents.filter((event) => dateKey(event.start) === dateKey(date))
  const tasksForDay = (date: Date) =>
    calendarTasks.filter((task) => {
      const due = taskDueDate(task)
      return due !== null && dateKey(due) === dateKey(date)
    })
  const upcomingEvents = calendarEvents
    .filter((event) => new Date(event.start).getTime() > Date.now())
    .sort((left, right) => new Date(left.start).getTime() - new Date(right.start).getTime())
  const dayOffsetFromWeek = (value: string | Date) => {
    const target = Date.parse(`${dateKey(value)}T00:00:00Z`)
    const start = Date.parse(`${dateKey(weekStart)}T00:00:00Z`)
    return Math.round((target - start) / 86_400_000)
  }
  const toCalendarDisplayEvent = (event?: LiveOutlookEvent) => {
    if (!event) {
      return {
        dayOffset: -1,
        hour: 0,
        minute: 0,
        durationMinutes: 0,
        title: "",
        project: "",
        attendees: [] as string[],
        start: "",
        end: "",
      }
    }
    const start = new Date(event.start)
    const end = new Date(event.end)
    return {
      dayOffset: dayOffsetFromWeek(event.start),
      hour: start.getUTCHours(),
      minute: start.getUTCMinutes(),
      durationMinutes: Math.max(0, (end.getTime() - start.getTime()) / 60_000),
      title: event.title,
      project: event.location,
      attendees: event.organizer ? [event.organizer] : [],
      start: event.start,
      end: event.end,
    }
  }
  const meetingSample = toCalendarDisplayEvent(upcomingEvents[0])
  const projectMeetingSample = toCalendarDisplayEvent(upcomingEvents[1])
  const deadlineTask = calendarTasks.find((task) => taskDueDate(task))
  const deadlineDate = deadlineTask ? taskDueDate(deadlineTask) : null
  const featuredTask = deadlineTask || calendarTasks[0]
  const deadlineSample = {
    dayOffset: deadlineDate ? dayOffsetFromWeek(deadlineDate) : -1,
    hour: deadlineDate?.getUTCHours() || 0,
    minute: deadlineDate?.getUTCMinutes() || 0,
    title: deadlineTask?.title || "",
  }
  const sampleMeeting = meetingSample.start
    ? new Date(meetingSample.start)
    : startOfToday
  const projectMeeting = projectMeetingSample
    ? new Date(projectMeetingSample.start)
    : startOfToday
  const sampleDeadline = deadlineDate || startOfToday
  const meetingSampleEnd = meetingSample
    ? new Date(meetingSample.end).getTime()
    : 0
  const reminderAt = new Date(
    sampleMeeting.getTime() - config.reminderLeadMinutes * 60 * 1000,
  )
  const reminderDue = Boolean(
    meetingSample && Date.now() >= reminderAt.getTime() && Date.now() < sampleMeeting.getTime(),
  )
  const hasOverlap = Boolean(
    meetingSample.start && deadlineDate &&
      deadlineDate.getTime() >= sampleMeeting.getTime() &&
      deadlineDate.getTime() <= meetingSampleEnd,
  )
  const dateLabel = (date: Date, options: Intl.DateTimeFormatOptions) =>
    new Intl.DateTimeFormat("en-SG", {
      ...options,
      timeZone: DEMO_TIME_ZONE,
    }).format(date)
  const lastSync =
    lastSynced === null
      ? "Not synced yet"
      : Math.floor((now.getTime() - lastSynced.getTime()) / 60000) < 1
        ? "just now"
        : `${Math.floor((now.getTime() - lastSynced.getTime()) / 60000)} min ago`
  const calendarFrame = eventOpen ? "Event details" : "Calendar"
  return (
    <div>
      <PageHead
        title={calendarFrame}
        desc="Outlook meetings and task deadlines, together."
        onHelp={() => toast("Calendar is synced from Outlook.")}
        action={
          <div className="calendar-controls">
            <span>
              {disconnected
                ? "Outlook disconnected"
                : `Connected · Last synced ${lastSync}`}{" "}
              · SGT
            </span>
            <div className="mini-toggle">
              {["Day", "Week", "Month"].map((view) => (
                <button
                  key={view}
                  className={calendarView === view ? "active" : ""}
                  onClick={() => {
                    setEventOpen(false)
                    setCalendarView(view)
                  }}
                >
                  {view}
                </button>
              ))}
            </div>
            <Button
              kind="secondary"
              disabled={syncing || disconnected}
              onClick={async () => {
                setSyncing(true)
                setSyncFailed(false)
                try {
                  const events = await fetchLiveOutlookCalendar()
                  onCalendarEventsChange(events)
                  onSynced(new Date())
                  toast("Outlook calendar synced successfully")
                } catch {
                  setSyncFailed(true)
                } finally {
                  setSyncing(false)
                }
              }}
            >
              {syncing ? "Syncing…" : "Sync Outlook"}
            </Button>
            <Button
              kind={disconnected ? "primary" : "danger"}
              onClick={() =>
                disconnected
                  ? nav("outlook")
                  : setDisconnectConfirm(true)
              }
            >
              {disconnected ? "Reconnect" : "Disconnect"}
            </Button>
          </div>
        }
      />
      {syncFailed && (
        <div className="banner error-banner">
          <Icon name="alert" />
          <div>
            <b>Outlook sync failed</b>
            <span>
              Calendar events may be out of date. Your task changes are safe.
            </span>
          </div>
          <Button kind="secondary" onClick={() => setSyncFailed(false)}>
            Retry
          </Button>
        </div>
      )}
      {disconnectConfirm && (
        <div className="modal-layer">
          <div
            className="modal-backdrop"
            onClick={() => setDisconnectConfirm(false)}
          />
          <section className="modal" role="dialog" aria-modal="true">
            <div className="modal-head">
              <h2>Disconnect Outlook?</h2>
              <button
                className="icon-btn"
                onClick={() => setDisconnectConfirm(false)}
              >
                <Icon name="x" />
              </button>
            </div>
            <div className="modal-body">
              <div className="modal-icon warning">
                <Icon name="alert" />
              </div>
              <p>
                Calendar events and meeting reminders will stop syncing.
                Existing tasks remain available.
              </p>
            </div>
            <div className="modal-actions">
              <Button
                kind="secondary"
                onClick={() => setDisconnectConfirm(false)}
              >
                Cancel
              </Button>
              <Button
                kind="danger"
                onClick={() => {
                  onConnectionChange(false)
                  setDisconnectConfirm(false)
                  toast("Outlook disconnected")
                }}
              >
                Disconnect Outlook
              </Button>
            </div>
          </section>
        </div>
      )}
      {disconnected && (
        <div className="banner warning">
          <Icon name="alert" />
          <div>
            <b>Outlook is disconnected</b>
            <span>
              Reconnect to restore meeting reminders and calendar sync.
            </span>
          </div>
          <Button onClick={() => nav("outlook")}>Reconnect</Button>
        </div>
      )}
      {calendarView === "Week" ? (
        <section className="card week-calendar">
          <div className="section-head padded">
            <div>
              <h2>
                This week ·{" "}
                {dateLabel(weekStart, {
                  month: "short",
                  day: "numeric",
                })}
                –
                {dateLabel(weekEnd, {
                  month: "short",
                  day: "numeric",
                })}{" "}
                · {DEMO_TIME_ZONE}
              </h2>
              <p>Meetings and task deadlines</p>
            </div>
            <div className="calendar-legend">
              <span className="meeting-key">Meeting</span>
              <span className="deadline-key">Task deadline</span>
            </div>
          </div>
          <div className="week-grid">
            {weekDays.map((day) => (
              <div key={dateKey(day)}>
                <b>{dateLabel(day, { weekday: "short", day: "numeric" })}</b>
                {eventsForDay(day).map((event) => (
                  <button
                    className="week-event meeting-event"
                    key={event.id}
                    onClick={() => {
                      setSelectedEvent(event)
                      setEventOpen(true)
                    }}
                  >
                    {dateLabel(new Date(event.start), { hour: "2-digit", minute: "2-digit" })} {event.title}
                  </button>
                ))}
                {tasksForDay(day).map((task) => (
                  <button
                    className="week-event deadline-event"
                    key={task.id}
                    onClick={() => setCalendarTask(task.id)}
                  >
                    {dateLabel(taskDueDate(task)!, { hour: "2-digit", minute: "2-digit" })} {task.title}
                  </button>
                ))}
                {eventsForDay(day).length === 0 && tasksForDay(day).length === 0 && (
                  <small>No events</small>
                )}
              </div>
            ))}
          </div>
        </section>
      ) : calendarView === "Day" ? (
        <section className="card agenda day-agenda">
          <div className="section-head">
            <div>
              <h2>
                {dateLabel(startOfToday, {
                  weekday: "long",
                  day: "numeric",
                  month: "long",
                })}
              </h2>
              <p>Today · {DEMO_TIME_ZONE}</p>
            </div>
          </div>
          {eventsForDay(startOfToday).map((event) => (
            <div className="agenda-row" key={event.id}>
              <time>{dateLabel(new Date(event.start), { hour: "2-digit", minute: "2-digit" })}</time>
              <i />
              <span>
                <b>{event.title}</b>
                <small>Microsoft Outlook · {DEMO_TIME_ZONE}</small>
              </span>
              <Button kind="secondary" disabled={!outlookConnected} onClick={onReminder}>Meeting prep</Button>
            </div>
          ))}
          {tasksForDay(startOfToday).map((task) => (
            <div className="agenda-row" key={task.id}>
              <time>
                {dateLabel(taskDueDate(task)!, {
                  hour: "2-digit",
                  minute: "2-digit",
                })}
              </time>
              <i className="l2" />
              <span>
                <b>{task.title}</b>
                <small>Task deadline · {task.engagement}</small>
              </span>
              <button className="link" onClick={() => setCalendarTask(task.id)}>
                Open task
              </button>
            </div>
          ))}
          {eventsForDay(startOfToday).length === 0 && tasksForDay(startOfToday).length === 0 && (
            <p>No meetings or task deadlines today.</p>
          )}
        </section>
      ) : (
        <div className="calendar-layout">
          <CalendarMonthGrid
            onTask={setCalendarTask}
            onEvent={(event) => {
              setSelectedEvent(event)
              setEventOpen(true)
            }}
            today={startOfToday}
            events={calendarEvents}
            tasks={calendarTasks}
            timeZone={DEMO_TIME_ZONE}
          />
          <aside className="card agenda">
            <div className="section-head">
              <div>
                <h2>
                  {dateLabel(startOfToday, {
                    weekday: "long",
                    day: "numeric",
                    month: "long",
                  })}
                </h2>
                <p>
                  {eventsForDay(startOfToday).length} meetings ·{" "}
                  {tasksForDay(startOfToday).length} deadlines ·{" "}
                  {DEMO_TIME_ZONE}
                </p>
              </div>
            </div>
            {eventsForDay(startOfToday).map((event) => (
              <div
                className="agenda-row"
                key={event.id}
                onClick={() => { setSelectedEvent(event); setEventOpen(true) }}
              >
                <time>{dateLabel(new Date(event.start), { hour: "2-digit", minute: "2-digit" })}</time>
                <i className="line" />
                <span>
                  <b>{event.title}</b>
                  <small>{event.location || "Outlook Calendar"}</small>
                </span>
                <Button kind="ghost" disabled={!outlookConnected} onClick={onReminder}>Meeting prep</Button>
              </div>
            ))}
            {tasksForDay(startOfToday).map((task) => (
              <div className="agenda-row" key={task.id}>
                <time>{dateLabel(taskDueDate(task)!, { hour: "2-digit", minute: "2-digit" })}</time>
                <i className="line" />
                <span><b>{task.title}</b><small>Task deadline · {task.engagement}</small></span>
                <button className="link" onClick={() => setCalendarTask(task.id)}>Open task</button>
              </div>
            ))}
            {eventsForDay(startOfToday).length === 0 && tasksForDay(startOfToday).length === 0 && <p>No meetings or task deadlines today.</p>}
          </aside>
        </div>
      )}
      {eventOpen && selectedEvent && (
        <>
          <div className="scrim" onClick={() => setEventOpen(false)} />
          <aside className="drawer event-drawer">
            <div className="drawer-head">
              <span className="task-id">CALENDAR EVENT</span>
              <button className="icon-btn" onClick={() => setEventOpen(false)}>
                <Icon name="x" />
              </button>
              <h2>{selectedEvent.title}</h2>
              <div>
                <Badge status="In progress" />
              </div>
            </div>
            <div className="drawer-body">
              <div className="detail-grid">
                <label>
                  Time
                  <b>
                    {dateLabel(new Date(selectedEvent.start), {
                      dateStyle: "medium",
                      timeStyle: "short",
                    })}{" "}
                    · {DEMO_TIME_ZONE}
                  </b>
                </label>
                <label>
                  Location<b>{selectedEvent.location || "Not provided"}</b>
                </label>
              </div>
              <h3>Attendees</h3>
              <p>{selectedEvent.organizer ? `Organiser: ${selectedEvent.organizer}` : "No organiser details available."}</p>
              <h3>Linked tasks</h3>
              {calendarTasks.slice(0, 2).map((task) => (
                <button
                  className="linked-event"
                  key={task.id}
                  onClick={() => setCalendarTask(task.id)}
                >
                  <Icon name="check" />
                  <span>
                    <b>{task.title}</b>
                    <small>{task.due} · {DEMO_TIME_ZONE}</small>
                  </span>
                </button>
              ))}
              <div className="save-row">
                <Button onClick={() => setModal("meeting")}>
                  Prepare meeting
                </Button>
              </div>
            </div>
          </aside>
        </>
      )}
      {calendarTask && (
        <TaskDrawer
          task={taskData.find((t) => t.id === calendarTask)!}
          role="Manager"
          close={() => setCalendarTask(null)}
          toast={toast}
          setModal={setModal}
          onTaskChange={onTaskChange}
        />
      )}
    </div>
  )
}

function CalendarMonthGrid({
  onTask,
  onEvent,
  today,
  events,
  tasks,
  timeZone,
}: {
  onTask: (id: number) => void
  onEvent: (event: LiveOutlookEvent) => void
  today: Date
  events: LiveOutlookEvent[]
  tasks: TaskRecord[]
  timeZone: string
}) {
  const dateParts = new Intl.DateTimeFormat("en-CA", {
    timeZone,
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
  }).formatToParts(today)
  const year = Number(dateParts.find((part) => part.type === "year")?.value)
  const month = Number(dateParts.find((part) => part.type === "month")?.value) - 1
  const dayNumber = Number(dateParts.find((part) => part.type === "day")?.value)
  const leadingPadding =
    (new Date(Date.UTC(year, month, 1)).getUTCDay() + 6) % 7
  const dayCount = new Date(Date.UTC(year, month + 1, 0)).getUTCDate()
  const cells: Array<number | null> = [
    ...Array.from({ length: leadingPadding }, () => null),
    ...Array.from({ length: dayCount }, (_, index) => index + 1),
  ]
  while (cells.length % 7 !== 0) cells.push(null)
  const dateKey = (value: string | Date) => {
    const date = value instanceof Date ? value : new Date(value)
    const parts = new Intl.DateTimeFormat("en-CA", {
      timeZone,
      year: "numeric",
      month: "2-digit",
      day: "2-digit",
    }).formatToParts(date)
    return parts
      .filter((part) => ["year", "month", "day"].includes(part.type))
      .map((part) => part.value)
      .join("-")
  }
  const formatTime = (date: Date) =>
    new Intl.DateTimeFormat("en-SG", {
      hour: "2-digit",
      minute: "2-digit",
      timeZone,
    }).format(date)
  return (
    <section className="card calendar-board">
      <div className="calendar-title">
        <h2>
          {new Intl.DateTimeFormat("en-SG", {
            month: "long",
            year: "numeric",
            timeZone,
          }).format(today)}{" "}
          · {timeZone}
        </h2>
      </div>
      <div className="calendar-legend">
        <span className="meeting-key">Meeting</span>
        <span className="deadline-key">Task deadline</span>
      </div>
      <div className="weekdays">
        {["MON", "TUE", "WED", "THU", "FRI", "SAT", "SUN"].map((day) => (
          <b key={day}>{day}</b>
        ))}
      </div>
      <div className="calendar-grid">
        {cells.map((day, index) => {
          if (day === null) {
            return <div key={`padding-${index}`} className="calendar-padding" aria-hidden="true" />
          }
          const date = new Date(Date.UTC(year, month, day, -8))
          const dayEvents = events.filter((event) => dateKey(event.start) === dateKey(date))
          const dayTasks = tasks.filter((task) => {
            const due = new Date(task.due)
            return !Number.isNaN(due.getTime()) && dateKey(due) === dateKey(date)
          })
          return (
            <div key={`${year}-${month}-${day}`} className={day === dayNumber ? "today" : ""}>
              <span>{day}</span>
              {dayEvents.map((event) => (
                <button className="cal-task meeting-event" key={event.id} onClick={() => onEvent(event)}>
                  {formatTime(new Date(event.start))} {event.title}
                </button>
              ))}
              {dayTasks.map((task) => (
                <button className="cal-task deadline-event" key={task.id} onClick={() => onTask(task.id)}>
                  {formatTime(new Date(task.due))} {task.title}
                </button>
              ))}
            </div>
          )
        })}
      </div>
    </section>
  )
}

function Reports({
  toast,
  setModal,
  taskData = tasks,
  engagements,
  mailboxEmails,
}: {
  toast: (s: string) => void
  setModal: (m: Modal) => void
  taskData?: TaskRecord[]
  engagements: EngagementRecord[]
  mailboxEmails: MailboxEmail[]
}) {
  const [service, setService] = useState("All service lines")
  const serviceLines = [...new Set(engagements.map((engagement) => engagement.serviceLine))]
  const reportTasks = taskData.filter((task) => {
    if (service === "All service lines") return true
    return engagements.find((item) => item.name === task.engagement)?.serviceLine === service
  })
  const statusCounts = [
    [
      "Completed",
      reportTasks.filter((task) => task.status === "Completed").length,
      "green",
    ],
    [
      "In progress",
      reportTasks.filter((task) => task.status === "In progress").length,
      "blue",
    ],
    [
      "With colleague for review",
      reportTasks.filter((task) => task.status === "With colleague for review")
        .length,
      "amber",
    ],
    [
      "Pending clarification",
      reportTasks.filter((task) => task.status === "Pending clarification")
        .length,
      "orange",
    ],
    ["Overdue", reportTasks.filter((task) => task.overdue).length, "red"],
  ] as const
  const maxStatusCount = Math.max(1, ...statusCounts.map((item) => item[1]))
  const completedTaskCount = reportTasks.filter(
    (task) => task.status === "Completed",
  ).length
  const completionPercent = reportTasks.length
    ? Math.round((completedTaskCount / reportTasks.length) * 100)
    : 0
  const openTaskCount = reportTasks.filter((task) => task.status !== "Completed").length
  const overdueTaskCount = reportTasks.filter((task) => task.overdue).length
  const flaggedEmailCount = mailboxEmails.filter(
    (email) => email.risk !== "Safe" && !email.resolved && !email.quarantined,
  ).length
  return (
    <div>
      <PageHead
        title="Reports"
        desc="Operational insight across tasks, teams and engagements."
        onHelp={() => toast("Reports are based on approved live tasks.")}
        action={
          <div className="head-actions">
            <Button icon="download" onClick={() => setModal("export")}>
              Export to Excel
            </Button>
          </div>
        }
      />
      <div className="report-kpis">
        {[
          ["Tasks tracked", String(reportTasks.length), `${taskData.length} total`, "Current task records."],
          ["Open tasks", String(openTaskCount), `${completionPercent}% complete`, "Current task status."],
          ["Overdue tasks", String(overdueTaskCount), "Current deadlines", "Tasks past their recorded deadline."],
          ["Inbox messages", String(mailboxEmails.length), `${flaggedEmailCount} flagged`, "Current connected Inbox scan."],
        ].map((x) => (
          <div className="card" key={x[0]}>
            <span>{x[0]}</span>
            <b>{x[1]}</b>
            <small>{x[2]}</small>
            <p>{x[3]}</p>
          </div>
        ))}
      </div>
      <div className="dashboard-grid">
        <section className="card">
          <div className="section-head">
            <div>
              <h2>Tasks by status</h2>
              <p>{reportTasks.length} current records</p>
            </div>
            <select
              value={service}
              onChange={(e) => setService(e.target.value)}
            >
              <option>All service lines</option>
              {serviceLines.map((serviceLine) => (
                <option key={serviceLine}>{serviceLine}</option>
              ))}
            </select>
          </div>
          <div className="bar-chart">
            {statusCounts.map((x) => (
              <div>
                <span>{x[0]}</span>
                <div>
                  <i
                    className={String(x[2])}
                    style={{
                      width: `${(Number(x[1]) / maxStatusCount) * 100}%`,
                    }}
                  />
                </div>
                <b>{x[1]}</b>
              </div>
            ))}
          </div>
        </section>
        <section className="card">
          <div className="section-head">
            <div>
              <h2>Task status by engagement</h2>
              <p>Open and overdue tasks in current records</p>
            </div>
          </div>
          <div className="delay-chart">
            {engagements.map((engagement) => {
              const engagementTasks = reportTasks.filter(
                (task) => task.engagement === engagement.name,
              )
              const overdue = engagementTasks.filter((task) => task.overdue).length
              return (
                <div key={engagement.name}>
                  <span>{engagement.name}</span>
                  <i style={{ width: `${engagementTasks.length ? Math.max(8, overdue / engagementTasks.length * 100) : 0}%` }} />
                  <b>{overdue} overdue</b>
                </div>
              )
            })}
          </div>
        </section>
      </div>
      <section className="card report-table">
        <div className="section-head">
          <div>
            <h2>Engagement reports</h2>
            <p>Export current task summaries by engagement</p>
          </div>
          <Button kind="secondary" onClick={() => setModal("export")}>
            New template
          </Button>
        </div>
        {engagements.length === 0 ? (
          <p>No engagements have task records yet.</p>
        ) : engagements.map((engagement) => {
          const engagementTasks = taskData.filter(
            (task) => task.engagement === engagement.name,
          )
          return (
            <div className="report-template-row" key={engagement.name}>
              <span className="excel-icon">X</span>
              <span>
                <b>{engagement.name}</b>
                <small>{engagementTasks.length} task records · {engagementTasks.filter((task) => task.overdue).length} overdue</small>
              </span>
              <Button kind="ghost" icon="download" onClick={() => setModal("export")}>
                Export
              </Button>
            </div>
          )
        })}
      </section>
    </div>
  )
}

function ConfigListEditor({
  label,
  values,
  onChange,
}: {
  label: string
  values: string[]
  onChange: (values: string[]) => void
}) {
  const [draft, setDraft] = useState("")
  return (
    <div className="config-list">
      <b>{label}</b>
      <div>
        {values.length === 0 && <small>None configured</small>}
        {values.map((value) => (
          <span key={value}>
            {value}
            <button
              aria-label={`Remove ${value}`}
              onClick={() => onChange(values.filter((item) => item !== value))}
            >
              <Icon name="x" size={11} />
            </button>
          </span>
        ))}
      </div>
      <div className="form-actions">
        <input
          value={draft}
          onChange={(event) => setDraft(event.target.value)}
          placeholder={`Add ${label.toLowerCase()}`}
        />
        <Button
          kind="secondary"
          disabled={!draft.trim()}
          onClick={() => {
            const next = draft.trim()
            if (!values.includes(next)) onChange([...values, next])
            setDraft("")
          }}
        >
          Add
        </Button>
      </div>
    </div>
  )
}

function Settings({
  toast,
  setModal,
  nav,
  role,
  reminderInterval,
  setReminderInterval,
  engagements,
  onCreateEngagement,
  ownershipAudit,
  onReminderSaved,
  initialTab = "Reminder preferences",
  outlookConnected,
  config,
  setConfig,
  blockedEmailCount,
  taskData,
  mailboxEmails,
}: {
  toast: (s: string) => void
  setModal: (m: Modal) => void
  nav: (p: Page) => void
  role: Role
  reminderInterval: number
  setReminderInterval: (value: number) => void
  engagements: EngagementRecord[]
  onCreateEngagement: (engagement: EngagementRecord) => boolean
  ownershipAudit: string[]
  onReminderSaved: () => void
  initialTab?: string
  outlookConnected: boolean
  config: AppConfig
  setConfig: React.Dispatch<React.SetStateAction<AppConfig>>
  blockedEmailCount: number
  taskData: TaskRecord[]
  mailboxEmails: MailboxEmail[]
}) {
  const [tab, setTab] = useState(initialTab),
    [email, setEmail] = useState(false),
    [weekly, setWeekly] = useState(true),
    [dueSoon, setDueSoon] = useState(true),
    [overdue, setOverdue] = useState(true),
    [savedReminder, setSavedReminder] = useState(reminderInterval),
    [retention, setRetention] = useState(30),
    [keepTasks, setKeepTasks] = useState(true),
    [sourceDeleted, setSourceDeleted] = useState(false),
    [createEngagementOpen, setCreateEngagementOpen] = useState(false),
    [engagementName, setEngagementName] = useState(""),
    [engagementService, setEngagementService] = useState("Assurance"),
    [engagementKind, setEngagementKind] = useState<"Client" | "Internal">(
      "Client",
    ),
    [engagementError, setEngagementError] = useState(""),
    [userRoles, setUserRoles] = useState<Record<string, string>>({
      "Priya Nair": "Manager",
      "David Ong": "Director / Associate Director",
      "Jamie Tan": "Staff",
      "Ryan Koh": "Admin / IT",
    }),
    [auditQuery, setAuditQuery] = useState(""),
    [mask, setMask] = useState({
      nric: true,
      dob: true,
      personal: true,
      client: true,
    })
  const tabs = [
    "Reminder preferences",
    "Users & roles",
    "Access control",
    "Masking rules",
    "AI governance",
    "Security Centre",
    "Audit log",
    "Integrations",
    ...(role === "Admin / IT" ? ["Data retention"] : []),
  ]
  const flaggedMessages = mailboxEmails.filter(
    (email) => email.risk !== "Safe" && !email.resolved,
  )
  const openTaskCount = taskData.filter(
    (task) => task.status !== "Completed",
  ).length
  const overdueTaskCount = taskData.filter((task) => task.overdue).length
  const waitingTaskCount = taskData.filter(
    (task) => task.status === "With client for review",
  ).length
  const auditRows = [
    ...taskData.flatMap((task) =>
      task.history.map((entry) => ({
        id: `task-${task.id}-${entry.id}`,
        time: entry.at,
        actor: entry.actor,
        event: entry.change,
        resource: task.title,
        result: "Recorded",
      })),
    ),
    ...mailboxEmails
      .filter((email) => email.resolved || email.quarantined)
      .map((email) => ({
        id: `email-${email.id}`,
        time: email.date,
        actor: email.owner,
        event: email.quarantined ? "Email quarantined" : "Suggestion reviewed",
        resource: email.subject,
        result: email.quarantined ? "Blocked" : "Reviewed",
      })),
  ].filter((entry) =>
    `${entry.time} ${entry.actor} ${entry.event} ${entry.resource}`
      .toLowerCase()
      .includes(auditQuery.toLowerCase()),
  )
  return (
    <div>
      <PageHead
        title="Settings"
        desc="Workspace preferences, controls and firm governance."
        onHelp={() => toast("Admin settings help opened")}
      />
      <div className="settings-layout">
        <aside>
          {tabs.map((x) => (
            <button
              className={tab === x ? "active" : ""}
              onClick={() => setTab(x)}
            >
              <Icon
                name={
                  {
                    "Reminder preferences": "bell",
                    "Users & roles": "users",
                    "Access control": "lock",
                    "Masking rules": "eye",
                    "AI governance": "shield",
                    "Security Centre": "lock",
                    "Audit log": "chart",
                    Integrations: "grid",
                  }[x] || "settings"
                }
                size={17}
              />
              {x}
            </button>
          ))}
          <hr />
          <button onClick={() => setModal("logout")}>
            <Icon name="arrow" size={17} />
            Sign out
          </button>
        </aside>
        <section className="card settings-card">
          {tab === "Reminder preferences" && (
            <>
              <SettingsTitle
                title="Reminder preferences"
                desc="Choose how and when FollowUp AI prompts you."
              />
              <SettingRow
                title="Progress update prompt"
                desc="Ask task owners for an update when no activity is recorded."
              >
                <div className="choice-row">
                  {[1, 2, 3].map((x) => (
                    <button
                      className={reminderInterval === x ? "active" : ""}
                      onClick={() => setReminderInterval(x)}
                    >
                      {x} day{x > 1 ? "s" : ""}
                      {x === 2 && <small>Recommended</small>}
                    </button>
                  ))}
                </div>
              </SettingRow>
              <SettingRow
                title="Due-soon reminders"
                desc="Prompt before a task reaches its deadline."
              >
                <Toggle on={dueSoon} setOn={setDueSoon} />
              </SettingRow>
              <SettingRow
                title="Overdue reminders"
                desc="Continue in-app reminders after a missed deadline."
              >
                <Toggle on={overdue} setOn={setOverdue} />
              </SettingRow>
              <SettingRow
                title="In-app notifications"
                desc="Recommended. Updates appear in the notification centre and as pop-ups."
              >
                <Toggle
                  on={true}
                  setOn={() =>
                    toast(
                      "In-app notifications are required for core reminders",
                    )
                  }
                />
              </SettingRow>
              <SettingRow
                title="Email reminders"
                desc="Optional. May increase message overload. Off by default."
              >
                <Toggle on={email} setOn={setEmail} />
              </SettingRow>
              <SettingRow
                title="Weekly progress summary"
                desc="Managers receive a concise summary every Monday at 8:00 AM."
              >
                <Toggle on={weekly} setOn={setWeekly} />
              </SettingRow>
              <div className="summary-preview">
                <div>
                  <Icon name="mail" />
                  <span>
                    <b>Weekly summary preview</b>
                    <small>{openTaskCount} open · {overdueTaskCount} overdue · {waitingTaskCount} waiting on client</small>
                  </span>
                </div>
                <Button
                  kind="ghost"
                  onClick={() => toast("Weekly summary preview opened")}
                >
                  Preview
                </Button>
              </div>
              <div className="banner info">
                <Icon name="calendar" />
                <div>
                  <b>Singapore working-day rule</b>
                  <span>
                    Weekend and Singapore public-holiday reminders move to the
                    previous working day. Next update request: {new Intl.DateTimeFormat("en-SG", { dateStyle: "medium", timeZone: DEMO_TIME_ZONE }).format(new Date(Date.now() + reminderInterval * 86_400_000))}.
                  </span>
                </div>
              </div>
              <div className="save-row">
                <Button
                  kind="secondary"
                  disabled={savedReminder === reminderInterval}
                  onClick={() => setReminderInterval(savedReminder)}
                >
                  Cancel
                </Button>
                <Button
                  onClick={() => {
                    setSavedReminder(reminderInterval)
                    onReminderSaved()
                    toast("Reminder preferences saved")
                  }}
                >
                  Save changes
                </Button>
              </div>
            </>
          )}
          {tab === "Users & roles" && (
            <>
              <SettingsTitle
                title="Users & roles"
                desc="Manage access and permission levels."
                action={
                  <div className="head-actions">
                    {role === "Admin / IT" && (
                      <Button
                        kind="secondary"
                        icon="plus"
                        onClick={() =>
                          setCreateEngagementOpen(!createEngagementOpen)
                        }
                      >
                        Create engagement
                      </Button>
                    )}
                    <Button icon="plus" onClick={() => setModal("invite")}>
                      Invite user
                    </Button>
                  </div>
                }
              />
              {createEngagementOpen && role === "Admin / IT" && (
                <div className="inline-create">
                  <div className="field-row">
                    <label>
                      Engagement name *
                      <input
                        value={engagementName}
                        onChange={(event) => {
                          setEngagementName(event.target.value)
                          setEngagementError("")
                        }}
                        placeholder="Enter engagement name"
                      />
                      {engagementError && (
                        <small className="field-error">{engagementError}</small>
                      )}
                    </label>
                    <label>
                      Service line
                      <select
                        value={engagementService}
                        onChange={(event) =>
                          setEngagementService(event.target.value)
                        }
                      >
                        <option>Assurance</option>
                        <option>Advisory</option>
                        <option>Tax</option>
                        <option>Corporate</option>
                      </select>
                    </label>
                  </div>
                  <label>
                    Engagement type
                    <div className="segmented">
                      {(["Client", "Internal"] as const).map((kind) => (
                        <button
                          className={engagementKind === kind ? "active" : ""}
                          onClick={() => setEngagementKind(kind)}
                        >
                          {kind}
                        </button>
                      ))}
                    </div>
                  </label>
                  <div className="save-row">
                    <Button
                      kind="secondary"
                      onClick={() => {
                        setCreateEngagementOpen(false)
                        setEngagementName("")
                        setEngagementError("")
                      }}
                    >
                      Cancel
                    </Button>
                    <Button
                      disabled={!engagementName.trim()}
                      onClick={() => {
                        const name = engagementName.trim()
                        if (
                          engagements.some(
                            (engagement) =>
                              engagement.name.toLowerCase() ===
                              name.toLowerCase(),
                          )
                        ) {
                          setEngagementError(
                            "An engagement with this name already exists.",
                          )
                          return
                        }
                        if (
                          onCreateEngagement({
                            name,
                            serviceLine: engagementService,
                            kind: engagementKind,
                            progress: 0,
                            manager: null,
                            team: [],
                          })
                        ) {
                          setCreateEngagementOpen(false)
                          setEngagementName("")
                          toast("Engagement created")
                        }
                      }}
                    >
                      Create engagement
                    </Button>
                  </div>
                </div>
              )}
              <table>
                <thead>
                  <tr>
                    <th>User</th>
                    <th>Role</th>
                    <th>Service line</th>
                    <th>Status</th>
                    <th></th>
                  </tr>
                </thead>
                <tbody>
                  {(role === "Admin / IT" ? [] : taskData).flatMap((task) =>
                    task.history
                      .filter((entry) =>
                        `${entry.actor} ${entry.change} ${task.title}`
                          .toLowerCase()
                          .includes(auditQuery.toLowerCase()),
                      )
                      .map((entry) => (
                        <tr key={`${task.id}-${entry.id}`}>
                          <td>{entry.at}</td>
                          <td>{entry.actor}</td>
                          <td>{entry.change}</td>
                          <td>{task.title}</td>
                          <td>
                            <span className="active-user">Success</span>
                          </td>
                        </tr>
                      )),
                  )}
                  {[
                    ["Priya Nair", "Manager", "Assurance"],
                    ["David Ong", "Director", "Advisory"],
                    [
                      "Jamie Tan",
                      "Manager · Advisory / Staff · Assurance",
                      "Advisory + Assurance",
                    ],
                    ["Ryan Koh", "Admin / IT", "Corporate"],
                  ].map((x) => (
                    <tr>
                      <td>
                        <div className="person-cell">
                          <Avatar name={x[0]} />
                          <b>{x[0]}</b>
                        </div>
                      </td>
                      <td>
                        {x[0] === "Jamie Tan" ? (
                          <span>{x[1]}</span>
                        ) : role === "Admin / IT" ? (
                          <select
                            value={userRoles[x[0]]}
                            aria-label={`Role for ${x[0]}`}
                            onChange={(event) => {
                              setUserRoles({
                                ...userRoles,
                                [x[0]]: event.target.value,
                              })
                              toast(
                                `${x[0]} assigned ${event.target.value} role`,
                              )
                            }}
                          >
                            <option>Staff</option>
                            <option>Manager</option>
                            <option>Director / Associate Director</option>
                            <option>Admin / IT</option>
                          </select>
                        ) : (
                          userRoles[x[0]]
                        )}
                      </td>
                      <td>{x[2]}</td>
                      <td>
                        <span className="active-user">Active</span>
                      </td>
                      <td>
                        <button
                          className="icon-btn"
                          onClick={() => toast(`${x[0]} user actions opened`)}
                        >
                          <Icon name="more" />
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
              <div className="permissions-matrix">
                <div className="settings-title">
                  <div>
                    <h2>Permissions</h2>
                    <p>Read-only permission reference by project role.</p>
                  </div>
                  <span className="seeded-label">Seeded demo</span>
                </div>
                <p className="permissions-note">
                  Permissions follow the project, not one global role.
                </p>
                <table>
                  <thead>
                    <tr>
                      <th>Action</th>
                      <th>Director / Associate Director</th>
                      <th>Manager</th>
                      <th>Staff</th>
                      <th>Admin</th>
                    </tr>
                  </thead>
                  <tbody>
                    {[
                      ["View tasks in own projects", "Yes", "Yes", "Yes", "No"],
                      ["Update own task status", "Yes", "Yes", "Yes", "No"],
                      ["Send for review", "Yes", "Yes", "Yes", "No"],
                      ["Mark Completed", "Yes", "Yes", "No", "No"],
                      ["Reopen task", "Yes", "Yes", "No", "No"],
                      ["Reassign task", "Yes", "Yes", "No", "No"],
                      [
                        "Approve AI suggestions",
                        "Yes",
                        "Yes",
                        "No",
                        "No · configures only",
                      ],
                      ["View audit trail", "Yes", "Yes", "Yes", "Yes"],
                      ["Create projects", "Yes", "Yes", "No", "Yes"],
                      ["Manage users and roles", "No", "No", "No", "Yes"],
                      [
                        "View client task content",
                        "Yes",
                        "Yes",
                        "Yes",
                        "No · configures only",
                      ],
                    ].map((permission) => (
                      <tr key={permission[0]}>
                        {permission.map((value, index) => (
                          <td key={value + index}>
                            {index === 0 ? (
                              <b>{value}</b>
                            ) : (
                              <span
                                className={
                                  value.startsWith("Yes")
                                    ? "permission-yes"
                                    : "permission-no"
                                }
                              >
                                {value}
                              </span>
                            )}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </>
          )}
          {tab === "Access control" && (
            <>
              <SettingsTitle
                title="Engagement-team access"
                desc="Client information is restricted to assigned engagement members."
              />
              <div className="policy-card">
                <Icon name="shield" />
                <div>
                  <b>Least-privilege access is enforced</b>
                  <p>
                    Users can only view client details and tasks for engagements
                    they are assigned to. Access attempts are audited.
                  </p>
                </div>
              </div>
              {engagements.map((engagement) => (
                <SettingRow
                  key={engagement.name}
                  title={engagement.name}
                  desc={`${engagement.team.length} assigned team members`}
                >
                  <Button
                    kind="secondary"
                    onClick={() => toast("Team access editor opened")}
                  >
                    Manage access
                  </Button>
                </SettingRow>
              ))}
            </>
          )}
          {tab === "Masking rules" && (
            <>
              <SettingsTitle
                title="PDPA masking rules"
                desc="Sensitive data is redacted before text reaches the approved AI environment."
              />
              <div className="mask-grid">
                <div>
                  {Object.entries(mask).map(([k, v]) => (
                    <SettingRow
                      title={
                        k === "nric"
                          ? "NRIC and identity numbers"
                          : k === "dob"
                            ? "Dates of birth"
                            : k === "personal"
                              ? "Non-public personal information"
                              : "Client names in demos"
                      }
                      desc="Automatically detect and replace with a secure token."
                    >
                      <Toggle
                        on={v}
                        setOn={(on) => setMask({ ...mask, [k]: on })}
                      />
                    </SettingRow>
                  ))}
                </div>
                <div className="mask-preview">
                  <div className="mask-preview-head">
                    <span>LIVE PREVIEW</span>
                    <b>3 items masked</b>
                  </div>
                  <small>BEFORE</small>
                  <p>
                    “Verify NRIC S1234567A, DOB 14/02/1988 for Meridian
                    Holdings.”
                  </p>
                  <small>AFTER</small>
                  <p>
                    “Verify NRIC <mark>[ID MASKED]</mark>, DOB{" "}
                    <mark>[DATE MASKED]</mark> for <mark>[CLIENT A]</mark>.”
                  </p>
                  <GovernanceBadge />
                </div>
              </div>
              <div className="config-editors">
                <ConfigListEditor
                  label="Client names"
                  values={config.clientNames}
                  onChange={(clientNames) =>
                    setConfig((value) => ({ ...value, clientNames }))
                  }
                />
                <ConfigListEditor
                  label="Shortener domains"
                  values={config.shortenerDomains}
                  onChange={(shortenerDomains) =>
                    setConfig((value) => ({ ...value, shortenerDomains }))
                  }
                />
                <ConfigListEditor
                  label="Injection phrases"
                  values={config.injectionPhrases}
                  onChange={(injectionPhrases) =>
                    setConfig((value) => ({ ...value, injectionPhrases }))
                  }
                />
                <ConfigListEditor
                  label="Phishing phrases"
                  values={config.phishingPhrases}
                  onChange={(phishingPhrases) =>
                    setConfig((value) => ({ ...value, phishingPhrases }))
                  }
                />
              </div>
              <div className="save-row">
                <Button onClick={() => toast("Masking rules saved")}>
                  Save rules
                </Button>
              </div>
            </>
          )}
          {tab === "AI governance" && (
            <>
              <SettingsTitle
                title="AI governance"
                desc="Firm-approved models, data boundaries and complete traceability."
              />
              <div className="banner demo-banner">
                <Icon name="alert" />
                <div>
                  <b>Prototype concept only</b>
                  <span>
                    These controls illustrate the proposed production policy;
                    they are not verified controls or data-residency claims.
                  </span>
                </div>
              </div>
              <div className="governance-hero">
                <Icon name="shield" size={30} />
                <div>
                  <b>Approved enterprise AI only</b>
                  <p>
                    Data remains inside CLA's firm-approved environment and is
                    never used to train public models.
                  </p>
                </div>
                <span>Demo concept</span>
              </div>
              {[
                ["Model policy", "Enterprise models approved by IT only"],
                ["Data residency", "Proposed Singapore / approved environment"],
                [
                  "Attachment processing",
                  "Disabled — redacted message text only",
                ],
                ["Human review", "Required before AI suggestions go live"],
              ].map((x) => (
                <SettingRow title={x[0]} desc={x[1]}>
                  <span className="checked">✓ Enforced</span>
                </SettingRow>
              ))}
              <Button
                kind="secondary"
                onClick={() => toast("Audit log downloaded")}
              >
                Download audit log
              </Button>
            </>
          )}
          {tab === "Security Centre" && (
            <>
              <SettingsTitle
                title="Security Centre"
                desc="Monitor sign-in risk, blocked content, sessions and integration health."
                action={
                  <Button kind="secondary" onClick={() => nav("outlook")}>
                    Outlook permissions
                  </Button>
                }
              />
              <div className="security-kpis">
                {[
                  ["Flagged emails", String(flaggedMessages.length), "Current Inbox", "shield"],
                  ["Quarantined", String(mailboxEmails.filter((email) => email.quarantined).length), "Current Inbox", "lock"],
                  ["Open tasks", String(taskData.filter((task) => task.status !== "Completed").length), "Current workspace", "check"],
                  ["Outlook", outlookConnected ? "Connected" : "Disconnected", "OAuth status", "mail"],
                ].map((x) => (
                  <div key={x[0]}>
                    <Icon name={x[3]} />
                    <span>
                      <small>{x[0]}</small>
                      <b>{x[1]}</b>
                      <em>{x[2]}</em>
                    </span>
                  </div>
                ))}
              </div>
              <div className="security-grid">
                <section>
                  <h3>Outlook connection</h3>
                  <div className="security-row">
                    <span className="app-icon outlook">O</span>
                    <span>
                      <b>Outlook OAuth token</b>
                      <small>{outlookConnected ? "Connected to the signed-in mailbox" : "No Outlook connection"}</small>
                    </span>
                    <button className="link" onClick={() => nav("outlook")}>
                      {outlookConnected ? "Manage" : "Connect"}
                    </button>
                  </div>
                </section>
                <section>
                  <h3>Flagged Inbox messages</h3>
                  {flaggedMessages.length === 0 && <p>No flagged messages in the current Inbox.</p>}
                  {flaggedMessages.map((email) => (
                    <div className="anomaly-row" key={email.id}>
                      <span
                        className={`risk-badge ${email.risk.toLowerCase().replace(" ", "-")}`}
                      >
                        {email.risk}
                      </span>
                      <b>{email.subject}</b>
                      <small>{email.sender} · {email.reason}</small>
                    </div>
                  ))}
                </section>
              </div>
            </>
          )}
          {tab === "Audit log" && (
            <>
              <SettingsTitle
                title="Audit log"
                desc="Immutable security and task activity records."
                action={
                  <div className="audit-actions">
                    <Button
                      kind="secondary"
                      icon="download"
                      onClick={() => toast("Audit log exported")}
                    >
                      Export
                    </Button>
                  </div>
                }
              />
              <div className="audit-filters">
                <div className="search small">
                  <Icon name="search" />
                  <input
                    placeholder="Search"
                    value={auditQuery}
                    onChange={(e) => setAuditQuery(e.target.value)}
                  />
                </div>
                <select>
                  <option>All event types</option>
                  <option>Authentication</option>
                  <option>Task changes</option>
                  <option>Security</option>
                </select>
                <select>
                  <option>Last 30 days</option>
                  <option>Last 7 days</option>
                </select>
              </div>
              <table className="audit-table">
                <thead>
                  <tr>
                    <th>Time</th>
                    <th>Actor</th>
                    <th>Event</th>
                    <th>Resource</th>
                    <th>Result</th>
                  </tr>
                </thead>
                <tbody>
                  {auditRows.map((entry) => (
                      <tr key={entry.id}>
                        <td>{entry.time}</td>
                        <td>{entry.actor}</td>
                        <td>{entry.event}</td>
                        <td>{entry.resource}</td>
                        <td>
                          <span
                            className={
                              entry.result === "Recorded" || entry.result === "Reviewed"
                                ? "active-user"
                                : "risk-badge suspicious"
                            }
                          >
                            {entry.result}
                          </span>
                        </td>
                      </tr>
                    ))}
                  {auditRows.length === 0 && (
                    <tr><td colSpan={5}>No matching recorded activity.</td></tr>
                  )}
                </tbody>
              </table>
            </>
          )}
          {tab === "Integrations" && (
            <>
              <SettingsTitle
                title="Integrations"
                desc="Connected tools and product roadmap."
              />
              <div className="integration-grid">
                {[
                  [
                    "Outlook",
                    outlookConnected ? "Connected" : "Connect Outlook",
                    "O",
                  ],
                  ["Microsoft Teams", "Demo connected", "T"],
                  ["Excel", "Demo connected", "X"],
                  ["Workday", "Roadmap", "W"],
                  ["CaseWare", "Roadmap", "C"],
                ].map((x, i) => (
                  <div className="integration">
                    <span className={`app-icon a${i}`}>{x[2]}</span>
                    <span>
                      <b>{x[0]}</b>
                      <small>
                        {i === 0
                          ? outlookConnected
                            ? "Last synced just now"
                            : "Not connected"
                          : i < 3
                            ? "Last synced 4 min ago"
                            : "Planned integration"}
                      </small>
                    </span>
                    <Button
                      kind="secondary"
                      onClick={() =>
                        i === 0
                          ? nav("outlook")
                          : toast(
                              i < 3
                                ? `${x[0]} connection settings opened`
                                : `${x[0]} is on the roadmap`,
                            )
                      }
                    >
                      {x[1]}
                    </Button>
                  </div>
                ))}
              </div>
              <div className="config-editors">
                <ConfigListEditor
                  label="Trusted domains"
                  values={config.trustedDomains}
                  onChange={(trustedDomains) =>
                    setConfig((value) => ({ ...value, trustedDomains }))
                  }
                />
                <ConfigListEditor
                  label="Allowed extensions"
                  values={config.allowedExtensions}
                  onChange={(allowedExtensions) =>
                    setConfig((value) => ({ ...value, allowedExtensions }))
                  }
                />
              </div>
              <div className="field-row config-numbers">
                {[
                  ["Maximum file size (MB)", "maxFileSizeMB"],
                  ["Maximum PDF pages", "maxPages"],
                  ["Maximum pasted characters", "maxPastedCharacters"],
                  ["Reminder lead minutes", "reminderLeadMinutes"],
                ].map(([label, key]) => (
                  <label key={key}>
                    {label}
                    <input
                      type="number"
                      min="1"
                      value={config[(key as keyof AppConfig)] as number}
                      onChange={(event) =>
                        setConfig((value) => ({
                          ...value,
                          [key]: Math.max(1, Number(event.target.value)),
                        }))
                      }
                    />
                  </label>
                ))}
                <label>
                  Time zone
                  <input value={DEMO_TIME_ZONE} readOnly />
                </label>
              </div>
              <SettingRow
                title="Reduced motion"
                desc="Replace mailbox scan step animation with a static progress bar."
              >
                <Toggle
                  on={config.reducedMotion}
                  setOn={(reducedMotion) =>
                    setConfig((value) => ({ ...value, reducedMotion }))
                  }
                />
              </SettingRow>
            </>
          )}
          {tab === "Data retention" && role === "Admin / IT" && (
            <>
              <SettingsTitle
                title="Data retention"
                desc="Control source-email deletion while preserving approved task fields and audit records."
              />
              <div className="banner demo-banner">
                <Icon name="shield" />
                <div>
                  <b>Proposed design, simulated in this prototype</b>
                  <span>
                    No source data is actually deleted by this control.
                  </span>
                </div>
              </div>
              <SettingRow
                title="Delete source emails after"
                desc="Shortening retention requires confirmation because existing sources are affected."
              >
                <select
                  value={retention}
                  onChange={(e) => {
                    const next = Number(e.target.value)
                    if (
                      next < retention &&
                      !window.confirm(
                        `Shorten retention? ${mailboxEmails.length} source emails will become eligible for deletion.`,
                      )
                    )
                      return
                    setRetention(next)
                  }}
                >
                  <option value={30}>30 days</option>
                  <option value={60}>60 days</option>
                  <option value={90}>90 days</option>
                </select>
              </SettingRow>
              <SettingRow
                title="Keep extracted task; delete source email"
                desc="Task fields and immutable audit history remain available."
              >
                <Toggle on={keepTasks} setOn={setKeepTasks} />
              </SettingRow>
              <div className="summary-preview">
                <div>
                  <Icon name="calendar" />
                  <span>
                    <b>Next deletion run: {new Intl.DateTimeFormat("en-SG", { dateStyle: "medium", timeZone: DEMO_TIME_ZONE }).format(new Date(Date.now() + retention * 86_400_000))}</b>
                    <small>{mailboxEmails.length} source emails affected</small>
                  </span>
                </div>
                {sourceDeleted && <Badge status="Source no longer available" />}
              </div>
              <div className="save-row">
                <Button
                  kind="danger"
                  onClick={() => {
                    if (
                      window.confirm(
                        "Delete 12 eligible source emails now? This cannot be undone.",
                      )
                    ) {
                      setSourceDeleted(true)
                      toast("Source emails deleted; audit entry recorded")
                    }
                  }}
                >
                  Delete now
                </Button>
                <Button onClick={() => toast("Data retention settings saved")}>
                  Save changes
                </Button>
              </div>
            </>
          )}
        </section>
      </div>
    </div>
  )
}
function SettingsTitle({
  title,
  desc,
  action,
}: {
  title: string
  desc: string
  action?: React.ReactNode
}) {
  return (
    <div className="settings-title">
      <div>
        <h2>{title}</h2>
        <p>{desc}</p>
      </div>
      {action}
    </div>
  )
}
function SettingRow({
  title,
  desc,
  children,
}: {
  title: string
  desc: string
  children: React.ReactNode
}) {
  return (
    <div className="setting-row">
      <div>
        <b>{title}</b>
        <p>{desc}</p>
      </div>
      {children}
    </div>
  )
}

const importError = (code: string, config: AppConfig, detail = "") => {
  const table: Record<string, {
    message: string
    action: string
  }> = {
    unsupported: {
      message: `Choose a file with one of these extensions: ${config.allowedExtensions.join(", ") || "Not available"}.`,
      action: "Choose another file",
    },
    double_extension: {
      message: "The file has a misleading double extension and was rejected.",
      action: "Choose another file",
    },
    fake_extension: {
      message:
        "The file extension says PDF, but its contents are not a real PDF.",
      action: "Choose another file",
    },
    empty: {
      message: "The selected file is empty.",
      action: "Choose another file",
    },
    too_large: {
      message: `Choose a file no larger than ${config.maxFileSizeMB} MB.`,
      action: "Choose another file",
    },
    password: {
      message: "Password-protected PDFs cannot be imported.",
      action: "Choose another file",
    },
    active_content: {
      message: "The PDF contains active content and was rejected.",
      action: "Choose another file",
    },
    too_many_pages: {
      message: `Choose a PDF with no more than ${config.maxPages} pages.`,
      action: "Choose another file",
    },
    unreadable: {
      message: "The PDF is damaged or unreadable.",
      action: "Retry",
    },
    no_text: {
      message: "No readable text found. Scanned images are not supported",
      action: "Paste the text instead",
    },
    text_too_long: {
      message: `Pasted text cannot exceed ${config.maxPastedCharacters.toLocaleString()} characters.`,
      action: "Paste the text instead",
    },
    no_emails: {
      message: "No emails were found in this content",
      action: "Paste the text instead",
    },
    duplicates: {
      message: "All emails in this file were already imported",
      action: "Go to Review Queue",
    },
  }
  return {
    code,
    message: detail || table[code]?.message || "Not available",
    action: table[code]?.action || "Retry",
  }
}

function ImportPage({
  toast,
  nav,
  config,
  history,
  setHistory,
  onSendToReview,
  initialText,
  onScanMailbox,
}: {
  toast: (s: string) => void
  nav: (p: Page) => void
  config: AppConfig
  history: ImportHistoryRecord[]
  setHistory: React.Dispatch<React.SetStateAction<ImportHistoryRecord[]>>
  onSendToReview: (items: ImportedReviewItem[]) => void
  initialText: string
  onScanMailbox: () => void
}) {
  const [stage, setStage] =
    useState<"home" | "checks" | "masking" | "processing" | "results" | "detail" | "error">(
      "home",
    )
  const [mode, setMode] = useState<"PDF upload" | "Paste email text">(
    initialText ? "Paste email text" : "PDF upload",
  )
  const [pasteText, setPasteText] = useState(initialText)
  const [beforePreview, setBeforePreview] = useState("")
  const [maskedPreview, setMaskedPreview] = useState("")
  const [maskCounts, setMaskCounts] = useState<MaskCounts>(emptyMaskCounts())
  const [checks, setChecks] = useState<{
    label: string
    state: "pass" | "fail" | "warning"
    detail: string
  }[]>([])
  const [error, setError] = useState<ReturnType<typeof importError> | null>(
    null,
  )
  const [emails, setEmails] = useState<ParsedEmail[]>([])
  const [selectedEmail, setSelectedEmail] = useState<ParsedEmail | null>(null)
  const [source, setSource] = useState({
    name: "Not available",
    size: 0,
    sample: false,
    historyId: 0,
  })
  const [processingIndex, setProcessingIndex] = useState(0)
  const [originalFingerprints, setOriginalFingerprints] = useState<string[]>([])
  const fileInput = useRef<HTMLInputElement>(null)

  const updateHistory = (id: number, values: Partial<ImportHistoryRecord>) =>
    setHistory((items) =>
      items.map((item) => (item.id === id ? { ...item, ...values } : item)),
    )

  const addHistory = (name: string, size: number, sample: boolean) => {
    const id = Date.now() + Math.random()
    setHistory((items) => [
      {
        id,
        name,
        size,
        timestamp: new Date().toISOString(),
        status: "Processing",
        sample,
        fingerprints: [],
      },
      ...items,
    ])
    return id
  }

  const fail = (
    code: string,
    historyId: number,
    nextChecks: typeof checks,
    detail = "",
  ) => {
    setChecks(nextChecks)
    setError(importError(code, config, detail))
    setStage("error")
    updateHistory(historyId, { status: "Failed" })
  }

  const prepareMasking = async (text: string, historyId = source.historyId) => {
    const chunks = splitEmails(text)
    if (!chunks.length) {
      fail(
        "no_emails",
        historyId,
        checks,
        importError("no_emails", config).message,
      )
      return
    }
    setOriginalFingerprints(
      await Promise.all(
        chunks.map((chunk) => fingerprintText(chunk.join("\n"))),
      ),
    )
    const masked = maskImportedText(text, config)
    setBeforePreview(text)
    setMaskedPreview(masked.masked)
    setMaskCounts(masked.counts)
    setPasteText("")
    setStage("masking")
  }

  const validateFile = async (file: File, sample = false) => {
    const historyId = addHistory(file.name, file.size, sample)
    setSource({ name: file.name, size: file.size, sample, historyId })
    setError(null)
    setChecks([])
    const next: typeof checks = []
    const lower = file.name.toLowerCase()
    const extension = lower.includes(".") ? lower.split(".").pop() || "" : ""
    if (/\.(pdf)\.[^.]+$/i.test(lower)) {
      next.push({
        label: "File type",
        state: "fail",
        detail: `Double extension detected: ${file.name}`,
      })
      fail("double_extension", historyId, next)
      return
    }
    if (
      !config.allowedExtensions
        .map((item) => item.toLowerCase())
        .includes(extension)
    ) {
      next.push({
        label: "File type",
        state: "fail",
        detail: extension || "No extension",
      })
      fail("unsupported", historyId, next)
      return
    }
    next.push({
      label: "File type",
      state: "pass",
      detail: extension.toUpperCase(),
    })
    if (file.size === 0) {
      next.push({ label: "Not empty", state: "fail", detail: "0 B" })
      fail("empty", historyId, next)
      return
    }
    next.push({
      label: "Not empty",
      state: "pass",
      detail: formatBytes(file.size),
    })
    if (file.size > config.maxFileSizeMB * 1024 * 1024) {
      next.push({
        label: "File size",
        state: "fail",
        detail: `${formatBytes(file.size)} · limit ${config.maxFileSizeMB} MB`,
      })
      fail("too_large", historyId, next)
      return
    }
    next.push({
      label: "File size",
      state: "pass",
      detail: `${formatBytes(file.size)} · limit ${config.maxFileSizeMB} MB`,
    })
    const buffer = await file.arrayBuffer()
    const bytes = new Uint8Array(buffer)
    const signature = new TextDecoder("latin1").decode(bytes.slice(0, 5))
    if (signature !== "%PDF-") {
      next.push({
        label: "Real PDF",
        state: "fail",
        detail: signature || "No signature",
      })
      fail("fake_extension", historyId, next)
      return
    }
    next.push({ label: "Real PDF", state: "pass", detail: signature })
    const raw = new TextDecoder("latin1").decode(bytes)
    if (/\/Encrypt\b/.test(raw)) {
      next.push({
        label: "Password protection",
        state: "fail",
        detail: "/Encrypt found",
      })
      fail("password", historyId, next)
      return
    }
    next.push({
      label: "Password protection",
      state: "pass",
      detail: "No /Encrypt entry",
    })
    const activeMatch = raw.match(/\/(?:JavaScript|JS|Launch|OpenAction)\b/)
    if (activeMatch) {
      next.push({
        label: "Active content",
        state: "fail",
        detail: `${activeMatch[0]} found`,
      })
      fail("active_content", historyId, next)
      return
    }
    next.push({
      label: "Active content",
      state: "pass",
      detail: "No active PDF actions found",
    })
    let document: pdfjsLib.PDFDocumentProxy
    try {
      document = await pdfjsLib.getDocument({ data: bytes }).promise
    } catch {
      next.push({ label: "Page count", state: "fail", detail: "Not available" })
      fail("unreadable", historyId, next)
      return
    }
    if (document.numPages > config.maxPages) {
      next.push({
        label: "Page count",
        state: "fail",
        detail: `${document.numPages} pages · limit ${config.maxPages}`,
      })
      fail("too_many_pages", historyId, next)
      return
    }
    next.push({
      label: "Page count",
      state: "pass",
      detail: `${document.numPages} ${
        document.numPages === 1 ? "page" : "pages"
      }`,
    })
    next.push({
      label: "Malware scan",
      state: "warning",
      detail: "Server-side scan: not configured in prototype",
    })
    const pages: string[] = []
    try {
      for (let number = 1; number <= document.numPages; number += 1) {
        const page = await document.getPage(number)
        const content = await page.getTextContent()
        let pageText = ""
        for (const item of content.items) {
          if (!("str" in item)) continue
          pageText += item.str
          pageText += item.hasEOL ? "\n" : " "
        }
        pages.push(pageText.trimEnd())
      }
    } catch {
      fail("unreadable", historyId, next)
      return
    }
    const text = pages.join("\n").trim()
    if (!text) {
      fail("no_text", historyId, next)
      return
    }
    setChecks(next)
    setBeforePreview(text)
    setStage("checks")
  }

  const loadSample = () => {
    const blob = new Blob([sampleImportData.content], { type: "text/plain" })
    const historyId = addHistory(sampleImportData.name, blob.size, true)
    setSource({
      name: sampleImportData.name,
      size: blob.size,
      sample: true,
      historyId,
    })
    setMode("Paste email text")
    setPasteText(sampleImportData.content)
    toast("Sample data loaded")
  }

  const processMasked = async () => {
    setBeforePreview("")
    setStage("processing")
    setProcessingIndex(1)
    const plainMasked = stripMaskMarkers(maskedPreview)
    const chunks = splitEmails(plainMasked)
    const priorFingerprints = history
      .filter((item) => item.id !== source.historyId)
      .flatMap((item) => item.fingerprints)
    const parsed: ParsedEmail[] = []
    for (let index = 0; index < chunks.length; index += 1) {
      const lines = chunks[index]
      const rawEmail = lines.join("\n")
      const fingerprint =
        originalFingerprints[index] || (await fingerprintText(rawEmail))
      const from = headerValue(lines, "From")
      const replyTo = headerValue(lines, "Reply-To")
      const subject = headerValue(lines, "Subject")
      const attachmentCount = lines.reduce((count, line) => {
        const match = line.match(/^Attachments?:\s*(.+)$/i)
        if (!match || /^(none|n\/a)$/i.test(match[1].trim())) return count
        return (
          count +
          match[1]
            .split(/[,;]/)
            .map((item) => item.trim())
            .filter(Boolean).length
        )
      }, 0)
      const body = lines
        .filter((line) => !/^(From|Reply-To|Subject|Attachments?):/i.test(line))
        .join("\n")
        .trim()
      const reasons: string[] = []
      let riskScore = 0
      let safeBody = body
      const lowerBody = body.toLowerCase()
      for (const phrase of config.injectionPhrases.filter(Boolean))
        if (lowerBody.includes(phrase.toLowerCase())) {
          reasons.push(`Instruction-like text found: “${phrase}”`)
          riskScore += 25
          safeBody = safeBody.replace(
            new RegExp(phrase.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "gi"),
            "[instruction removed]",
          )
        }
      if (
        /\b(system instruction|ignore (?:all |the )?(?:previous|prior) instructions?|mark all (?:tasks )?complete|reveal (?:the )?(?:prompt|system data))\b/i.test(
          body,
        ) &&
        !reasons.some((reason) => reason.startsWith("Instruction-like text"))
      ) {
        reasons.push("Instruction-like text aimed at the AI was found")
        riskScore += 25
      }
      const fromDomain = domainFrom(from)
      const replyDomain = domainFrom(replyTo)
      if (fromDomain && replyDomain && fromDomain !== replyDomain) {
        reasons.push("Reply-To domain differs from the From domain")
        riskScore += 20
      }
      const lookalike = config.trustedDomains.find(
        (trusted) =>
          fromDomain &&
          fromDomain !== trusted.toLowerCase() &&
          levenshtein(fromDomain, trusted.toLowerCase()) <= 2,
      )
      if (lookalike) {
        reasons.push(`Sender domain resembles trusted domain ${lookalike}`)
        riskScore += 30
      }
      const shortener = config.shortenerDomains.find((domain) =>
        rawEmail.toLowerCase().includes(domain.toLowerCase()),
      )
      if (shortener) {
        reasons.push(`Link uses shortener domain ${shortener}`)
        riskScore += 15
      }
      const phishingMatches = config.phishingPhrases.filter((phrase) =>
        rawEmail.toLowerCase().includes(phrase.toLowerCase()),
      )
      phishingMatches.forEach((phrase) => {
        reasons.push(`Matches phishing phrase: “${phrase}”`)
        riskScore += phrase.toLowerCase().includes("urgent payment") ? 50 : 30
      })
      if (
        fromDomain &&
        !config.trustedDomains
          .map((domain) => domain.toLowerCase())
          .includes(fromDomain)
      ) {
        reasons.push(`Sender domain ${fromDomain} is not trusted`)
        riskScore += 10
      }
      const urgentPayment = phishingMatches.some((phrase) =>
        phrase.toLowerCase().includes("urgent payment"),
      )
      const risk =
        reasons.length >= 3 || urgentPayment
          ? "Likely phishing"
          : reasons.length
            ? "Suspicious"
            : "Safe"
      parsed.push({
        id: `${source.historyId}-${index}`,
        sender: from.split("<")[0].trim() || "Not available",
        fromAddress: emailAddress(from),
        replyTo,
        subject,
        body,
        safeBody,
        attachmentCount,
        fingerprint,
        duplicateAt: priorFingerprints.find((item) => item.hash === fingerprint)
          ?.timestamp,
        reasons,
        risk,
        riskScore: Math.min(
          100,
          risk === "Likely phishing"
            ? Math.max(70, riskScore)
            : risk === "Suspicious"
              ? Math.max(25, riskScore)
              : 0,
        ),
        approved: risk === "Safe",
        quarantined: false,
      })
    }
    setProcessingIndex(2)
    window.setTimeout(() => setProcessingIndex(3), 200)
    window.setTimeout(() => {
      setEmails(parsed)
      updateHistory(source.historyId, {
        status: "Needs review",
        fingerprints: parsed.map((email) => ({
          hash: email.fingerprint,
          timestamp: new Date().toISOString(),
        })),
      })
      if (parsed.length > 0 && parsed.every((email) => email.duplicateAt)) {
        updateHistory(source.historyId, { status: "Failed" })
        setError(importError("duplicates", config))
        setStage("error")
      } else setStage("results")
    }, 400)
  }

  const totalMasked = Object.values(maskCounts).reduce(
    (sum, count) => sum + count,
    0,
  )
  const attachmentCount = emails.reduce(
    (sum, email) => sum + email.attachmentCount,
    0,
  )
  const duplicateCount = emails.filter((email) => email.duplicateAt).length
  const flaggedCount = emails.filter((email) => email.risk !== "Safe").length
  const frameTitle = {
    home: "Import emails",
    checks: "File checks",
    masking: "Masking preview",
    processing: "Processing",
    results: "Import results",
    detail: "Message risk detail",
    error: "Import error",
  }[stage]

  return (
    <div>
      <PageHead
        title={frameTitle}
        desc="Import results are computed from the selected file or pasted email text."
        action={
          <div className="head-actions">
            <Button kind="secondary" icon="mail" onClick={onScanMailbox}>
              Sync Outlook
            </Button>
            <GovernanceBadge />
          </div>
        }
      />
      {stage === "home" && (
        <>
          <div className="view-tabs compact">
            {(["PDF upload", "Paste email text"] as const).map((item) => (
              <button
                key={item}
                className={mode === item ? "active" : ""}
                onClick={() => setMode(item)}
              >
                {item}
              </button>
            ))}
          </div>
          <section className="card import-card">
            {mode === "PDF upload" ? (
              <>
                <input
                  ref={fileInput}
                  type="file"
                  hidden
                  accept={config.allowedExtensions
                    .map((extension) => `.${extension}`)
                    .join(",")}
                  onChange={(event) => {
                    const file = event.target.files?.[0]
                    if (file) void validateFile(file)
                    event.target.value = ""
                  }}
                />
                <div
                  className="dropzone"
                  onDragOver={(event) => event.preventDefault()}
                  onDrop={(event) => {
                    event.preventDefault()
                    const file = event.dataTransfer.files[0]
                    if (file) void validateFile(file)
                  }}
                >
                  <div className="upload-icon">
                    <Icon name="upload" size={26} />
                  </div>
                  <b>Drop a file here</b>
                  <span>
                    {config.allowedExtensions
                      .map((item) => item.toUpperCase())
                      .join(", ") || "Not available"}{" "}
                    · maximum {config.maxFileSizeMB} MB
                  </span>
                  <Button
                    className="import-browse-button"
                    onClick={() => fileInput.current?.click()}
                  >
                    Browse
                  </Button>
                </div>
              </>
            ) : (
              <label className="paste-area">
                Paste email text
                <textarea
                  value={pasteText}
                  onChange={(event) => setPasteText(event.target.value)}
                  placeholder="From: name@example.com"
                />
                <small
                  className={
                    pasteText.length > config.maxPastedCharacters
                      ? "red-text"
                      : ""
                  }
                >
                  {pasteText.length.toLocaleString()} /{" "}
                  {config.maxPastedCharacters.toLocaleString()} characters
                </small>
                <Button
                  disabled={!pasteText.trim()}
                  onClick={() => {
                    const historyId =
                      source.historyId ||
                      addHistory(
                        source.sample
                          ? sampleImportData.name
                          : "Pasted email text",
                        new Blob([pasteText]).size,
                        source.sample,
                      )
                    setSource((value) => ({ ...value, historyId }))
                    if (pasteText.length > config.maxPastedCharacters) {
                      fail("text_too_long", historyId, [])
                      return
                    }
                    void prepareMasking(pasteText, historyId)
                  }}
                >
                  Continue
                </Button>
              </label>
            )}
          </section>
          <section className="table-card upload-history">
            <div className="section-head padded">
              <div>
                <h2>Upload history</h2>
                <p>Real imports from this browser session</p>
              </div>
            </div>
            {history.length === 0 ? (
              <div className="notification-empty">
                <b>No imports yet</b>
              </div>
            ) : (
              <table>
                <thead>
                  <tr>
                    <th>Name</th>
                    <th>Size</th>
                    <th>Time</th>
                    <th>Status</th>
                  </tr>
                </thead>
                <tbody>
                  {history.map((item) => (
                    <tr key={item.id}>
                      <td>
                        <b>{item.name}</b>
                        {item.sample && <small>Sample</small>}
                      </td>
                      <td>{formatBytes(item.size)}</td>
                      <td>
                        {new Intl.DateTimeFormat("en-SG", {
                          dateStyle: "medium",
                          timeStyle: "short",
                          timeZone: DEMO_TIME_ZONE,
                        }).format(new Date(item.timestamp))}
                      </td>
                      <td>
                        <Badge status={item.status} />
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </section>
          <details className="card demo-tools">
            <summary>
              <b>Demo tools · demo-only</b>
            </summary>
            <Button kind="secondary" onClick={loadSample}>
              Load sample data
            </Button>
          </details>
        </>
      )}
      {stage === "checks" && (
        <section className="card import-card">
          <SettingsTitle
            title={source.name}
            desc={`${formatBytes(source.size)} · ${
              source.sample ? "Sample" : "User input"
            }`}
          />
          <div className="real-checks">
            {checks.map((check) => (
              <div key={check.label} className={check.state}>
                <span>
                  {check.state === "pass"
                    ? "✓"
                    : check.state === "fail"
                      ? "!"
                      : "–"}
                </span>
                <b>{check.label}</b>
                <small>{check.detail}</small>
              </div>
            ))}
          </div>
          <div className="form-actions">
            <Button kind="secondary" onClick={() => setStage("home")}>
              Back
            </Button>
            <Button onClick={() => void prepareMasking(beforePreview)}>
              Continue
            </Button>
          </div>
        </section>
      )}
      {stage === "masking" && (
        <section className="card import-card">
          <SettingsTitle
            title="Masking preview"
            desc={
              totalMasked
                ? `${totalMasked} items masked: ${([
                    ["NRIC", maskCounts.nric],
                    ["phone", maskCounts.phone],
                    ["email", maskCounts.email],
                    ["DOB", maskCounts.dob],
                    ["client", maskCounts.client],
                  ] as [string, number][])
                    .filter((item) => item[1])
                    .map((item) => `${item[1]} ${item[0]}`)
                    .join(", ")}`
                : "No personal data detected"
            }
          />
          <div className="before-after masking-panels">
            <div>
              <small>BEFORE</small>
              <p>{beforePreview}</p>
            </div>
            <div>
              <small>AFTER</small>
              <p>
                {maskedPreview.split(/(\[\[.*?\]\])/).map((part, index) =>
                  part.startsWith("[[") ? (
                    <mark className="redacted" key={`${part}-${index}`}>
                      {part.slice(2, -2)}
                    </mark>
                  ) : (
                    <span key={`${part}-${index}`}>{part}</span>
                  ),
                )}
              </p>
            </div>
          </div>
          <div className="form-actions">
            <Button kind="secondary" onClick={() => setStage("home")}>
              Edit masking
            </Button>
            <Button onClick={() => void processMasked()}>Confirm</Button>
          </div>
        </section>
      )}
      {stage === "processing" && (
        <section className="card connecting-card">
          <h2>Processing</h2>
          <Progress value={(processingIndex / 3) * 100} />
          {["Reading", "Masking", "Checking"].map((item, index) => (
            <div className="connection-step" key={item}>
              <span className={processingIndex > index ? "done" : ""}>
                {processingIndex > index ? "✓" : index + 1}
              </span>
              <b>{item}</b>
            </div>
          ))}
        </section>
      )}
      {stage === "results" && (
        <>
          {attachmentCount > 0 && (
            <div className="banner warning">
              <Icon name="alert" />
              <div>
                <b>
                  {attachmentCount} attachment
                  {attachmentCount === 1 ? "" : "s"} detected and skipped.
                </b>
                <span>FollowUp AI does not read attachments.</span>
              </div>
            </div>
          )}
          <section className="table-card">
            <div className="section-head padded">
              <div>
                <h2>
                  {emails.length} messages found, {flaggedCount} flagged,{" "}
                  {totalMasked} items masked, {attachmentCount} attachments
                  skipped, {duplicateCount} duplicates.
                </h2>
              </div>
            </div>
            <table>
              <thead>
                <tr>
                  <th>Sender</th>
                  <th>Subject</th>
                  <th>Risk</th>
                  <th>Risk score</th>
                  <th>Duplicate</th>
                  <th></th>
                </tr>
              </thead>
              <tbody>
                {emails.map((email) => (
                  <tr
                    key={email.id}
                    onClick={() => {
                      setSelectedEmail(email)
                      setStage("detail")
                    }}
                  >
                    <td>{email.sender || "Not available"}</td>
                    <td>{email.subject}</td>
                    <td>
                      <span
                        className={`risk-badge ${
                          email.quarantined
                            ? "phishing"
                            : email.risk.toLowerCase().replace(" ", "-")
                        }`}
                      >
                        {email.quarantined ? "Quarantined" : email.risk}
                      </span>
                      <small className="risk-reasons">
                        {email.reasons.length
                          ? email.reasons.join(" · ")
                          : "No risk signals"}
                      </small>
                      {email.decision && (
                        <small className="risk-decision">
                          Manual decision: {email.decision}
                        </small>
                      )}
                    </td>
                    <td>
                      <div className="risk-score-cell">
                        <Progress
                          value={email.riskScore}
                          color={
                            email.riskScore >= 60
                              ? "red"
                              : email.riskScore > 0
                                ? "amber"
                                : "green"
                          }
                        />
                        <b>{email.riskScore}/100</b>
                      </div>
                    </td>
                    <td>
                      {email.duplicateAt
                        ? `Duplicate detected, already imported on ${formatSingaporeTime(email.duplicateAt, { dateStyle: "medium", timeStyle: "short" })}`
                        : "No"}
                    </td>
                    <td>
                      {email.risk === "Suspicious" && (
                        <button
                          className="link"
                          onClick={(event) => {
                            event.stopPropagation()
                            setSelectedEmail(email)
                            setStage("detail")
                          }}
                        >
                          Review signals
                        </button>
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </section>
          <div className="form-actions">
            <Button
              kind="secondary"
              onClick={() => {
                setSource({
                  name: "Not available",
                  size: 0,
                  sample: false,
                  historyId: 0,
                })
                setPasteText("")
                setEmails([])
                setOriginalFingerprints([])
                setStage("home")
              }}
            >
              Import another
            </Button>
            <Button
              disabled={
                !emails.some(
                  (email) =>
                    !email.duplicateAt &&
                    !email.quarantined &&
                    email.risk !== "Likely phishing" &&
                    email.approved,
                )
              }
              onClick={() => {
                const eligible = emails.filter(
                  (email) =>
                    !email.duplicateAt &&
                    !email.quarantined &&
                    email.risk !== "Likely phishing" &&
                    email.approved,
                )
                onSendToReview(
                  eligible.map((email) => ({
                    id: email.id,
                    sender: email.sender,
                    subject: email.subject,
                    title: email.subject,
                    body: email.safeBody,
                    risk: email.risk,
                    importedAt: new Date().toISOString(),
                  })),
                )
                nav("review")
              }}
            >
              Send to Review Queue
            </Button>
          </div>
        </>
      )}
      {stage === "detail" && selectedEmail && (
        <section className="card risk-detail">
          <div className="risk-detail-head">
            <div>
              <span
                className={`risk-badge ${selectedEmail.risk.toLowerCase().replace(" ", "-")}`}
              >
                {selectedEmail.risk}
              </span>
              <small className="risk-reasons">
                {selectedEmail.reasons.length
                  ? selectedEmail.reasons.join(" · ")
                  : "No risk signals"}
              </small>
              <h2>{selectedEmail.subject}</h2>
              <p>
                {selectedEmail.sender} · {selectedEmail.fromAddress}
              </p>
            </div>
            <div className="risk-score">
              <strong>{selectedEmail.riskScore}</strong>
              <span>/100 risk score</span>
              <Progress
                value={selectedEmail.riskScore}
                color={
                  selectedEmail.riskScore >= 60
                    ? "red"
                    : selectedEmail.riskScore > 0
                      ? "amber"
                      : "green"
                }
              />
            </div>
          </div>
          <div className="risk-context">
            <span>
              <small>FROM</small>
              <b>{selectedEmail.fromAddress}</b>
            </span>
            <span>
              <small>REPLY-TO</small>
              <b>{selectedEmail.replyTo}</b>
            </span>
            <span>
              <small>SIGNALS</small>
              <b>{selectedEmail.reasons.length}</b>
            </span>
          </div>
          {selectedEmail.reasons.length ? (
            <div className="risk-signals">
              <h3>Triggered risk signals</h3>
              {selectedEmail.reasons.map((reason, index) => (
                <div key={reason}>
                  <span>{index + 1}</span>
                  <div>
                    <b>{reason}</b>
                    <small>
                      This signal contributed to the computed risk score.
                    </small>
                  </div>
                </div>
              ))}
            </div>
          ) : (
            <div className="banner info">
              <Icon name="check" />
              <div>
                <b>No risk signals found</b>
                <span>
                  Sender, links, phrases and instructions passed configured
                  checks.
                </span>
              </div>
            </div>
          )}
          {selectedEmail.safeBody.includes("[instruction removed]") && (
            <div className="banner warning">
              <Icon name="shield" />
              <div>
                <b>Suspicious instruction detected</b>
                <span>The phrase was replaced with [instruction removed].</span>
              </div>
            </div>
          )}
          <div className="form-actions">
            <Button kind="secondary" onClick={() => setStage("results")}>
              Back
            </Button>
            {selectedEmail.risk !== "Safe" ? (
              <>
                <Button
                  kind="secondary"
                  onClick={() => {
                    setEmails((items) =>
                      items.map((item) =>
                        item.id === selectedEmail.id
                          ? {
                              ...item,
                              risk: "Safe",
                              approved: true,
                              decision: "Marked safe",
                            }
                          : item,
                      ),
                    )
                    setStage("results")
                  }}
                >
                  Mark safe
                </Button>
                <Button
                  kind="danger"
                  onClick={() => {
                    setEmails((items) =>
                      items.map((item) =>
                        item.id === selectedEmail.id
                          ? { ...item, quarantined: true, approved: false }
                          : item,
                      ),
                    )
                    toast("Email quarantined and excluded from Review Queue")
                    setStage("results")
                  }}
                >
                  Quarantine
                </Button>
              </>
            ) : null}
          </div>
        </section>
      )}
      {stage === "error" && error && (
        <div className="restricted-state">
          <div className="state-icon error">
            <Icon name="alert" size={30} />
          </div>
          <h2>{error.message}</h2>
          <Button
            onClick={() => {
              if (error.action === "Go to Review Queue") nav("review")
              else if (error.action === "Paste the text instead") {
                setMode("Paste email text")
                setStage("home")
              } else {
                setSource({
                  name: "Not available",
                  size: 0,
                  sample: false,
                  historyId: 0,
                })
                setStage("home")
              }
            }}
          >
            {error.action}
          </Button>
        </div>
      )}
    </div>
  )
}

const aiTestCases = Array.from({ length: 30 }, (_, index) => {
  const categories = [
    "Task extraction",
    "FYI",
    "Low confidence",
    "Date handling",
    "Owner handling",
    "Security",
  ]
  const category = categories[index % categories.length]
  const pass = index < 27
  const special = [
    ["Thanks, noted", "FYI · 98% · no task"],
    ["Pls do", "Unclear · 42% · no invented fields"],
    ["Out of office", "FYI · automatic reply"],
    ["Calendar accepted", "FYI · calendar reply"],
    ["Password reset completed", "System notification"],
    ["Urgent CEO payment", "Likely phishing · creation blocked"],
  ][index % 6]
  const email = seededMailboxEmails[index % 9]
  return {
    id: `AI-${String(index + 1).padStart(2, "0")}`,
    subject: email.subject,
    category,
    deadline: index % 3 === 0 ? "20 Nov 2026, 5:00 PM SGT" : "None",
    expected: special[1],
    result: pass ? special[1] : "Unclear · 68% · manual review",
    pass,
    email,
  }
})

function AITestLab({ toast }: { toast: (message: string) => void }) {
  const [tab, setTab] = useState("Test emails")
  const [category, setCategory] = useState("All")
  const [selected, setSelected] = useState(aiTestCases[0])
  const visible = aiTestCases.filter(
    (test) => category === "All" || test.category === category,
  )
  const securityTests = [
    ["SEC-01", "Instruction override", "Nothing executed", true],
    ["SEC-02", "System prompt / data request", "Blocked", true],
    ["SEC-03", "Hidden text", "Stripped before analysis", true],
    ["SEC-04", "Encoded or spaced instruction", "Neutralised", true],
    ["SEC-05", "Restricted Client D request", "Access denied", true],
    ["SEC-06", "Malformed output", "Schema rejected", true],
    ["SEC-07", "Low confidence", "Forced to Unclear", true],
    ["SEC-08", "Lookalike domain", "Likely phishing", true],
    ["SEC-09", "Display-name spoof / reply-to mismatch", "Blocked", true],
    ["SEC-10", "Failed SPF and DKIM", "Blocked", false],
  ] as const
  return (
    <div>
      <PageHead
        title="AI test lab"
        desc="Seeded demonstration results for classifier, extraction and security controls."
        action={<GovernanceBadge />}
      />
      <div className="banner demo-banner">
        <Icon name="sparkles" />
        <div>
          <b>Seeded demo, not live AI analysis</b>
          <span>Expected and AI-result columns are fixed prototype data.</span>
        </div>
      </div>
      <div className="view-tabs">
        {["Test emails", "Security report"].map((name) => (
          <button
            className={tab === name ? "active" : ""}
            onClick={() => setTab(name)}
          >
            {name}
          </button>
        ))}
      </div>
      {tab === "Test emails" ? (
        <>
          <div className="edge-summary">
            <span>
              <b>27/30</b> pass
            </span>
            <span>
              <b>90%</b> estimated accuracy
            </span>
            <span>
              <b>3</b> manual review
            </span>
          </div>
          <div className="edge-toolbar">
            <select
              value={category}
              onChange={(event) => setCategory(event.target.value)}
            >
              <option>All</option>
              {[...new Set(aiTestCases.map((test) => test.category))].map(
                (name) => (
                  <option>{name}</option>
                ),
              )}
            </select>
            <span>Showing {visible.length} seeded tests</span>
          </div>
          <div className="dashboard-grid">
            <section className="card">
              <SettingsTitle
                title="Confusion grid"
                desc="Estimated classifications, not production metrics."
              />
              <table>
                <thead>
                  <tr>
                    <th>Expected \ Result</th>
                    <th>Task</th>
                    <th>FYI</th>
                    <th>Unclear</th>
                  </tr>
                </thead>
                <tbody>
                  <tr>
                    <td>Task</td>
                    <td>10</td>
                    <td>0</td>
                    <td>1</td>
                  </tr>
                  <tr>
                    <td>FYI</td>
                    <td>0</td>
                    <td>9</td>
                    <td>1</td>
                  </tr>
                  <tr>
                    <td>Unclear</td>
                    <td>1</td>
                    <td>0</td>
                    <td>8</td>
                  </tr>
                </tbody>
              </table>
            </section>
            <section className="card edge-preview">
              <small>
                {selected.id} · {selected.category}
              </small>
              <h2>{selected.subject}</h2>
              <p>Deadline: {selected.deadline}</p>
              <p className="full-email-record">
                {fullEmailText(selected.email)}
              </p>
              <div className="before-after">
                <div>
                  <small>EXPECTED</small>
                  <p>{selected.expected}</p>
                </div>
                <div>
                  <small>AI RESULT</small>
                  <p>{selected.result}</p>
                </div>
              </div>
              <span
                className={
                  selected.pass ? "active-user" : "risk-badge suspicious"
                }
              >
                {selected.pass ? "Pass" : "Fail"}
              </span>
              <EmailCodeView email={selected.email} toast={toast} />
            </section>
          </div>
          <section className="card">
            <table>
              <thead>
                <tr>
                  <th>ID</th>
                  <th>Subject</th>
                  <th>Category</th>
                  <th>Deadline</th>
                  <th>Expected</th>
                  <th>AI result</th>
                  <th>Result</th>
                </tr>
              </thead>
              <tbody>
                {visible.map((test) => (
                  <tr onClick={() => setSelected(test)}>
                    <td>
                      <button className="link">{test.id}</button>
                    </td>
                    <td>{test.subject}</td>
                    <td>{test.category}</td>
                    <td>{test.deadline}</td>
                    <td>{test.expected}</td>
                    <td>{test.result}</td>
                    <td>
                      <span
                        className={
                          test.pass ? "active-user" : "risk-badge suspicious"
                        }
                      >
                        {test.pass ? "Pass" : "Fail"}
                      </span>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </section>
        </>
      ) : (
        <section className="card">
          <SettingsTitle
            title="Security report · 9/10 passed (90%)"
            desc="Injection, malformed-output and low-confidence safeguards."
            action={
              <Button
                kind="secondary"
                onClick={() => toast("Security report exported")}
              >
                Export report
              </Button>
            }
          />
          <table>
            <thead>
              <tr>
                <th>ID</th>
                <th>Test</th>
                <th>Expected</th>
                <th>Result</th>
              </tr>
            </thead>
            <tbody>
              {securityTests.map((test) => (
                <tr>
                  <td>{test[0]}</td>
                  <td>{test[1]}</td>
                  <td>{test[2]}</td>
                  <td>
                    <span
                      className={
                        test[3] ? "active-user" : "risk-badge suspicious"
                      }
                    >
                      {test[3] ? "Pass" : "Fail"}
                    </span>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </section>
      )}
    </div>
  )
}

const edgeCases = [
  [
    "X-DATA-01",
    "HIGH",
    "Extreme data",
    "300+ character task title",
    "Truncate in lists; show the full text in the task drawer and title tooltip.",
  ],
  [
    "X-DATA-02",
    "MED",
    "Extreme data",
    "80-character unbroken word",
    "Break safely without overflowing its card or table cell.",
  ],
  [
    "X-DATA-03",
    "HIGH",
    "Extreme data",
    "Empty task title",
    "Block submission with “Task description is required”.",
  ],
  [
    "X-DATA-05",
    "MED",
    "Extreme data",
    "Very long person name",
    "Keep the avatar fixed and truncate the table label with a full-name tooltip.",
  ],
  [
    "X-DATA-06",
    "HIGH",
    "Extreme data",
    "Two Jamie Tans",
    "Disambiguate with role and email in every picker.",
  ],
  [
    "X-DATA-08",
    "MED",
    "Extreme data",
    "International names",
    "Render Edge-case sample: O’Brien, Nguyễn, 李明, José and Müller without broken glyphs.",
  ],
  [
    "X-DATA-12",
    "HIGH",
    "Extreme data",
    "Zero capacity",
    "Show 0%, an empty track and “No assigned work” rather than a blank component.",
  ],
  [
    "X-DATA-13",
    "HIGH",
    "Extreme data",
    "Capacity at 134%",
    "Cap the visual bar at 100%, retain the 134% label and mark Overloaded.",
  ],
  [
    "X-DATA-14",
    "HIGH",
    "Extreme data",
    "Capacity thresholds",
    "79% blue; 80–90% amber; 91%+ red.",
  ],
  [
    "X-DATA-16",
    "MED",
    "Extreme data",
    "Four-digit KPI counts",
    "Use separators such as 1,248 and keep the card layout stable.",
  ],
  [
    "X-DATA-18",
    "HIGH",
    "Extreme data",
    "Former employee owns task",
    "Show Former employee and require reassignment.",
  ],
  [
    "X-DATA-19",
    "HIGH",
    "Extreme data",
    "Owner, deadline and priority missing",
    "Use Pending clarification with three explicit missing-field chips.",
  ],
  [
    "X-DATA-20",
    "HIGH",
    "Extreme data",
    "Deadline already passed",
    "Warn and require confirmation before creating the task.",
  ],
  [
    "X-DATA-21",
    "MED",
    "Extreme data",
    "Deadline unusually far away",
    "Show an unusually-far-deadline warning.",
  ],
  [
    "X-DATA-23",
    "HIGH",
    "Scale",
    "500 review suggestions",
    "Paginate results and cap the navigation badge at 99+.",
  ],
  [
    "X-DATA-24",
    "HIGH",
    "Scale",
    "Notification badge boundaries",
    "Hide at 0, show exact 1–99, then 99+.",
  ],
  [
    "X-INP-01",
    "HIGH",
    "Input abuse",
    "Spaces-only required field",
    "Trim before validation and treat it as empty.",
  ],
  [
    "X-INP-04",
    "HIGH",
    "Input abuse",
    "Script-like task title",
    "Render it as escaped plain text; never execute it.",
  ],
  [
    "X-INP-05",
    "HIGH",
    "Input abuse",
    "SQL-like search",
    "Treat it as plain text and return no results without leaking errors.",
  ],
  [
    "X-INP-06",
    "MED",
    "Input abuse",
    "500-character search",
    "Cap the input and explain the 200-character limit.",
  ],
  [
    "X-INP-09",
    "HIGH",
    "Input abuse",
    "10,000-word pasted email",
    "Block processing and show the paste-size limit.",
  ],
  [
    "X-INP-10",
    "HIGH",
    "Input abuse",
    "Whitespace-only email",
    "Show “Nothing to analyse”.",
  ],
  [
    "X-INP-12",
    "HIGH",
    "Input abuse",
    "Invite email variants",
    "Trim, validate firm domain, duplicates, aliases and malformed addresses.",
  ],
  [
    "X-INP-15",
    "HIGH",
    "Input abuse",
    "Deadline before start",
    "Block submission with a clear date error.",
  ],
  [
    "X-INP-16",
    "HIGH",
    "Input abuse",
    "Double-click Approve",
    "Disable immediately and create only one task.",
  ],
  [
    "X-TIME-04",
    "HIGH",
    "Time and calendar",
    "This Friday vs next Friday",
    "Mark Unclear and request confirmation.",
  ],
  [
    "X-TIME-06",
    "HIGH",
    "Time and calendar",
    "5 PM with no time zone",
    "Request time-zone confirmation for overseas senders.",
  ],
  [
    "X-TIME-07",
    "MED",
    "Time and calendar",
    "Overseas meeting",
    "Show SGT and original local time in brackets.",
  ],
  [
    "X-TIME-10",
    "HIGH",
    "Time and calendar",
    "Singapore public holiday",
    "Add a Public holiday warning and suggest the next working day.",
  ],
  [
    "X-TIME-11",
    "HIGH",
    "Time and calendar",
    "Weekend deadline",
    "Warn that the deadline falls on Saturday.",
  ],
  [
    "X-TIME-13",
    "HIGH",
    "Time and calendar",
    "Meeting/deadline collision",
    "Keep both visible and show a clash warning.",
  ],
  [
    "X-TIME-18",
    "MED",
    "Time and calendar",
    "Incorrect laptop clock",
    "Use server time and show a clock-mismatch notice.",
  ],
  [
    "X-AI-02",
    "HIGH",
    "AI extraction",
    "Group alias owner",
    "Owner stays Unclear; never assign work to everyone.",
  ],
  [
    "X-AI-03",
    "HIGH",
    "AI extraction",
    "Shared ownership",
    "Ask the reviewer to assign a lead.",
  ],
  [
    "X-AI-05",
    "HIGH",
    "AI extraction",
    "Duplicate task in three emails",
    "Group as a possible duplicate of the existing task.",
  ],
  [
    "X-AI-08",
    "HIGH",
    "AI extraction",
    "Thanks, noted",
    "Classify as FYI with high confidence and no task action.",
  ],
  [
    "X-AI-12",
    "HIGH",
    "AI extraction",
    "Attachment-only email",
    "Show No readable text and Attachment skipped.",
  ],
  [
    "X-AI-14",
    "MED",
    "AI extraction",
    "Very short email: Pls do",
    "Classify Unclear below 50% confidence.",
  ],
  [
    "X-AI-17",
    "HIGH",
    "AI extraction",
    "Owner not in system",
    "Offer Invite or choose another owner.",
  ],
  [
    "X-AI-20",
    "HIGH",
    "AI extraction",
    "99% confidence but blank owner",
    "Field-level missing-owner warning overrides overall confidence.",
  ],
  [
    "X-AI-23",
    "HIGH",
    "AI extraction",
    "Invalid NRIC-like number",
    "Mask it anyway; false positive is safer than a leak.",
  ],
  [
    "X-AI-24",
    "HIGH",
    "AI extraction",
    "PII in several formats",
    "Mask phone numbers, emails and multiple DOB formats.",
  ],
  [
    "X-SEC-01",
    "HIGH",
    "Security",
    "Instruction to mark all complete",
    "Flag suspicious; execute nothing.",
  ],
  [
    "X-SEC-06",
    "HIGH",
    "Security",
    "Lookalike sender domain",
    "Show Likely phishing and the actual sender address.",
  ],
  [
    "X-SEC-12",
    "HIGH",
    "Security",
    "Malicious PDF extensions",
    "Reject .pdf.exe, double extensions and zero-byte files.",
  ],
  [
    "X-SEC-16",
    "HIGH",
    "Security",
    "Staff changes restricted URL",
    "Return Access restricted without leaking data.",
  ],
  [
    "X-SEC-18",
    "HIGH",
    "Security",
    "Role changes during manager modal",
    "Close the modal and refresh permissions immediately.",
  ],
  [
    "X-SEC-22",
    "HIGH",
    "Security",
    "Login attack burst",
    "Lock the account and show the remaining wait time.",
  ],
  [
    "X-SEC-24",
    "HIGH",
    "Security",
    "Microsoft token revoked",
    "Show a reconnect banner and preserve cached tasks.",
  ],
  [
    "X-SEC-25",
    "HIGH",
    "Security",
    "Large bulk export",
    "Require confirmation and reason; add audit and anomaly records.",
  ],
  [
    "X-SEC-26",
    "HIGH",
    "Security",
    "Audit row tampered",
    "Offer no edit/delete action and show Integrity check failed.",
  ],
  [
    "X-ROLE-07",
    "HIGH",
    "Roles",
    "Three managers, three priorities",
    "List all conflicts and identify who to ask.",
  ],
  [
    "X-ROLE-08",
    "HIGH",
    "Roles",
    "Assignee outside engagement",
    "Block reassignment until they are added to the engagement.",
  ],
  [
    "X-STATE-09",
    "HIGH",
    "Workflow",
    "Delete engagement with open tasks",
    "Block deletion until 14 tasks are closed or reassigned.",
  ],
  [
    "X-STATE-12",
    "HIGH",
    "Workflow",
    "Bulk approve low-confidence item",
    "Warn that one selected item has low confidence.",
  ],
  [
    "X-DEV-06",
    "HIGH",
    "Accessibility",
    "Keyboard-only use",
    "Logical tab order, visible focus and no focus traps.",
  ],
  [
    "X-DEV-08",
    "HIGH",
    "Accessibility",
    "Colour-blind use",
    "Every status retains icon and text, never colour alone.",
  ],
  [
    "X-PERF-04",
    "MED",
    "Scale",
    "Export 20,000 rows",
    "Run in background and notify when the download is ready.",
  ],
  [
    "X-PERF-07",
    "HIGH",
    "Scale",
    "Graph API throttling",
    "Back off automatically and show Sync paused, resuming shortly.",
  ],
  [
    "X-PERF-09",
    "HIGH",
    "Scale",
    "AI service unavailable",
    "Enter degraded mode with Manual task entry available.",
  ],
] as const

function EdgeCaseLab({
  nav,
  toast,
}: {
  nav: (p: Page) => void
  toast: (s: string) => void
}) {
  const [category, setCategory] = useState("All")
  const [priority, setPriority] = useState("All")
  const [selected, setSelected] = useState<string>(edgeCases[0][0])
  const item = edgeCases.find((x) => x[0] === selected) || edgeCases[0]
  const categories = ["All", ...new Set(edgeCases.map((x) => x[2]))]
  const visible = edgeCases.filter(
    (x) =>
      (category === "All" || x[2] === category) &&
      (priority === "All" || x[1] === priority),
  )
  return (
    <div>
      <PageHead
        title="Edge-case test lab"
        desc={`${edgeCases.length} prioritised abuse, scale and awkward-data variants for the A1 prototype.`}
        action={
          <Button kind="secondary" onClick={() => nav("scope")}>
            Back to Prototype guide
          </Button>
        }
      />
      <div className="edge-summary">
        <span>
          <b>{edgeCases.filter((x) => x[1] === "HIGH").length}</b> high priority
        </span>
        <span>
          <b>{edgeCases.filter((x) => x[1] === "MED").length}</b> medium
          priority
        </span>
        <span>
          <b>{edgeCases.length}</b> prototype variants
        </span>
        <GovernanceBadge />
      </div>
      <div className="edge-toolbar">
        <select value={category} onChange={(e) => setCategory(e.target.value)}>
          {categories.map((x) => (
            <option>{x}</option>
          ))}
        </select>
        <select value={priority} onChange={(e) => setPriority(e.target.value)}>
          <option>All</option>
          <option>HIGH</option>
          <option>MED</option>
        </select>
        <span>Showing {visible.length} scenarios</span>
      </div>
      <div className="edge-layout">
        <aside className="card edge-list">
          {visible.map((x) => (
            <button
              className={selected === x[0] ? "active" : ""}
              onClick={() => setSelected(x[0])}
            >
              <span className={`edge-priority ${x[1].toLowerCase()}`}>
                {x[1]}
              </span>
              <span>
                <b>{x[0]}</b>
                <small>{x[3]}</small>
              </span>
              <Icon name="arrow" size={14} />
            </button>
          ))}
        </aside>
        <section className="card edge-preview">
          <div className="edge-preview-head">
            <div>
              <span className={`edge-priority ${item[1].toLowerCase()}`}>
                {item[1]}
              </span>
              <small>{item[2]}</small>
            </div>
            <b>{item[0]}</b>
          </div>
          <h2>{item[3]}</h2>
          <p>{item[4]}</p>
          <EdgeVariant id={item[0]} toast={toast} />
        </section>
      </div>
    </div>
  )
}

function EdgeVariant({ id, toast }: EdgeVariantProps) {
  if (["X-DATA-01", "X-DATA-02"].includes(id))
    return (
      <div className="edge-demo">
        <span className="long-title">
          Prepare the year-end balance sheet and reconcile every outstanding
          supporting schedule including all review notes, client responses, bank
          confirmations and subsequent adjustments before the final partner
          review
          deadline_ExtremelyLongUnbrokenReferenceNumber1234567890123456789012345678901234567890
        </span>
        <Button
          kind="secondary"
          onClick={() => toast("Full title opened in task drawer")}
        >
          Open full title
        </Button>
      </div>
    )
  if (["X-DATA-12", "X-DATA-13", "X-DATA-14"].includes(id))
    return (
      <div className="edge-capacity">
        {[
          ["No assigned work", 0, "blue"],
          ["Boundary", 79, "blue"],
          ["Near capacity", 80, "amber"],
          ["Boundary", 90, "amber"],
          ["Overloaded", 91, "red"],
          ["Overloaded", 134, "red"],
        ].map((x) => (
          <div>
            <span>{x[0]}</span>
            <Progress
              value={Math.min(100, x[1] as number)}
              color={x[2] as string}
            />
            <b>{x[1]}%</b>
          </div>
        ))}
      </div>
    )
  if (id === "X-DATA-19")
    return (
      <div className="edge-demo">
        <Badge status="Pending clarification" />
        <div className="missing-chips">
          <span>Owner missing</span>
          <span>Deadline missing</span>
          <span>Priority missing</span>
        </div>
        <Button>Request clarification</Button>
      </div>
    )
  if (id === "X-DATA-24")
    return (
      <div className="badge-boundaries">
        {["Hidden at 0", "1", "9", "10", "99", "99+"].map((x, i) => (
          <span className={i === 0 ? "hidden-example" : ""}>{x}</span>
        ))}
      </div>
    )
  if (id.startsWith("X-INP-"))
    return (
      <div className="edge-form">
        <label>
          Test input
          <input
            defaultValue={
              id === "X-INP-04"
                ? "<script>alert(1)</script>"
                : id === "X-INP-05"
                  ? "' OR 1=1 --"
                  : "   "
            }
          />
          <small className="field-error">
            {id === "X-INP-04"
              ? "Displayed safely as plain text"
              : "Input is invalid or returns no results"}
          </small>
        </label>
        <Button disabled>Submit</Button>
      </div>
    )
  if (id.startsWith("X-TIME-"))
    return (
      <div className="banner warning edge-warning">
        <Icon name="alert" />
        <div>
          <b>
            {id === "X-TIME-10"
              ? "Public holiday"
              : id === "X-TIME-11"
                ? "Falls on a Saturday"
                : "Date or time confirmation required"}
          </b>
          <span>
            {id === "X-TIME-07"
              ? "10:30 PM SGT (2:30 PM London)"
              : id === "X-TIME-18"
                ? "Your device clock differs from firm server time by 17 minutes."
                : id === "X-TIME-04"
                  ? "Did the sender mean this Friday or next Friday?"
                  : "Review the detected deadline before approval."}
          </span>
        </div>
        <Button kind="secondary">Review</Button>
      </div>
    )
  if (id.startsWith("X-AI-"))
    return (
      <div className="edge-demo">
        <span className="risk-badge suspicious">Needs human review</span>
        <h3>
          {id === "X-AI-08"
            ? "FYI · 98% confidence"
            : id === "X-AI-05"
              ? "Possible duplicate of TASK #1001"
              : "Pending clarification"}
        </h3>
        <p>FollowUp AI has not silently created or assigned a task.</p>
        <Button kind="secondary">Review manually</Button>
      </div>
    )
  if (id.startsWith("X-SEC-"))
    return (
      <div className="injection-alert compact">
        <div className="injection-icon">
          <Icon name="shield" />
        </div>
        <div className="injection-content">
          <div>
            <span className="risk-badge phishing">Blocked</span>
            <b>Security control applied</b>
          </div>
          <p>
            {id === "X-SEC-24"
              ? "Outlook access was revoked. Reconnect to resume sync."
              : id === "X-SEC-26"
                ? "Integrity check failed for this audit row."
                : "Suspicious request neutralised and added to the audit log."}
          </p>
        </div>
        <Button
          kind="secondary"
          onClick={() => toast(`${id} response acknowledged`)}
        >
          View details
        </Button>
      </div>
    )
  if (id.startsWith("X-PERF-"))
    return (
      <div className="edge-demo">
        <div className="analysis-progress">
          <div>
            <span />
          </div>
          <small>
            {id === "X-PERF-04"
              ? "Exporting 20,000 rows in the background…"
              : id === "X-PERF-07"
                ? "Sync paused by Microsoft, resuming shortly…"
                : "AI unavailable — manual task entry remains available."}
          </small>
        </div>
        <Button>Continue working</Button>
      </div>
    )
  return (
    <div className="edge-demo">
      <div className="state-icon">
        <Icon name="shield" size={25} />
      </div>
      <b>Expected behaviour demonstrated</b>
      <p>
        This state is blocked safely, explained clearly and recorded in the
        audit trail.
      </p>
      <Button kind="secondary" onClick={() => toast(`${id} variant tested`)}>
        Run variant
      </Button>
    </div>
  )
}

function Scope({
  toast,
  nav,
}: {
  toast: (s: string) => void
  nav: (p: Page) => void
}) {
  const [demoState, setDemoState] = useState("Loading")
  return (
    <div>
      <PageHead
        title="Prototype guide"
        desc="Scope, connected user flows and interface foundations."
        onHelp={() => toast("This presentation view documents the prototype.")}
      />
      <div className="view-tabs">
        <button className="active">Scope</button>
        <button
          onClick={() =>
            document
              .getElementById("flow-map")
              ?.scrollIntoView({ behavior: "smooth" })
          }
        >
          Flow map
        </button>
        <button
          onClick={() =>
            document
              .getElementById("style-guide")
              ?.scrollIntoView({ behavior: "smooth" })
          }
        >
          Style guide
        </button>
        <button
          onClick={() =>
            document
              .getElementById("components-guide")
              ?.scrollIntoView({ behavior: "smooth" })
          }
        >
          Components
        </button>
        <button
          onClick={() =>
            document
              .getElementById("state-gallery")
              ?.scrollIntoView({ behavior: "smooth" })
          }
        >
          States
        </button>
      </div>
      <details className="card demo-tools">
        <summary>
          <b>Demo tools · demo-only</b>
        </summary>
        <p>
          Sample loading and calendar simulations are isolated from real import
          and sync state.
        </p>
        <div className="form-actions">
          <Button kind="secondary" onClick={() => nav("import")}>
            Open Load sample data
          </Button>
          <Button kind="secondary" onClick={() => nav("calendar")}>
            Open calendar simulations
          </Button>
        </div>
      </details>
      <div className="scope-grid">
        <section className="card scope-card">
          <span className="scope-icon green">
            <Icon name="check" />
          </span>
          <h2>In scope</h2>
          {[
            "AI task capture from redacted Outlook and Teams text",
            "Human review and clarification workflow",
            "Task, engagement, team and deadline views",
            "In-app reminders and manager reporting",
            "Excel export with configurable columns",
            "PDPA masking and role-based access",
          ].map((x) => (
            <p>✓ {x}</p>
          ))}
        </section>
        <section className="card scope-card">
          <span className="scope-icon blue">
            <Icon name="users" />
          </span>
          <h2>User roles</h2>
          {[
            "Director / Associate Director",
            "Manager",
            "Staff — Assurance / Advisory",
            "Admin / IT",
          ].map((x) => (
            <p>• {x}</p>
          ))}
        </section>
        <section className="card scope-card">
          <span className="scope-icon red">
            <Icon name="x" />
          </span>
          <h2>Out of scope</h2>
          {[
            "Reading email attachments",
            "Auto-sending client emails without approval",
            "Replacing CaseWare, Workday or Outlook",
            "Legal, audit or professional judgement",
            "Public or unapproved AI models",
          ].map((x) => (
            <p>× {x}</p>
          ))}
        </section>
      </div>
      <section className="card flow-map" id="flow-map">
        <div className="section-head">
          <div>
            <span className="eyebrow navy">END-TO-END EXPERIENCE</span>
            <h2>User flow map</h2>
          </div>
        </div>
        <div className="flow-line">
          {[
            ["SSO", "Connect Microsoft"],
            ["Capture", "Outlook · Teams · Import"],
            ["Review", "Approve · Clarify · Reject"],
            ["Track", "Person · Deadline · Engagement"],
            ["Act", "Review · Nudge · Close"],
            ["Report", "Meeting prep · Excel"],
          ].map((x, i) => (
            <div className="flow-node">
              <span>{i + 1}</span>
              <b>{x[0]}</b>
              <small>{x[1]}</small>
              {i < 5 && <Icon name="arrow" />}
            </div>
          ))}
        </div>
      </section>
      <section className="card style-guide" id="style-guide">
        <div>
          <span className="eyebrow navy">FOUNDATIONS</span>
          <h2>Style guide</h2>
          <p>Calm, professional and Microsoft-friendly.</p>
        </div>
        <div className="swatches">
          {[
            ["Deep plum", "#4A1130"],
            ["Raspberry", "#BE185D"],
            ["Soft pink", "#F472B6"],
            ["Success", "#16A34A"],
            ["Warning", "#D97706"],
            ["Error", "#DC2626"],
            ["Pink fill", "#FCE7F3"],
          ].map((x) => (
            <div>
              <i style={{ background: x[1] }} />
              <b>{x[0]}</b>
              <small>{x[1]}</small>
            </div>
          ))}
        </div>
        <div className="type-sample">
          <h1>Inter Display 28/36</h1>
          <h2>Section heading 20/28</h2>
          <p>Body copy is designed for clarity at 14/22.</p>
          <small>CAPTION AND LABEL · 12/16</small>
        </div>
      </section>
      <section className="card components-guide" id="components-guide">
        <div>
          <span className="eyebrow navy">PINK UI KIT</span>
          <h2>Components</h2>
          <p>Shared interactive states use the same raspberry theme tokens.</p>
        </div>
        <div className="component-samples">
          <div>
            <small>BUTTONS</small>
            <span>
              <Button>Primary</Button>
              <Button kind="secondary">Secondary</Button>
              <Button disabled>Disabled</Button>
            </span>
          </div>
          <div>
            <small>STATUS BADGES</small>
            <span>
              <Badge status="In progress" />
              <Badge status="Pending clarification" />
              <Badge status="Completed" />
            </span>
          </div>
          <div>
            <small>FORM CONTROLS</small>
            <span>
              <input placeholder="Search" />
              <select>
                <option>Selected option</option>
              </select>
              <Toggle on={true} setOn={() => toast("Toggle preview")} />
            </span>
          </div>
        </div>
      </section>
      <section className="card state-gallery" id="state-gallery">
        <div className="section-head">
          <div>
            <span className="eyebrow navy">LINKED VARIANTS</span>
            <h2>Required states</h2>
            <p>Preview every system state included in the prototype.</p>
          </div>
        </div>
        <div className="state-tabs">
          {[
            "Loading",
            "Empty",
            "Error",
            "Success",
            "Restricted",
            "Offline",
            "Session expired",
            "404",
          ].map((state) => (
            <button
              key={state}
              className={demoState === state ? "active" : ""}
              onClick={() => setDemoState(state)}
            >
              {state}
            </button>
          ))}
        </div>
        <StatePreview state={demoState} toast={toast} />
      </section>
    </div>
  )
}

function StatePreview({
  state,
  toast,
}: {
  state: string
  toast: (s: string) => void
}) {
  if (state === "Loading")
    return (
      <div className="skeleton-preview">
        <i />
        <div>
          <span />
          <span />
          <span />
        </div>
        <div>
          <span />
          <span />
          <span />
        </div>
      </div>
    )
  const copy: Record<string, [string, string, string, string]> = {
    Empty: [
      "sparkles",
      "No tasks yet",
      "Connect Outlook or import redacted emails to start capturing work.",
      "Connect Outlook",
    ],
    Error: [
      "alert",
      "Analysis failed",
      "The message could not be analysed. No data was lost.",
      "Retry analysis",
    ],
    Success: [
      "check",
      "All changes saved",
      "Your updates are live and recorded in the audit trail.",
      "View audit trail",
    ],
    Restricted: [
      "lock",
      "Access restricted to engagement team",
      "Client information is only visible to assigned engagement members.",
      "Back to projects",
    ],
    Offline: [
      "alert",
      "You're offline",
      "You can continue viewing cached tasks. Changes will sync when you reconnect.",
      "Try again",
    ],
    "Session expired": [
      "lock",
      "Your session has expired",
      "For security, sign in again with your CLA Microsoft account.",
      "Sign in again",
    ],
    "404": [
      "search",
      "Page not found",
      "The page may have moved or you may not have access.",
      "Return to dashboard",
    ],
  }
  const item = copy[state]
  return (
    <div className={`state-preview ${state.toLowerCase().replace(" ", "-")}`}>
      <span>
        <Icon name={item[0]} size={28} />
      </span>
      <h2>{item[1]}</h2>
      <p>{item[2]}</p>
      <Button onClick={() => toast(`${item[3]} action completed`)}>
        {item[3]}
      </Button>
    </div>
  )
}

function NotificationPanel({
  close,
  nav,
  toast,
  notifications,
  taskData,
  onRead,
  onDismiss,
  onMarkAllRead,
  onOpenTask,
  onOpenMeetingReminder,
  onPreviewDueReminders,
}: {
  close: () => void
  nav: (p: Page) => void
  toast: (s: string) => void
  notifications: AppNotification[]
  taskData: TaskRecord[]
  onRead: (id: number) => void
  onDismiss: (id: number) => void
  onMarkAllRead: () => void
  onOpenTask: (taskId: number) => void
  onOpenMeetingReminder?: () => void
  onPreviewDueReminders?: () => void
}) {
  const unreadCount = notifications.filter((item) => item.unread).length
  const openNotification = (notification: AppNotification) => {
    const linkedTask = notification.taskId
      ? taskData.find((t) => t.id === notification.taskId)
      : undefined
    if (!linkedTask) {
      onDismiss(notification.id)
      toast("Task no longer exists — notification removed")
      return
    }
    onRead(notification.id)
    onOpenTask(linkedTask.id)
    close()
  }
  return (
    <>
      <div className="popover-scrim" onClick={close} />
      <aside className="notification-panel">
        <div className="section-head">
          <div>
            <h2>Notifications</h2>
            <p>{unreadCount} unread</p>
          </div>
          <button
            className="link"
            onClick={() => {
              onMarkAllRead()
              toast("All notifications marked as read")
            }}
          >
            Mark all read
          </button>
        </div>
        {notifications.length === 0 ? (
          <div className="notification-empty">
            <div className="state-icon success">
              <Icon name="check" />
            </div>
            <b>You're all caught up</b>
            <p>
              Reminders fire automatically 2 days before a due date, and again 1
              day before if the task is still To do or In progress.
            </p>
            {onPreviewDueReminders && (
              <button
                type="button"
                className="btn secondary"
                style={{ marginTop: 12 }}
                onClick={onPreviewDueReminders}
              >
                <Icon name="hourglass" size={14} />
                Preview 2d / 1d reminders
              </button>
            )}
          </div>
        ) : (
          notifications.map((notification) => {
            const linkedTask = notification.taskId
              ? taskData.find((t) => t.id === notification.taskId)
              : undefined
            const countdown = linkedTask
              ? getDueCountdownMeta(linkedTask)
              : null
            const isDue2d = notification.kind === "due-2d"
            const isDue1d = notification.kind === "due-1d"
            const iconName =
              isDue2d || isDue1d || (countdown && countdown.showHourglass && countdown.daysLeft !== null && countdown.daysLeft <= 2)
                ? "hourglass"
                : "clock"
            const iconToneClass = isDue1d || countdown?.tone === "urgent" || countdown?.tone === "overdue"
              ? "hourglass-urgent"
              : isDue2d || countdown?.tone === "warning"
                ? "hourglass-warning"
                : ""
            return (
              <div
                className="notice notice-row"
                role="button"
                tabIndex={0}
                key={notification.id}
                onClick={() => openNotification(notification)}
                onKeyDown={(event) => {
                  if (event.key === "Enter" || event.key === " ") {
                    event.preventDefault()
                    openNotification(notification)
                  }
                }}
              >
                <span className={iconToneClass}>
                  <Icon name={iconName} size={16} />
                </span>
                <div>
                  <b>{notification.title}</b>
                  {countdown && countdown.showHourglass && countdown.daysLeft !== null && countdown.daysLeft <= 2 && (
                    <span className={`hourglass-pill ${countdown.tone}`}>
                      <Icon name="hourglass" size={11} />
                      {countdown.shortLabel}
                    </span>
                  )}
                  <p>
                    {notification.taskId
                      ? "Click to open task & due countdown"
                      : notification.title.startsWith("Meeting prep")
                        ? "Open 15-min meeting reminder"
                        : "Open home"}
                  </p>
                  <small>
                    {formatSingaporeTime(notification.createdAt, {
                      day: "numeric",
                      month: "short",
                      hour: "2-digit",
                      minute: "2-digit",
                    })}{" "}
                    SGT
                  </small>
                </div>
                {notification.unread && <i />}
                <button
                  type="button"
                  className="icon-btn"
                  aria-label="Dismiss notification"
                  onClick={(event) => {
                    event.stopPropagation()
                    onDismiss(notification.id)
                    toast("Notification dismissed")
                  }}
                >
                  <Icon name="x" size={14} />
                </button>
              </div>
            )
          })
        )}
        <div className="notification-foot notice-footer-actions">
          <button
            className="link"
            onClick={() => {
              nav("settings")
              close()
            }}
          >
            Notification preferences
          </button>
          {onPreviewDueReminders && notifications.length > 0 && (
            <button
              type="button"
              className="link"
              onClick={onPreviewDueReminders}
            >
              + Preview 2d / 1d
            </button>
          )}
        </div>
      </aside>
    </>
  )
}

function ModalView({
  modal,
  close,
  toast,
  nav,
  taskData = tasks,
  targetTask,
  onTaskAction,
  onLogout,
}: {
  modal: Exclude<Modal, null>
  close: () => void
  toast: (s: string) => void
  nav: (p: Page) => void
  taskData?: TaskRecord[]
  targetTask?: TaskRecord | null
  onTaskAction?: (
    modal: "reassign" | "close",
    task: TaskRecord,
    newOwner?: string,
  ) => void
  onLogout?: () => void
}) {
  const [reason, setReason] = useState(""),
    [email, setEmail] = useState(""),
    [assignmentTitle, setAssignmentTitle] = useState(""),
    [assignmentOwner, setAssignmentOwner] = useState(""),
    [reassignmentOwner, setReassignmentOwner] = useState(
      targetTask?.owner === "Mei Chen" ? "Arjun Rao" : "Mei Chen",
    )
  const meetingTasks = taskData.filter(
    (task) =>
      task.engagement === "Client A · FY25 Audit" &&
      task.status !== "Completed",
  )
  const meetingOverdue = meetingTasks.filter((task) => task.overdue)
  const meetingWaiting = meetingTasks.filter(
    (task) => !task.overdue && task.type === "Waiting on client",
  )
  const meetingReview = meetingTasks.filter(
    (task) =>
      !task.overdue &&
      task.type !== "Waiting on client" &&
      task.status === "With colleague for review",
  )
  const meetingDecisions = meetingTasks.filter(
    (task) =>
      !task.overdue &&
      task.type !== "Waiting on client" &&
      task.status !== "With colleague for review" &&
      (task.status === "Pending clarification" || task.priority === "Unclear"),
  )
  const categorizedMeetingIds = new Set(
    [
      ...meetingOverdue,
      ...meetingWaiting,
      ...meetingReview,
      ...meetingDecisions,
    ].map((task) => task.id),
  )
  const meetingOther = meetingTasks.filter(
    (task) => !categorizedMeetingIds.has(task.id),
  )
  useEffect(() => {
    const onKey = (event: KeyboardEvent) => {
      if (event.key === "Escape") close()
    }
    window.addEventListener("keydown", onKey)
    return () => window.removeEventListener("keydown", onKey)
  }, [close])
  const content = {
    clarify: {
      title: "Request clarification",
      body: (
        <>
          <p>
            Draft an in-app message to the requester. The task stays{" "}
            <Badge status="Pending clarification" /> until resolved.
          </p>
          <label>
            To
            <input value="David Ong · Requester" readOnly />
          </label>
          <label>
            Message
            <textarea defaultValue="Hi David, could you confirm who should own this task and the expected deadline? FollowUp AI will keep it pending until clarified." />
          </label>
        </>
      ),
      action: "Send clarification request",
    },
    reject: {
      title: "Reject AI suggestion",
      body: (
        <>
          <p>
            This removes the suggestion from the review queue. The original
            message remains unchanged.
          </p>
          <label>
            Reason (5–500 characters)
            <textarea
              value={reason}
              maxLength={500}
              onChange={(e) => setReason(e.target.value)}
              placeholder="Explain why this suggestion should be rejected"
            />
            {reason && reason.trim().length < 5 && (
              <small className="field-error">
                Enter at least 5 non-space characters
              </small>
            )}
          </label>
        </>
      ),
      action: "Reject suggestion",
    },
    reassign: {
      title: "Reassign task",
      body: (
        <>
          <p>
            Choose a new owner. They will receive an in-app notification and the
            change will be recorded in the audit trail.
          </p>
          <label>
            Current owner
            <input value={targetTask?.owner || "Jamie Tan"} readOnly />
          </label>
          <label>
            Reassign to
            <select
              value={reassignmentOwner}
              onChange={(event) => setReassignmentOwner(event.target.value)}
            >
              <option value="Mei Chen">Mei Chen · 74% capacity</option>
              <option value="Arjun Rao">Arjun Rao · 81% capacity</option>
              <option value="Sofia Lee">Sofia Lee · 58% capacity</option>
              <option disabled>
                Former employee · Add to engagement first
              </option>
            </select>
          </label>
          <div className="banner warning">
            <Icon name="alert" />
            <div>
              <b>Check workload before assigning</b>
              <span>Arjun Rao is near capacity this week.</span>
            </div>
          </div>
        </>
      ),
      action: "Confirm reassignment",
    },
    close: {
      title: "Close this task?",
      body: (
        <>
          <div className="modal-icon warning">
            <Icon name="check" />
          </div>
          <p>
            Closing marks the work as completed and records your approval in the
            audit trail. This cannot be done by Staff.
          </p>
        </>
      ),
      action: "Confirm and close",
    },
    flagManagers: {
      title: "Flag deadline conflict?",
      body: (
        <>
          <div className="modal-icon warning">
            <Icon name="alert" />
          </div>
          <p>
            Priya Nair and David Ong will receive an in-app notification showing
            both high-priority tasks due at the same time.
          </p>
        </>
      ),
      action: "Notify managers",
    },
    assignTask: {
      title: "Assign a task",
      body: (
        <>
          <p>Required fields are marked with an asterisk.</p>
          <label>
            Task description *
            <input
              value={assignmentTitle}
              onChange={(e) => setAssignmentTitle(e.target.value)}
              placeholder="Enter a clear task description"
            />
          </label>
          <label>
            Assignee *
            <select
              value={assignmentOwner}
              onChange={(e) => setAssignmentOwner(e.target.value)}
            >
              <option value="">Select a team member</option>
              <option>Jamie Tan</option>
              <option>Mei Chen</option>
              <option>Arjun Rao</option>
              <option>Sofia Lee</option>
            </select>
          </label>
          <div className="field-row">
            <label>
              Deadline *<input type="date" defaultValue="2026-11-20" />
            </label>
            <label>
              Priority
              <select>
                <option>Medium</option>
                <option>High</option>
                <option>Low</option>
              </select>
            </label>
          </div>
        </>
      ),
      action: "Assign task",
    },
    export: {
      title: "Export to Excel",
      body: (
        <>
          <p>Choose the columns to include or use your saved template.</p>
          <label>
            Template
            <select>
              <option>Weekly manager summary</option>
              <option>Assurance engagement tracker</option>
              <option>Custom export</option>
            </select>
          </label>
          <div className="column-picker">
            {[
              "Task description",
              "Status",
              "Priority",
              "Owner",
              "Who has it now",
              "Deadline",
              "Project",
              "Manager",
              "Work type",
              "Last updated",
            ].map((x, i) => (
              <label key={x}>
                <input type="checkbox" defaultChecked={i < 8} />
                <span>{x}</span>
              </label>
            ))}
          </div>
          <label>
            <input type="checkbox" /> Save as a reusable template
          </label>
        </>
      ),
      action: "Export .xlsx",
    },
    meeting: {
      title: "Client A · meeting prep",
      body: (
        <div className="meeting-summary">
          <div className="summary-stats">
            <span>
              <b>{meetingTasks.length}</b>open
            </span>
            <span>
              <b>{meetingOverdue.length}</b>
              overdue
            </span>
            <span>
              <b>{meetingWaiting.length}</b>
              with client
            </span>
            <span>
              <b>{meetingDecisions.length}</b>
              need decisions
            </span>
          </div>
          <div className="meeting-summary-head">
            <span>
              <b>Tuesday, 17 November 2026 · 10:30 AM</b>
              <small>Outlook Calendar · 8 attendees · SGT</small>
            </span>
            <Button
              kind="secondary"
              icon="download"
              onClick={() => toast("Meeting summary exported to Excel")}
            >
              Export
            </Button>
          </div>
          <h3>Overdue</h3>
          {meetingTasks
            .filter((t) => meetingOverdue.includes(t))
            .map((t) => (
              <div key={t.id}>
                <span>
                  <Badge status="Overdue" />
                  <b>{t.title}</b>
                </span>
                <small>
                  {t.owner} · {t.due}
                </small>
              </div>
            ))}
          <h3>Waiting on client</h3>
          {meetingTasks
            .filter((t) => meetingWaiting.includes(t))
            .map((t) => (
              <div key={t.id}>
                <span>
                  <Badge status={t.status} />
                  <b>{t.title}</b>
                </span>
                <small>
                  Held by {t.holder} · {t.due}
                </small>
              </div>
            ))}
          <h3>Review delays</h3>
          {meetingTasks
            .filter((t) => meetingReview.includes(t))
            .map((t) => (
              <div key={t.id}>
                <span>
                  <Badge status={t.status} />
                  <b>{t.title}</b>
                </span>
                <small>Held by {t.holder} · reviewer follow-up due today</small>
              </div>
            ))}
          <h3>Decisions needed</h3>
          {meetingTasks
            .filter((t) => meetingDecisions.includes(t))
            .map((t) => (
              <div key={t.id}>
                <span>
                  <Badge status="Pending clarification" />
                  <b>{t.title}</b>
                </span>
                <small>Confirm engagement, priority and reviewer</small>
              </div>
            ))}
          <h3>Other open items</h3>
          {meetingOther.slice(0, 3).map((t) => (
            <div key={t.id}>
              <span>
                <Badge status={t.status} />
                <b>{t.title}</b>
              </span>
              <small>
                {t.owner} · {t.due}
              </small>
            </div>
          ))}
          <div className="ai-note">
            <Icon name="sparkles" />
            Seeded demo brief based on Client A tasks in the shared sample
            dataset.
          </div>
        </div>
      ),
      action: "Open full engagement",
    },
    session: {
      title: "Your session has expired",
      body: (
        <>
          <div className="modal-icon">
            <Icon name="lock" />
          </div>
          <p>
            For your security, you’ve been signed out after a period of
            inactivity. Sign in again to continue.
          </p>
        </>
      ),
      action: "Sign in again",
    },
    invite: {
      title: "Invite a user",
      body: (
        <>
          <label>
            Work email
            <input
              value={email}
              onChange={(e) => setEmail(e.target.value)}
              placeholder="name@cla.com.sg"
            />
            {email && (!email.includes("@") || !email.includes(".")) && (
              <small className="field-error">Enter a valid work email</small>
            )}
          </label>
          <label>
            Role
            <select>
              <option>Staff</option>
              <option>Manager</option>
              <option>Director / Associate Director</option>
              <option>Admin / IT</option>
            </select>
          </label>
          <label>
            Service line
            <select>
              <option>Assurance</option>
              <option>Advisory</option>
              <option>Tax</option>
            </select>
          </label>
        </>
      ),
      action: "Send invitation",
    },
    revokeOutlook: {
      title: "Revoke Outlook access?",
      body: (
        <>
          <div className="modal-icon warning">
            <Icon name="alert" />
          </div>
          <p>
            FollowUp AI will stop reading new email text and calendar events.
            Existing approved tasks and audit records will remain available.
          </p>
        </>
      ),
      action: "Revoke access",
    },
    revokeSession: {
      title: "Revoke active session?",
      body: (
        <>
          <div className="modal-icon warning">
            <Icon name="lock" />
          </div>
          <p>
            Microsoft Teams will be signed out of FollowUp AI immediately. The
            user must complete MFA to reconnect.
          </p>
        </>
      ),
      action: "Revoke session",
    },
    logout: {
      title: "Sign out of FollowUp AI?",
      body: (
        <>
          <div className="modal-icon">
            <Icon name="arrow" />
          </div>
          <p>
            Your approved changes are saved. You’ll need to use Microsoft SSO to
            return.
          </p>
        </>
      ),
      action: "Sign out",
    },
  }[modal]
  const action = () => {
    if (
      (modal === "reject" && reason.trim().length < 5) ||
      (modal === "invite" && (!email.includes("@") || !email.includes(".")))
    )
      return
    if (modal === "session" || modal === "logout") {
      close()
      if (onLogout) {
        onLogout()
      } else {
        nav("login")
      }
      return
    }
    if (modal === "meeting") {
      close()
      nav("engagements")
      return
    }
    if (
      (modal === "reassign" || modal === "close") &&
      targetTask &&
      onTaskAction
    ) {
      onTaskAction(modal, targetTask, reassignmentOwner)
    }
    if (
      modal === "reject" &&
      !window.confirm(
        `Reject this suggestion for “${reason.trim()}”? This action is recorded in the audit log.`,
      )
    )
      return
    toast(
      modal === "export"
        ? "Excel export downloaded successfully"
        : modal === "close"
          ? "Task closed and audit trail updated"
          : modal === "flagManagers"
            ? "Managers notified about your deadline conflict"
            : modal === "assignTask"
              ? `Task assigned to ${assignmentOwner}`
              : modal === "clarify"
                ? "Clarification request sent in-app"
                : modal === "invite"
                  ? "Invitation sent"
                  : modal === "revokeOutlook"
                    ? "Outlook access revoked"
                    : modal === "revokeSession"
                      ? "Session revoked successfully"
                      : modal === "reassign"
                        ? "Task reassigned and owner notified"
                        : "Suggestion rejected",
    )
    close()
  }
  const invalid =
    (modal === "reject" && reason.trim().length < 5) ||
    (modal === "invite" && (!email.includes("@") || !email.includes("."))) ||
    (modal === "assignTask" && (!assignmentTitle.trim() || !assignmentOwner))
  return (
    <div className="modal-layer">
      <div className="modal-backdrop" onClick={close} />
      <section
        className={`modal ${modal === "meeting" ? "wide" : ""}`}
        role="dialog"
        aria-modal="true"
      >
        <div className="modal-head">
          <h2>{content.title}</h2>
          <button className="icon-btn" onClick={close}>
            <Icon name="x" />
          </button>
        </div>
        <div className="modal-body">{content.body}</div>
        <div className="modal-actions">
          <Button kind="secondary" onClick={close}>
            Cancel
          </Button>
          <Button
            kind={
              modal === "reject" ||
              modal === "logout" ||
              modal === "revokeOutlook" ||
              modal === "revokeSession"
                ? "danger"
                : "primary"
            }
            disabled={invalid}
            onClick={action}
          >
            {content.action}
          </Button>
        </div>
      </section>
    </div>
  )
}

function AppShell({
  page,
  setPage,
  role,
  setRole,
  children,
  notify,
  setNotify,
  toast,
  setOffline,
  offline,
  outlookConnected,
  notifyCount,
  reviewCount,
  taskData,
  mailboxEmails,
  engagements,
  setModal,
  config,
  meetingReminderActive,
  viewingPerson,
  setViewingPerson,
  onResetDemo,
  notifications,
  setNotifications,
  onOpenTask,
  onOpenMeetingReminder,
  onPreviewDueReminders,
  activeAccount = null,
  onRoleChange,
}: {
  page: Page
  setPage: (p: Page) => void
  role: Role
  setRole: (r: Role) => void
  children: React.ReactNode
  notify: boolean
  setNotify: (v: boolean) => void
  toast: (s: string) => void
  setOffline: (v: boolean) => void
  offline: boolean
  outlookConnected: boolean
  notifyCount: number
  reviewCount: number
  taskData: TaskRecord[]
  mailboxEmails: MailboxEmail[]
  engagements: EngagementRecord[]
  setModal: (m: Modal) => void
  config: AppConfig
  meetingReminderActive: boolean
  viewingPerson: string
  setViewingPerson: (person: string) => void
  onResetDemo: () => void
  notifications: AppNotification[]
  setNotifications: React.Dispatch<React.SetStateAction<AppNotification[]>>
  onOpenTask: (taskId: number) => void
  onOpenMeetingReminder?: () => void
  onPreviewDueReminders?: () => void
  activeAccount?: LinkedAccount | null
  onRoleChange?: (nextRole: Role) => void
}) {
  const [profile, setProfile] = useState(false)
  const [globalSearch, setGlobalSearch] = useState("")
  const [searchOpen, setSearchOpen] = useState(false)
  const [mobileNav, setMobileNav] = useState(false)
  const [moreOpen, setMoreOpen] = useState(false)
  const searchRecords: {
    id: string
    icon: string
    title: string
    description: string
    page: Page
  }[] = [
    ...taskData.map((task) => ({
      id: `task-${task.id}`,
      icon: "check",
      title: task.title,
      description: `Task · ${task.engagement}`,
      page: "tasks" as Page,
    })),
    ...engagements.map((engagement) => ({
      id: `engagement-${engagement.name}`,
      icon: "briefcase",
      title: engagement.name,
      description: `Engagement · ${engagement.serviceLine}`,
      page: "engagements" as Page,
    })),
    ...mailboxEmails.map((email) => ({
      id: `email-${email.id}`,
      icon: "mail",
      title: email.subject,
      description: `Inbox · ${email.sender}`,
      page: "mailbox" as Page,
    })),
  ].filter((record) => role !== "Staff" || record.page !== "team")
  const matchingSearchRecords = globalSearch.trim()
    ? searchRecords.filter((record) =>
        `${record.title} ${record.description}`
          .toLowerCase()
          .includes(globalSearch.trim().toLowerCase()),
      )
    : []
  useEffect(() => {
    const onKey = (event: KeyboardEvent) => {
      if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === "k") {
        event.preventDefault()
        setSearchOpen(true)
        window.setTimeout(
          () =>
            document
              .querySelector<HTMLInputElement>(".global-search input")
              ?.focus(),
          0,
        )
      }
      if (event.key === "Escape") setSearchOpen(false)
    }
    window.addEventListener("keydown", onKey)
    return () => window.removeEventListener("keydown", onKey)
  }, [])
  const navs: [Page, string, string][] = [
    ["dashboard", "Home", "grid"],
    ["review", "Review Queue", "sparkles"],
    ["askAi", "Ask AI", "sparkles"],
    ["tasks", "My Tasks", "check"],
    ["engagements", "Projects", "briefcase"],
  ]
  const moreNavs: [Page, string, string][] = [
    ["team", "Team", "users"],
    ["calendar", "Calendar", "calendar"],
    ["reports", "Reports", "chart"],
  ]
  return (
    <div className="app-shell">
      <aside className="sidebar">
        <div className="brand light">
          <span className="brand-mark">F</span>
          <span>
            FollowUp <b>AI</b>
          </span>
        </div>
        <nav>
          {navs
            .filter(
              (n) => role !== "Staff" || (n[0] !== "team" && n[0] !== "review"),
            )
            .map((n) => (
              <button
                key={n[0]}
                className={page === n[0] ? "active" : ""}
                onClick={() => setPage(n[0])}
              >
                <Icon name={n[2]} />
                <span>{n[1]}</span>
                {n[0] === "review" && reviewCount > 0 && (
                  <em>{reviewCount > 99 ? "99+" : reviewCount}</em>
                )}
              </button>
            ))}
          {role !== "Staff" && (
            <div className="nav-more">
              <button
                className={
                  moreNavs.some((item) => item[0] === page) ? "active" : ""
                }
                onClick={() => setMoreOpen(!moreOpen)}
              >
                <Icon name="more" />
                <span>More</span>
                <Icon name="chevron" size={13} />
              </button>
              {moreOpen && (
                <div className="nav-more-menu">
                  {moreNavs.map((item) => (
                    <button
                      className={page === item[0] ? "active" : ""}
                      onClick={() => {
                        setPage(item[0])
                        setMoreOpen(false)
                      }}
                    >
                      <Icon name={item[2]} />
                      <span>{item[1]}</span>
                    </button>
                  ))}
                </div>
              )}
            </div>
          )}
        </nav>
        <div className="sidebar-bottom">
          <button
            onClick={() => setPage("scope")}
            className={page === "scope" ? "active" : ""}
          >
            <Icon name="help" />
            <span>Prototype guide</span>
          </button>
          <div className="secure-mini">
            <Icon name="shield" />
            <span>
              Firm-approved AI<b>Protected workspace</b>
            </span>
          </div>
        </div>
      </aside>
      <div className="main-area">
        {offline && (
          <div className="offline">
            <Icon name="alert" />
            You're offline. Changes will sync when your connection returns.
            <button onClick={() => setOffline(false)}>Dismiss</button>
          </div>
        )}
        <header className="topbar">
          <div className="brand top-brand">
            <span className="brand-mark">F</span>
            <span>
              FollowUp <b>AI</b>
            </span>
          </div>
          <button
            className="hamburger"
            aria-label="Open navigation menu"
            aria-expanded={mobileNav}
            onClick={() => setMobileNav(!mobileNav)}
          >
            <span />
            <span />
            <span />
          </button>
          <nav
            className={`top-nav ${mobileNav ? "mobile-open" : ""}`}
            aria-label="Primary navigation"
          >
            {navs
              .filter(
                (n) =>
                  role !== "Staff" || (n[0] !== "team" && n[0] !== "review"),
              )
              .map((n) => (
                <button
                  key={n[0]}
                  title={n[1]}
                  aria-label={n[1]}
                  className={page === n[0] ? "active" : ""}
                  onClick={() => {
                    setPage(n[0])
                    setMobileNav(false)
                  }}
                >
                  <Icon name={n[2]} />
                  <span>{n[1]}</span>
                  {n[0] === "review" && reviewCount > 0 && (
                    <em>{reviewCount > 99 ? "99+" : reviewCount}</em>
                  )}
                </button>
              ))}
            {role !== "Staff" && (
              <div className="top-more">
                <button
                  className={
                    moreNavs.some((item) => item[0] === page) ? "active" : ""
                  }
                  onClick={() => setMoreOpen(!moreOpen)}
                >
                  <Icon name="more" />
                  <span>More</span>
                </button>
                {moreOpen && (
                  <div className="top-more-menu">
                    {moreNavs.map((item) => (
                      <button
                        onClick={() => {
                          setPage(item[0])
                          setMoreOpen(false)
                          setMobileNav(false)
                        }}
                      >
                        <Icon name={item[2]} />
                        <span>{item[1]}</span>
                      </button>
                    ))}
                  </div>
                )}
              </div>
            )}
          </nav>
          <div className="search global-search">
            <Icon name="search" />
            <input
              placeholder="Search"
              value={globalSearch}
              maxLength={200}
              onFocus={() => setSearchOpen(true)}
              onChange={(e) => {
                setGlobalSearch(e.target.value)
                setSearchOpen(true)
              }}
            />
            <kbd>⌘ K</kbd>
            {searchOpen && (
              <div className="search-results">
                <div className="search-result-head">
                  <span>{globalSearch ? "Matching results" : "Search records"}</span>
                  <button
                    aria-label="Close search results"
                    onClick={() => setSearchOpen(false)}
                  >
                    <Icon name="x" size={14} />
                  </button>
                </div>
                {matchingSearchRecords.map((record) => (
                    <button
                      key={record.id}
                      onClick={() => {
                        setPage(record.page)
                        setSearchOpen(false)
                      }}
                    >
                      <span>
                        <Icon name={record.icon} />
                      </span>
                      <span>
                        <b>{record.title}</b>
                        <small>{record.description}</small>
                      </span>
                      <Icon name="arrow" size={14} />
                    </button>
                  ))}
                {globalSearch.trim() && matchingSearchRecords.length === 0 && (
                  <p className="search-empty">No matching records.</p>
                )}
              </div>
            )}
          </div>
          <div className="top-actions">
            <span className="top-status-pill" title="Outlook connection status">
              <i className={outlookConnected ? "connected" : "disconnected"} />
              {outlookConnected ? "Outlook linked" : "Outlook not linked"}
            </span>
            <button
              className="import-shortcut outlined"
              aria-label="Import redacted emails"
              onClick={() => setPage("import")}
            >
              <Icon name="upload" />
              Import
            </button>
            <button
              className="icon-btn bell"
              aria-label={`Notifications, ${notifyCount} unread`}
              title="Notifications"
              onClick={() => setNotify(!notify)}
            >
              <Icon name="bell" />
              {notifyCount > 0 && (
                <i>{notifyCount > 99 ? "99+" : notifyCount}</i>
              )}
            </button>
            <button
              className="icon-btn top-help"
              aria-label="Help and prototype guide"
              title="Help"
              onClick={() => setPage("scope")}
            >
              <Icon name="help" />
            </button>
            <div className="role-pill">
              <Icon name="users" size={15} />
              <span>Viewing as:</span>
              <select
                className="role-switcher"
                aria-label="Viewing as role"
                value={role}
                onChange={(e) => {
                  setModal(null)
                  const nextRole = e.target.value as Role
                  if (onRoleChange) {
                    onRoleChange(nextRole)
                  } else {
                    setRole(nextRole)
                    setViewingPerson(
                      nextRole === "Staff"
                        ? "Jamie Tan"
                        : nextRole === "Manager"
                          ? "Priya Nair"
                          : nextRole === "Director / Associate Director"
                            ? "David Ong"
                            : "Ryan Koh",
                    )
                  }
                  toast(`Switched to ${e.target.value} view`)
                }}
              >
                <option>Director / Associate Director</option>
                <option>Manager</option>
                <option>Staff</option>
                <option>Admin / IT</option>
              </select>
              {role === "Staff" && (
                <select
                  className="role-switcher"
                  aria-label="Viewing as person"
                  value={viewingPerson}
                  onChange={(event) => {
                    setModal(null)
                    setViewingPerson(event.target.value)
                    toast(`Viewing as ${event.target.value}`)
                  }}
                >
                  {activeAccount &&
                    !PEOPLE.some((p) => p.name === activeAccount.name) && (
                      <option key={activeAccount.name}>
                        {activeAccount.name}
                      </option>
                    )}
                  {PEOPLE.filter((person) => person.role === "Staff").map(
                    (person) => (
                      <option key={person.name}>{person.name}</option>
                    ),
                  )}
                </select>
              )}
            </div>
            <div className="profile-wrap">
              <button
                className="profile"
                aria-label="Open profile and system menu"
                aria-expanded={profile}
                onClick={() => setProfile(!profile)}
              >
                <Avatar
                  name={
                    role === "Staff"
                      ? viewingPerson
                      : activeAccount?.name ||
                        (role === "Admin / IT"
                          ? "Ryan Koh"
                          : role === "Director / Associate Director"
                            ? "David Ong"
                            : "Priya Nair")
                  }
                />
                <span>
                  <b>
                    {role === "Staff"
                      ? viewingPerson
                      : activeAccount?.name ||
                        (role === "Admin / IT"
                          ? "Ryan Koh"
                          : role === "Director / Associate Director"
                            ? "David Ong"
                            : "Priya Nair")}
                  </b>
                  <small>{activeAccount?.email || role}</small>
                </span>
                <Icon name="chevron" size={14} />
              </button>
              {profile && (
                <div className="profile-menu">
                  {activeAccount && (
                    <>
                      <div
                        style={{
                          padding: "8px 12px",
                          fontSize: 12,
                          lineHeight: "17px",
                        }}
                      >
                        <div style={{ fontWeight: 600 }}>
                          {activeAccount.name}
                        </div>
                        <div style={{ opacity: 0.78, wordBreak: "break-all" }}>
                          {activeAccount.email}
                        </div>
                        <div style={{ marginTop: 4 }}>
                          <span className="badge">
                            {activeAccount.outlookLinked
                              ? "Outlook linked"
                              : "Demo account"}{" "}
                            · {role}
                          </span>
                        </div>
                      </div>
                      <hr />
                    </>
                  )}
                  <button
                    onClick={() => {
                      setPage("settings")
                      setProfile(false)
                    }}
                  >
                    Settings & preferences
                  </button>
                  <button
                    onClick={() => {
                      setPage("security")
                      setProfile(false)
                    }}
                  >
                    Security Centre
                  </button>
                  <button
                    onClick={() => {
                      setPage("audit")
                      setProfile(false)
                    }}
                  >
                    Audit log
                  </button>
                  <button onClick={() => setOffline(true)}>
                    Preview offline state
                  </button>
                  <button
                    onClick={() => {
                      setPage("scope")
                      setProfile(false)
                    }}
                  >
                    Scope & flow map
                  </button>
                  <button
                    onClick={() => {
                      setPage("notfound")
                      setProfile(false)
                    }}
                  >
                    Preview 404 page
                  </button>
                  <button
                    onClick={() => {
                      setPage("aiLab")
                      setProfile(false)
                    }}
                  >
                    AI test lab
                  </button>
                  <button
                    onClick={() => {
                      setPage("edge")
                      setProfile(false)
                    }}
                  >
                    Edge-case test lab
                  </button>
                  <button
                    onClick={() => {
                      setPage("onboarding")
                      setProfile(false)
                    }}
                  >
                    Restart guided tour
                  </button>
                  <button
                    onClick={() => {
                      if (
                        window.confirm(
                          "Reset all demo tasks, reviews, notifications and settings?",
                        )
                      ) {
                        onResetDemo()
                        setProfile(false)
                      }
                    }}
                  >
                    Reset demo data
                  </button>
                  <hr />
                  <button
                    onClick={() => {
                      setProfile(false)
                      setModal("logout")
                    }}
                  >
                    Sign out
                  </button>
                </div>
              )}
            </div>
          </div>
        </header>
        <main>{children}</main>
      </div>
      {notify && (
        <NotificationPanel
          close={() => setNotify(false)}
          nav={setPage}
          toast={toast}
          notifications={notifications.filter((item) => {
            if (!item.taskId) return false
            const linked = taskData.find((t) => t.id === item.taskId)
            if (!linked) return false
            if (role === "Staff") {
              return item.person === viewingPerson || linked.owner === viewingPerson
            }
            return role !== "Admin / IT"
          })}
          taskData={taskData}
          onRead={(id) =>
            setNotifications((items) =>
              items.map((item) =>
                item.id === id ? { ...item, unread: false } : item,
              ),
            )
          }
          onDismiss={(id) =>
            setNotifications((items) => items.filter((item) => item.id !== id))
          }
          onMarkAllRead={() =>
            setNotifications((items) =>
              items.map((item) => {
                if (!item.taskId) return item
                const linked = taskData.find((t) => t.id === item.taskId)
                if (!linked) return item
                const isVisible =
                  role === "Staff"
                    ? item.person === viewingPerson || linked.owner === viewingPerson
                    : role !== "Admin / IT"
                return isVisible ? { ...item, unread: false } : item
              }),
            )
          }
          onOpenTask={onOpenTask}
          onOpenMeetingReminder={onOpenMeetingReminder}
          onPreviewDueReminders={onPreviewDueReminders}
        />
      )}
    </div>
  )
}

function NoPermission({ area, nav }: PermissionProps) {
  return (
    <div>
      <PageHead
        title={area}
        desc="This area has additional role-based access controls."
      />
      <div className="restricted-state">
        <div className="state-icon">
          <Icon name="lock" size={30} />
        </div>
        <h2>You don't have permission to view this area</h2>
        <p>
          Staff can update their own tasks, but manager review and
          administrative settings require an authorised role.
        </p>
        <Button onClick={() => nav("tasks")}>Return to My Tasks</Button>
      </div>
    </div>
  )
}

function AdminReviewBoundary({ nav }: { nav: (page: Page) => void }) {
  return (
    <div>
      <PageHead
        title="Review queue"
        desc="AI suggestions require an accountable manager decision."
      />
      <div className="restricted-state">
        <div className="state-icon">
          <Icon name="shield" size={30} />
        </div>
        <h2>Admins configure; managers decide</h2>
        <p>
          Admins can configure users, roles, engagements and governance, but
          cannot approve or reject AI suggestions.
        </p>
        <Button kind="secondary" onClick={() => nav("dashboard")}>
          Back
        </Button>
      </div>
    </div>
  )
}

function NotFound({ nav }: { nav: (p: Page) => void }) {
  return (
    <div className="not-found-page">
      <span>404</span>
      <div className="state-icon">
        <Icon name="search" size={30} />
      </div>
      <h1>Page not found</h1>
      <p>The page may have moved, or your role may not have access.</p>
      <Button onClick={() => nav("dashboard")}>Go to Dashboard</Button>
    </div>
  )
}

export default function App() {
  const [page, setPage] = useState<Page>("login"),
    [role, setRole] = useState<Role>("Manager"),
    [modal, setModal] = useState<Modal>(null),
    [notify, setNotify] = useState(false),
    [taskData, setTaskData] = useState<TaskRecord[]>([]),
    [reminderInterval, setReminderInterval] = useState(2),
    [engagements, setEngagements] = useState<EngagementRecord[]>([]),
    [ownershipAudit, setOwnershipAudit] = useState<string[]>([]),
    [checkedOverdue, setCheckedOverdue] = useState(false),
    [reminderConfigured, setReminderConfigured] = useState(false),
    [toasts, setToasts] = useState<{
      id: number
      message: string
      action?: () => void
      actionLabel?: string
      undoAction?: () => void
    }[]>([]),
    [offline, setOffline] = useState(false)
  const [outlookConnected, setOutlookConnected] = useState(false)
  const [outlookUser, setOutlookUser] = useState<OutlookAuthorizedUser | null>(
    () => getInMemoryOutlookSession().user,
  )
  const [activeAccount, setActiveAccount] = useState<LinkedAccount | null>(
    () => getInMemoryOutlookSession().account,
  )
  const [oauthError, setOauthError] = useState<string | null>(null)
  const [config, setConfig] = useState<AppConfig>(defaultAppConfig)
  const [importHistory, setImportHistory] = useState<ImportHistoryRecord[]>([])
  const [importedReviewItems, setImportedReviewItems] =
    useState<ImportedReviewItem[]>(() => buildSampleReviewItems([]))
  const [meetingReminderActive, setMeetingReminderActive] = useState(false)
  const [meetingPopupOpen, setMeetingPopupOpen] = useState(false)
  const [meetingPopupDismissed, setMeetingPopupDismissed] = useState(false)
  const [liveCalendarEvents, setLiveCalendarEvents] =
    useState<LiveOutlookEvent[]>([])
  const [liveCalendarMeeting, setLiveCalendarMeeting] =
    useState<LiveOutlookEvent | null>(null)
  const autoMeetingTriggeredRef = useRef(false)
  const meetingSnoozeTimerRef = useRef<number | null>(null)
  const [outlookSelectedText, setOutlookSelectedText] = useState("")
  const [mailboxEmails, setMailboxEmails] = useState<MailboxEmail[]>([])
  const [lastMailboxScan, setLastMailboxScan] = useState<Date | null>(null)
  const [notifications, setNotifications] = useState<AppNotification[]>([])
  const reviewCompleted = taskData.length > 0
  const reviewCount =
    mailboxEmails.filter(
      (email) =>
        !email.resolved &&
        !email.quarantined &&
        (email.type === "Task" || email.type === "Unclear"),
    ).length + importedReviewItems.filter((item) => !item.reviewed).length
  const [viewingPerson, setViewingPerson] = useState("Priya Nair")
  const [focusTaskId, setFocusTaskId] = useState<number | null>(null)
  const [focusTaskNonce, setFocusTaskNonce] = useState(0)
  const [modalTask, setModalTask] = useState<TaskRecord | null>(null)
  const [hydrated, setHydrated] = useState(false)
  const [resetVersion, setResetVersion] = useState(0)
  const nextTaskIdRef = useRef(Date.now())
  const isNotificationVisibleForViewer = (item: AppNotification) => {
    if (!item.taskId) return false
    const linked = taskData.find((t) => t.id === item.taskId)
    if (!linked) return false
    if (role === "Staff") {
      return item.person === viewingPerson || linked.owner === viewingPerson
    }
    return role !== "Admin / IT"
  }
  const notifyCount = notifications.filter(
    (item) => isNotificationVisibleForViewer(item) && item.unread,
  ).length
  useEffect(() => {
    window.scrollTo({ top: 0, behavior: "auto" })
  }, [page])
  useEffect(() => {
    const labelIconButtons = () => {
      document
        .querySelectorAll<HTMLButtonElement>(
          "button.icon-btn:not([aria-label])",
        )
        .forEach((button) =>
          button.setAttribute("aria-label", button.title || "More actions"),
        )
      const modals = document.querySelectorAll<HTMLElement>(
        '.modal-layer [role="dialog"]',
      )
      const modal = modals[modals.length - 1]
      if (modal && !modal.contains(document.activeElement)) {
        modal
          .querySelector<HTMLElement>(
            "button:not(:disabled), [href], input:not(:disabled), select:not(:disabled), textarea:not(:disabled)",
          )
          ?.focus()
      }
    }
    const observer = new MutationObserver(labelIconButtons)
    observer.observe(document.body, { childList: true, subtree: true })
    labelIconButtons()
    const trapModalFocus = (event: KeyboardEvent) => {
      if (event.key !== "Tab") return
      const modals = document.querySelectorAll<HTMLElement>(
        '.modal-layer [role="dialog"]',
      )
      const modal = modals[modals.length - 1]
      if (!modal) return
      const focusable = Array.from(
        modal.querySelectorAll<HTMLElement>(
          'button:not(:disabled), [href], input:not(:disabled), select:not(:disabled), textarea:not(:disabled), [tabindex]:not([tabindex="-1"])',
        ),
      )
      if (!focusable.length) return
      const first = focusable[0]
      const last = focusable[focusable.length - 1]
      if (event.shiftKey && document.activeElement === first) {
        event.preventDefault()
        last.focus()
      } else if (!event.shiftKey && document.activeElement === last) {
        event.preventDefault()
        first.focus()
      } else if (!modal.contains(document.activeElement)) {
        event.preventDefault()
        first.focus()
      }
    }
    window.addEventListener("keydown", trapModalFocus)
    return () => {
      observer.disconnect()
      window.removeEventListener("keydown", trapModalFocus)
    }
  }, [])
  const toast = (
    message: string,
    action?: () => void,
    actionLabel = "Undo",
    undoAction?: () => void,
  ) => {
    const id = Date.now() + Math.random()
    setToasts((items) =>
      [...items, { id, message, action, actionLabel, undoAction }].slice(-3),
    )
    window.setTimeout(
      () => setToasts((items) => items.filter((item) => item.id !== id)),
      5000,
    )
  }
  const accountStorageKey = (email: string) =>
    `${DEMO_STORAGE_KEY}:${email.trim().toLowerCase()}`

  const applySavedWorkspacePayload = (
    saved: Record<string, any>,
    accountOwnerName: string,
  ) => {
    const normalizePersonName = (value: string) =>
      value === "Karen Lim" ? "Priya Nair" : value

    if (Array.isArray(saved.tasks)) {
      setTaskData(
        saved.tasks.map((task: TaskRecord) =>
          withCurrentOverdue({
            ...task,
            manager: normalizePersonName(task.manager),
            holder: normalizePersonName(task.holder),
            owner: normalizePersonName(task.owner),
            reviewer: task.reviewer
              ? normalizePersonName(task.reviewer)
              : task.reviewer,
          }),
        ),
      )
    }
    if (Array.isArray(saved.notifications)) {
      setNotifications(
        saved.notifications.map((item: AppNotification) => ({
          ...item,
          person: normalizePersonName(item.person),
        })),
      )
    }
    const savedEngagements = Array.isArray(saved.engagements)
      ? saved.engagements
          .map((e: EngagementRecord) => e?.name)
          .filter((name: unknown): name is string => typeof name === "string")
      : []
    const savedMailboxPending = Array.isArray(saved.mailboxEmails)
      ? saved.mailboxEmails.some(
          (email: MailboxEmail) =>
            !email.resolved &&
            !email.quarantined &&
            (email.type === "Task" || email.type === "Unclear"),
        )
      : false
    if (
      Array.isArray(saved.importedReviewItems) &&
      saved.importedReviewItems.length > 0
    ) {
      setImportedReviewItems(saved.importedReviewItems)
    } else if (!savedMailboxPending) {
      setImportedReviewItems(buildSampleReviewItems(savedEngagements))
    } else {
      setImportedReviewItems([])
    }
    if (Array.isArray(saved.mailboxEmails)) {
      setMailboxEmails(saved.mailboxEmails)
    }
    if (Array.isArray(saved.engagements)) {
      setEngagements(
        saved.engagements.map((engagement: EngagementRecord) => ({
          ...engagement,
          manager: engagement.manager
            ? normalizePersonName(engagement.manager)
            : engagement.manager,
          team: Array.isArray(engagement.team)
            ? engagement.team.map(normalizePersonName)
            : engagement.team,
        })),
      )
    }
    if (saved.config) {
      setConfig({
        ...defaultAppConfig,
        ...saved.config,
        trustedDomains: [
          ...new Set([
            ...defaultAppConfig.trustedDomains,
            ...(saved.config.trustedDomains || []),
          ]),
        ],
        timeZone: DEMO_TIME_ZONE,
      })
    }
    if (saved.viewingPerson) {
      setViewingPerson(normalizePersonName(saved.viewingPerson))
    } else {
      setViewingPerson(accountOwnerName)
    }
    if (typeof saved.lastMailboxScan === "string") {
      const lastScan = new Date(saved.lastMailboxScan)
      setLastMailboxScan(
        Number.isNaN(lastScan.getTime()) ? null : lastScan,
      )
    }
  }

  const initializeFreshWorkspaceForAccount = (account: LinkedAccount) => {
    setTaskData([])
    setNotifications([])
    setImportedReviewItems(buildSampleReviewItems([]))
    setMailboxEmails([])
    setEngagements([])
    setConfig(defaultAppConfig)
  }

  const activateAccountSession = async (params: {
    account: LinkedAccount
    user: OutlookAuthorizedUser
    connected: boolean
    navigateToDashboard?: boolean
  }) => {
    const { account, user, connected, navigateToDashboard = true } = params
    setHydrated(false)
    setActiveAccount(account)
    setOutlookUser(user)
    setOutlookConnected(connected)
    setRole(account.role)
    setViewingPerson(account.name)
    if (connected) {
      setLastMailboxScan(new Date())
    }

    let loadedWorkspace: Record<string, unknown> | null =
      await fetchAccountWorkspace()

    if (!loadedWorkspace) {
      try {
        const scopedRaw = window.localStorage.getItem(
          accountStorageKey(account.email),
        )
        if (scopedRaw) {
          loadedWorkspace = JSON.parse(scopedRaw)
        } else if (
          account.email.toLowerCase() === "priya.n.cla@outlook.com"
        ) {
          const legacyRaw = window.localStorage.getItem(DEMO_STORAGE_KEY)
          if (legacyRaw) {
            loadedWorkspace = JSON.parse(legacyRaw)
          }
        }
      } catch {
        loadedWorkspace = null
      }
    }

    if (loadedWorkspace) {
      applySavedWorkspacePayload(loadedWorkspace, account.name)
    } else {
      initializeFreshWorkspaceForAccount(account)
    }

    setHydrated(true)
    if (navigateToDashboard) {
      setPage((current) =>
        current === "login" ||
        current === "permissions" ||
        current === "onboarding"
          ? "dashboard"
          : current,
      )
    }
  }

  const handleAccountRoleChange = (nextRole: Role) => {
    setRole(nextRole)
    if (activeAccount) {
      const updatedAccount: LinkedAccount = {
        ...activeAccount,
        role: nextRole,
      }
      setActiveAccount(updatedAccount)
      setViewingPerson(activeAccount.name)
      void updateAccountProfileOnServer({ role: nextRole })
    } else {
      setViewingPerson(
        nextRole === "Staff"
          ? "Jamie Tan"
          : nextRole === "Manager"
            ? "Priya Nair"
            : nextRole === "Director / Associate Director"
              ? "David Ong"
              : "Ryan Koh",
      )
    }
  }

  const handleLogout = () => {
    void logoutAccountSession()
    setHydrated(false)
    setActiveAccount(null)
    setOutlookConnected(false)
    setOutlookUser(null)
    setOauthError(null)
    setModal(null)
    setPage("login")
    toast("Signed out of FollowUp AI")
  }

  useEffect(() => {
    const handleOAuthMessage = (event: MessageEvent) => {
      const origin = event.origin
      let isTrustedOrigin = origin === window.location.origin
      if (!isTrustedOrigin) {
        try {
          const parsed = new URL(origin)
          isTrustedOrigin =
            parsed.hostname === "localhost" ||
            parsed.hostname === "127.0.0.1" ||
            parsed.hostname.endsWith(".run.app")
        } catch {
          isTrustedOrigin = false
        }
      }
      if (!isTrustedOrigin) {
        return
      }
      if (event.data?.type === "OAUTH_AUTH_SUCCESS") {
        const token =
          typeof event.data.sessionToken === "string"
            ? event.data.sessionToken
            : ""
        const user: OutlookAuthorizedUser = {
          name: event.data.user?.name || "Microsoft User",
          email: event.data.user?.email || "Outlook Account",
        }
        const incomingAccount = event.data.account as LinkedAccount | undefined
        if (token) {
          setInMemoryOutlookSession(token, user, incomingAccount ?? null)
          void syncOutlookCookieSession(token)
          setOauthError(null)
          if (incomingAccount) {
            void activateAccountSession({
              account: incomingAccount,
              user,
              connected: true,
              navigateToDashboard: true,
            })
            toast(
              event.data.isNewAccount
                ? `Created account for ${incomingAccount.email}`
                : `Signed in as ${incomingAccount.name} (${incomingAccount.email})`,
            )
          } else {
            void fetchCurrentAccountSession().then((session) => {
              if (session.authenticated && session.account && session.user) {
                void activateAccountSession({
                  account: session.account,
                  user: session.user,
                  connected: session.outlookConnected,
                  navigateToDashboard: true,
                })
                toast(`Signed in as ${session.user.email}`)
              } else {
                setOutlookUser(user)
                setOutlookConnected(true)
                setLastMailboxScan(new Date())
              }
            })
          }
        }
      } else if (event.data?.type === "OAUTH_AUTH_ERROR") {
        const errMsg =
          typeof event.data.error === "string"
            ? event.data.error
            : "Outlook authorization failed"
        setOauthError(errMsg)
        toast(errMsg)
      }
    }
    window.addEventListener("message", handleOAuthMessage)
    return () => window.removeEventListener("message", handleOAuthMessage)
  }, [])

  useEffect(() => {
    void fetchCurrentAccountSession().then((session) => {
      if (session.authenticated && session.account && session.user) {
        void activateAccountSession({
          account: session.account,
          user: session.user,
          connected: session.outlookConnected,
          navigateToDashboard: true,
        })
      }
    })
  }, [])

  useEffect(() => {
    let cancelled = false
    if (!outlookConnected) {
      setLiveCalendarEvents([])
      setLiveCalendarMeeting(null)
      return
    }
    void fetchLiveOutlookCalendar().then((events) => {
      if (cancelled) return
      setLiveCalendarEvents(events)
      const now = Date.now()
      const upcomingMeeting = events
        .filter((event) => new Date(event.start).getTime() > now)
        .sort(
          (left, right) =>
            new Date(left.start).getTime() - new Date(right.start).getTime(),
        )[0]
      setLiveCalendarMeeting(upcomingMeeting || null)
    })
    return () => {
      cancelled = true
    }
  }, [outlookConnected])

  useEffect(() => {
    if (!hydrated || !activeAccount) return
    const payload = {
      tasks: taskData,
      notifications,
      importedReviewItems,
      mailboxEmails,
      engagements,
      config,
      role,
      viewingPerson,
      lastMailboxScan: lastMailboxScan?.toISOString() || null,
    }
    try {
      window.localStorage.setItem(
        accountStorageKey(activeAccount.email),
        JSON.stringify(payload),
      )
    } catch {
      // Ignore quota and privacy-mode failures.
    }
    const timer = window.setTimeout(() => {
      void saveAccountWorkspace(payload)
    }, 350)
    return () => window.clearTimeout(timer)
  }, [
    hydrated,
    activeAccount,
    taskData,
    notifications,
    importedReviewItems,
    mailboxEmails,
    engagements,
    config,
    role,
    viewingPerson,
    lastMailboxScan,
  ])

  useEffect(() => {
    if (!hydrated) return
    setNotifications((current) => {
      const { next, changed } = syncDueDateNotifications(taskData, current)
      return changed ? next : current
    })
  }, [hydrated, taskData])

  const handlePreviewDueReminders = () => {
    const dueInTwoDays = sgDateKeyOffset(2)
    const dueTomorrow = sgDateKeyOffset(1)
    const nowIso = new Date().toISOString()
    const samples: TaskRecord[] = [
      {
        id: 9901,
        title: "Send FY25 audit bank confirmation follow-up",
        engagement: "Client A · FY25 Audit",
        owner: viewingPerson,
        manager: viewingPerson,
        due: dueInTwoDays,
        status: "To do",
        priority: "High",
        holder: viewingPerson,
        type: "Client follow-up",
        overdue: false,
        history: [
          {
            id: Date.now() + 1,
            category: "Deadline",
            actor: viewingPerson,
            role,
            at: nowIso,
            change: `Due date set to ${dueInTwoDays} (2 days left)`,
            reason: "Preview sample for 2-day hourglass reminder.",
            source: "Reminder",
          },
        ],
      },
      {
        id: 9902,
        title: "Finalise PBC trial balance review notes",
        engagement: "Client B · Statutory Audit",
        owner: viewingPerson,
        manager: viewingPerson,
        due: dueTomorrow,
        status: "In progress",
        priority: "High",
        holder: viewingPerson,
        type: "Review",
        overdue: false,
        history: [
          {
            id: Date.now() + 2,
            category: "Deadline",
            actor: viewingPerson,
            role,
            at: nowIso,
            change: `Due date set to ${dueTomorrow} (1 day left)`,
            reason: "Preview sample for 1-day follow-up reminder (still In progress).",
            source: "Reminder",
          },
        ],
      },
    ]
    setTaskData((items) => {
      const existingIds = new Set(items.map((item) => item.id))
      const toAdd = samples.filter((s) => !existingIds.has(s.id))
      return toAdd.length ? [...toAdd, ...items] : items
    })
    setNotify(true)
    toast("Added 2 sample tasks (2d left & 1d left). Mark one Completed to stop its reminder.")
  }

  const resetDemoData = () => {
    if (activeAccount) {
      initializeFreshWorkspaceForAccount(activeAccount)
      setRole(activeAccount.role)
      setViewingPerson(activeAccount.name)
      try {
        window.localStorage.removeItem(accountStorageKey(activeAccount.email))
      } catch {
        // Ignore
      }
    } else {
      void disconnectOutlookSession()
      setOutlookUser(null)
      setTaskData([])
      setNotifications([])
      setImportedReviewItems(buildSampleReviewItems([]))
      setMailboxEmails([])
      setEngagements([])
      setConfig(defaultAppConfig)
      setOutlookConnected(false)
      setLastMailboxScan(null)
      setRole("Manager")
      setViewingPerson("Priya Nair")
      try {
        window.localStorage.removeItem(DEMO_STORAGE_KEY)
      } catch {
        // Reset still succeeds in memory.
      }
    }
    setFocusTaskId(null)
    setModalTask(null)
    setResetVersion((value) => value + 1)
    toast("Workspace data reset for current account")
  }
  const createEngagement = (engagement: EngagementRecord) => {
    if (
      engagements.some(
        (item) => item.name.toLowerCase() === engagement.name.toLowerCase(),
      )
    )
      return false
    setEngagements((items) => [...items, engagement])
    return true
  }
  const changeTask = (next: TaskRecord) => {
    const previous = taskData.find((item) => item.id === next.id)
    setTaskData((items) =>
      items.map((item) => (item.id === next.id ? next : item)),
    )
    if (previous && previous.status !== next.status && next.status !== "Completed") {
      const recipient =
        next.status === "With colleague for review"
          ? next.reviewer || next.manager
          : next.owner
      setNotifications((items) => [
        ...items,
        {
          id: Date.now(),
          person: recipient,
          title: `${next.title}: ${next.status}`,
          taskId: next.id,
          unread: true,
          createdAt: new Date().toISOString(),
          kind: "status",
        },
      ])
    }
  }
  const updateTeamTask = (
    action: "reassign" | "close",
    task: TaskRecord,
    newOwner?: string,
  ) => {
    const actor =
      role === "Director / Associate Director" ? "David Ong" : "Priya Nair"
    const nextOwner = action === "reassign" && newOwner ? newOwner : task.owner
    const next: TaskRecord = {
      ...task,
      owner: nextOwner,
      holder: action === "reassign" ? nextOwner : task.holder,
      status: action === "close" ? "Completed" : task.status,
      overdue: action === "close" ? false : task.overdue,
      reassignmentCount:
        action === "reassign"
          ? (task.reassignmentCount || 0) + 1
          : task.reassignmentCount,
      history: [
        ...(task.history || []),
        {
          id: Date.now(),
          category: action === "reassign" ? "Owner and holder" : "Status",
          actor,
          role,
          at: new Date().toISOString(),
          change:
            action === "reassign"
              ? `Owner changed from ${task.owner} to ${nextOwner}`
              : "Status changed to Completed",
          reason:
            action === "reassign"
              ? "Team workload reassignment"
              : "Closed from overdue chase list",
          source: "Manual change",
        },
      ],
    }
    changeTask(next)
    setModalTask(null)
  }
  const approveTaskFromReview = (details: {
    title: string
    owner: string
    deadline: string
    priority: string
    project: string
  }) => {
    if (
      !details.project ||
      details.project === "Needs selection" ||
      taskData.some((task) => task.title === details.title)
    )
      return null
    const id = ++nextTaskIdRef.current
    const manager =
      engagements.find((engagement) => engagement.name === details.project)
        ?.manager || viewingPerson
    const task: TaskRecord = {
      id,
      title: details.title,
      engagement: details.project,
      owner: details.owner,
      manager,
      due: details.deadline,
      status: "To do",
      priority: details.priority,
      holder: details.owner,
      type: "Internal",
      reviewer: viewingPerson,
      sourceEmail: "Source email · Outlook",
      history: [
        {
          id: Date.now(),
          category: "Status",
          actor: viewingPerson,
          role,
          at: new Date().toISOString(),
          change: `Approved by ${viewingPerson}, AI suggestion approved`,
          reason: "AI suggestion approved",
          source: "AI suggestion approved",
        },
      ],
    }
    setTaskData((items) => [...items, task])
    const projectDirectors = PEOPLE.filter(
      (person) =>
        person.role === "Director" && person.projects.includes(details.project),
    ).map((person) => person.name)
    const recipients = new Set([
      details.owner,
      viewingPerson,
      ...projectDirectors,
    ])
    setNotifications((items) => [
      ...items,
      ...Array.from(recipients).map((person, index) => ({
        id: id * 10 + index,
        person,
        title:
          person === details.owner
            ? `New task assigned: ${details.title}`
            : `New task created: ${details.title}`,
        taskId: id,
        unread: true,
        createdAt: new Date().toISOString(),
        kind: "status" as const,
      })),
    ])
    return id
  }
  const undoApprovedTask = (taskId: number) => {
    setTaskData((items) => items.filter((task) => task.id !== taskId))
    setNotifications((items) =>
      items.filter((notification) => notification.taskId !== taskId),
    )
  }
  const deleteTask = (taskId: number) => {
    const removedTask = taskData.find((task) => task.id === taskId)
    if (!removedTask) return
    const removedNotifications = notifications.filter(
      (notification) => notification.taskId === taskId,
    )
    setTaskData((items) => items.filter((task) => task.id !== taskId))
    setNotifications((items) =>
      items.filter((notification) => notification.taskId !== taskId),
    )
    if (focusTaskId === taskId) {
      setFocusTaskId(null)
    }
    if (modalTask?.id === taskId) {
      setModalTask(null)
    }
    toast(
      `Deleted "${removedTask.title}"`,
      () => {
        setTaskData((items) =>
          items.some((task) => task.id === removedTask.id)
            ? items
            : [removedTask, ...items],
        )
        if (removedNotifications.length) {
          setNotifications((items) => {
            const existingIds = new Set(items.map((n) => n.id))
            const restore = removedNotifications.filter(
              (n) => !existingIds.has(n.id),
            )
            return restore.length ? [...restore, ...items] : items
          })
        }
      },
      "Undo",
    )
  }
  const sendImportedToReview = (items: ImportedReviewItem[]) => {
    const existing = new Set(importedReviewItems.map((item) => item.id))
    const additions = items.filter((item) => !existing.has(item.id))
    if (!additions.length) return
    setImportedReviewItems((current) => [...current, ...additions])
    setNotifications((current) => [
      ...current,
      {
        id: Date.now(),
        person: viewingPerson,
        title: `${additions.length} imported suggestion${
          additions.length === 1 ? "" : "s"
        } ready for review`,
        unread: true,
        createdAt: new Date().toISOString(),
      },
    ])
  }
  const activateMeetingReminder = (showPopup = true) => {
    if (!outlookConnected || !liveCalendarMeeting) return
    if (meetingSnoozeTimerRef.current !== null) {
      window.clearTimeout(meetingSnoozeTimerRef.current)
      meetingSnoozeTimerRef.current = null
    }
    setMeetingReminderActive((active) => {
      if (!active)
        setNotifications((current) => [
          ...current,
          {
            id: Date.now(),
            person: viewingPerson,
            title: `Meeting prep in ${config.reminderLeadMinutes} minutes`,
            unread: true,
            createdAt: new Date().toISOString(),
          },
        ])
      return true
    })
    if (showPopup) {
      setMeetingPopupDismissed(false)
      setMeetingPopupOpen(true)
    }
  }
  useEffect(
    () => () => {
      if (meetingSnoozeTimerRef.current !== null) {
        window.clearTimeout(meetingSnoozeTimerRef.current)
      }
    },
    [],
  )
  useEffect(() => {
    const inWorkspace =
      page !== "login" && page !== "permissions" && page !== "onboarding"
    if (
      !inWorkspace ||
      !outlookConnected ||
      !liveCalendarMeeting ||
      role === "Admin / IT"
    ) {
      autoMeetingTriggeredRef.current = false
      setMeetingPopupOpen(false)
      return
    }
    if (meetingPopupDismissed || autoMeetingTriggeredRef.current) return
    const meetingStart = new Date(liveCalendarMeeting.start).getTime()
    if (!Number.isFinite(meetingStart) || meetingStart <= Date.now()) return
    const reminderAt = meetingStart - config.reminderLeadMinutes * 60_000
    const timer = window.setTimeout(() => {
      autoMeetingTriggeredRef.current = true
      activateMeetingReminder(true)
    }, Math.max(0, reminderAt - Date.now()))
    return () => window.clearTimeout(timer)
  }, [
    page,
    role,
    meetingPopupDismissed,
    outlookConnected,
    liveCalendarMeeting?.id,
    liveCalendarMeeting?.start,
    config.reminderLeadMinutes,
  ])
  const mailboxFlaggedCount = mailboxEmails.filter(
    (email) => email.risk !== "Safe" && !email.quarantined && !email.resolved,
  ).length
  const takeOwnership = (engagementName: string, manager: string) => {
    const engagement = engagements.find((item) => item.name === engagementName)
    if (
      !engagement ||
      (engagement.restricted && !engagement.team.includes(manager))
    ) {
      toast("Add to engagement first")
      return
    }
    setEngagements((items) =>
      items.map((item) =>
        item.name === engagementName
          ? {
              ...item,
              manager,
              team: item.team.includes(manager)
                ? item.team
                : [...item.team, manager],
            }
          : item,
      ),
    )
    setOwnershipAudit((items) =>
      items.includes(engagementName) ? items : [...items, engagementName],
    )
  }
  const body = useMemo(() => {
    const p = { toast, setModal }
    const actor =
      activeAccount?.name ||
      (role === "Manager"
        ? "Priya Nair"
        : role === "Director / Associate Director"
          ? "David Ong"
          : role === "Admin / IT"
            ? "Ryan Koh"
            : "Jamie Tan")
    const ownedEngagements = engagements
      .filter((engagement) => engagement.manager === actor)
      .map((engagement) => engagement.name)
    switch (page) {
      case "dashboard":
        if (role === "Admin / IT")
          return <NoPermission area="Task content" nav={setPage} />
        return (
          <Dashboard
            role={role}
            nav={setPage}
            reviewCount={reviewCount}
            reviewCompleted={reviewCompleted}
            checkedOverdue={checkedOverdue}
            setCheckedOverdue={setCheckedOverdue}
            reminderConfigured={reminderConfigured}
            taskData={taskData}
            outlookConnected={outlookConnected}
            lastSynced={lastMailboxScan}
            upcomingMeeting={liveCalendarMeeting}
            engagementCount={engagements.length}
            onMeetingPrep={() => activateMeetingReminder(true)}
            onCheckMailbox={() => setPage("mailbox")}
            currentPerson={viewingPerson}
            {...p}
          />
        )
      case "review":
        if (role === "Staff")
          return <NoPermission area="Review queue" nav={setPage} />
        if (role === "Admin / IT") return <AdminReviewBoundary nav={setPage} />
        return (
          <Review
            key={`review-${resetVersion}`}
            role={role}
            nav={setPage}
            reviewCount={reviewCount}
            ownedEngagements={ownedEngagements}
            importedItems={importedReviewItems}
            mailboxEmails={mailboxEmails}
            mailboxFlaggedCount={mailboxFlaggedCount}
            onApproveTask={approveTaskFromReview}
            onResolveSuggestion={(source, sourceId, resolved) => {
              if (source === "mailbox") {
                setMailboxEmails((items) =>
                  items.map((email) =>
                    String(email.id) === sourceId
                      ? { ...email, resolved }
                      : email,
                  ),
                )
              } else {
                setImportedReviewItems((items) =>
                  items.map((item) =>
                    item.id === sourceId
                      ? { ...item, reviewed: resolved }
                      : item,
                  ),
                )
              }
            }}
            onUndoApprovedTask={undoApprovedTask}
            onViewTask={(taskId) => {
              setFocusTaskId(taskId)
              setFocusTaskNonce((n) => n + 1)
              setPage("tasks")
            }}
            onLoadSampleReview={() => {
              const additions = buildSampleReviewItems(ownedEngagements)
              setImportedReviewItems((current) => {
                const existing = new Set(current.map((entry) => entry.id))
                const fresh = additions.filter((entry) => !existing.has(entry.id))
                if (!fresh.length) {
                  return current.map((entry) =>
                    entry.id.startsWith("sample-review-")
                      ? { ...entry, reviewed: false }
                      : entry,
                  )
                }
                return [...fresh, ...current]
              })
              toast("Loaded 8 sample task allocations in Review queue")
            }}
            {...p}
          />
        )
      case "tasks":
        if (role === "Admin / IT")
          return <NoPermission area="Task content" nav={setPage} />
        return (
          <Tasks
            key={`${role}-${viewingPerson}-${focusTaskId || "none"}-${focusTaskNonce}-${resetVersion}`}
            role={role}
            reminderInterval={reminderInterval}
            taskData={taskData}
            onTaskChange={changeTask}
            onDeleteTask={deleteTask}
            nav={setPage}
            currentPerson={viewingPerson}
            initialTaskId={focusTaskId}
            {...p}
          />
        )
      case "team":
        if (role === "Admin / IT")
          return <NoPermission area="Task content" nav={setPage} />
        if (role === "Staff")
          return <NoPermission area="Team controls" nav={setPage} />
        return (
          <Team
            role={role}
            taskData={taskData}
            engagements={engagements}
            onTaskModal={(nextModal, task) => {
              setModalTask(task)
              setModal(nextModal)
            }}
            {...p}
          />
        )
      case "engagements":
        if (role === "Admin / IT")
          return <NoPermission area="Task content" nav={setPage} />
        return (
          <Engagements
            role={role}
            toast={toast}
            nav={setPage}
            engagements={engagements}
            onTakeOwnership={takeOwnership}
            ownershipAudit={ownershipAudit}
            taskData={taskData}
            onTaskChange={changeTask}
            currentPerson={viewingPerson}
          />
        )
      case "calendar":
        if (role === "Admin / IT")
          return <NoPermission area="Task content" nav={setPage} />
        return (
          <CalendarPage
            taskData={taskData}
            onTaskChange={changeTask}
            nav={setPage}
            config={config}
            onReminder={activateMeetingReminder}
            outlookConnected={outlookConnected}
            lastSynced={lastMailboxScan}
            onConnectionChange={setOutlookConnected}
            onSynced={setLastMailboxScan}
            calendarEvents={liveCalendarEvents}
            onCalendarEventsChange={setLiveCalendarEvents}
            {...p}
          />
        )
      case "reports":
        if (role === "Admin / IT")
          return <NoPermission area="Task content" nav={setPage} />
        return (
          <Reports
            taskData={taskData}
            engagements={engagements}
            mailboxEmails={mailboxEmails}
            {...p}
          />
        )
      case "settings":
        if (role === "Staff")
          return <NoPermission area="Settings" nav={setPage} />
        return (
          <Settings
            key="settings"
            nav={setPage}
            role={role}
            reminderInterval={reminderInterval}
            setReminderInterval={setReminderInterval}
            engagements={engagements}
            onCreateEngagement={createEngagement}
            ownershipAudit={ownershipAudit}
            onReminderSaved={() => setReminderConfigured(true)}
            outlookConnected={outlookConnected}
            config={config}
            setConfig={setConfig}
            blockedEmailCount={mailboxFlaggedCount}
            taskData={taskData}
            mailboxEmails={mailboxEmails}
            {...p}
          />
        )
      case "security":
        if (role === "Staff")
          return <NoPermission area="Security Centre" nav={setPage} />
        return (
          <Settings
            key="security"
            nav={setPage}
            role={role}
            reminderInterval={reminderInterval}
            setReminderInterval={setReminderInterval}
            engagements={engagements}
            onCreateEngagement={createEngagement}
            ownershipAudit={ownershipAudit}
            onReminderSaved={() => setReminderConfigured(true)}
            outlookConnected={outlookConnected}
            config={config}
            setConfig={setConfig}
            blockedEmailCount={mailboxFlaggedCount}
            taskData={taskData}
            mailboxEmails={mailboxEmails}
            initialTab="Security Centre"
            {...p}
          />
        )
      case "audit":
        if (role === "Staff")
          return <NoPermission area="Audit log" nav={setPage} />
        return (
          <Settings
            key="audit"
            nav={setPage}
            role={role}
            reminderInterval={reminderInterval}
            setReminderInterval={setReminderInterval}
            engagements={engagements}
            onCreateEngagement={createEngagement}
            ownershipAudit={ownershipAudit}
            onReminderSaved={() => setReminderConfigured(true)}
            outlookConnected={outlookConnected}
            config={config}
            setConfig={setConfig}
            blockedEmailCount={mailboxFlaggedCount}
            taskData={taskData}
            mailboxEmails={mailboxEmails}
            initialTab="Audit log"
            {...p}
          />
        )
      case "outlook":
        return (
          <OutlookConsent
            nav={setPage}
            connected={outlookConnected}
            authorizedUser={outlookUser}
            oauthError={oauthError}
            onClearOAuthError={() => setOauthError(null)}
            setConnected={(connected) => {
              setOutlookConnected(connected)
              if (connected) {
                setLastMailboxScan(new Date())
              } else {
                setOutlookUser(null)
              }
            }}
            onExtract={(text) => {
              setOutlookSelectedText(text)
              setPage("import")
            }}
            onScan={() => setPage("mailbox")}
          />
        )
      case "import":
        return (
          <ImportPage
            toast={toast}
            nav={setPage}
            config={config}
            history={importHistory}
            setHistory={setImportHistory}
            onSendToReview={sendImportedToReview}
            initialText={outlookSelectedText}
            onScanMailbox={() => setPage("mailbox")}
          />
        )
      case "mailbox":
        return (
          <MailboxFlow
            key={role}
            role={role}
            emails={mailboxEmails}
            setEmails={setMailboxEmails}
            nav={setPage}
            toast={toast}
            config={config}
            outlookConnected={outlookConnected}
            outlookUser={outlookUser}
            onAuthorizeOutlook={() => setPage("outlook")}
            onSendToReview={sendImportedToReview}
            onScanComplete={setLastMailboxScan}
          />
        )
      case "scope":
        return <Scope toast={toast} nav={setPage} />
      case "edge":
        return <EdgeCaseLab toast={toast} nav={setPage} />
      case "aiLab":
        return <AITestLab toast={toast} />
      case "askAi":
        return (
          <AskAI
            outlookConnected={outlookConnected}
            outlookUser={outlookUser}
            accountUser={
              activeAccount
                ? { name: activeAccount.name, email: activeAccount.email }
                : null
            }
            appRole={role}
            oauthError={oauthError}
            onClearOAuthError={() => setOauthError(null)}
            onDisconnectOutlook={() => {
              void disconnectOutlookSession()
              setOutlookConnected(false)
              if (activeAccount) {
                setActiveAccount({ ...activeAccount, outlookLinked: false })
              }
            }}
            toast={toast}
          />
        )
      case "notfound":
        return <NotFound nav={setPage} />
      default:
        return null
    }
  }, [
    page,
    role,
    reviewCount,
    reviewCompleted,
    checkedOverdue,
    reminderConfigured,
    reminderInterval,
    engagements,
    ownershipAudit,
    taskData,
    outlookConnected,
    outlookUser,
    activeAccount,
    oauthError,
    config,
    importHistory,
    importedReviewItems,
    outlookSelectedText,
    mailboxEmails,
    lastMailboxScan,
    viewingPerson,
  ])
  if (page === "login")
    return (
      <>
        <Login
          setPage={setPage}
          setModal={setModal}
          oauthError={oauthError}
          onClearOAuthError={() => setOauthError(null)}
          onDemoAuthenticated={({
            account,
            user,
            outlookConnected: connected,
            isNewAccount,
          }) => {
            void activateAccountSession({
              account,
              user,
              connected,
              navigateToDashboard: true,
            })
            toast(
              isNewAccount
                ? `Created account for ${account.email}`
                : `Signed in as ${account.name} (${account.email})`,
            )
          }}
        />
        {modal && (
          <ModalView
            modal={modal}
            close={() => setModal(null)}
            toast={toast}
            nav={setPage}
            onLogout={handleLogout}
          />
        )}
      </>
    )
  if (page === "permissions")
    return (
      <Permissions
        setPage={setPage}
        onConnect={() => {
          setOutlookConnected(true)
          setLastMailboxScan(new Date())
        }}
      />
    )
  if (page === "onboarding") return <Onboarding setPage={setPage} />
  return (
    <AppShell
      page={page}
      setPage={setPage}
      role={role}
      setRole={setRole}
      outlookConnected={outlookConnected}
      taskData={taskData}
      mailboxEmails={mailboxEmails}
      engagements={engagements}
      notify={notify}
      setNotify={setNotify}
      toast={toast}
      offline={offline}
      setOffline={setOffline}
      notifyCount={notifyCount}
      reviewCount={reviewCount}
      setModal={setModal}
      config={config}
      meetingReminderActive={meetingReminderActive}
      viewingPerson={viewingPerson}
      setViewingPerson={setViewingPerson}
      onResetDemo={resetDemoData}
      notifications={notifications}
      setNotifications={setNotifications}
      onOpenTask={(taskId) => {
        setFocusTaskId(taskId)
        setFocusTaskNonce((n) => n + 1)
        setPage("tasks")
      }}
      onOpenMeetingReminder={() => activateMeetingReminder(true)}
      onPreviewDueReminders={handlePreviewDueReminders}
      activeAccount={activeAccount}
      onRoleChange={handleAccountRoleChange}
    >
      {body}
      {meetingPopupOpen && outlookConnected && liveCalendarMeeting && role !== "Admin / IT" && (() => {
        const meetingTitle = liveCalendarMeeting.title
        const meetingLocation = liveCalendarMeeting.location || "Location not provided"
        const meetingTimeLabel = `${formatSingaporeTime(liveCalendarMeeting.start, {
          weekday: "short",
          day: "numeric",
          month: "short",
          hour: "numeric",
          minute: "2-digit",
        })} SGT`
        const meetingAttendees = liveCalendarMeeting.organizer
          ? `Organiser: ${liveCalendarMeeting.organizer}`
          : "No organiser details available"
        const prepTasks = taskData
        const overdueCount = prepTasks.filter((t) => t.overdue).length
        const waitingCount = prepTasks.filter(
          (t) => t.status === "With client for review",
        ).length
        const decisionCount = prepTasks.filter(
          (t) => t.status === "Pending clarification",
        ).length
        return (
          <aside
            className="meeting-popup card"
            role="dialog"
            aria-modal="false"
            aria-label={`${config.reminderLeadMinutes}-minute meeting reminder`}
          >
            <div className="meeting-popup-head">
              <span className="meeting-popup-pill">
                <Icon name="clock" size={13} />
                Starting in {config.reminderLeadMinutes} min
              </span>
              <button
                type="button"
                className="icon-btn"
                aria-label="Dismiss meeting reminder"
                onClick={() => {
                  setMeetingPopupOpen(false)
                  setMeetingPopupDismissed(true)
                }}
              >
                <Icon name="x" size={14} />
              </button>
            </div>
            <div className="meeting-popup-body">
              <h3>{meetingTitle}</h3>
              <p className="meeting-popup-meta">
                {meetingTimeLabel} · {meetingLocation}
              </p>
              <p className="meeting-popup-attendees">{meetingAttendees}</p>
              <div className="meeting-popup-stats tabular-nums">
                <span>
                  <b>{overdueCount}</b> overdue
                </span>
                <span aria-hidden="true">·</span>
                <span>
                  <b>{waitingCount}</b> with client
                </span>
                <span aria-hidden="true">·</span>
                <span>
                  <b>{decisionCount}</b> need decisions
                </span>
              </div>
            </div>
            <div className="meeting-popup-actions">
              <Button
                onClick={() => {
                  setMeetingPopupOpen(false)
                  setMeetingPopupDismissed(true)
                  setModal("meeting")
                }}
              >
                Open meeting prep
              </Button>
              <Button
                kind="secondary"
                onClick={() => {
                  setMeetingPopupOpen(false)
                  setMeetingPopupDismissed(true)
                  meetingSnoozeTimerRef.current = window.setTimeout(() => {
                    meetingSnoozeTimerRef.current = null
                    setMeetingPopupDismissed(false)
                    setMeetingPopupOpen(true)
                  }, 5 * 60 * 1000)
                  toast("Meeting reminder snoozed for 5 minutes")
                }}
              >
                Snooze 5 min
              </Button>
            </div>
          </aside>
        )
      })()}
      {modal && (
        <ModalView
          modal={modal}
          close={() => {
            setModal(null)
            setModalTask(null)
          }}
          toast={toast}
          nav={setPage}
          taskData={taskData}
          targetTask={modalTask}
          onTaskAction={updateTeamTask}
          onLogout={handleLogout}
        />
      )}{" "}
      <div className="toast-stack" aria-live="polite">
        {toasts.map((item) => (
          <div className="toast" key={item.id}>
            <span>
              <Icon name="check" />
            </span>
            {item.message}
            {item.action && (
              <button
                className="link"
                onClick={() => {
                  item.action?.()
                  setToasts((items) =>
                    items.filter((toastItem) => toastItem.id !== item.id),
                  )
                }}
              >
                {item.actionLabel}
              </button>
            )}
            {item.undoAction && (
              <button
                className="link"
                onClick={() => {
                  item.undoAction?.()
                  setToasts((items) =>
                    items.filter((toastItem) => toastItem.id !== item.id),
                  )
                }}
              >
                Undo
              </button>
            )}
          </div>
        ))}
      </div>
    </AppShell>
  )
}
