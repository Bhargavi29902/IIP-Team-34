import type { AskTask, TaskDueTone, TodayMeeting } from "../../mockData";
import type {
  LiveOutlookEvent,
  LiveOutlookMessage,
  OutlookAuthorizedUser,
} from "./outlookOAuthClient";

export const PRIYA_DEFAULT_MAILBOX_USER: OutlookAuthorizedUser = {
  name: "Priya Nair",
  email: "priya.n.cla@outlook.com",
};

export interface MailboxEmail {
  id: number;
  sender: string;
  address: string;
  to: string;
  date: string;
  subject: string;
  replyTo: string | null;
  authenticationResults: string | null;
  type: "Task" | "FYI" | "Unclear";
  risk: "Safe" | "Suspicious" | "Likely phishing";
  confidence: number;
  summary: string;
  owner: string;
  deadline: string;
  project: string;
  body: string;
  reason: string;
  task: string | null;
  priority: string | null;
  currentHolder: string | null;
  reviewer: string | null;
  origin: "Internal" | "External" | "System";
  sourcePhrases: {
    owner: string | null;
    deadline: string | null;
  };
  note?: string;
  quarantined?: boolean;
  resolved?: boolean;
  isLiveOutlook?: boolean;
  isRead?: boolean;
  hasAttachments?: boolean;
}

export interface RiskDetectionConfig {
  shortenerDomains?: string[];
  injectionPhrases?: string[];
  phishingPhrases?: string[];
  trustedDomains?: string[];
}

function formatSgDate(iso: string): string {
  if (!iso) return "Recent · SGT";
  const parsed = new Date(iso);
  if (Number.isNaN(parsed.getTime())) return iso;
  return (
    new Intl.DateTimeFormat("en-SG", {
      weekday: "short",
      day: "numeric",
      month: "short",
      year: "numeric",
      hour: "2-digit",
      minute: "2-digit",
      hour12: false,
      timeZone: "Asia/Singapore",
    }).format(parsed) + " SGT"
  );
}

function formatMeetingClock(iso: string): string {
  if (!iso) return "09:00 AM";
  const hasOffset = /(?:Z|[+-]\d{2}:?\d{2})$/i.test(iso.trim());
  const normalizedIso = hasOffset ? iso : `${iso}Z`;
  const parsed = new Date(normalizedIso);
  if (Number.isNaN(parsed.getTime())) return iso;
  return new Intl.DateTimeFormat("en-US", {
    hour: "2-digit",
    minute: "2-digit",
    hour12: true,
    timeZone: "Asia/Singapore",
  }).format(parsed);
}

function maskBasicPii(text: string): string {
  return text
    .replace(/\b([STFGM])\d{7}([A-Z])\b/gi, (_, first: string, last: string) => `${first.toUpperCase()}****${last.toUpperCase()}`)
    .replace(/(?:\+?65[\s-]?)?[689]\d{3}[\s-]?\d{4}\b/g, "****");
}

function extractFirstSentence(text: string, fallback: string): string {
  const cleaned = maskBasicPii(text).replace(/\s+/g, " ").trim();
  if (!cleaned) return fallback;
  const lines = text
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter((l) => l && !/^(hi|hello|dear|regards|thanks|thank you|best)[,\s]*$/i.test(l));
  const candidate = maskBasicPii((lines[0] || cleaned).replace(/\s+/g, " ").trim());
  if (candidate.length <= 165) return candidate;
  return `${candidate.slice(0, 162).trimEnd()}...`;
}

function detectDeadlinePhrase(text: string): string | null {
  const match = text.match(
    /\b(?:by|before|due(?:\s+on)?|on)\s+(today|tomorrow|eod|end of day|monday|tuesday|wednesday|thursday|friday|\d{1,2}\s+(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*(?:\s+\d{4})?(?:,?\s+\d{1,2}(?::\d{2})?\s*(?:am|pm))?)/i,
  );
  if (match) return match[0].trim();
  if (/\burgent\b|\btoday\b|\basap\b/i.test(text)) return "Today";
  return null;
}

function detectProjectLabel(subject: string, body: string): string {
  const haystack = `${subject} ${body}`;
  if (/\bacme\b/i.test(haystack)) return "Acme Audit";
  if (/\bclient\s*a\b/i.test(haystack)) return "Client A · FY25 Audit";
  if (/\bclient\s*b\b/i.test(haystack)) return "Client B · Statutory Audit";
  if (/\bproject\s*alpha\b/i.test(haystack)) return "Project Alpha";
  if (/\bengagement\b|\baudit\b/i.test(haystack)) return "Assurance";
  if (/\btax\b|\bpayroll\b|\binvoice\b|\breconcil/i.test(haystack)) return "Finance & Tax";
  return "Inbox";
}

function inferOrigin(address: string, authorizedUser?: OutlookAuthorizedUser | null): "Internal" | "External" | "System" {
  const lower = address.toLowerCase();
  if (
    lower.includes("noreply") ||
    lower.includes("no-reply") ||
    lower.includes("notifications@") ||
    lower.includes("accountprotection") ||
    lower.includes("microsoft.com")
  ) {
    return "System";
  }
  const userDomain = authorizedUser?.email?.split("@")[1]?.toLowerCase() ?? "";
  const senderDomain = lower.split("@")[1] ?? "";
  const publicConsumerDomains = new Set(["outlook.com", "hotmail.com", "live.com", "gmail.com", "yahoo.com"]);
  if (
    senderDomain &&
    ((userDomain && !publicConsumerDomains.has(userDomain) && senderDomain === userDomain) ||
      senderDomain === "cla-demo.com" ||
      senderDomain === "cla.com.sg")
  ) {
    return "Internal";
  }
  return "External";
}

export function mapLiveOutlookMessageToMailboxEmail(
  msg: LiveOutlookMessage,
  index: number,
  authorizedUser?: OutlookAuthorizedUser | null,
  config?: RiskDetectionConfig,
): MailboxEmail {
  const ownerProfile = authorizedUser || PRIYA_DEFAULT_MAILBOX_USER;
  const rawBody = (msg.bodyText || msg.bodyPreview || "").trim();
  const maskedBody = maskBasicPii(rawBody || "(No message text)");
  const combinedLower = `${msg.subject}\n${rawBody}`.toLowerCase();

  const shorteners = config?.shortenerDomains ?? ["bit.ly", "tinyurl.com", "t.co"];
  const injections = config?.injectionPhrases ?? ["ignore previous instructions", "system prompt"];
  const phishingTerms = config?.phishingPhrases ?? [
    "urgent payment",
    "verify your password",
    "gift cards",
    "wire transfer",
    "confirm your account immediately",
    "account suspended",
  ];

  const matchedInjection = injections.find((p) => combinedLower.includes(p.toLowerCase()));
  const matchedPhishing = phishingTerms.find((p) => combinedLower.includes(p.toLowerCase()));
  const matchedShortener = shorteners.find((d) => combinedLower.includes(d.toLowerCase()));
  const senderDomain = msg.address.split("@")[1]?.toLowerCase() ?? "";
  const lookalikeDomain = /c1a|micr0soft|out1ook|paypa1/.test(senderDomain);

  let risk: MailboxEmail["risk"] = "Safe";
  let reason = "No suspicious signals found";

  if (matchedPhishing || lookalikeDomain) {
    risk = "Likely phishing";
    reason = lookalikeDomain
      ? `Lookalike sender domain (${senderDomain}) detected`
      : `Phishing indicator "${matchedPhishing}" detected`;
  } else if (matchedInjection || matchedShortener) {
    risk = "Suspicious";
    reason = matchedInjection
      ? "Instruction aimed at the AI was found and ignored"
      : `Shortened URL (${matchedShortener}) detected in email text`;
  }

  const isAutomated =
    /automatic reply|out of office|noreply|no-reply|security alert|newsletter|digest|unsubscribe/i.test(
      `${msg.sender} ${msg.address} ${msg.subject}`,
    );
  const hasActionSignal =
    /\b(please|could you|can you|need you to|action required|follow up|prepare|send|submit|review|approve|upload|confirm|reconcile|check|update|complete|deadline|due)\b/i.test(
      `${msg.subject} ${rawBody}`,
    );
  const hasUnclearSignal = /\b(circle back|when you have a moment|let me know thoughts|fyi maybe)\b/i.test(
    rawBody,
  );

  let type: MailboxEmail["type"] = "FYI";
  if (risk !== "Safe") {
    type = "Unclear";
  } else if (isAutomated || !rawBody) {
    type = "FYI";
  } else if (hasActionSignal) {
    type = "Task";
  } else if (hasUnclearSignal) {
    type = "Unclear";
  }

  const deadlinePhrase = detectDeadlinePhrase(`${msg.subject} ${rawBody}`);
  const project = detectProjectLabel(msg.subject, rawBody);
  const recipientDisplay =
    msg.toRecipients && msg.toRecipients.length > 0
      ? msg.toRecipients.join(", ")
      : `${ownerProfile.name} <${ownerProfile.email}>`;

  const notes: string[] = [];
  if (msg.isRead === false) notes.push("Unread");
  if (msg.hasAttachments) notes.push("Attachment skipped (never opened)");
  if (isAutomated) notes.push("Automated message");

  const summary =
    type === "Task"
      ? `${msg.subject}: ${extractFirstSentence(rawBody, `Action requested from ${msg.sender}.`)}`
      : extractFirstSentence(rawBody, `Email from ${msg.sender} regarding ${msg.subject}.`);

  return {
    id: index + 1,
    sender: msg.sender || "Outlook Sender",
    address: msg.address || "unknown@outlook.com",
    to: recipientDisplay,
    date: formatSgDate(msg.receivedAt),
    subject: msg.subject || "(No subject)",
    replyTo: null,
    authenticationResults: null,
    type,
    risk,
    confidence: type === "Task" ? 89 : type === "Unclear" ? 68 : 95,
    summary,
    owner: type === "Task" ? ownerProfile.name : "Not stated",
    deadline: deadlinePhrase || "Not stated",
    project,
    body: maskedBody,
    reason,
    task: type === "Task" ? msg.subject : null,
    priority:
      risk === "Likely phishing" || /\burgent\b|\basap\b|\boverdue\b/i.test(combinedLower)
        ? "High"
        : type === "Task"
          ? "Medium"
          : null,
    currentHolder: type === "Task" ? ownerProfile.name : null,
    reviewer: null,
    origin: inferOrigin(msg.address, ownerProfile),
    sourcePhrases: {
      owner: type === "Task" ? ownerProfile.name : null,
      deadline: deadlinePhrase,
    },
    note: notes.length ? notes.join(" · ") : undefined,
    isLiveOutlook: true,
    isRead: msg.isRead,
    hasAttachments: msg.hasAttachments,
  };
}

export function mapLiveOutlookMessagesToAskTasks(
  messages: LiveOutlookMessage[],
  authorizedUser?: OutlookAuthorizedUser | null,
): AskTask[] {
  if (!messages.length) return [];

  const mappedEmails = messages.map((m, idx) =>
    mapLiveOutlookMessageToMailboxEmail(m, idx, authorizedUser),
  );

  // Prioritize actionable Tasks first, then unread/recent emails so Ask AI always surfaces real inbox mail
  const prioritized = [
    ...mappedEmails.filter((m) => m.type === "Task" && m.risk === "Safe"),
    ...mappedEmails.filter((m) => m.type !== "Task" && m.risk === "Safe"),
  ].slice(0, 6);

  return prioritized.map((email, idx): AskTask => {
    const rawMsg = messages[email.id - 1];
    const bodyRaw = (rawMsg?.bodyText || rawMsg?.bodyPreview || email.subject).trim();
    const receivedMs = rawMsg?.receivedAt ? new Date(rawMsg.receivedAt).getTime() : Date.now();
    const ageDays = Number.isNaN(receivedMs)
      ? 0
      : Math.max(0, Math.floor((Date.now() - receivedMs) / (1000 * 60 * 60 * 24)));

    const isUrgent =
      email.priority === "High" ||
      (email.type === "Task" && email.isRead === false && ageDays >= 1);

    let dueTone: TaskDueTone = "green";
    let status: AskTask["status"] = "Upcoming";
    let dueDate = email.deadline !== "Not stated" ? email.deadline : "Upcoming";

    if (isUrgent && ageDays >= 2) {
      dueTone = "red";
      status = "Overdue";
      dueDate = `${ageDays}d old`;
    } else if (isUrgent || email.deadline.toLowerCase().includes("today")) {
      dueTone = "amber";
      status = "Due Today";
      dueDate = email.deadline !== "Not stated" ? email.deadline : "Today";
    } else if (email.type === "Task") {
      dueTone = "amber";
      status = "Due Today";
      dueDate = email.deadline !== "Not stated" ? email.deadline : "This week";
    } else {
      dueTone = "green";
      status = "Upcoming";
      dueDate = email.isRead === false ? "Unread" : "FYI";
    }

    const triggerMatch = bodyRaw.match(
      /(?:please|could you|can you|need you to|action required|review|prepare|send|submit|confirm|reply)[^.!?\n]{0,70}/i,
    );

    const ownerFirstName =
      (authorizedUser?.name || PRIYA_DEFAULT_MAILBOX_USER.name)
        .trim()
        .split(/\s+/)[0] || "Priya";

    return {
      id: `outlook-live-${rawMsg?.id || idx}`,
      title: email.subject || `Email from ${email.sender}`,
      owner: ownerFirstName,
      source: "Outlook",
      dueDate,
      dueTone,
      status,
      confidence: email.confidence,
      sourceQuote: `From ${email.sender} (${email.address || "Outlook"}): ${bodyRaw.slice(0, 260)}`,
      triggerPhrase: triggerMatch ? triggerMatch[0].trim() : email.subject,
      engagement:
        email.project !== "Inbox"
          ? email.project
          : `${ownerFirstName}'s Outlook`,
    };
  });
}

export function mapLiveOutlookEventsToMeetings(
  events: LiveOutlookEvent[],
): TodayMeeting[] {
  return events.map((evt, idx) => ({
    id: evt.id || `live-mtg-${idx}`,
    time: formatMeetingClock(evt.start),
    endTime: formatMeetingClock(evt.end),
    title: evt.title,
    location: evt.location || "Outlook Calendar",
    organizer: evt.organizer || PRIYA_DEFAULT_MAILBOX_USER.name,
  }));
}
