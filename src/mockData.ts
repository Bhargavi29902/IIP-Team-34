export type AskRole = "Manager" | "Staff";
export type TaskSource = "Outlook" | "Teams";
export type TaskDueTone = "red" | "amber" | "green";
export type AskTaskStatus =
  | "Overdue"
  | "Due Today"
  | "Upcoming"
  | "Confirmed"
  | "Done"
  | "Dismissed";

export interface AskTask {
  id: string;
  title: string;
  owner: "Priya" | "Rahul" | "Meera" | "Arun";
  source: TaskSource;
  dueDate: string;
  dueTone: TaskDueTone;
  status: AskTaskStatus;
  confidence: number;
  sourceQuote: string;
  triggerPhrase: string;
  engagement: string;
  confirmed?: boolean;
  edited?: boolean;
  dismissed?: boolean;
}

export interface TodayMeeting {
  id: string;
  time: string;
  endTime: string;
  title: string;
  location: string;
  organizer: string;
  slotTaskId?: string;
}

export interface HandoffNode {
  id: string;
  name: string;
  initials: string;
  role: string;
  timestamp: string;
  email: string;
  isCurrentHolder?: boolean;
  waitingLabel?: string;
}

export interface HandoffChainData {
  title: string;
  nodes: HandoffNode[];
  evidenceQuote: string;
  triggerPhrase: string;
  confidence: number;
  source: TaskSource;
}

export interface ActivityLogEntry {
  id: string;
  time: string;
  user: string;
  action: string;
}

export interface EntraMockUser {
  id: string;
  name: string;
  email: string;
  role: AskRole;
  initials: string;
  signedInAt: string;
}

export const SUGGESTION_CHIPS = [
  "What's in Priya's Outlook inbox?",
  "What's overdue on the Acme audit?",
  "Who is holding up the report?",
  "What does my day look like?",
] as const;

export const ENTRA_MOCK_USERS: Record<AskRole, EntraMockUser> = {
  Manager: {
    id: "entra-mgr-01",
    name: "Priya Nair",
    email: "priya.n.cla@outlook.com",
    role: "Manager",
    initials: "PN",
    signedInAt: "09:05 AM SGT",
  },
  Staff: {
    id: "entra-stf-02",
    name: "Priya",
    email: "priya.n.cla@outlook.com",
    role: "Staff",
    initials: "PN",
    signedInAt: "09:10 AM SGT",
  },
};

export const INITIAL_ASK_TASKS: AskTask[] = [
  {
    id: "task-1",
    title: "Send signed Acme revenue confirmation",
    owner: "Priya",
    source: "Outlook",
    dueDate: "3d late",
    dueTone: "red",
    status: "Overdue",
    confidence: 92,
    sourceQuote:
      "Hi team, please ask Priya (priya.sharma@client.com, +65 9123 4567) to send the signed Acme revenue confirmation before partner sign-off — NRIC ref S9123456A is on the cover sheet.",
    triggerPhrase: "send the signed Acme revenue confirmation",
    engagement: "Acme Audit",
  },
  {
    id: "task-2",
    title: "Reconcile intercompany AP ledger",
    owner: "Rahul",
    source: "Teams",
    dueDate: "2d late",
    dueTone: "red",
    status: "Overdue",
    confidence: 89,
    sourceQuote:
      "@Rahul (rahul.menon@acme-corp.sg) can you reconcile intercompany AP ledger today? Call +65 8841 2209 if the controller needs an update.",
    triggerPhrase: "reconcile intercompany AP ledger",
    engagement: "Acme Audit",
  },
  {
    id: "task-3",
    title: "Approve Q4 payroll variance memo",
    owner: "Meera",
    source: "Outlook",
    dueDate: "Today",
    dueTone: "amber",
    status: "Due Today",
    confidence: 94,
    sourceQuote:
      "Meera (meera.tan@client.com) needs to approve Q4 payroll variance memo by 5:00 PM SGT. HR reference T8841209K is in the folder.",
    triggerPhrase: "approve Q4 payroll variance memo",
    engagement: "Acme Audit",
  },
  {
    id: "task-4",
    title: "Upload tax residency certificate",
    owner: "Priya",
    source: "Teams",
    dueDate: "Today",
    dueTone: "amber",
    status: "Due Today",
    confidence: 86,
    sourceQuote:
      "Reminder for Priya (priya.sharma@client.com): please upload tax residency certificate to the Acme audit workspace before 6 PM.",
    triggerPhrase: "upload tax residency certificate",
    engagement: "Acme Audit",
  },
  {
    id: "task-5",
    title: "Verify fixed asset depreciation schedule",
    owner: "Arun",
    source: "Outlook",
    dueDate: "2d left",
    dueTone: "green",
    status: "Upcoming",
    confidence: 91,
    sourceQuote:
      "Arun (arun.kumar@client.com, +65 9772 3104) will verify fixed asset depreciation schedule once Meera clears the lead sheet.",
    triggerPhrase: "verify fixed asset depreciation schedule",
    engagement: "Acme Audit",
  },
  {
    id: "task-6",
    title: "Draft management letter point on controls",
    owner: "Rahul",
    source: "Teams",
    dueDate: "2d left",
    dueTone: "green",
    status: "Upcoming",
    confidence: 83,
    sourceQuote:
      "Can Rahul (rahul.menon@acme-corp.sg) draft management letter point on controls? Ref ID S8401922D for partner review.",
    triggerPhrase: "draft management letter point on controls",
    engagement: "Acme Audit",
  },
];

export const TODAY_MEETINGS: TodayMeeting[] = [
  {
    id: "mtg-1",
    time: "09:30 AM",
    endTime: "10:15 AM",
    title: "Acme Audit Stand-up",
    location: "Microsoft Teams",
    organizer: "Priya Nair (priya.n.cla@outlook.com)",
    slotTaskId: "task-1",
  },
  {
    id: "mtg-2",
    time: "11:00 AM",
    endTime: "12:00 PM",
    title: "Client Controls Walkthrough",
    location: "Outlook Calendar · Room 4B",
    organizer: "Priya Nair (priya.n.cla@outlook.com)",
    slotTaskId: "task-3",
  },
  {
    id: "mtg-3",
    time: "02:00 PM",
    endTime: "02:45 PM",
    title: "Tax & Payroll Variance Check-in",
    location: "Microsoft Teams",
    organizer: "Meera (meera.tan@client.com)",
    slotTaskId: "task-4",
  },
  {
    id: "mtg-4",
    time: "04:30 PM",
    endTime: "05:00 PM",
    title: "Partner Readiness Debrief",
    location: "Outlook Calendar",
    organizer: "Arun (arun.kumar@client.com)",
    slotTaskId: "task-5",
  },
];

export const REPORT_HANDOFF: HandoffChainData = {
  title: "Acme Audit Summary Report",
  nodes: [
    {
      id: "node-a",
      name: "Priya",
      initials: "PR",
      role: "Prepared draft",
      timestamp: "Mon · Outlook",
      email: "priya.sharma@client.com",
    },
    {
      id: "node-b",
      name: "Rahul",
      initials: "RA",
      role: "Reconciled figures",
      timestamp: "Tue · Teams",
      email: "rahul.menon@acme-corp.sg",
    },
    {
      id: "node-c",
      name: "Meera",
      initials: "ME",
      role: "Partner review",
      timestamp: "Since Tue",
      email: "meera.tan@client.com",
      isCurrentHolder: true,
      waitingLabel: "waiting 3 days",
    },
  ],
  evidenceQuote:
    "Hi Meera (meera.tan@client.com, +65 9340 1182), Rahul passed the Acme Audit Summary Report to you on Tuesday — waiting on your final review before client issue.",
  triggerPhrase: "waiting on your final review",
  confidence: 91,
  source: "Teams",
};

export const INITIAL_ACTIVITY_LOG: ActivityLogEntry[] = [
  {
    id: "act-1",
    time: "09:05 AM",
    user: "Priya Nair (Manager)",
    action: "Opened Priya's Outlook mailbox workspace",
  },
  {
    id: "act-2",
    time: "09:12 AM",
    user: "Priya Nair (Manager)",
    action: "PDPA masking enabled by default",
  },
];

/**
 * Masks personal identifiers (emails, phone numbers, NRIC-style IDs) by default.
 * Unmasked output is returned ONLY when explicitly enabled by a Manager role.
 */
export function maskPersonalIdentifiers(
  text: string,
  showFull: boolean,
  role: AskRole,
): string {
  if (showFull && role === "Manager") {
    return text;
  }

  let masked = text.replace(
    /\b([a-zA-Z0-9])[a-zA-Z0-9._%+-]*@([a-zA-Z0-9.-]+\.[a-zA-Z]{2,})\b/g,
    "$1***@$2",
  );

  // Singapore & general phone numbers
  masked = masked.replace(
    /(?:\+65[\s-]?)?[689]\d{3}[\s-]?\d{4}\b/g,
    "****",
  );

  // NRIC / FIN-style identifiers
  masked = masked.replace(/\b[STFGM]\d{7}[A-Z]\b/gi, "****");

  return masked;
}

export function getInitials(name: string): string {
  return name
    .split(" ")
    .filter(Boolean)
    .map((part) => part[0]?.toUpperCase() ?? "")
    .slice(0, 2)
    .join("");
}

export function filterTasksByRole(tasks: AskTask[], role: AskRole, staffName = "Priya"): AskTask[] {
  if (role === "Manager") {
    return tasks;
  }
  return tasks.filter((task) => task.owner === staffName);
}
