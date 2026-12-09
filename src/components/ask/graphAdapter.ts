import type { AskTask, TodayMeeting } from "../../mockData";
import { INITIAL_ASK_TASKS, TODAY_MEETINGS } from "../../mockData";

export interface GraphMessageSummary {
  id: string;
  source: "Outlook" | "Teams";
  sender: string;
  subject: string;
  receivedAt: string;
  excerpt: string;
}

/**
 * Adapter interface for Microsoft Graph (Mail, Teams, Calendar).
 * Keeps calendar and mail retrieval decoupled so MockGraphAdapter can be swapped for GraphApiAdapter.
 */
export interface MicrosoftGraphAdapter {
  readonly mode: "mock" | "graph";
  getMessages(): Promise<GraphMessageSummary[]>;
  getTodayCalendar(): Promise<TodayMeeting[]>;
  getExtractedTasks(): Promise<AskTask[]>;
}

export class MockGraphAdapter implements MicrosoftGraphAdapter {
  readonly mode = "mock";

  async getMessages(): Promise<GraphMessageSummary[]> {
    return INITIAL_ASK_TASKS.map((task) => ({
      id: task.id,
      source: task.source,
      sender: task.owner,
      subject: task.title,
      receivedAt: "Today",
      excerpt: task.sourceQuote,
    }));
  }

  async getTodayCalendar(): Promise<TodayMeeting[]> {
    return TODAY_MEETINGS;
  }

  async getExtractedTasks(): Promise<AskTask[]> {
    return INITIAL_ASK_TASKS;
  }
}

/**
 * Microsoft Graph API adapter stub for IT security and scope review.
 *
 * Delegated read-only scopes required (user-consented, least privilege):
 * - Mail.Read            : Read user's Outlook message subject, sender, date, and body text (no attachments).
 * - Calendars.Read       : Read user's today calendar events for timeline slotting.
 *
 * NOTE ON TEAMS SCOPES FOR IT REVIEW:
 * - ChannelMessage.Read.All is NOT assumed or requested by default because it grants tenant-wide
 *   channel read privileges. IT should review scoped alternatives such as Chat.Read (delegated) or
 *   RSC (Resource-Specific Consent) per team/channel before enabling live Teams ingestion.
 */
export class GraphApiAdapter implements MicrosoftGraphAdapter {
  readonly mode = "graph";

  static readonly REVIEW_SCOPES = {
    requiredDelegated: ["Mail.Read", "Calendars.Read"],
    requiresItReview: ["Chat.Read"],
    notAssumedTenantWide: ["ChannelMessage.Read.All"],
  } as const;

  async getMessages(): Promise<GraphMessageSummary[]> {
    throw new Error("GraphApiAdapter is not enabled in this prototype.");
  }

  async getTodayCalendar(): Promise<TodayMeeting[]> {
    throw new Error("GraphApiAdapter is not enabled in this prototype.");
  }

  async getExtractedTasks(): Promise<AskTask[]> {
    throw new Error("GraphApiAdapter is not enabled in this prototype.");
  }
}

export const activeGraphAdapter: MicrosoftGraphAdapter = new MockGraphAdapter();
