import { z } from "zod";

/** Queue used between GraphWebhook (producer) and ReadMail (consumer). Bound with AzureWebJobsStorage. */
export const MAIL_QUEUE_NAME = "mail-notifications";

export const mailQueueMessageSchema = z.discriminatedUnion("kind", [
  // One new mail to save.
  z.object({
    kind: z.literal("message"),
    mailbox: z.string().min(3),
    messageId: z.string().min(1),
    subscriptionId: z.string().min(1),
    // Set only for mail found in Sent Items; absent means the Inbox.
    folder: z.literal("sent").optional(),
  }),
  // Graph said it missed notifications: re-check recent inbox mail (duplicates are skipped later).
  z.object({ kind: z.literal("catchup"), mailbox: z.string().min(3) }),
  // Graph asked for the subscription to be renewed or recreated now.
  z.object({ kind: z.literal("renew"), mailbox: z.string().min(3) }),
]);

export type MailQueueMessage = z.infer<typeof mailQueueMessageSchema>;

/** Queue between ReadMail (producer) and SummarizeCase (consumer). */
export const SUMMARY_QUEUE_NAME = "summarize-case";

/** One saved mail whose case needs a new AI summary. */
export const summaryRequestSchema = z.object({
  mailbox: z.string().min(3),
  messageId: z.string().min(1),
  siteAddress: z.string().min(1),
  caseId: z.string().regex(/^\d+$/),
});

export type SummaryRequest = z.infer<typeof summaryRequestSchema>;

/** Queue between ReadMail (producer) and DraftReply (consumer). The messages have the same shape as summary requests. */
export const DRAFT_QUEUE_NAME = "draft-reply";
