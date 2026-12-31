import { z } from "zod";
import { parseClientState } from "./auth.js";
import type { MailQueueMessage } from "./queue.js";

const notificationBody = z.object({
  value: z
    .array(
      z
        .object({
          subscriptionId: z.string(),
          clientState: z.string().optional(),
          changeType: z.string().optional(),
          lifecycleEvent: z.string().optional(),
          resourceData: z.object({ id: z.string().optional() }).optional(),
        })
        .passthrough()
    )
    .max(1000),
});

export type WebhookOutcome =
  | { ok: true; messages: MailQueueMessage[]; rejected: number }
  | { ok: false; reason: "malformed" };

/**
 * Turns a Graph notification batch into queue messages. Items whose clientState is not genuine
 * are counted as rejected and ignored.
 */
export function processNotifications(body: unknown, secret: string, folder: "inbox" | "sent" = "inbox"): WebhookOutcome {
  const parsed = notificationBody.safeParse(body);
  if (!parsed.success) {
    return { ok: false, reason: "malformed" };
  }

  const messages: MailQueueMessage[] = [];
  let rejected = 0;
  for (const item of parsed.data.value) {
    const mailbox = parseClientState(item.clientState, secret);
    if (!mailbox) {
      rejected += 1;
      continue;
    }
    if (item.lifecycleEvent) {
      // A missed Sent Items notification is not re-read: sent files are only added to rows the app already wrote.
      if (item.lifecycleEvent === "missed" && folder === "inbox") {
        messages.push({ kind: "catchup", mailbox });
      } else if (item.lifecycleEvent === "reauthorizationRequired" || item.lifecycleEvent === "subscriptionRemoved") {
        messages.push({ kind: "renew", mailbox });
      }
      continue;
    }
    const messageId = item.resourceData?.id;
    if (item.changeType === "created" && messageId) {
      messages.push({
        kind: "message",
        mailbox,
        messageId,
        subscriptionId: item.subscriptionId,
        ...(folder === "sent" ? { folder: "sent" as const } : {}),
      });
    }
  }
  return { ok: true, messages, rejected };
}
