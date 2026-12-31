import { app, output, type InvocationContext } from "@azure/functions";
import { maskEmail } from "../lib/logging.js";
import { ActivityNotReadyError } from "../lib/caseSite.js";
import { getConfig } from "../lib/config.js";
import { catchUpMailbox, processMessage, processSentMessage } from "../lib/processMail.js";
import { DRAFT_QUEUE_NAME, MAIL_QUEUE_NAME, SUMMARY_QUEUE_NAME, mailQueueMessageSchema, type SummaryRequest } from "../lib/queue.js";
import { renewMailbox } from "../lib/subscriptions.js";

const summaryQueue = output.storageQueue({ queueName: SUMMARY_QUEUE_NAME, connection: "AzureWebJobsStorage" });
const draftQueue = output.storageQueue({ queueName: DRAFT_QUEUE_NAME, connection: "AzureWebJobsStorage" });

/**
 * Runs once per queued notification. If it throws, the queue retries (host.json maxDequeueCount),
 * then moves the message to the poison queue.
 */
export async function readMailHandler(queueItem: unknown, context: InvocationContext): Promise<void> {
  const parsed = mailQueueMessageSchema.safeParse(
    typeof queueItem === "string" ? safeJson(queueItem) : queueItem
  );
  if (!parsed.success) {
    // A message that can never be valid should not be retried.
    context.error("ReadMail ignored a queue message with an unexpected shape");
    return;
  }

  const message = parsed.data;
  const log = (text: string) => context.log(text);
  switch (message.kind) {
    case "message": {
      if (message.folder === "sent") {
        try {
          const result = await processSentMessage(message.mailbox, message.messageId, log);
          context.log(`ReadMail sent ${maskEmail(message.mailbox)}: ${result}`);
        } catch (error) {
          // The app may write its row a little after sending. Retry; on the last try, stop quietly
          // (a mail sent from Outlook directly never has a row, and must not fill the poison queue).
          if (error instanceof ActivityNotReadyError && Number(context.triggerMetadata?.["dequeueCount"] ?? 1) >= 5) {
            context.warn(`ReadMail sent ${maskEmail(message.mailbox)}: no activity row found, left alone`);
            return;
          }
          throw error;
        }
        break;
      }
      const summaryRequests: SummaryRequest[] = [];
      const result = await processMessage(message.mailbox, message.messageId, log, summaryRequests);
      context.log(`ReadMail ${maskEmail(message.mailbox)}: ${result}`);
      // Ask for a summary and a draft reply only after the mail is saved, and only when Azure OpenAI is set up.
      if (summaryRequests.length > 0 && getConfig().AZURE_OPENAI_ENDPOINT) {
        context.extraOutputs.set(summaryQueue, summaryRequests);
        context.extraOutputs.set(draftQueue, summaryRequests);
      }
      break;
    }
    case "catchup": {
      const summary = await catchUpMailbox(message.mailbox, log);
      context.log(
        `ReadMail catch-up ${maskEmail(message.mailbox)}: found=${summary.found} saved=${summary.saved} skipped-internal=${summary["skipped-internal"]} skipped-inactive=${summary["skipped-inactive"]} skipped-duplicate=${summary["skipped-duplicate"]}`
      );
      break;
    }
    case "renew":
      await renewMailbox(message.mailbox);
      context.log(`ReadMail renewed subscription for ${maskEmail(message.mailbox)}`);
      break;
  }
}

function safeJson(text: string): unknown {
  try {
    return JSON.parse(text);
  } catch {
    return undefined;
  }
}

app.storageQueue("ReadMail", {
  queueName: MAIL_QUEUE_NAME,
  connection: "AzureWebJobsStorage",
  extraOutputs: [summaryQueue, draftQueue],
  handler: readMailHandler,
});
