import { app, type InvocationContext } from "@azure/functions";
import { draftReply } from "../lib/draftReply.js";
import { maskEmail } from "../lib/logging.js";
import { DRAFT_QUEUE_NAME, summaryRequestSchema } from "../lib/queue.js";

/**
 * Writes a suggested reply into the DraftReply column after a new mail was saved. It runs apart from ReadMail
 * and from the summary, so a slow or failing draft can never stop a mail from being saved. A failure is retried,
 * then the message goes to the poison queue (host.json maxDequeueCount). Nothing is ever sent from here.
 */
export async function draftReplyHandler(queueItem: unknown, context: InvocationContext): Promise<void> {
  const parsed = summaryRequestSchema.safeParse(typeof queueItem === "string" ? safeJson(queueItem) : queueItem);
  if (!parsed.success) {
    context.error("DraftReply ignored a queue message with an unexpected shape");
    return;
  }
  const result = await draftReply(parsed.data);
  context.log(`DraftReply ${maskEmail(parsed.data.mailbox)}: ${result}`);
}

function safeJson(text: string): unknown {
  try {
    return JSON.parse(text);
  } catch {
    return undefined;
  }
}

app.storageQueue("DraftReply", {
  queueName: DRAFT_QUEUE_NAME,
  connection: "AzureWebJobsStorage",
  handler: draftReplyHandler,
});
