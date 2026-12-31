import { app, type InvocationContext } from "@azure/functions";
import { maskEmail } from "../lib/logging.js";
import { SUMMARY_QUEUE_NAME, summaryRequestSchema } from "../lib/queue.js";
import { summariseCase } from "../lib/summary.js";

/**
 * Writes the AI summary of a case after a new mail was saved. It runs apart from ReadMail, so a slow or
 * failing summary can never stop a mail from being saved. A failure is retried, then the message goes to
 * the poison queue (host.json maxDequeueCount).
 */
export async function summarizeCaseHandler(queueItem: unknown, context: InvocationContext): Promise<void> {
  const parsed = summaryRequestSchema.safeParse(typeof queueItem === "string" ? safeJson(queueItem) : queueItem);
  if (!parsed.success) {
    context.error("SummarizeCase ignored a queue message with an unexpected shape");
    return;
  }
  const result = await summariseCase(parsed.data);
  context.log(`SummarizeCase ${maskEmail(parsed.data.mailbox)}: ${result}`);
}

function safeJson(text: string): unknown {
  try {
    return JSON.parse(text);
  } catch {
    return undefined;
  }
}

app.storageQueue("SummarizeCase", {
  queueName: SUMMARY_QUEUE_NAME,
  connection: "AzureWebJobsStorage",
  handler: summarizeCaseHandler,
});
