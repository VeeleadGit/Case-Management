import {
  app,
  output,
  type HttpRequest,
  type HttpResponseInit,
  type InvocationContext,
} from "@azure/functions";
import { getConfig } from "../lib/config.js";
import { MAIL_QUEUE_NAME } from "../lib/queue.js";
import { processNotifications } from "../lib/webhook.js";

const MAX_BODY_CHARS = 256_000;

const queueOutput =output.storageQueue({
  queueName: MAIL_QUEUE_NAME,
  connection: "AzureWebJobsStorage",
});

/**
 * Public HTTPS endpoint called by Microsoft Graph. It only checks the call and puts work on the
 * queue, so it can answer within Graph's time limit. Reading the mail happens in ReadMail.
 */
export async function graphWebhookHandler(
  request: HttpRequest,
  context: InvocationContext
): Promise<HttpResponseInit> {
  // Handshake sent once when a subscription is created: echo the token back as plain text.
  const validationToken = request.query.get("validationToken");
  if (validationToken) {
    if (validationToken.length > 1000) {
      return { status: 400 };
    }
    return { status: 200, headers: { "Content-Type": "text/plain; charset=utf-8" }, body: validationToken };
  }

  // Graph batches are small. A size cap keeps oversized bodies away from the parser.
  let body: unknown;
  try {
    const raw = await request.text();
    if (raw.length > MAX_BODY_CHARS) {
      return { status: 413 };
    }
    body = JSON.parse(raw);
  } catch {
    return { status: 400 };
  }

  const outcome = processNotifications(body, getConfig().WEBHOOK_SECRET, request.query.get("folder") === "sent" ? "sent" : "inbox");
  if (!outcome.ok) {
    return { status: 400 };
  }
  if (outcome.rejected > 0) {
    context.warn(`GraphWebhook rejected ${outcome.rejected} notification(s) with an invalid clientState`);
  }
  if (outcome.messages.length === 0 && outcome.rejected > 0) {
    return { status: 401 };
  }

  context.extraOutputs.set(queueOutput, outcome.messages);
  return { status: 202 };
}

app.http("GraphWebhook", {
  methods: ["POST"],
  authLevel: "function",
  route: "graph-webhook",
  extraOutputs: [queueOutput],
  handler: graphWebhookHandler,
});
