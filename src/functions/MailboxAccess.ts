import {
  app,
  type HttpRequest,
  type HttpResponseInit,
  type InvocationContext,
} from "@azure/functions";
import { z } from "zod";
import { changeAccess } from "../lib/access.js";
import { AuthError, isRateLimited, verifyCaller } from "../lib/auth.js";
import { getConfig } from "../lib/config.js";
import { describeError, maskEmail } from "../lib/logging.js";
import { isAllowedEmail } from "../lib/mail.js";

const requestSchema = z
  .object({
    mailbox: z.string().trim().toLowerCase(),
    action: z.enum(["Add", "Remove", "List"]),
    users: z.array(z.string().trim().toLowerCase()).max(20).default([]),
  })
  .strict();

function corsHeaders(origin: string | null, allowedOrigin: string): Record<string, string> {
  if (origin !== allowedOrigin) {
    return {};
  }
  return {
    "Access-Control-Allow-Origin": allowedOrigin,
    "Access-Control-Allow-Methods": "POST, OPTIONS",
    "Access-Control-Allow-Headers": "Authorization, Content-Type",
    "Access-Control-Max-Age": "600",
    Vary: "Origin",
  };
}

/**
 * Called by the SPFx web part. Add or Remove changes Full Access for the listed people on one shared mailbox;
 * List shows who has it. Only the mailbox managers may call it (not the case agents).
 */
export async function mailboxAccessHandler(
  request: HttpRequest,
  context: InvocationContext
): Promise<HttpResponseInit> {
  let cfg: ReturnType<typeof getConfig>;
  try {
    cfg = getConfig();
  } catch (error) {
    context.error(`Configuration error: ${describeError(error)}`);
    return { status: 500, jsonBody: { ok: false, message: "The service is not configured correctly." } };
  }

  const cors = corsHeaders(request.headers.get("origin"), cfg.SPFX_ALLOWED_ORIGIN);
  const reply = (status: number, message: string, extra: Record<string, unknown> = {}): HttpResponseInit => ({
    status,
    headers: cors,
    jsonBody: { ok: status < 300, message, ...extra },
  });

  if (request.method === "OPTIONS") {
    return Object.keys(cors).length > 0 ? { status: 204, headers: cors } : { status: 403 };
  }

  let callerId: string;
  try {
    callerId = (await verifyCaller(request.headers.get("authorization"), cfg)).oid;
  } catch (error) {
    if (error instanceof AuthError) {
      return reply(error.status, error.message);
    }
    context.error(`Token check failed: ${describeError(error)}`);
    return reply(401, "Invalid or expired token");
  }

  if (isRateLimited(`access:${callerId}`, 10)) {
    return reply(429, "Too many requests. Try again in a minute.");
  }

  let input: z.infer<typeof requestSchema>;
  try {
    input = requestSchema.parse(await request.json());
  } catch {
    return reply(400, "Send JSON with mailbox, action (Add, Remove or List) and users (up to 20 emails).");
  }
  if (!isAllowedEmail(input.mailbox, cfg.ALLOWED_EMAIL_DOMAINS)) {
    return reply(400, "That mailbox address is not valid or not in an allowed domain.");
  }
  if (input.action !== "List" && input.users.length === 0) {
    return reply(400, "Add at least one person in users.");
  }
  // Company accounts only: access is never given to an outside address.
  if (!input.users.every((u) => isAllowedEmail(u, cfg.ALLOWED_EMAIL_DOMAINS))) {
    return reply(400, "Every person must have a valid email address in an allowed domain.");
  }

  context.log(`MailboxAccess ${input.action} ${maskEmail(input.mailbox)} people ${input.users.length} by ${callerId}`);
  try {
    const result = await changeAccess(input);
    if (result.status === "mailbox-not-found") {
      return reply(404, "That mailbox is not switched on for automation.");
    }
    if (result.status === "not-shared") {
      return reply(400, "Access can only be changed on a shared mailbox.");
    }
    const failed = result.results?.filter((r) => r.outcome === "failed").length ?? 0;
    context.log(`MailboxAccess ${maskEmail(input.mailbox)} ${input.action}: failed ${failed}`);
    return reply(failed > 0 ? 207 : 200, failed > 0 ? "Some people could not be changed." : "Done.", {
      mailbox: input.mailbox,
      people: result.people,
      results: result.results,
    });
  } catch (error) {
    context.error(`MailboxAccess ${input.action} failed: ${describeError(error)}`);
    return reply(500, "The request failed. Check that the function has the Exchange access role.");
  }
}

app.http("MailboxAccess", {
  methods: ["POST", "OPTIONS"],
  authLevel: "anonymous", // the Entra ID token is validated in code, as for ManageMailbox
  route: "mailbox-access",
  handler: mailboxAccessHandler,
});
