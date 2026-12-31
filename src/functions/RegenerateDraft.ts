import {
  app,
  type HttpRequest,
  type HttpResponseInit,
  type InvocationContext,
} from "@azure/functions";
import { z } from "zod";
import { AuthError, isRateLimited, verifyCaller } from "../lib/auth.js";
import { getConfig } from "../lib/config.js";
import { listFullAccess } from "../lib/exchange.js";
import { regenerateDraft, type RegenerateResult } from "../lib/draftReply.js";
import { describeError, maskEmail } from "../lib/logging.js";
import { isAllowedEmail } from "../lib/mail.js";

const requestSchema = z
  .object({
    mailbox: z.string().trim().toLowerCase(),
    activityId: z.number().int().positive(),
    instruction: z.string().trim().max(500).optional(),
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

const MESSAGES: Record<RegenerateResult, { status: number; message: string }> = {
  written: { status: 200, message: "A new draft was saved." },
  "no-reply-needed": { status: 200, message: "This mail needs no reply, so the draft was left as it is." },
  disabled: { status: 503, message: "Draft writing is not switched on." },
  "mailbox-not-found": { status: 404, message: "That mailbox is not switched on for automation." },
  "activity-not-found": { status: 404, message: "That mail was not found." },
  "not-an-email": { status: 400, message: "Drafts can only be made for an incoming email." },
  "mail-gone": { status: 404, message: "The original mail is no longer in the mailbox." },
};

/**
 * Called by the SPFx web part when an agent presses Regenerate. The caller sends only the mailbox, the id of the
 * Incoming Email row and an optional style request; the mail itself is read again on the server. Nothing is sent.
 */
export async function regenerateDraftHandler(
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

  let caller: Awaited<ReturnType<typeof verifyCaller>>;
  try {
    caller = await verifyCaller(request.headers.get("authorization"), cfg, undefined, true);
  } catch (error) {
    if (error instanceof AuthError) {
      return reply(error.status, error.message);
    }
    context.error(`Token check failed: ${describeError(error)}`);
    return reply(401, "Invalid or expired token");
  }

  const callerId = caller.oid;
  // Each call costs an AI request, so the limit is tighter than for mailbox management.
  if (isRateLimited(`regenerate:${callerId}`, 6)) {
    return reply(429, "Too many requests. Try again in a minute.");
  }

  let input: z.infer<typeof requestSchema>;
  try {
    input = requestSchema.parse(await request.json());
  } catch {
    return reply(400, "Send JSON with mailbox, activityId and optionally instruction (up to 500 characters).");
  }
  if (!isAllowedEmail(input.mailbox, cfg.ALLOWED_EMAIL_DOMAINS)) {
    return reply(400, "That email address is not valid or not in an allowed domain.");
  }

  context.log(`RegenerateDraft ${maskEmail(input.mailbox)} activity ${input.activityId} by ${callerId}`);
  try {
    // The agents group covers every mailbox, so an agent may only use mailboxes they have Full Access to.
    // Fail closed: no readable sign-in name or no Exchange answer means no access.
    if (!caller.isManager) {
      const upn = caller.upn?.toLowerCase();
      const people = upn ? await listFullAccess(input.mailbox) : [];
      if (!upn || !people.includes(upn)) {
        return reply(403, "You do not have access to that mailbox.");
      }
    }
    const result = await regenerateDraft(input);
    const { status, message } = MESSAGES[result];
    return reply(status, message, { status: result });
  } catch (error) {
    context.error(`RegenerateDraft failed: ${describeError(error)}`);
    return reply(500, "The draft could not be made. Try again in a moment.");
  }
}

app.http("RegenerateDraft", {
  methods: ["POST", "OPTIONS"],
  authLevel: "anonymous", // the Entra ID token is validated in code, as for ManageMailbox
  route: "regenerate-draft",
  handler: regenerateDraftHandler,
});
