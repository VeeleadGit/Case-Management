import {
  app,
  type HttpRequest,
  type HttpResponseInit,
  type InvocationContext,
} from "@azure/functions";
import { z } from "zod";
import { AuthError, isRateLimited, verifyCaller } from "../lib/auth.js";
import { getConfig } from "../lib/config.js";
import { describeError, maskEmail } from "../lib/logging.js";
import { addMailbox, ManageError, removeMailbox } from "../lib/manage.js";
import { isAllowedEmail } from "../lib/mail.js";

const requestSchema = z
  .object({
    action: z.enum(["Add", "Delete"]),
    email: z.string().trim().toLowerCase(),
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
 * Called by the SPFx web part. Add prepares a shared mailbox for automation; Delete only switches
 * it off. Nothing is ever deleted from Exchange or SharePoint.
 */
export async function manageMailboxHandler(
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

  if (isRateLimited(callerId)) {
    return reply(429, "Too many requests. Try again in a minute.");
  }

  let input: z.infer<typeof requestSchema>;
  try {
    input = requestSchema.parse(await request.json());
  } catch {
    return reply(400, "Send JSON with action (Add or Delete) and email.");
  }
  if (!isAllowedEmail(input.email, cfg.ALLOWED_EMAIL_DOMAINS)) {
    return reply(400, "That email address is not valid or not in an allowed domain.");
  }

  context.log(`ManageMailbox ${input.action} ${maskEmail(input.email)} by ${callerId}`);
  try {
    const result =
      input.action === "Add" ? await addMailbox(input.email) : await removeMailbox(input.email);
    return reply(result.status === "pending-access" ? 202 : 200, result.message, {
      action: input.action,
      email: input.email,
      status: result.status,
    });
  } catch (error) {
    if (error instanceof ManageError) {
      return reply(error.httpStatus, error.message);
    }
    context.error(`ManageMailbox ${input.action} failed: ${describeError(error)}`);
    return reply(500, "The request failed. Check the Last Error column for this mailbox.");
  }
}

app.http("ManageMailbox", {
  methods: ["POST", "OPTIONS"],
  authLevel: "anonymous", // the Entra ID token is validated in code; the webhook must stay reachable without one
  route: "manage-mailbox",
  handler: manageMailboxHandler,
});
