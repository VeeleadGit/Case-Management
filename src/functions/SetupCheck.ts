import { app, type HttpRequest, type HttpResponseInit, type InvocationContext } from "@azure/functions";
import { describeError } from "../lib/logging.js";
import { runSetupCheck } from "../lib/setupCheck.js";

/**
 * GET /api/setup/check with the function key (x-functions-key). Reports in plain words whether the app is ready:
 * settings, SharePoint access, mailbox access and the AI model. It never returns a secret.
 */
export async function setupCheckHandler(_request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  try {
    const result = await runSetupCheck();
    return { status: 200, jsonBody: result };
  } catch (error) {
    context.error(`SetupCheck failed: ${describeError(error)}`);
    return { status: 500, jsonBody: { ready: false, checks: [{ name: "Setup check", ok: false, detail: "The check itself failed. Try again." }] } };
  }
}

app.http("SetupCheck", {
  methods: ["GET"],
  authLevel: "function",
  route: "setup/check",
  handler: setupCheckHandler,
});
