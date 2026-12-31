// Plain-language check of everything the app needs, for the installer page and for admins. It changes nothing
// except one tiny test question to the AI model. No secret, mail text or customer name appears in the answer.

import { callChat } from "./summary.js";
import { getConfig } from "./config.js";
import { GraphError, probeMailboxAccess } from "./graph.js";
import { getSiteId, listActiveRows } from "./sharepoint.js";

export interface SetupCheckItem {
  name: string;
  ok: boolean;
  detail: string;
  /** false = reported, but does not stop the setup (a step that is done by hand after the install). */
  required?: boolean;
}

const PLACEHOLDER_KEY = "pending-install";

async function check(name: string, run: () => Promise<string>): Promise<SetupCheckItem> {
  try {
    return { name, ok: true, detail: await run() };
  } catch (error) {
    return { name, ok: false, detail: explain(error) };
  }
}

/** Short advice, never the raw error: raw errors can carry ids or text. */
function explain(error: unknown): string {
  if (error instanceof GraphError && (error.status === 401 || error.status === 403)) {
    return "Permission not active yet or not granted. New permissions take 5 to 10 minutes: wait and check again.";
  }
  if (error instanceof GraphError && error.status === 404) {
    return "Not found. Check the site address and list names in the settings.";
  }
  if (error instanceof Error && /Azure OpenAI answered with status 40[13]/.test(error.message)) {
    return "The AI model refused the function. The OpenAI role may still be starting: wait 5 minutes and check again.";
  }
  if (error instanceof Error && /Azure OpenAI answered with status 404/.test(error.message)) {
    return "The AI deployment was not found. Check AZURE_OPENAI_DEPLOYMENT.";
  }
  if (error instanceof Error && /Azure OpenAI answered with status 429/.test(error.message)) {
    return "The AI model has no free capacity right now. Try again, or raise its quota.";
  }
  return "The check failed. Try again in a few minutes, and look at the function's logs if it keeps failing.";
}

export async function runSetupCheck(): Promise<{ ready: boolean; checks: SetupCheckItem[] }> {
  const checks: SetupCheckItem[] = [];

  let cfg: ReturnType<typeof getConfig> | undefined;
  try {
    cfg = getConfig();
    checks.push({ name: "App settings", ok: true, detail: "All required settings are present." });
  } catch (error) {
    // The message lists the names of missing settings, never their values.
    checks.push({ name: "App settings", ok: false, detail: error instanceof Error ? error.message : "Settings are not valid." });
    return { ready: false, checks };
  }

  checks.push({
    name: "Webhook key",
    ok: cfg.WEBHOOK_FUNCTION_KEY !== PLACEHOLDER_KEY,
    detail: cfg.WEBHOOK_FUNCTION_KEY !== PLACEHOLDER_KEY ? "Set." : "Not set yet. The installer sets it after the code is installed.",
  });

  const site = await check("SharePoint site access", async () => {
    await getSiteId();
    return "The function can read the Cases site.";
  });
  checks.push(site);

  if (site.ok) {
    let rows: Awaited<ReturnType<typeof listActiveRows>> = [];
    const control = await check("Mailbox control list", async () => {
      rows = await listActiveRows();
      return `Found. ${rows.length} mailbox(es) switched on.`;
    });
    checks.push(control);
    const first = rows[0];
    if (control.ok && first) {
      checks.push(
        // Exchange access is given by an admin after the install (docs/TEMPLATE.md), so this must not stop the setup.
        {
          ...(await check("Mail access (Exchange scope)", async () => {
            if ((await probeMailboxAccess(first.email)) !== "ok") {
              throw new GraphError(403, "denied", "");
            }
            return "The function can read a switched-on mailbox.";
          })),
          required: false,
        }
      );
    }
  }

  checks.push(
    await check("AI model", async () => {
      if (!cfg.AZURE_OPENAI_ENDPOINT) {
        throw new Error("not configured");
      }
      const answer = await callChat({
        system: "Answer with the JSON object {\"ok\": true}.",
        content: [{ type: "text", text: "ping" }],
        schemaName: "ping",
        schema: { type: "object", additionalProperties: false, required: ["ok"], properties: { ok: { type: "boolean" } } },
        maxTokens: 20,
        temperature: 0,
      });
      if (JSON.parse(answer).ok !== true) {
        throw new Error("unexpected answer");
      }
      return "The AI model answers.";
    })
  );

  return { ready: checks.every((c) => c.ok || c.required === false), checks };
}
