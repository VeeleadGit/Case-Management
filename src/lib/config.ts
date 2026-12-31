import { z } from "zod";

const csvDomainList = z
  .string()
  .min(1, "Must be a non-empty comma-separated list of domains")
  .transform((val) =>
    val
      .split(",")
      .map((item) => item.trim().toLowerCase())
      .filter((item) => item.length > 0)
  )
  .refine((items) => items.length > 0, {
    message: "Must contain at least one domain",
  });

const configSchema = z
  .object({
    TENANT_ID: z.string().uuid("TENANT_ID must be a valid UUID"),
    SP_SITE_HOSTNAME: z
      .string()
      .min(1, "SP_SITE_HOSTNAME is required (e.g. contoso.sharepoint.com)"),
    SP_SITE_PATH: z
      .string()
      .startsWith("/", "SP_SITE_PATH must start with '/' (e.g. /sites/Cases)"),
    CONTROL_LIST_NAME: z
      .string()
      .min(1, "CONTROL_LIST_NAME is required (e.g. SharedMailboxAddress)"),
    ATTACHMENTS_LIBRARY: z
      .string()
      .min(1, "ATTACHMENTS_LIBRARY is required (e.g. MailAttachments)"),
    WEBHOOK_BASE_URL: z
      .string()
      .url("WEBHOOK_BASE_URL must be a valid HTTPS URL")
      .refine((url) => url.startsWith("https://"), {
        message: "WEBHOOK_BASE_URL must use https://",
      }),
    WEBHOOK_SECRET: z
      .string()
      .min(32, "WEBHOOK_SECRET must be at least 32 characters"),
    INTERNAL_DOMAINS: csvDomainList,
    ALLOWED_EMAIL_DOMAINS: csvDomainList,
    ALLOWED_CALLER_GROUP: z.string().trim().optional(),
    ALLOWED_CALLER_ROLE: z.string().trim().optional(),
    // Case agents: may call the agent endpoints (regenerate a draft) but never ManageMailbox.
    ALLOWED_AGENT_GROUP: z.string().trim().optional(),
    SPFX_ALLOWED_ORIGIN: z
      .string()
      .url("SPFX_ALLOWED_ORIGIN must be a valid HTTPS origin")
      .refine((url) => url.startsWith("https://"), {
        message: "SPFX_ALLOWED_ORIGIN must use https://",
      }),
    API_AUDIENCE: z.string().min(1, "API_AUDIENCE is required"),
    // Function key appended to the webhook URL given to Graph (a secret; app setting only).
    WEBHOOK_FUNCTION_KEY: z.string().min(10, "WEBHOOK_FUNCTION_KEY is required"),
    // Internal name of the column in the control list that holds the mailbox address.
    CONTROL_LIST_EMAIL_COLUMN: z.string().min(1).default("Title"),
    // Mail-enabled security group that defines the mailboxes the app may read (Exchange RBAC scope).
    EXCHANGE_SCOPE_GROUP: z.string().min(1).default("grp-case-mail-auto-mailboxes"),
    // Mail-enabled security group of the case agents, managed through Exchange. Empty = people are not added to it.
    EXCHANGE_AGENT_GROUP: z.string().trim().min(1).optional(),
    // Azure OpenAI used to write the case summary. Without an endpoint the summary step does nothing.
    AZURE_OPENAI_ENDPOINT: z
      .string()
      .url("AZURE_OPENAI_ENDPOINT must be a valid HTTPS URL")
      .refine((url) => url.startsWith("https://"), { message: "AZURE_OPENAI_ENDPOINT must use https://" })
      .optional(),
    AZURE_OPENAI_DEPLOYMENT: z.string().min(1).default("summary"),
    // The list on the Cases site where the setup saves the app's addresses and function key (created by the front-end team).
    CONFIG_LIST_NAME: z.string().min(1).default("CMConfig"),
    // Filled in by the template; saved to the config list once every check passes.
    FUNCTION_APP_NAME: z.string().trim().min(1).optional(),
    SETUP_KEY: z.string().trim().min(10).optional(),
    TEMPLATE_VERSION: z.string().trim().min(1).optional(),
    // When this install started (UTC, ISO). The newest install owns the saved settings.
    INSTALLED_AT: z.string().trim().min(1).optional(),
  })
  .refine(
    (cfg) =>
      Boolean(cfg.ALLOWED_CALLER_GROUP && cfg.ALLOWED_CALLER_GROUP.length > 0) ||
      Boolean(cfg.ALLOWED_CALLER_ROLE && cfg.ALLOWED_CALLER_ROLE.length > 0),
    {
      message:
        "At least one of ALLOWED_CALLER_GROUP or ALLOWED_CALLER_ROLE must be configured",
      path: ["ALLOWED_CALLER_GROUP"],
    }
  );

export type AppConfig = z.infer<typeof configSchema>;

let cachedConfig: AppConfig | null = null;

/**
 * Parses and validates application settings from the given environment object.
 * Fails fast with a clear, secret-free error message listing invalid/missing keys.
 */
export function loadConfig(env: NodeJS.ProcessEnv = process.env): AppConfig {
  const result = configSchema.safeParse(env);
  if (!result.success) {
    const details = result.error.issues
      .map((issue) => {
        const key = issue.path.length > 0 ? issue.path.join(".") : "config";
        return `- ${key}: ${issue.message}`;
      })
      .join("\n");
    throw new Error(`Invalid or missing application configuration:\n${details}`);
  }
  return result.data;
}

/**
 * Returns a memoized validated configuration for the running Function App.
 */
export function getConfig(): AppConfig {
  if (!cachedConfig) {
    cachedConfig = loadConfig(process.env);
  }
  return cachedConfig;
}

/**
 * Clears the cached config (intended for tests).
 */
export function resetConfigCache(): void {
  cachedConfig = null;
}
