import { describe, expect, it } from "vitest";
import { loadConfig } from "../src/lib/config.js";

const validEnv: NodeJS.ProcessEnv = {
  TENANT_ID: "11111111-1111-4111-8111-111111111111",
  SP_SITE_HOSTNAME: "contoso.sharepoint.com",
  SP_SITE_PATH: "/sites/Cases",
  CONTROL_LIST_NAME: "SharedMailboxAddress",
  ATTACHMENTS_LIBRARY: "MailAttachments",
  WEBHOOK_BASE_URL: "https://func-contoso-mail.azurewebsites.net",
  WEBHOOK_SECRET: "a".repeat(32),
  WEBHOOK_FUNCTION_KEY: "k".repeat(20),
  INTERNAL_DOMAINS: "contoso.com, contoso.com",
  ALLOWED_EMAIL_DOMAINS: "contoso.com",
  ALLOWED_CALLER_GROUP: "11111111-1111-4111-8111-111111111111",
  SPFX_ALLOWED_ORIGIN: "https://contoso.sharepoint.com",
  API_AUDIENCE: "api://case-mail-auto",
};

describe("loadConfig", () => {
  it("parses valid settings and normalizes CSV domain lists", () => {
    const cfg = loadConfig(validEnv);
    expect(cfg.TENANT_ID).toBe(validEnv.TENANT_ID);
    expect(cfg.INTERNAL_DOMAINS).toEqual(["contoso.com", "contoso.com"]);
    expect(cfg.ALLOWED_EMAIL_DOMAINS).toEqual(["contoso.com"]);
    expect(cfg.CONTROL_LIST_EMAIL_COLUMN).toBe("Title");
    expect(cfg.EXCHANGE_SCOPE_GROUP).toBe("grp-case-mail-auto-mailboxes");
  });

  it("fails fast with a clear error listing missing required settings", () => {
    expect(() => loadConfig({})).toThrowError(/Invalid or missing application configuration/);
    expect(() => loadConfig({})).toThrowError(/TENANT_ID/);
    expect(() => loadConfig({})).toThrowError(/WEBHOOK_SECRET/);
  });

  it("rejects non-HTTPS URLs for webhook and SPFx origin", () => {
    expect(() =>
      loadConfig({
        ...validEnv,
        WEBHOOK_BASE_URL: "http://func-contoso-mail.azurewebsites.net",
      })
    ).toThrowError(/WEBHOOK_BASE_URL/);

    expect(() =>
      loadConfig({
        ...validEnv,
        SPFX_ALLOWED_ORIGIN: "http://contoso.sharepoint.com",
      })
    ).toThrowError(/SPFX_ALLOWED_ORIGIN/);
  });

  it("requires at least one of ALLOWED_CALLER_GROUP or ALLOWED_CALLER_ROLE", () => {
    const envWithoutCallerAuth = { ...validEnv };
    delete envWithoutCallerAuth.ALLOWED_CALLER_GROUP;
    expect(() => loadConfig(envWithoutCallerAuth)).toThrowError(
      /ALLOWED_CALLER_GROUP or ALLOWED_CALLER_ROLE/
    );
  });
});
