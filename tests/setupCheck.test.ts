import { beforeEach, describe, expect, it, vi } from "vitest";

const cfg = vi.hoisted(() => ({ value: {} as Record<string, unknown>, fail: false }));
const sp = vi.hoisted(() => ({ getSiteId: vi.fn(), listActiveRows: vi.fn() }));
const chat = vi.hoisted(() => vi.fn());
const probe = vi.hoisted(() => vi.fn());

vi.mock("../src/lib/config.js", () => ({
  getConfig: () => {
    if (cfg.fail) throw new Error("Invalid or missing application configuration:\n- TENANT_ID: required");
    return cfg.value;
  },
}));
vi.mock("../src/lib/sharepoint.js", () => sp);
vi.mock("../src/lib/summary.js", () => ({ callChat: chat }));
vi.mock("../src/lib/graph.js", async () => {
  const actual = await vi.importActual<typeof import("../src/lib/graph.js")>("../src/lib/graph.js");
  return { GraphError: actual.GraphError, probeMailboxAccess: probe };
});

const { runSetupCheck } = await import("../src/lib/setupCheck.js");
const { GraphError } = await import("../src/lib/graph.js");

describe("runSetupCheck", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    cfg.fail = false;
    cfg.value = { WEBHOOK_FUNCTION_KEY: "real-key-value", AZURE_OPENAI_ENDPOINT: "https://x.openai.azure.com" };
    sp.getSiteId.mockResolvedValue("site");
    sp.listActiveRows.mockResolvedValue([{ email: "careers@x.com" }]);
    probe.mockResolvedValue("ok");
    chat.mockResolvedValue('{"ok":true}');
  });

  it("is ready when every part answers", async () => {
    const r = await runSetupCheck();
    expect(r.ready).toBe(true);
    expect(r.checks.every((c) => c.ok)).toBe(true);
  });

  it("stops early and names the missing settings", async () => {
    cfg.fail = true;
    const r = await runSetupCheck();
    expect(r.ready).toBe(false);
    expect(r.checks).toHaveLength(1);
    expect(r.checks[0]?.detail).toContain("TENANT_ID");
  });

  it("says a new permission may need minutes instead of showing the raw error", async () => {
    sp.getSiteId.mockRejectedValue(new GraphError(403, "Forbidden: secret detail", "x"));
    const r = await runSetupCheck();
    const site = r.checks.find((c) => c.name === "SharePoint site access");
    expect(site?.ok).toBe(false);
    expect(site?.detail).toContain("5 to 10 minutes");
    expect(JSON.stringify(r)).not.toContain("secret detail");
    expect(r.ready).toBe(false);
  });

  it("is not ready while the webhook key is still the placeholder, or the AI refuses", async () => {
    cfg.value = { ...cfg.value, WEBHOOK_FUNCTION_KEY: "pending-install" };
    chat.mockRejectedValue(new Error("Azure OpenAI answered with status 403"));
    const r = await runSetupCheck();
    expect(r.checks.find((c) => c.name === "Webhook key")?.ok).toBe(false);
    expect(r.checks.find((c) => c.name === "AI model")?.ok).toBe(false);
  });

  it("does not fail when no mailbox is switched on yet", async () => {
    sp.listActiveRows.mockResolvedValue([]);
    const r = await runSetupCheck();
    expect(r.ready).toBe(true);
    expect(probe).not.toHaveBeenCalled();
  });

  it("still finishes the setup when a switched-on mailbox cannot be read yet (Exchange access is done by hand afterwards)", async () => {
    probe.mockResolvedValue("denied");
    const r = await runSetupCheck();
    const mail = r.checks.find((c) => c.name === "Mail access (Exchange scope)");
    expect(mail?.ok).toBe(false);
    expect(mail?.required).toBe(false);
    expect(r.ready).toBe(true);
  });

  it("is still not ready when a required part fails, even if mail access also fails", async () => {
    probe.mockResolvedValue("denied");
    chat.mockRejectedValue(new Error("no model"));
    const r = await runSetupCheck();
    expect(r.ready).toBe(false);
  });
});
