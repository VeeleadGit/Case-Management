import type { HttpRequest, InvocationContext } from "@azure/functions";
import { beforeEach, describe, expect, it, vi } from "vitest";

const regenerate = vi.fn();
const verify = vi.fn();
const fullAccess = vi.fn();

vi.mock("@azure/functions", () => ({ app: { http: vi.fn() } }));
vi.mock("../src/lib/config.js", () => ({
  getConfig: () => ({ SPFX_ALLOWED_ORIGIN: "https://tenant.sharepoint.com", ALLOWED_EMAIL_DOMAINS: ["contoso.com"] }),
}));
vi.mock("../src/lib/draftReply.js", () => ({ regenerateDraft: (...a: unknown[]) => regenerate(...a) }));
vi.mock("../src/lib/exchange.js", () => ({ listFullAccess: (...a: unknown[]) => fullAccess(...a) }));
vi.mock("../src/lib/auth.js", async () => {
  const actual = await vi.importActual<typeof import("../src/lib/auth.js")>("../src/lib/auth.js");
  return { ...actual, verifyCaller: (...a: unknown[]) => verify(...a) };
});

const { regenerateDraftHandler } = await import("../src/functions/RegenerateDraft.js");
const { AuthError, resetRateLimits } = await import("../src/lib/auth.js");

const context = { log: vi.fn(), error: vi.fn() } as unknown as InvocationContext;
const call = (body: unknown, method = "POST") =>
  regenerateDraftHandler(
    {
      method,
      headers: new Headers({ authorization: "Bearer x", origin: "https://tenant.sharepoint.com" }),
      json: async () => body,
    } as unknown as HttpRequest,
    context
  );

describe("RegenerateDraft", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    resetRateLimits();
    verify.mockResolvedValue({ oid: "agent-1", upn: "Agent@Contoso.com", isManager: false, roles: [], groups: [] });
    fullAccess.mockResolvedValue(["agent@contoso.com"]);
    regenerate.mockResolvedValue("written");
  });

  it("makes a draft for a signed-in agent and allows agents through the token check", async () => {
    const res = await call({ mailbox: "Careers@Contoso.com", activityId: 12, instruction: " shorter " });
    expect(res.status).toBe(200);
    expect(verify.mock.calls[0]?.[3]).toBe(true);
    expect(regenerate).toHaveBeenCalledWith({ mailbox: "careers@contoso.com", activityId: 12, instruction: "shorter" });
  });

  it("refuses an agent who has no Full Access to that mailbox", async () => {
    fullAccess.mockResolvedValue(["other@contoso.com"]);
    expect((await call({ mailbox: "hr@contoso.com", activityId: 1 })).status).toBe(403);
    expect(regenerate).not.toHaveBeenCalled();
  });

  it("refuses an agent whose token has no sign-in name, and does not ask Exchange", async () => {
    verify.mockResolvedValue({ oid: "agent-1", isManager: false, roles: [], groups: [] });
    expect((await call({ mailbox: "hr@contoso.com", activityId: 1 })).status).toBe(403);
    expect(fullAccess).not.toHaveBeenCalled();
  });

  it("lets a manager use any mailbox without the Full Access check", async () => {
    verify.mockResolvedValue({ oid: "m-1", isManager: true, roles: [], groups: [] });
    expect((await call({ mailbox: "hr@contoso.com", activityId: 1 })).status).toBe(200);
    expect(fullAccess).not.toHaveBeenCalled();
  });

  it("refuses when Exchange cannot be read", async () => {
    fullAccess.mockRejectedValue(new Error("boom"));
    expect((await call({ mailbox: "hr@contoso.com", activityId: 1 })).status).toBe(500);
    expect(regenerate).not.toHaveBeenCalled();
  });

  it("refuses a caller the token check refuses, without touching anything", async () => {
    verify.mockRejectedValue(new AuthError(403, "Caller is not allowed to manage mailboxes"));
    expect((await call({ mailbox: "careers@contoso.com", activityId: 1 })).status).toBe(403);
    expect(regenerate).not.toHaveBeenCalled();
  });

  it("rejects bad input", async () => {
    for (const body of [
      {},
      { mailbox: "careers@contoso.com", activityId: "12" },
      { mailbox: "careers@contoso.com", activityId: -1 },
      { mailbox: "careers@contoso.com", activityId: 1, instruction: "x".repeat(501) },
      { mailbox: "careers@contoso.com", activityId: 1, extra: true },
      { mailbox: "someone@other.com", activityId: 1 },
    ]) {
      expect((await call(body)).status).toBe(400);
    }
    expect(regenerate).not.toHaveBeenCalled();
  });

  it("limits how often one person can call", async () => {
    let last = 0;
    for (let i = 0; i < 7; i += 1) {
      last = (await call({ mailbox: "careers@contoso.com", activityId: 1 })).status ?? 0;
    }
    expect(last).toBe(429);
  });

  it("maps outcomes and hides error details", async () => {
    regenerate.mockResolvedValueOnce("mail-gone");
    expect((await call({ mailbox: "careers@contoso.com", activityId: 1 })).status).toBe(404);
    regenerate.mockRejectedValueOnce(new Error("secret detail"));
    const res = await call({ mailbox: "careers@contoso.com", activityId: 1 });
    expect(res.status).toBe(500);
    expect(JSON.stringify(res.jsonBody)).not.toContain("secret detail");
  });

  it("answers a preflight only for the allowed origin", async () => {
    expect((await call(undefined, "OPTIONS")).status).toBe(204);
  });
});
