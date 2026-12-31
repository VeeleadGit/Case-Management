import type { HttpRequest, InvocationContext } from "@azure/functions";
import { beforeEach, describe, expect, it, vi } from "vitest";

const change = vi.fn();
const verify = vi.fn();

vi.mock("@azure/functions", () => ({ app: { http: vi.fn() } }));
vi.mock("../src/lib/config.js", () => ({
  getConfig: () => ({ SPFX_ALLOWED_ORIGIN: "https://tenant.sharepoint.com", ALLOWED_EMAIL_DOMAINS: ["contoso.com"] }),
}));
vi.mock("../src/lib/access.js", () => ({ changeAccess: (...a: unknown[]) => change(...a) }));
vi.mock("../src/lib/auth.js", async () => {
  const actual = await vi.importActual<typeof import("../src/lib/auth.js")>("../src/lib/auth.js");
  return { ...actual, verifyCaller: (...a: unknown[]) => verify(...a) };
});

const { mailboxAccessHandler } = await import("../src/functions/MailboxAccess.js");
const { AuthError, resetRateLimits } = await import("../src/lib/auth.js");

const context = { log: vi.fn(), error: vi.fn() } as unknown as InvocationContext;
const call = (body: unknown) =>
  mailboxAccessHandler(
    {
      method: "POST",
      headers: new Headers({ authorization: "Bearer x", origin: "https://tenant.sharepoint.com" }),
      json: async () => body,
    } as unknown as HttpRequest,
    context
  );

describe("MailboxAccess", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    resetRateLimits();
    verify.mockResolvedValue({ oid: "admin-1", roles: [], groups: [] });
    change.mockResolvedValue({ status: "ok", results: [{ user: "a@contoso.com", outcome: "done" }] });
  });

  it("changes access for managers only: the agent group is not let in", async () => {
    const res = await call({ mailbox: "HR@contoso.com", action: "Add", users: ["A@contoso.com"] });
    expect(res.status).toBe(200);
    expect(verify.mock.calls[0]).toHaveLength(2);
    expect(change).toHaveBeenCalledWith({ mailbox: "hr@contoso.com", action: "Add", users: ["a@contoso.com"] });
  });

  it("stops a caller the token check refuses", async () => {
    verify.mockRejectedValue(new AuthError(403, "no"));
    expect((await call({ mailbox: "hr@contoso.com", action: "List" })).status).toBe(403);
    expect(change).not.toHaveBeenCalled();
  });

  it("rejects bad input, outside addresses and an empty list", async () => {
    for (const body of [
      {},
      { mailbox: "hr@contoso.com", action: "Delete", users: [] },
      { mailbox: "hr@contoso.com", action: "Add", users: [] },
      { mailbox: "hr@contoso.com", action: "Add", users: ["x@gmail.com"] },
      { mailbox: "hr@contoso.com", action: "Add", users: Array.from({ length: 21 }, (_, i) => `u${i}@contoso.com`) },
      { mailbox: "hr@other.com", action: "List" },
      { mailbox: "hr@contoso.com", action: "List", extra: 1 },
    ]) {
      expect((await call(body)).status).toBe(400);
    }
    expect(change).not.toHaveBeenCalled();
  });

  it("maps outcomes and hides error details", async () => {
    change.mockResolvedValueOnce({ status: "mailbox-not-found" });
    expect((await call({ mailbox: "hr@contoso.com", action: "List" })).status).toBe(404);
    change.mockResolvedValueOnce({ status: "not-shared" });
    expect((await call({ mailbox: "hr@contoso.com", action: "List" })).status).toBe(400);
    change.mockResolvedValueOnce({ status: "ok", results: [{ user: "a@contoso.com", outcome: "failed" }] });
    expect((await call({ mailbox: "hr@contoso.com", action: "Add", users: ["a@contoso.com"] })).status).toBe(207);
    change.mockRejectedValueOnce(new Error("secret detail"));
    const res = await call({ mailbox: "hr@contoso.com", action: "List" });
    expect(res.status).toBe(500);
    expect(JSON.stringify(res.jsonBody)).not.toContain("secret detail");
  });
});
