import { beforeEach, describe, expect, it, vi } from "vitest";

const ex = vi.hoisted(() => ({
  getMailbox: vi.fn(),
  isSharedMailbox: (m: { RecipientTypeDetails?: string }) => m.RecipientTypeDetails === "SharedMailbox",
  listFullAccess: vi.fn(),
  addFullAccess: vi.fn(),
  removeFullAccess: vi.fn(),
  addSendAs: vi.fn(),
  removeSendAs: vi.fn(),
  addToAgentGroup: vi.fn(),
  removeFromAgentGroup: vi.fn(),
}));
vi.mock("../src/lib/exchange.js", async () => {
  const actual = await vi.importActual<typeof import("../src/lib/exchange.js")>("../src/lib/exchange.js");
  return { ExchangeError: actual.ExchangeError, ...ex };
});
const findControlRow = vi.hoisted(() => vi.fn());
const listActiveRows = vi.hoisted(() => vi.fn());
vi.mock("../src/lib/sharepoint.js", () => ({ findControlRow, listActiveRows }));

const { changeAccess } = await import("../src/lib/access.js");
const { ExchangeError } = await import("../src/lib/exchange.js");

describe("changeAccess", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    findControlRow.mockResolvedValue({ id: "1", email: "hr@contoso.com" });
    ex.getMailbox.mockResolvedValue({ RecipientTypeDetails: "SharedMailbox" });
    listActiveRows.mockResolvedValue([{ email: "hr@contoso.com" }, { email: "careers@contoso.com" }]);
    ex.listFullAccess.mockResolvedValue([]);
  });

  it("touches nothing when the mailbox is not switched on in the control list", async () => {
    findControlRow.mockResolvedValue(null);
    expect((await changeAccess({ mailbox: "hr@contoso.com", action: "Add", users: ["a@contoso.com"] })).status).toBe("mailbox-not-found");
    expect(ex.addFullAccess).not.toHaveBeenCalled();
  });

  it("refuses a mailbox that is not shared, so nobody gets into a personal mailbox", async () => {
    ex.getMailbox.mockResolvedValue({ RecipientTypeDetails: "UserMailbox" });
    expect((await changeAccess({ mailbox: "hr@contoso.com", action: "Add", users: ["a@contoso.com"] })).status).toBe("not-shared");
    expect(ex.addFullAccess).not.toHaveBeenCalled();
  });

  it("adds each listed person once and reports one result each", async () => {
    const r = await changeAccess({ mailbox: "hr@contoso.com", action: "Add", users: ["a@contoso.com", "b@contoso.com", "a@contoso.com"] });
    expect(ex.addFullAccess).toHaveBeenCalledTimes(2);
    expect(r.results).toEqual([{ user: "a@contoso.com", outcome: "done" }, { user: "b@contoso.com", outcome: "done" }]);
  });

  it("also lets the person send as the mailbox and joins the case agents group", async () => {
    await changeAccess({ mailbox: "hr@contoso.com", action: "Add", users: ["a@contoso.com"] });
    expect(ex.addSendAs).toHaveBeenCalledWith("hr@contoso.com", "a@contoso.com");
    expect(ex.addToAgentGroup).toHaveBeenCalledWith("a@contoso.com");
  });

  it("leaves the agents group on removal only when no other mailbox is left", async () => {
    ex.listFullAccess.mockImplementation(async (m: string) => (m === "careers@contoso.com" ? ["a@contoso.com"] : []));
    await changeAccess({ mailbox: "hr@contoso.com", action: "Remove", users: ["a@contoso.com"] });
    expect(ex.removeSendAs).toHaveBeenCalledWith("hr@contoso.com", "a@contoso.com");
    expect(ex.removeFromAgentGroup).not.toHaveBeenCalled();
    ex.listFullAccess.mockResolvedValue([]);
    await changeAccess({ mailbox: "hr@contoso.com", action: "Remove", users: ["a@contoso.com"] });
    expect(ex.removeFromAgentGroup).toHaveBeenCalledWith("a@contoso.com");
  });

  it("removes only the listed people", async () => {
    await changeAccess({ mailbox: "hr@contoso.com", action: "Remove", users: ["a@contoso.com"] });
    expect(ex.removeFullAccess).toHaveBeenCalledWith("hr@contoso.com", "a@contoso.com");
    expect(ex.addFullAccess).not.toHaveBeenCalled();
  });

  it("lists who has access without changing anything", async () => {
    ex.listFullAccess.mockResolvedValue(["a@contoso.com"]);
    expect(await changeAccess({ mailbox: "hr@contoso.com", action: "List", users: [] })).toEqual({ status: "ok", people: ["a@contoso.com"] });
    expect(ex.addFullAccess).not.toHaveBeenCalled();
  });

  it("marks one person as failed and carries on, but stops when the function has no permission", async () => {
    ex.addFullAccess.mockRejectedValueOnce(new ExchangeError(400, "bad user"));
    const r = await changeAccess({ mailbox: "hr@contoso.com", action: "Add", users: ["x@contoso.com", "b@contoso.com"] });
    expect(r.results?.map((x) => x.outcome)).toEqual(["failed", "done"]);
    ex.addFullAccess.mockRejectedValue(new ExchangeError(403, "denied"));
    await expect(changeAccess({ mailbox: "hr@contoso.com", action: "Add", users: ["c@contoso.com"] })).rejects.toThrow();
  });
});
