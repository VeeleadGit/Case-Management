import { beforeEach, describe, expect, it, vi } from "vitest";

vi.mock("../src/lib/exchange.js", () => ({
  getMailbox: vi.fn(),
  isSharedMailbox: vi.fn(),
  convertToShared: vi.fn(),
  addToScopeGroup: vi.fn(),
}));
vi.mock("../src/lib/graph.js", async () => {
  const actual = await vi.importActual<typeof import("../src/lib/graph.js")>("../src/lib/graph.js");
  return {
    GraphError: actual.GraphError,
    probeMailboxAccess: vi.fn(),
    deleteSubscription: vi.fn(),
  };
});
vi.mock("../src/lib/sharepoint.js", () => ({
  getOrCreateControlRow: vi.fn(),
  findControlRow: vi.fn(),
  listInactiveRows: vi.fn(),
  updateControlRow: vi.fn(),
  ensureMailList: vi.fn(),
  ensureAttachmentsLibrary: vi.fn(),
}));
vi.mock("../src/lib/subscriptions.js", () => ({ ensureSubscription: vi.fn(), ensureSentSubscription: vi.fn() }));
vi.mock("../src/lib/caseSite.js", async () => {
  const actual = await vi.importActual<typeof import("../src/lib/caseSite.js")>("../src/lib/caseSite.js");
  return { CaseSiteError: actual.CaseSiteError, resolveCaseSite: vi.fn() };
});

import * as caseSite from "../src/lib/caseSite.js";
import * as exchange from "../src/lib/exchange.js";
import * as graph from "../src/lib/graph.js";
import * as sp from "../src/lib/sharepoint.js";
import * as subs from "../src/lib/subscriptions.js";
import { addMailbox, ManageError, recheckPendingAccess, removeMailbox } from "../src/lib/manage.js";

const row = { id: "r1", email: "hr@contoso.com", flowActivated: "No", subscriptionId: "", listId: "" };

beforeEach(() => {
  vi.resetAllMocks();
  vi.mocked(sp.getOrCreateControlRow).mockResolvedValue(row);
  vi.mocked(sp.findControlRow).mockResolvedValue({ ...row, flowActivated: "Yes", subscriptionId: "sub1" });
  vi.mocked(graph.probeMailboxAccess).mockResolvedValue("ok");
  vi.mocked(sp.updateControlRow).mockResolvedValue(undefined);
  vi.mocked(sp.ensureMailList).mockResolvedValue("L1");
  vi.mocked(subs.ensureSubscription).mockResolvedValue({ id: "sub1", expiry: "2026-12-12T00:00:00Z" });
  vi.mocked(subs.ensureSentSubscription).mockResolvedValue({ id: "sent1", expiry: "2026-12-12T01:00:00Z" });
});

describe("addMailbox", () => {
  it("sets up list, library, and subscription when mailbox access is ok, without calling Exchange", async () => {
    const result = await addMailbox("hr@contoso.com");
    expect(result.status).toBe("active");
    expect(graph.probeMailboxAccess).toHaveBeenCalledWith("hr@contoso.com");
    expect(exchange.getMailbox).not.toHaveBeenCalled();
    expect(exchange.convertToShared).not.toHaveBeenCalled();
    expect(exchange.addToScopeGroup).not.toHaveBeenCalled();
    expect(sp.ensureMailList).toHaveBeenCalledWith("hr@contoso.com");
    expect(sp.ensureAttachmentsLibrary).toHaveBeenCalled();
    expect(sp.updateControlRow).toHaveBeenLastCalledWith("r1", {
      FlowActivated: "Yes",
      ListId: "L1",
      SubscriptionId: "sub1",
      SubscriptionExpiry: "2026-12-12T00:00:00Z",
      LastError: "",
    });
  });

  it("returns pending-access and sets row No with guidance when mailbox access is denied", async () => {
    vi.mocked(graph.probeMailboxAccess).mockResolvedValue("denied");
    const result = await addMailbox("hr@contoso.com");
    expect(result).toEqual({
      status: "pending-access",
      message: "Ask an admin to add this mailbox to the group grp-case-mail-auto-mailboxes, then run Add again",
    });
    expect(exchange.getMailbox).not.toHaveBeenCalled();
    expect(exchange.addToScopeGroup).not.toHaveBeenCalled();
    expect(sp.ensureMailList).not.toHaveBeenCalled();
    expect(subs.ensureSubscription).not.toHaveBeenCalled();
    expect(sp.updateControlRow).toHaveBeenCalledWith("r1", {
      FlowActivated: "No",
      LastError: "Ask an admin to add this mailbox to the group grp-case-mail-auto-mailboxes, then run Add again",
    });
  });

  it("fails with 404 when Graph reports the mailbox does not exist and marks the row Failed", async () => {
    vi.mocked(graph.probeMailboxAccess).mockRejectedValue(new graph.GraphError(404, "Mailbox not found"));
    await expect(addMailbox("hr@contoso.com")).rejects.toMatchObject({ httpStatus: 404 });
    await expect(addMailbox("hr@contoso.com")).rejects.toBeInstanceOf(ManageError);
    expect(sp.updateControlRow).toHaveBeenCalledWith("r1", expect.objectContaining({ FlowActivated: "Failed" }));
    expect(sp.ensureMailList).not.toHaveBeenCalled();
  });

  it("marks the row Failed when a later step fails", async () => {
    vi.mocked(subs.ensureSubscription).mockRejectedValue(new Error("graph down"));
    await expect(addMailbox("hr@contoso.com")).rejects.toThrow("graph down");
    expect(sp.updateControlRow).toHaveBeenCalledWith("r1", { FlowActivated: "Failed", LastError: "graph down" });
  });
});

describe("addMailbox with a case site", () => {
  const siteRow = { ...row, siteAddress: "https://contoso.sharepoint.com/sites/Cases/HR" };

  it("checks the site, subscribes, and creates no list or library", async () => {
    vi.mocked(sp.getOrCreateControlRow).mockResolvedValue(siteRow);
    vi.mocked(caseSite.resolveCaseSite).mockResolvedValue({ siteId: "S", casesListId: "C", activitiesListId: "A", driveId: "D" });
    const result = await addMailbox("hr@contoso.com");
    expect(result.status).toBe("active");
    expect(caseSite.resolveCaseSite).toHaveBeenCalledWith(siteRow.siteAddress);
    expect(sp.ensureMailList).not.toHaveBeenCalled();
    expect(sp.ensureAttachmentsLibrary).not.toHaveBeenCalled();
    expect(sp.updateControlRow).toHaveBeenLastCalledWith("r1", {
      FlowActivated: "Yes",
      SubscriptionId: "sub1",
      SubscriptionExpiry: "2026-12-12T00:00:00Z",
      SentSubscriptionId: "sent1",
      SentSubscriptionExpiry: "2026-12-12T01:00:00Z",
      LastError: "",
    });
  });

  it("marks the row Failed with the reason when the site is missing a list, and subscribes to nothing", async () => {
    vi.mocked(sp.getOrCreateControlRow).mockResolvedValue(siteRow);
    vi.mocked(caseSite.resolveCaseSite).mockRejectedValue(new caseSite.CaseSiteError("The site is missing the CaseActivities list or library. It was not created."));
    await expect(addMailbox("hr@contoso.com")).rejects.toMatchObject({ httpStatus: 400 });
    expect(subs.ensureSubscription).not.toHaveBeenCalled();
    expect(sp.updateControlRow).toHaveBeenCalledWith("r1", expect.objectContaining({ FlowActivated: "Failed" }));
  });
});

describe("recheckPendingAccess", () => {
  const PENDING = "Ask an admin to add this mailbox to the group grp-case-mail-auto-mailboxes, then run Add again";
  const pendingRow = { ...row, lastError: PENDING };

  it("switches a waiting mailbox on once access exists", async () => {
    vi.mocked(sp.listInactiveRows).mockResolvedValue([pendingRow]);
    const result = await recheckPendingAccess(() => undefined);
    expect(result).toEqual({ activated: 1, stillPending: 0, failed: 0 });
    expect(sp.updateControlRow).toHaveBeenLastCalledWith("r1", expect.objectContaining({ FlowActivated: "Yes" }));
  });

  it("leaves a mailbox alone, and writes nothing, while access is still denied", async () => {
    vi.mocked(sp.listInactiveRows).mockResolvedValue([pendingRow]);
    vi.mocked(graph.probeMailboxAccess).mockResolvedValue("denied");
    const result = await recheckPendingAccess(() => undefined);
    expect(result).toEqual({ activated: 0, stillPending: 1, failed: 0 });
    expect(sp.updateControlRow).not.toHaveBeenCalled();
  });

  it("never switches back on a mailbox that was turned off with Delete", async () => {
    vi.mocked(sp.listInactiveRows).mockResolvedValue([{ ...row, lastError: "" }]);
    const result = await recheckPendingAccess(() => undefined);
    expect(result).toEqual({ activated: 0, stillPending: 0, failed: 0 });
    expect(graph.probeMailboxAccess).not.toHaveBeenCalled();
  });

  it("counts a failure and keeps going with the other mailboxes", async () => {
    vi.mocked(sp.listInactiveRows).mockResolvedValue([pendingRow, { ...pendingRow, id: "r2", email: "it@contoso.com" }]);
    vi.mocked(graph.probeMailboxAccess).mockRejectedValueOnce(new Error("graph down")).mockResolvedValue("ok");
    const result = await recheckPendingAccess(() => undefined);
    expect(result).toEqual({ activated: 1, stillPending: 0, failed: 1 });
  });
});

describe("removeMailbox", () => {
  it("removes only the subscription and switches the flow off", async () => {
    const result = await removeMailbox("hr@contoso.com");
    expect(result.status).toBe("inactive");
    expect(graph.deleteSubscription).toHaveBeenCalledWith("sub1");
    expect(sp.updateControlRow).toHaveBeenCalledWith("r1", {
      FlowActivated: "No",
      SubscriptionId: "",
      SubscriptionExpiry: null,
      LastError: "",
    });
    // nothing else is touched
    expect(exchange.convertToShared).not.toHaveBeenCalled();
    expect(sp.ensureMailList).not.toHaveBeenCalled();
  });

  it("also removes the Sent Items subscription when there is one", async () => {
    vi.mocked(sp.findControlRow).mockResolvedValue({ ...row, flowActivated: "Yes", subscriptionId: "sub1", sentSubscriptionId: "sent1" });
    await removeMailbox("hr@contoso.com");
    expect(graph.deleteSubscription).toHaveBeenCalledWith("sub1");
    expect(graph.deleteSubscription).toHaveBeenCalledWith("sent1");
    expect(sp.updateControlRow).toHaveBeenCalledWith("r1", expect.objectContaining({ SentSubscriptionId: "", SentSubscriptionExpiry: null }));
  });

  it("is a harmless no-op for a mailbox that was never set up", async () => {
    vi.mocked(sp.findControlRow).mockResolvedValue(null);
    expect((await removeMailbox("hr@contoso.com")).status).toBe("inactive");
    expect(graph.deleteSubscription).not.toHaveBeenCalled();
    expect(sp.updateControlRow).not.toHaveBeenCalled();
  });
});
