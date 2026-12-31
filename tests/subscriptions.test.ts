import { beforeEach, describe, expect, it, vi } from "vitest";

vi.mock("../src/lib/config.js", () => ({
  getConfig: () => ({ WEBHOOK_BASE_URL: "https://f.example", WEBHOOK_FUNCTION_KEY: "k".repeat(12), WEBHOOK_SECRET: "s".repeat(40) }),
}));
vi.mock("../src/lib/graph.js", async () => {
  const actual = await vi.importActual<typeof import("../src/lib/graph.js")>("../src/lib/graph.js");
  return { GraphError: actual.GraphError, createMailSubscription: vi.fn(), renewSubscription: vi.fn() };
});
vi.mock("../src/lib/sharepoint.js", () => ({ findControlRow: vi.fn(), listActiveRows: vi.fn(), updateControlRow: vi.fn() }));

import * as graph from "../src/lib/graph.js";
import * as sp from "../src/lib/sharepoint.js";
import { ensureMissingSentSubscriptions, webhookUrl } from "../src/lib/subscriptions.js";

const base = { flowActivated: "Yes", subscriptionId: "in1", listId: "" };

beforeEach(() => {
  vi.resetAllMocks();
  vi.mocked(sp.updateControlRow).mockResolvedValue(undefined);
  vi.mocked(graph.createMailSubscription).mockResolvedValue({ id: "sent9", expirationDateTime: "2026-12-13T00:00:00Z" });
});

describe("webhookUrl", () => {
  it("marks the Sent Items subscription so its mail is told apart", () => {
    expect(webhookUrl("inbox")).not.toContain("folder=");
    expect(webhookUrl("sentitems")).toMatch(/&folder=sent$/);
  });
});

describe("ensureMissingSentSubscriptions", () => {
  it("creates a Sent Items subscription only for active case-site mailboxes that lack one", async () => {
    vi.mocked(sp.listActiveRows).mockResolvedValue([
      { ...base, id: "r1", email: "careers@contoso.com", siteAddress: "https://x/sites/Cases/Careers" },
      { ...base, id: "r2", email: "has@contoso.com", siteAddress: "https://x/sites/Cases/HR", sentSubscriptionId: "already" },
      { ...base, id: "r3", email: "legacy@contoso.com", siteAddress: "" },
    ]);
    const result = await ensureMissingSentSubscriptions(() => undefined);
    expect(result).toEqual({ created: 1, failed: 0 });
    expect(graph.createMailSubscription).toHaveBeenCalledTimes(1);
    expect(graph.createMailSubscription).toHaveBeenCalledWith(expect.objectContaining({ mailbox: "careers@contoso.com", folder: "sentitems" }));
    expect(sp.updateControlRow).toHaveBeenCalledWith("r1", { SentSubscriptionId: "sent9", SentSubscriptionExpiry: "2026-12-13T00:00:00Z" });
  });

  it("counts a failure and keeps going", async () => {
    vi.mocked(sp.listActiveRows).mockResolvedValue([
      { ...base, id: "r1", email: "a@contoso.com", siteAddress: "https://x/sites/Cases/A" },
      { ...base, id: "r2", email: "b@contoso.com", siteAddress: "https://x/sites/Cases/B" },
    ]);
    vi.mocked(graph.createMailSubscription).mockRejectedValueOnce(new Error("denied"));
    expect(await ensureMissingSentSubscriptions(() => undefined)).toEqual({ created: 1, failed: 1 });
  });
});
