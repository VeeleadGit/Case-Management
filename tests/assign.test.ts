import { beforeEach, describe, expect, it, vi } from "vitest";

const calls: { method: string; path: string; body?: Record<string, unknown> }[] = [];
let controlRows: unknown[] = [];
let freshRow: unknown = null;
let freshThrows = false;

const row = (over: Record<string, unknown> = {}) => ({
  id: "1", email: "careers@x.com", flowActivated: "Yes", subscriptionId: "s", listId: "", siteAddress: "https://h.sharepoint.com/sites/Cases/Careers", isPaused: false, ...over,
});

vi.mock("../src/lib/sharepoint.js", () => ({
  getSiteId: async () => "main",
  listActiveRows: async () => controlRows,
  findControlRow: async () => {
    if (freshThrows) throw new Error("cannot read");
    return freshRow;
  },
}));
vi.mock("../src/lib/caseSite.js", () => ({ resolveCaseSite: async () => ({ siteId: "sub", casesListId: "cases", activitiesListId: "acts", driveId: "d" }) }));
vi.mock("../src/lib/graph.js", () => {
  class GraphError extends Error {
    constructor(readonly status: number, message: string) {
      super(message);
    }
  }
  const fresh = Date.now() - 20_000;
  const list = async (path: string) => {
    if (path.includes("/lists/CMSettings/")) return [{ id: "1", fields: { Title: "DispatcherMode", Value: "azure" } }];
    if (path.includes("CMHolidays") || path.includes("CMLeave") || path.includes("CMTeamCover")) return [];
    if (path.endsWith("/lists?$select=id,displayName")) {
      return ["AssignmentQueueAgents", "SLASettings", "AssignmentQueue", "BusinessHours", "NotificationHistory", "CaseAuditHistory"].map((n) => ({ id: n, displayName: n }));
    }
    if (path.includes("/AssignmentQueueAgents/")) {
      return [1, 2, 3].map((n) => ({ id: String(n), fields: { Title: `Agent ${n}`, AgentLookupId: String(10 + n), OrderIndex: n, IsActive: true, CapacityPerDay: 0, LastSeen: new Date(fresh).toISOString() } }));
    }
    if (path.includes("/SLASettings/")) return [{ id: "1", fields: { AssignmentMode: "Auto", SLA_Due: 60, SLA_Unit: "Minutes" } }];
    if (path.includes("/AssignmentQueue/")) return [{ id: "1", "@odata.etag": '"q"', fields: { Title: "Dispatcher", LastAgentId: 0 } }];
    if (path.includes("/BusinessHours/")) return [];
    if (path.includes("AgentAssignedTime ge")) return [];
    if (path.includes("/cases/items")) return [{ id: "100", "@odata.etag": '"c"', fields: { AssignmentStatus: "Pending", Status: "New" } }];
    return [];
  };
  return {
    GraphError,
    odataString: (s: string) => s,
    graphList: list,
    graphRequest: async (method: string, path: string, options: { body?: Record<string, unknown> } = {}) => {
      calls.push({ method, path, body: options.body });
      if (method === "GET") return { "@odata.etag": '"c"', fields: { Title: "t", AssignmentStatus: "Pending" } };
      return undefined;
    },
  };
});

import { runAssignmentPass } from "../src/lib/assign.js";

const writesToCases = () => calls.filter((c) => c.method === "PATCH" && c.path.includes("/lists/cases/items/"));

beforeEach(() => {
  calls.length = 0;
  controlRows = [row()];
  freshRow = row();
  freshThrows = false;
});

describe("runAssignmentPass and paused mailboxes", () => {
  it("assigns in a mailbox that is not paused", async () => {
    const summary = await runAssignmentPass(() => undefined);
    expect(summary.assigned).toBe(1);
    expect(writesToCases()).toHaveLength(1);
    expect(writesToCases()[0]?.body).toMatchObject({ AssignmentStatus: "Assigned" });
  });

  it("a paused mailbox is skipped before anything is read from it", async () => {
    controlRows = [row({ isPaused: true })];
    const summary = await runAssignmentPass(() => undefined);
    expect(summary.assigned).toBe(0);
    expect(calls).toHaveLength(0);
    expect(summary.notes.join(" ")).toContain("paused");
  });

  it("a mailbox paused a moment before the write (fresh read) gets nothing", async () => {
    freshRow = row({ isPaused: true });
    const summary = await runAssignmentPass(() => undefined);
    expect(summary.assigned).toBe(0);
    expect(calls.some((c) => c.method === "PATCH")).toBe(false);
  });

  it("when the pause flag cannot be read, the mailbox counts as paused and nothing is assigned", async () => {
    freshThrows = true;
    const summary = await runAssignmentPass(() => undefined);
    expect(summary.assigned).toBe(0);
    expect(calls.some((c) => c.method === "PATCH")).toBe(false);
  });

  it("a mailbox switched off in the meantime gets nothing either", async () => {
    freshRow = row({ flowActivated: "No" });
    expect((await runAssignmentPass(() => undefined)).assigned).toBe(0);
  });
});
