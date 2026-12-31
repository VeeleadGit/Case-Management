import { beforeEach, describe, expect, it, vi } from "vitest";

const calls: { method: string; path: string; body?: Record<string, unknown>; ifMatch?: string }[] = [];
let handler: (method: string, path: string, body?: Record<string, unknown>) => unknown = () => undefined;

vi.mock("../src/lib/graph.js", () => {
  class GraphError extends Error {
    constructor(readonly status: number, message: string) {
      super(message);
    }
  }
  return {
    GraphError,
    graphRequest: async (method: string, path: string, options: { body?: Record<string, unknown>; headers?: Record<string, string> } = {}) => {
      calls.push({ method, path, body: options.body, ifMatch: options.headers?.["If-Match"] });
      return handler(method, path, options.body);
    },
    graphList: async () => [{ id: "hist", displayName: "CaseAuditHistory" }],
  };
});

import { GraphError } from "../src/lib/graph.js";
import { mergeCases } from "../src/lib/merge.js";
import type { CaseInfo } from "../src/lib/mergeLogic.js";

const site = { siteId: "s", casesListId: "cases", activitiesListId: "acts", driveId: "d" };
const info = (id: number, caseId: string): CaseInfo => ({
  id, caseId, requester: "a@x.com", status: "New", spam: false, deleted: false, isSource: false, isPrimary: false, mergedInto: "", conversationId: `c${id}`, createdMs: id,
});
const source = info(2, "CS-B");
const primary = info(1, "CS-A");
const row = (over: Record<string, unknown> = {}, etag = '"1"') => ({ "@odata.etag": etag, fields: { Status: "New", ...over } });
const patches = () => calls.filter((c) => c.method === "PATCH");

beforeEach(() => {
  calls.length = 0;
  handler = (method, path) => (method === "GET" ? (path.includes("/items/1?") ? row({ MergedSourceCaseIDs: '["CS-Z"]' }, '"p"') : row({}, '"s"')) : undefined);
});

describe("mergeCases", () => {
  it("writes the source, then the primary, then each optional column on its own, then two history rows", async () => {
    expect(await mergeCases(site, source, primary, 95, "why", () => undefined, Date.parse("2026-12-28T10:00:00Z"))).toBe("merged");
    const p = patches();
    expect(p.map((c) => Object.keys(c.body ?? {}).join(","))).toEqual([
      "IsMergedSource,MergedIntoCaseID,MergedOn", "IsMergedPrimary,MergedSourceCaseIDs", "MergeFlag", "PrimaryCaseLookup", "ClosedReason", "MergeFlag",
    ]);
    expect(p[0]?.path).toContain("/items/2/fields");
    expect(p[0]?.body).toMatchObject({ IsMergedSource: true, MergedIntoCaseID: "CS-A" });
    expect(p[1]?.path).toContain("/items/1/fields");
    expect(p[1]?.body?.["MergedSourceCaseIDs"]).toBe('["CS-Z","CS-B"]');
    expect(p[0]?.ifMatch).toBe('"s"');
    expect(p[1]?.ifMatch).toBe('"p"');
    expect(p[4]?.body).toEqual({ ClosedReason: "Merged into CS-A" });
    const history = calls.filter((c) => c.method === "POST");
    expect(history).toHaveLength(2);
    expect(history.every((h) => (h.body as { fields: Record<string, unknown> }).fields["ChangedBy"] === "Auto-merge")).toBe(true);
    expect(history.every((h) => (h.body as { fields: Record<string, unknown> }).fields["Action"] === "Merged")).toBe(true);
  });

  it("a missing optional column never fails the merge", async () => {
    handler = (method, path, body) => {
      if (method === "PATCH" && body && ("MergeFlag" in body || "PrimaryCaseLookup" in body || "ClosedReason" in body)) {
        throw new GraphError(400, "column does not exist");
      }
      return method === "GET" ? row({}, '"x"') : undefined;
    };
    expect(await mergeCases(site, source, primary, 95, "why", () => undefined)).toBe("merged");
  });

  it("a person editing the source a moment ago: the write is rejected, nothing else is written", async () => {
    handler = (method) => {
      if (method === "PATCH") throw new GraphError(412, "etag");
      return row();
    };
    expect(await mergeCases(site, source, primary, 95, "why", () => undefined)).toBe("changed");
    expect(patches()).toHaveLength(1);
  });

  it("step 2 failing puts the source back", async () => {
    handler = (method, path, body) => {
      if (method === "PATCH" && path.includes("/items/1/fields")) throw new GraphError(500, "boom");
      return method === "GET" ? row() : body && undefined;
    };
    expect(await mergeCases(site, source, primary, 95, "why", () => undefined)).toBe("failed");
    const last = patches().at(-1);
    expect(last?.path).toContain("/items/2/fields");
    expect(last?.body).toEqual({ IsMergedSource: false, MergedIntoCaseID: "", MergedOn: null });
    expect(calls.some((c) => c.method === "POST")).toBe(false);
  });

  it("the primary changed by a person (412 on step 2) is undone and judged again later", async () => {
    handler = (method, path) => {
      if (method === "PATCH" && path.includes("/items/1/fields")) throw new GraphError(412, "etag");
      return method === "GET" ? row() : undefined;
    };
    expect(await mergeCases(site, source, primary, 95, "why", () => undefined)).toBe("changed");
    expect(patches().at(-1)?.body).toMatchObject({ IsMergedSource: false });
  });

  it("a case that was closed, marked spam or merged in the meantime is not merged at all", async () => {
    for (const over of [{ Status: "Resolved" }, { IsSpam: true }, { IsDeleted: true }, { IsMergedSource: true }]) {
      calls.length = 0;
      handler = (method) => (method === "GET" ? row(over) : undefined);
      expect(await mergeCases(site, source, primary, 95, "why", () => undefined)).toBe("changed");
      expect(patches()).toHaveLength(0);
    }
  });
});
