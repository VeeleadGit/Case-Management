import { beforeEach, describe, expect, it, vi } from "vitest";

const graphList = vi.fn();
const graphRequest = vi.fn();
const runSetupCheck = vi.fn();
const listActiveRows = vi.fn();
const resolveCaseSite = vi.fn();

vi.mock("../src/lib/config.js", () => ({
  getConfig: () => ({
    CONFIG_LIST_NAME: "CMConfig",
    WEBHOOK_BASE_URL: "https://func-x.azurewebsites.net",
    FUNCTION_APP_NAME: "func-x",
    SETUP_KEY: "k".repeat(20),
    TEMPLATE_VERSION: "v1.0.0",
    INSTALLED_AT: "2026-06-02T00:00:00Z",
  }),
}));
vi.mock("../src/lib/graph.js", () => ({
  graphList: (...a: unknown[]) => graphList(...a),
  graphRequest: (...a: unknown[]) => graphRequest(...a),
}));
vi.mock("../src/lib/sharepoint.js", () => ({ getSiteId: async () => "site-1", listActiveRows: () => listActiveRows() }));
vi.mock("../src/lib/setupCheck.js", () => ({ runSetupCheck: () => runSetupCheck() }));
vi.mock("../src/lib/caseSite.js", () => ({ resolveCaseSite: (...a: unknown[]) => resolveCaseSite(...a) }));

const { finishSetup, checkSchema } = await import("../src/lib/finishSetup.js");

const lists = [
  { id: "l1", name: "CMSettings" },
  { id: "l2", name: "CMConfig" },
];
function wire(opts: { configRows?: unknown[]; columns?: string[]; allLists?: typeof lists } = {}) {
  graphList.mockImplementation(async (path: string) => {
    if (path.includes("/columns")) return (opts.columns ?? ["Title", "Value"]).map((name) => ({ name }));
    if (path.includes("/items")) return opts.configRows ?? [];
    return opts.allLists ?? lists;
  });
  graphRequest.mockResolvedValue({});
}

describe("finishSetup", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    runSetupCheck.mockResolvedValue({ ready: true, checks: [{ name: "AI model", ok: true, detail: "ok" }] });
    listActiveRows.mockResolvedValue([]);
    wire();
  });

  it("saves the settings and writes azureSetup last when every check passes", async () => {
    const result = await finishSetup(new Date("2026-01-01T00:00:00Z"));
    expect(result).toEqual({ done: true, alreadyDone: false });
    const titles = graphRequest.mock.calls.map((c) => (c[2] as { body: { fields: { Title: string } } }).body.fields.Title);
    expect(titles).toEqual(["AzureBackend", "azureSetup"]);
    const backend = JSON.parse((graphRequest.mock.calls[0]?.[2] as { body: { fields: { Value: string } } }).body.fields.Value);
    expect(backend).toMatchObject({ apiBaseUrl: "https://func-x.azurewebsites.net/api", functionAppName: "func-x", templateVersion: "v1.0.0" });
    const done = JSON.parse((graphRequest.mock.calls[1]?.[2] as { body: { fields: { Value: string } } }).body.fields.Value);
    expect(done.stage).toBe("done");
  });

  it("still saves when only the by-hand mail access step is not done yet", async () => {
    runSetupCheck.mockResolvedValue({
      ready: true,
      checks: [
        { name: "AI model", ok: true, detail: "ok" },
        { name: "Mail access (Exchange scope)", ok: false, required: false, detail: "not yet" },
      ],
    });
    const result = await finishSetup(new Date("2026-01-01T00:00:00Z"));
    expect(result).toEqual({ done: true, alreadyDone: false });
    const titles = graphRequest.mock.calls.map((c) => (c[2] as { body: { fields: { Title: string } } }).body.fields.Title);
    expect(titles).toEqual(["AzureBackend", "azureSetup"]);
  });

  it("saves nothing when a check fails", async () => {
    runSetupCheck.mockResolvedValue({ ready: false, checks: [{ name: "AI model", ok: false, detail: "no" }] });
    const result = await finishSetup();
    expect(result.done).toBe(false);
    expect(graphRequest).not.toHaveBeenCalled();
  });

  it("saves nothing when the config list is missing, and says so", async () => {
    wire({ allLists: [{ id: "l1", name: "CMSettings" }] });
    const result = await finishSetup();
    expect(result.done).toBe(false);
    expect(graphRequest).not.toHaveBeenCalled();
    expect(JSON.stringify(result)).toContain("CMConfig");
  });

  it("saves nothing when a config column is missing", async () => {
    wire({ columns: ["Title"] });
    const result = await finishSetup();
    expect(result.done).toBe(false);
    expect(graphRequest).not.toHaveBeenCalled();
  });

  it("does nothing again once azureSetup says done for this app", async () => {
    wire({ configRows: [{ id: "9", fields: { Title: "azureSetup", Value: '{"stage":"done","functionAppName":"func-x"}' } }] });
    expect(await finishSetup()).toEqual({ done: true, alreadyDone: true });
    expect(runSetupCheck).not.toHaveBeenCalled();
    expect(graphRequest).not.toHaveBeenCalled();
  });

  it("stands down when a NEWER install is already saved", async () => {
    wire({ configRows: [{ id: "9", fields: { Title: "azureSetup", Value: '{"stage":"done","functionAppName":"func-new","installedAt":"2026-07-01T00:00:00Z"}' } }] });
    expect(await finishSetup()).toEqual({ done: true, alreadyDone: true });
    expect(graphRequest).not.toHaveBeenCalled();
  });

  it("takes over from an OLDER install", async () => {
    wire({ configRows: [{ id: "9", fields: { Title: "azureSetup", Value: '{"stage":"done","functionAppName":"func-old","installedAt":"2026-01-01T00:00:00Z"}' } }, { id: "8", fields: { Title: "AzureBackend" } }] });
    expect(await finishSetup()).toEqual({ done: true, alreadyDone: false });
    const done = JSON.parse((graphRequest.mock.calls[1]?.[2] as { body: { Value: string } }).body.Value);
    expect(done.functionAppName).toBe("func-x");
  });

  it("does not trust a row that is not done", async () => {
    wire({ configRows: [{ id: "9", fields: { Title: "azureSetup", Value: '{"stage":"failed","functionAppName":"func-x"}' } }] });
    expect((await finishSetup()).done).toBe(true);
    expect(runSetupCheck).toHaveBeenCalled();
  });

  it("updates an existing row instead of adding a second one", async () => {
    wire({ configRows: [{ id: "7", fields: { Title: "AzureBackend" } }] });
    await finishSetup();
    expect(graphRequest.mock.calls[0]?.[0]).toBe("PATCH");
    expect(graphRequest.mock.calls[1]?.[0]).toBe("POST");
  });

  it("reports a mailbox site whose lists or columns are missing", async () => {
    listActiveRows.mockResolvedValue([{ siteAddress: "https://t.sharepoint.com/sites/X/careers" }]);
    resolveCaseSite.mockRejectedValue(new Error("Cases is missing the column(s): AISummary."));
    const items = await checkSchema();
    const sites = items.find((i) => i.name === "Mailbox sites");
    expect(sites?.ok).toBe(false);
    expect(sites?.detail).toContain("AISummary");
  });
});
