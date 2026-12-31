import { beforeEach, describe, expect, it, vi } from "vitest";

const config = { AZURE_OPENAI_ENDPOINT: "https://oai.example.com/" as string | undefined, AZURE_OPENAI_DEPLOYMENT: "summary" };
vi.mock("../src/lib/config.js", () => ({ getConfig: () => config }));
vi.mock("../src/lib/graph.js", () => ({
  getMessage: vi.fn(),
  getToken: vi.fn(async () => "token"),
  graphRequest: vi.fn(),
  graphList: vi.fn(),
  listAttachments: vi.fn(),
  getAttachmentBytes: vi.fn(),
}));
vi.mock("../src/lib/caseSite.js", () => ({ resolveCaseSite: vi.fn() }));

import * as caseSite from "../src/lib/caseSite.js";
import * as graph from "../src/lib/graph.js";
import {
  buildPrompt,
  cleanCategory,
  cleanSummary,
  extensionOf,
  fieldsToWrite,
  htmlToText,
  parseTriage,
  readAttachment,
  summariseCase,
} from "../src/lib/summary.js";

const mocked = <T extends (...args: never[]) => unknown>(fn: T) => vi.mocked(fn);
const request = { mailbox: "careers@contoso.com", messageId: "m1", siteAddress: "https://x.sharepoint.com/sites/Cases/careers", caseId: "42" };

describe("pure helpers", () => {
  it("finds the file type", () => {
    expect(extensionOf("Report.FINAL.PDF")).toBe("pdf");
    expect(extensionOf("noext")).toBe("");
  });

  it("turns mail HTML into plain text without scripts", () => {
    const text = htmlToText("<p>Hello&nbsp;<b>team</b></p><script>alert(1)</script><div>Second &amp; last</div>");
    expect(text).toContain("Hello team");
    expect(text).toContain("Second & last");
    expect(text).not.toContain("alert");
  });

  it("cleans and shortens the model answer", () => {
    expect(cleanSummary("  <b>Hi</b>\u0000 there ")).toBe("Hi there");
    const long = cleanSummary("a".repeat(5000));
    expect(long.length).toBeLessThanOrEqual(1500);
    expect(long.endsWith("…")).toBe(true);
  });
});

describe("triage helpers", () => {
  const answer = (over: Record<string, unknown> = {}) =>
    JSON.stringify({ summary: "Sum", category: "Job Application", priority: "High", ...over });

  it("reads the model's JSON and keeps only valid values", () => {
    expect(parseTriage(answer())).toEqual({ summary: "Sum", category: "Job Application", priority: "High" });
    expect(parseTriage(answer({ priority: "Urgent!!" })).priority).toBeNull();
    expect(parseTriage(answer({ category: "<b>Billing\nQuery</b>" })).category).toBe("b Billing Query /b");
  });

  it("falls back to the plain text as the summary when the answer is not JSON", () => {
    expect(parseTriage("Just a sentence.")).toEqual({ summary: "Just a sentence.", category: "", priority: null });
  });

  it("cleans and shortens a category", () => {
    expect(cleanCategory("  Leave   Request ")).toBe("Leave Request");
    expect(cleanCategory("x".repeat(200)).length).toBe(60);
  });

  const t = (over = {}) => ({ summary: "Sum", category: "Billing Query", priority: "High" as const, ...over });

  it("fills an empty category and never overwrites one that is there", () => {
    expect(fieldsToWrite({ category: "", priority: "Medium", mailCount: 1 }, t())).toMatchObject({ Category: "Billing Query" });
    expect(fieldsToWrite({ category: "Laboratory", priority: "Medium", mailCount: 1 }, t())).not.toHaveProperty("Category");
  });

  it("sets the priority on the first mail when it is still the default", () => {
    expect(fieldsToWrite({ category: "", priority: "Medium", mailCount: 1 }, t({ priority: "Low" }))).toMatchObject({ Priority: "Low" });
    expect(fieldsToWrite({ category: "", priority: "", mailCount: 1 }, t())).toMatchObject({ Priority: "High" });
  });

  it("never replaces a priority a person chose on the first mail", () => {
    expect(fieldsToWrite({ category: "", priority: "Critical", mailCount: 1 }, t({ priority: "Low" }))).not.toHaveProperty("Priority");
  });

  it("only raises the priority on later mails", () => {
    expect(fieldsToWrite({ category: "x", priority: "Medium", mailCount: 3 }, t({ priority: "Critical" }))).toMatchObject({ Priority: "Critical" });
    expect(fieldsToWrite({ category: "x", priority: "High", mailCount: 3 }, t({ priority: "Low" }))).not.toHaveProperty("Priority");
    expect(fieldsToWrite({ category: "x", priority: "low", mailCount: 3 }, t({ priority: "High" }))).toMatchObject({ Priority: "High" });
  });
});

describe("readAttachment", () => {
  it("reads plain text and csv files", async () => {
    expect(await readAttachment("notes.txt", Buffer.from("hello"))).toEqual({ kind: "text", name: "notes.txt", text: "hello" });
    expect((await readAttachment("a.csv", Buffer.from("a,b\n1,2"))).kind).toBe("text");
  });

  it("cuts very long text", async () => {
    const read = await readAttachment("big.txt", Buffer.from("x".repeat(50_000)));
    expect(read.kind === "text" && read.text.length).toBeLessThan(12_100);
  });

  it("passes images on for the vision model", async () => {
    const read = await readAttachment("scan.PNG", Buffer.from([1, 2, 3]));
    expect(read).toMatchObject({ kind: "image", name: "scan.PNG" });
    expect(read.kind === "image" && read.dataUrl.startsWith("data:image/png;base64,")).toBe(true);
  });

  it("skips audio, unknown types and broken files with a reason", async () => {
    expect(await readAttachment("call.mp3", Buffer.from("x"))).toMatchObject({ kind: "skipped", reason: expect.stringContaining("mp3") });
    expect(await readAttachment("data.bin", Buffer.from("x"))).toMatchObject({ kind: "skipped" });
    expect(await readAttachment("broken.pdf", Buffer.from("not a pdf"))).toMatchObject({ kind: "skipped", reason: "the file could not be opened" });
    expect(await readAttachment("broken.docx", Buffer.from("nope"))).toMatchObject({ kind: "skipped" });
  });
});

describe("buildPrompt", () => {
  it("puts the previous summary, the mail and every attachment in the prompt", () => {
    const parts = buildPrompt({
      subject: "Job",
      sender: "a@b.com",
      body: "Please see my CV",
      previousSummary: "Earlier: asked about the role.",
      files: [
        { kind: "text", name: "cv.txt", text: "Ten years of nursing" },
        { kind: "skipped", name: "call.mp3", reason: "mp3 files are not read" },
        { kind: "image", name: "id.png", dataUrl: "data:image/png;base64,AAA" },
      ],
    });
    const text = parts[0]?.text ?? "";
    expect(text).toContain("PREVIOUS SUMMARY OF THE CASE");
    expect(text).toContain("Please see my CV");
    expect(text).toContain("Ten years of nursing");
    expect(text).toContain("call.mp3: not read");
    expect(parts[1]).toEqual({ type: "image_url", image_url: { url: "data:image/png;base64,AAA" } });
  });
});

describe("summariseCase", () => {
  const fetchMock = vi.fn();
  beforeEach(() => {
    vi.resetAllMocks();
    vi.stubGlobal("fetch", fetchMock);
    config.AZURE_OPENAI_ENDPOINT = "https://oai.example.com/";
    mocked(graph.getToken).mockResolvedValue("token");
    mocked(caseSite.resolveCaseSite).mockResolvedValue({ siteId: "s1", casesListId: "L1", activitiesListId: "L2", driveId: "d1" });
    mocked(graph.getMessage).mockResolvedValue({
      id: "m1", subject: "Hello", from: { emailAddress: { address: "client@gmail.com" } },
      receivedDateTime: "2026-12-24T08:00:00Z", internetMessageId: "<a@b>", hasAttachments: false, body: { content: "<p>Need help</p>" },
    });
    mocked(graph.graphRequest).mockImplementation((async (method: string) =>
      method === "GET" ? { fields: { AISummary: "Old summary", Category: "", Priority: "Medium", MailCount: 1 } } : undefined) as never);
    mocked(graph.graphList).mockResolvedValue([{ id: "1", fields: { Category: "Laboratory" } }, { id: "2", fields: { Category: "Laboratory" } }, { id: "3", fields: { Category: "" } }] as never);
    fetchMock.mockResolvedValue({
      ok: true,
      status: 200,
      json: async () => ({ choices: [{ message: { content: JSON.stringify({ summary: "  New summary  ", category: "Job Application", priority: "High" }) } }] }),
    });
  });

  it("does nothing when Azure OpenAI is not set up", async () => {
    config.AZURE_OPENAI_ENDPOINT = undefined;
    expect(await summariseCase(request)).toBe("skipped-disabled");
    expect(fetchMock).not.toHaveBeenCalled();
  });

  it("asks the model with the identity token and writes the cleaned answer to the case", async () => {
    expect(await summariseCase(request)).toBe("written");
    const [url, init] = fetchMock.mock.calls[0] as [string, { headers: Record<string, string>; body: string }];
    expect(url).toBe("https://oai.example.com/openai/deployments/summary/chat/completions?api-version=2024-10-21");
    expect(init.headers["Authorization"]).toBe("Bearer token");
    expect(init.body).toContain("Old summary");
    expect(init.body).toContain("Need help");
    expect(init.body).toContain("CATEGORIES ALREADY USED ON THIS SITE");
    expect(init.body).toContain("Laboratory");
    expect(init.body).toContain("json_schema");
    expect(graph.graphRequest).toHaveBeenCalledWith("PATCH", "/sites/s1/lists/L1/items/42/fields", {
      body: { AISummary: "New summary", Category: "Job Application", Priority: "High" },
    });
  });

  it("reads attachments and tells the model about unreadable ones", async () => {
    mocked(graph.getMessage).mockResolvedValue({
      id: "m1", subject: "Docs", from: { emailAddress: { address: "c@g.com" } }, receivedDateTime: "2026-12-24T08:00:00Z",
      internetMessageId: "<a@b>", hasAttachments: true, body: { content: "see attached" },
    });
    mocked(graph.listAttachments).mockResolvedValue([
      { id: "a1", name: "notes.txt", size: 5, isInline: false, "@odata.type": "#microsoft.graph.fileAttachment" },
      { id: "a2", name: "voice.mp3", size: 5, isInline: false, "@odata.type": "#microsoft.graph.fileAttachment" },
      { id: "a3", name: "logo.png", size: 5, isInline: true, "@odata.type": "#microsoft.graph.fileAttachment" },
    ]);
    mocked(graph.getAttachmentBytes).mockResolvedValue(Buffer.from("patient letter"));
    await summariseCase(request);
    const body = (fetchMock.mock.calls[0] as [string, { body: string }])[1].body;
    expect(body).toContain("patient letter");
    expect(body).toContain("voice.mp3: not read");
    expect(body).not.toContain("logo.png");
  });

  it("repeats a call without temperature, with a bigger budget, when the model refuses temperature", async () => {
    const ok = { ok: true, status: 200, json: async () => ({ choices: [{ message: { content: JSON.stringify({ summary: "S", category: "C", priority: "Low" }) } }] }) };
    fetchMock.mockResolvedValueOnce({ ok: false, status: 400, clone: () => ({ text: async () => "Unsupported value: 'temperature' does not support 0.2" }) });
    fetchMock.mockResolvedValue(ok);
    expect(await summariseCase(request)).toBe("written");
    const first = JSON.parse((fetchMock.mock.calls[0] as [string, { body: string }])[1].body);
    const second = JSON.parse((fetchMock.mock.calls[1] as [string, { body: string }])[1].body);
    expect(first.temperature).toBe(0.2);
    expect(first.max_completion_tokens).toBe(600);
    expect(second.temperature).toBeUndefined();
    expect(second.max_completion_tokens).toBeGreaterThan(600);
  });

  it("fails without writing when the model call fails, so the queue can retry", async () => {
    fetchMock.mockResolvedValue({ ok: false, status: 429, json: async () => ({}) });
    await expect(summariseCase(request)).rejects.toThrow("status 429");
    expect(graph.graphRequest).not.toHaveBeenCalledWith("PATCH", expect.anything(), expect.anything());
  });
});
