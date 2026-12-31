import { beforeEach, describe, expect, it, vi } from "vitest";

vi.mock("../src/lib/config.js", () => ({
  getConfig: () => ({ SP_SITE_HOSTNAME: "contoso.sharepoint.com", SP_SITE_PATH: "/sites/Cases" }),
}));
vi.mock("../src/lib/graph.js", async () => {
  const actual = await vi.importActual<typeof import("../src/lib/graph.js")>("../src/lib/graph.js");
  return {
    odataString: actual.odataString,
    graphRequest: vi.fn(),
    graphList: vi.fn(),
    listAttachments: vi.fn(),
    getAttachmentBytes: vi.fn(),
  };
});
vi.mock("../src/lib/sharepoint.js", () => ({ uploadFile: vi.fn() }));

import * as graph from "../src/lib/graph.js";
import * as sp from "../src/lib/sharepoint.js";
import {
  cleanHtml,
  fileTimestamp,
  formatAttachmentLinks,
  formatFromToCc,
  makeCaseId,
  parseSiteAddress,
  saveCaseMail,
  attachSentMailFiles,
  ActivityNotReadyError,
  timestampedName,
  type CaseSite,
} from "../src/lib/caseSite.js";

const HOST = "contoso.sharepoint.com";

describe("parseSiteAddress", () => {
  it("accepts a subsite directly under the Cases site", () => {
    expect(parseSiteAddress(`https://${HOST}/sites/Cases/Careers`, HOST, "/sites/Cases")).toBe("/sites/Cases/Careers");
    expect(parseSiteAddress(`https://${HOST}/sites/Cases/HR/`, HOST, "/sites/Cases")).toBe("/sites/Cases/HR");
  });
  it.each([
    "http://contoso.sharepoint.com/sites/Cases/HR",
    "https://evil.example.com/sites/Cases/HR",
    "https://contoso.sharepoint.com/sites/Other/HR",
    "https://contoso.sharepoint.com/sites/Cases",
    "https://contoso.sharepoint.com/sites/Cases/HR/Lists/Cases",
    "https://contoso.sharepoint.com/sites/Cases/HR?x=1",
    "https://user@contoso.sharepoint.com/sites/Cases/HR",
    "not a url",
  ])("rejects %s", (address) => {
    expect(parseSiteAddress(address, HOST, "/sites/Cases")).toBeNull();
  });
});

describe("formats that must match the existing rows", () => {
  it("writes FromToCC as the same JSON the incoming rows use, with CC shown", () => {
    const text = formatFromToCc({
      from: { emailAddress: { address: "client@gmail.com" } },
      toRecipients: [{ emailAddress: { address: "hr@contoso.com" } }, { emailAddress: { address: "b@contoso.com" } }],
      ccRecipients: [{ emailAddress: { address: "boss@gmail.com" } }],
    });
    expect(text).toBe('{"from":"client@gmail.com","to":"hr@contoso.com, b@contoso.com","cc":"boss@gmail.com"}');
  });
  it("leaves cc empty when nobody was copied", () => {
    expect(formatFromToCc({ from: { emailAddress: { address: "a@x.com" } }, toRecipients: [{ emailAddress: { address: "h@v.com" } }] })).toBe(
      '{"from":"a@x.com","to":"h@v.com","cc":""}'
    );
  });
  it("lists every attachment on its own line as 'name | link'", () => {
    expect(
      formatAttachmentLinks([
        { name: "a_1.png", url: "https://sp/a_1.png" },
        { name: "b_1.pdf", url: "https://sp/b_1.pdf" },
      ])
    ).toBe("a_1.png | https://sp/a_1.png\nb_1.pdf | https://sp/b_1.pdf\n");
  });
  it("adds a 17-digit timestamp before the extension", () => {
    expect(fileTimestamp("2026-09-17T14:06:29.713Z")).toBe("20260917140629713");
    expect(timestampedName("JEEVA_RESUME.pdf", "20260917140629713")).toBe("JEEVA_RESUME_20260917140629713.pdf");
    expect(timestampedName("noext", "1")).toBe("noext_1");
  });
  it("makes case ids shaped like CS-yyyyMMdd-HHmmss-xxxx", () => {
    expect(makeCaseId(new Date("2026-09-10T09:54:20Z"))).toMatch(/^CS-20260910-095420-[0-9a-f]{4}$/);
  });
});

describe("cleanHtml", () => {
  it("removes scripts, handlers, images and javascript links but keeps the text and safe links", () => {
    const out = cleanHtml(
      '<p onclick="x()">Hi <script>alert(1)</script><img src="http://t/p.gif"><a href="javascript:alert(1)">bad</a> <a href="https://ok.example/">ok</a></p>'
    );
    expect(out).not.toMatch(/script|onclick|<img|javascript:/i);
    expect(out).toContain("Hi");
    expect(out).toContain('href="https://ok.example/"');
  });
  it("shortens a very long body instead of overflowing the column", () => {
    const out = cleanHtml(`<p>${"x".repeat(80_000)}</p>`);
    expect(out.length).toBeLessThan(60_001);
    expect(out).toContain("[Message shortened]");
  });
});

describe("saveCaseMail", () => {
  const site: CaseSite = { siteId: "S", casesListId: "CL", activitiesListId: "AL", driveId: "D" };
  const message = (over: Record<string, unknown> = {}) => ({
    id: "m1",
    subject: "Job enquiry",
    from: { emailAddress: { address: "client@gmail.com" } },
    toRecipients: [{ emailAddress: { address: "careers@contoso.com" } }],
    ccRecipients: [],
    receivedDateTime: "2026-12-11T08:00:00.123Z",
    internetMessageId: "<abc@mail>",
    conversationId: "conv1",
    hasAttachments: false,
    body: { content: "<p>Hello</p>" },
    ...over,
  });
  const posts = () => vi.mocked(graph.graphRequest).mock.calls.filter((c) => c[0] === "POST");
  const patches = () => vi.mocked(graph.graphRequest).mock.calls.filter((c) => c[0] === "PATCH");

  beforeEach(() => {
    vi.resetAllMocks();
    vi.mocked(graph.graphList).mockResolvedValue([]);
    let n = 0;
    vi.mocked(graph.graphRequest).mockImplementation(async (method: string) => (method === "POST" ? { id: `new${(n += 1)}` } : undefined) as never);
  });

  it("opens a new case and an activity for a new conversation", async () => {
    expect(await saveCaseMail(site, "careers@contoso.com", message() as never)).toBe("saved");
    const [caseCall, activityCall] = posts();
    expect(caseCall?.[1]).toBe("/sites/S/lists/CL/items");
    expect((caseCall?.[2] as { body: { fields: Record<string, unknown> } }).body.fields).toMatchObject({
      Title: "Job enquiry",
      RequesterEmail: "client@gmail.com",
      Status: "New",
      Priority: "Medium",
      ConversationId: "conv1",
      InternetMessageId_First: "<abc@mail>",
      EscalationLevel: "None",
      AssignmentStatus: "Pending",
      PendingSLACalculation: true,
      MailCount: 1,
    });
    expect((activityCall?.[2] as { body: { fields: Record<string, unknown> } }).body.fields).toMatchObject({
      CaseLookupId: Number("new1"),
      ActivityType: "Incoming Email",
      Status: "Waiting for Reply",
      FromToCC: '{"from":"client@gmail.com","to":"careers@contoso.com","cc":""}',
      MessageHtml: "<p>Hello</p>",
    });
  });

  it("adds to the existing open case of the same conversation", async () => {
    vi.mocked(graph.graphList).mockImplementation(async (path: string) =>
      (path.includes("/CL/") || path.includes("/lists/CL/")
        ? path.includes("ConversationId")
          ? [{ id: "7", fields: { Status: "InProgress" } }]
          : []
        : []) as never
    );
    await saveCaseMail(site, "careers@contoso.com", message() as never);
    expect(posts()).toHaveLength(1); // only the activity, no new case
    expect(posts()[0]?.[1]).toBe("/sites/S/lists/AL/items");
    expect((posts()[0]?.[2] as { body: { fields: Record<string, unknown> } }).body.fields["CaseLookupId"]).toBe(7);
  });

  it("starts a new case when the earlier case is Resolved or Closed", async () => {
    vi.mocked(graph.graphList).mockImplementation(async (path: string) =>
      (path.includes("lists/CL/items") ? [{ id: "7", fields: { Status: "Resolved" } }, { id: "8", fields: { Status: "Closed" } }] : []) as never
    );
    await saveCaseMail(site, "careers@contoso.com", message() as never);
    expect(posts()).toHaveLength(2); // a new case and its activity
  });

  it("does nothing for a message that was already saved", async () => {
    vi.mocked(graph.graphList).mockImplementation(async (path: string) =>
      (path.includes("InternetMessageId") ? [{ id: "5", fields: { CaseLookupId: "7", AttachmentLinks: "" } }] : []) as never
    );
    expect(await saveCaseMail(site, "careers@contoso.com", message() as never)).toBe("skipped-duplicate");
    expect(posts()).toHaveLength(0);
  });

  it("saves every attachment with a timestamped name and lists them all in AttachmentLinks", async () => {
    vi.mocked(graph.listAttachments).mockResolvedValue([
      { id: "a1", name: "scan.png", size: 1, isInline: false, "@odata.type": "#microsoft.graph.fileAttachment" },
      { id: "a2", name: "scan.png", size: 1, isInline: false, "@odata.type": "#microsoft.graph.fileAttachment" },
      { id: "a3", name: "logo.png", size: 1, isInline: true, "@odata.type": "#microsoft.graph.fileAttachment" },
    ]);
    vi.mocked(graph.getAttachmentBytes).mockResolvedValue(Buffer.from("x"));
    vi.mocked(sp.uploadFile)
      .mockResolvedValueOnce({ id: "f1", webUrl: "https://sp/CaseDocuments/scan_20261211080000123.png" })
      .mockResolvedValueOnce({ id: "f2", webUrl: "https://sp/CaseDocuments/scan (2)_20261211080000123.png" });

    await saveCaseMail(site, "careers@contoso.com", message({ hasAttachments: true }) as never);

    expect(sp.uploadFile).toHaveBeenCalledTimes(2); // the inline image is skipped
    expect(vi.mocked(sp.uploadFile).mock.calls.map((c) => c[1])).toEqual([
      "scan_20261211080000123.png",
      "scan (2)_20261211080000123.png",
    ]);
    const links = patches().find((c) => String(c[1]).endsWith("/AL/items/new2/fields") || String(c[1]).includes("/AL/items/"))?.[2] as {
      body: { AttachmentLinks: string };
    };
    expect(links.body.AttachmentLinks.trim().split("\n")).toHaveLength(2);
    const fileFields = patches().find((c) => String(c[1]).includes("/drives/D/items/f1/listItem/fields"))?.[2] as {
      body: Record<string, unknown>;
    };
    expect(fileFields.body).toMatchObject({ FileSource: "Incoming", ConversationId: "conv1", InternetMessageId: "<abc@mail>" });
  });
});

describe("attachSentMailFiles", () => {
  const site: CaseSite = { siteId: "S", casesListId: "CL", activitiesListId: "AL", driveId: "D" };
  const sent = (over: Record<string, unknown> = {}) => ({
    id: "m1",
    subject: "Re: Job enquiry",
    from: { emailAddress: { address: "careers@contoso.com" } },
    receivedDateTime: "2026-12-11T09:00:00.000Z",
    internetMessageId: "<sent1@mail>",
    conversationId: "conv1",
    hasAttachments: true,
    ...over,
  });
  const patches = () => vi.mocked(graph.graphRequest).mock.calls.filter((c) => c[0] === "PATCH");

  beforeEach(() => {
    vi.resetAllMocks();
    vi.mocked(graph.graphRequest).mockResolvedValue(undefined as never);
    vi.mocked(graph.listAttachments).mockResolvedValue([
      { id: "a1", name: "offer.pdf", size: 1, isInline: false, "@odata.type": "#microsoft.graph.fileAttachment" },
    ]);
    vi.mocked(graph.getAttachmentBytes).mockResolvedValue(Buffer.from("x"));
    vi.mocked(sp.uploadFile).mockResolvedValue({ id: "f1", webUrl: "https://sp/CaseDocuments/offer_20261211090000000.pdf" });
  });

  it("does nothing for a sent mail without attachments, and never looks for a row", async () => {
    expect(await attachSentMailFiles(site, "careers@contoso.com", sent({ hasAttachments: false }) as never)).toBe("skipped-no-attachments");
    expect(graph.graphList).not.toHaveBeenCalled();
  });

  it("waits (throws) when the app has not written the activity row yet", async () => {
    vi.mocked(graph.graphList).mockResolvedValue([]);
    await expect(attachSentMailFiles(site, "careers@contoso.com", sent() as never)).rejects.toBeInstanceOf(ActivityNotReadyError);
    expect(sp.uploadFile).not.toHaveBeenCalled();
  });

  it("saves the files as AgentReply and writes the link on the app's own row, creating no case or activity", async () => {
    vi.mocked(graph.graphList).mockResolvedValue([{ id: "41", fields: { CaseLookupId: "7", AttachmentLinks: "" } }] as never);
    expect(await attachSentMailFiles(site, "careers@contoso.com", sent() as never)).toBe("saved");
    expect(vi.mocked(graph.graphRequest).mock.calls.filter((c) => c[0] === "POST")).toHaveLength(0);
    expect(vi.mocked(sp.uploadFile).mock.calls[0]?.[1]).toBe("offer_20261211090000000.pdf");
    const fileFields = patches().find((c) => String(c[1]).includes("/drives/D/items/f1/listItem/fields"))?.[2] as { body: Record<string, unknown> };
    expect(fileFields.body).toMatchObject({ CaseLookupId: 7, FileSource: "AgentReply", FromMessageId: "careers@contoso.com", InternetMessageId: "<sent1@mail>" });
    const links = patches().find((c) => String(c[1]).endsWith("/lists/AL/items/41/fields"))?.[2] as { body: Record<string, unknown> };
    expect(links.body).toEqual({ AttachmentLinks: "offer_20261211090000000.pdf | https://sp/CaseDocuments/offer_20261211090000000.pdf\n" });
  });

  it("leaves a row that already has links alone", async () => {
    vi.mocked(graph.graphList).mockResolvedValue([{ id: "41", fields: { CaseLookupId: "7", AttachmentLinks: "a | b" } }] as never);
    expect(await attachSentMailFiles(site, "careers@contoso.com", sent() as never)).toBe("skipped-duplicate");
    expect(sp.uploadFile).not.toHaveBeenCalled();
  });
});
