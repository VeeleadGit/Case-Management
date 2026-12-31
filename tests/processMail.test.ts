import { beforeEach, describe, expect, it, vi } from "vitest";

vi.mock("../src/lib/config.js", () => ({ getConfig: () => ({ INTERNAL_DOMAINS: ["contoso.com"] }) }));
vi.mock("../src/lib/graph.js", () => {
  class GraphError extends Error {
    constructor(readonly status: number, message: string) {
      super(message);
    }
  }
  return {
    GraphError,
    getMessage: vi.fn(),
    listAttachments: vi.fn(),
    getAttachmentBytes: vi.fn(),
    listRecentMessageIds: vi.fn(),
  };
});
vi.mock("../src/lib/sharepoint.js", () => ({
  findControlRow: vi.fn(),
  findMailItemByMessageId: vi.fn(),
  createMailItem: vi.fn(),
  ensureAttachmentsLibrary: vi.fn(),
  uploadFile: vi.fn(),
  getFolderUrl: vi.fn(),
  setAttachmentsFolderLink: vi.fn(),
}));

vi.mock("../src/lib/caseSite.js", () => ({ resolveCaseSite: vi.fn(), saveCaseMail: vi.fn(), attachSentMailFiles: vi.fn() }));

import * as caseSite from "../src/lib/caseSite.js";
import * as graph from "../src/lib/graph.js";
import * as sp from "../src/lib/sharepoint.js";
import { catchUpMailbox, processMessage, processSentMessage } from "../src/lib/processMail.js";

const mocked = <T extends (...args: never[]) => unknown>(fn: T) => vi.mocked(fn);

const activeRow = { id: "r1", email: "hr@contoso.com", flowActivated: "Yes", subscriptionId: "s", listId: "L1" };
const message = (over: Record<string, unknown> = {}) => ({
  id: "m1",
  subject: "Hello",
  from: { emailAddress: { address: "client@gmail.com", name: "Client" } },
  receivedDateTime: "2026-12-10T08:00:00Z",
  internetMessageId: "<abc@mail>",
  conversationId: "c1",
  hasAttachments: false,
  body: { content: "Hi there" },
  ...over,
});

beforeEach(() => {
  vi.resetAllMocks();
  mocked(sp.findControlRow).mockResolvedValue(activeRow);
  mocked(sp.findMailItemByMessageId).mockResolvedValue(null);
  mocked(sp.createMailItem).mockResolvedValue("item1");
  mocked(sp.ensureAttachmentsLibrary).mockResolvedValue({ listId: "lib", driveId: "drv" });
  mocked(sp.getFolderUrl).mockResolvedValue("https://sp/folder");
});

describe("processMessage", () => {
  it("saves an external mail as plain fields in the mailbox's list", async () => {
    mocked(graph.getMessage).mockResolvedValue(message());
    expect(await processMessage("hr@contoso.com", "m1")).toBe("saved");
    expect(sp.createMailItem).toHaveBeenCalledWith(
      "L1",
      expect.objectContaining({
        Title: "Hello",
        Sender: "Client <client@gmail.com>",
        MessageId: "<abc@mail>",
        Body: "Hi there",
        HasAttachments: false,
      })
    );
    expect(sp.uploadFile).not.toHaveBeenCalled();
  });

  it("does nothing when the flow is off or the mailbox is unknown", async () => {
    mocked(sp.findControlRow).mockResolvedValue({ ...activeRow, flowActivated: "No" });
    expect(await processMessage("hr@contoso.com", "m1")).toBe("skipped-inactive");
    mocked(sp.findControlRow).mockResolvedValue(null);
    expect(await processMessage("hr@contoso.com", "m1")).toBe("skipped-inactive");
    expect(graph.getMessage).not.toHaveBeenCalled();
  });

  it("skips mail from internal senders", async () => {
    mocked(graph.getMessage).mockResolvedValue(message({ from: { emailAddress: { address: "boss@contoso.com" } } }));
    expect(await processMessage("hr@contoso.com", "m1")).toBe("skipped-internal");
    expect(sp.createMailItem).not.toHaveBeenCalled();
  });

  it("skips a duplicate and creates nothing", async () => {
    mocked(graph.getMessage).mockResolvedValue(message());
    mocked(sp.findMailItemByMessageId).mockResolvedValue({ id: "item1", hasFolder: false });
    expect(await processMessage("hr@contoso.com", "m1")).toBe("skipped-duplicate");
    expect(sp.createMailItem).not.toHaveBeenCalled();
  });

  it("treats a failed create as a duplicate when the item now exists (parallel run)", async () => {
    mocked(graph.getMessage).mockResolvedValue(message());
    mocked(sp.findMailItemByMessageId).mockResolvedValueOnce(null).mockResolvedValueOnce({ id: "x", hasFolder: false });
    mocked(sp.createMailItem).mockRejectedValue(new graph.GraphError(409, "unique"));
    expect(await processMessage("hr@contoso.com", "m1")).toBe("skipped-duplicate");
  });

  it("throws other create errors so the queue retries", async () => {
    mocked(graph.getMessage).mockResolvedValue(message());
    mocked(sp.createMailItem).mockRejectedValue(new Error("boom"));
    await expect(processMessage("hr@contoso.com", "m1")).rejects.toThrow("boom");
  });

  it("saves file attachments under {listId}/{itemId}/ and links the folder, skipping inline images", async () => {
    mocked(graph.getMessage).mockResolvedValue(message({ hasAttachments: true }));
    mocked(graph.listAttachments).mockResolvedValue([
      { id: "a1", name: "report.pdf", size: 10, isInline: false, "@odata.type": "#microsoft.graph.fileAttachment" },
      { id: "a2", name: "report.pdf", size: 10, isInline: false, "@odata.type": "#microsoft.graph.fileAttachment" },
      { id: "a3", name: "logo.png", size: 10, isInline: true, "@odata.type": "#microsoft.graph.fileAttachment" },
      { id: "a4", name: "fwd", size: 10, isInline: false, "@odata.type": "#microsoft.graph.itemAttachment" },
    ]);
    mocked(graph.getAttachmentBytes).mockResolvedValue(Buffer.from("data"));

    expect(await processMessage("hr@contoso.com", "m1")).toBe("saved");
    expect(sp.uploadFile).toHaveBeenCalledTimes(2);
    expect(sp.uploadFile).toHaveBeenNthCalledWith(1, "drv", "L1/item1/report.pdf", expect.any(Buffer));
    expect(sp.uploadFile).toHaveBeenNthCalledWith(2, "drv", "L1/item1/report (2).pdf", expect.any(Buffer));
    expect(sp.setAttachmentsFolderLink).toHaveBeenCalledWith("L1", "item1", "https://sp/folder");
  });

  it("resumes the attachments of an item whose earlier run stopped half way, without a second item", async () => {
    mocked(graph.getMessage).mockResolvedValue(message({ hasAttachments: true }));
    mocked(sp.findMailItemByMessageId).mockResolvedValue({ id: "item9", hasFolder: false });
    mocked(graph.listAttachments).mockResolvedValue([
      { id: "a1", name: "x.pdf", size: 1, isInline: false, "@odata.type": "#microsoft.graph.fileAttachment" },
    ]);
    mocked(graph.getAttachmentBytes).mockResolvedValue(Buffer.from("d"));
    expect(await processMessage("hr@contoso.com", "m1")).toBe("saved");
    expect(sp.createMailItem).not.toHaveBeenCalled();
    expect(sp.uploadFile).toHaveBeenCalledWith("drv", "L1/item9/x.pdf", expect.any(Buffer));
  });

  it("lets an upload failure surface so the message is retried", async () => {
    mocked(graph.getMessage).mockResolvedValue(message({ hasAttachments: true }));
    mocked(graph.listAttachments).mockResolvedValue([
      { id: "a1", name: "x.pdf", size: 1, isInline: false, "@odata.type": "#microsoft.graph.fileAttachment" },
    ]);
    mocked(graph.getAttachmentBytes).mockResolvedValue(Buffer.from("d"));
    mocked(sp.uploadFile).mockRejectedValue(new Error("upload failed"));
    await expect(processMessage("hr@contoso.com", "m1")).rejects.toThrow("upload failed");
    expect(sp.setAttachmentsFolderLink).not.toHaveBeenCalled();
  });

  it("keeps two mailboxes separate", async () => {
    mocked(sp.findControlRow).mockImplementation(async (email: string) =>
      email === "it@contoso.com" ? { ...activeRow, email, listId: "L2" } : activeRow
    );
    mocked(graph.getMessage).mockResolvedValue(message());
    await processMessage("hr@contoso.com", "m1");
    await processMessage("it@contoso.com", "m2");
    expect(sp.createMailItem).toHaveBeenNthCalledWith(1, "L1", expect.anything());
    expect(sp.createMailItem).toHaveBeenNthCalledWith(2, "L2", expect.anything());
  });
});

describe("catchUpMailbox", () => {
  it("processes each recent message and reports counts per result", async () => {
    mocked(graph.listRecentMessageIds).mockResolvedValue(["m1", "m2", "m3"]);
    mocked(graph.getMessage)
      .mockResolvedValueOnce(message({ id: "m1" }))
      .mockResolvedValueOnce(message({ id: "m2" }))
      .mockResolvedValueOnce(message({ id: "m3", from: { emailAddress: { address: "boss@contoso.com" } } }));
    mocked(sp.findMailItemByMessageId).mockResolvedValueOnce(null).mockResolvedValueOnce({ id: "i", hasFolder: false });
    expect(await catchUpMailbox("hr@contoso.com", () => undefined)).toEqual({
      found: 3,
      saved: 1,
      "skipped-internal": 1,
      "skipped-inactive": 0,
      "skipped-duplicate": 1,
    });
  });
});

describe("processMessage with a case site", () => {
  const siteRow = { ...activeRow, listId: "", siteAddress: "https://contoso.sharepoint.com/sites/Cases/HR" };
  const site = { siteId: "S", casesListId: "CL", activitiesListId: "AL", driveId: "D" };

  it("saves into the case site with an HTML body instead of the mailbox list", async () => {
    mocked(sp.findControlRow).mockResolvedValue(siteRow);
    mocked(graph.getMessage).mockResolvedValue(message());
    mocked(caseSite.resolveCaseSite).mockResolvedValue(site);
    mocked(caseSite.saveCaseMail).mockResolvedValue("saved");
    expect(await processMessage("hr@contoso.com", "m1")).toBe("saved");
    expect(graph.getMessage).toHaveBeenCalledWith("hr@contoso.com", "m1", "html");
    expect(caseSite.resolveCaseSite).toHaveBeenCalledWith(siteRow.siteAddress);
    expect(caseSite.saveCaseMail).toHaveBeenCalled();
    expect(sp.createMailItem).not.toHaveBeenCalled();
  });

  it("saves mail from company addresses too", async () => {
    mocked(sp.findControlRow).mockResolvedValue(siteRow);
    mocked(graph.getMessage).mockResolvedValue(message({ from: { emailAddress: { address: "staff@contoso.com" } } }));
    mocked(caseSite.resolveCaseSite).mockResolvedValue(site);
    mocked(caseSite.saveCaseMail).mockResolvedValue("saved");
    expect(await processMessage("hr@contoso.com", "m1")).toBe("saved");
    expect(caseSite.saveCaseMail).toHaveBeenCalled();
  });

  it("skips a mail the mailbox sent to itself, so no loop can open cases", async () => {
    mocked(sp.findControlRow).mockResolvedValue(siteRow);
    mocked(graph.getMessage).mockResolvedValue(message({ from: { emailAddress: { address: "HR@contoso.com" } } }));
    expect(await processMessage("hr@contoso.com", "m1")).toBe("skipped-internal");
    expect(caseSite.saveCaseMail).not.toHaveBeenCalled();
  });
});

describe("processSentMessage", () => {
  const siteRow = { ...activeRow, listId: "", siteAddress: "https://contoso.sharepoint.com/sites/Cases/HR" };
  const site = { siteId: "S", casesListId: "CL", activitiesListId: "AL", driveId: "D" };

  it("hands a sent mail with attachments to the case site", async () => {
    mocked(sp.findControlRow).mockResolvedValue(siteRow);
    mocked(graph.getMessage).mockResolvedValue(message({ hasAttachments: true }));
    mocked(caseSite.resolveCaseSite).mockResolvedValue(site);
    mocked(caseSite.attachSentMailFiles).mockResolvedValue("saved");
    expect(await processSentMessage("hr@contoso.com", "m1")).toBe("saved");
    expect(caseSite.attachSentMailFiles).toHaveBeenCalled();
  });

  it("ignores sent mail for a mailbox without a case site, and sent mail without attachments", async () => {
    mocked(sp.findControlRow).mockResolvedValue(activeRow);
    expect(await processSentMessage("hr@contoso.com", "m1")).toBe("skipped-inactive");
    mocked(sp.findControlRow).mockResolvedValue(siteRow);
    mocked(graph.getMessage).mockResolvedValue(message({ hasAttachments: false }));
    expect(await processSentMessage("hr@contoso.com", "m1")).toBe("skipped-no-attachments");
    expect(caseSite.attachSentMailFiles).not.toHaveBeenCalled();
  });
});
