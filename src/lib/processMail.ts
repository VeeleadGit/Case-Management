import { getConfig } from "./config.js";
import {
  getAttachmentBytes,
  getMessage,
  GraphError,
  listAttachments,
  listRecentMessageIds,
  type MailMessage,
} from "./graph.js";
import { attachSentMailFiles, resolveCaseSite, saveCaseMail } from "./caseSite.js";
import { isExternalSender, uniqueFileNames } from "./mail.js";
import type { SummaryRequest } from "./queue.js";
import {
  createMailItem,
  ensureAttachmentsLibrary,
  findControlRow,
  findMailItemByMessageId,
  getFolderUrl,
  setAttachmentsFolderLink,
  uploadFile,
} from "./sharepoint.js";

export type ProcessResult = "saved" | "skipped-inactive" | "skipped-internal" | "skipped-duplicate";

const MAX_BODY_CHARS = 60_000;
const MAX_TITLE_CHARS = 255;
const CATCHUP_DAYS = 2;

function toFields(message: MailMessage) {
  const from = message.from?.emailAddress;
  const sender = from?.name && from.address ? `${from.name} <${from.address}>` : (from?.address ?? "");
  return {
    Title: (message.subject?.trim() || "(no subject)").slice(0, MAX_TITLE_CHARS),
    Sender: sender,
    Received: message.receivedDateTime,
    // Plain text only, so nothing can run when someone opens the item.
    Body: (message.body?.content ?? "").slice(0, MAX_BODY_CHARS),
    MessageId: message.internetMessageId,
    ConversationId: message.conversationId ?? "",
    HasAttachments: message.hasAttachments,
  };
}

async function saveAttachments(
  mailbox: string,
  messageId: string,
  listId: string,
  itemId: string,
  log: (message: string) => void
): Promise<void> {
  const all = await listAttachments(mailbox, messageId);
  const files = all.filter((a) => a["@odata.type"] === "#microsoft.graph.fileAttachment" && !a.isInline);
  if (files.length < all.length) {
    log(`Skipped ${all.length - files.length} inline or non-file attachment(s)`);
  }
  if (files.length === 0) {
    return;
  }
  const names = uniqueFileNames(files.map((f) => f.name));
  const { driveId } = await ensureAttachmentsLibrary();
  const folder = `${listId}/${itemId}`;
  for (const [index, file] of files.entries()) {
    const bytes = await getAttachmentBytes(mailbox, messageId, file.id);
    await uploadFile(driveId, `${folder}/${names[index]}`, bytes);
  }
  await setAttachmentsFolderLink(listId, itemId, await getFolderUrl(driveId, folder));
}

/** Saves one mail. Safe to run twice for the same message: it never creates a second item or file set. */
export async function processMessage(
  mailbox: string,
  messageId: string,
  log: (message: string) => void = () => undefined,
  summaryRequests?: SummaryRequest[]
): Promise<ProcessResult> {
  const row = await findControlRow(mailbox);
  if (!row || row.flowActivated !== "Yes") {
    return "skipped-inactive";
  }
  // A mailbox with a SiteAddress saves into that site's case lists; otherwise into its own mail list.
  const caseMode = Boolean(row.siteAddress);
  if (!caseMode && !row.listId) {
    throw new Error("Mailbox is activated but its list is not set up");
  }

  const message = await getMessage(mailbox, messageId, caseMode ? "html" : "text");
  const sender = message.from?.emailAddress?.address;
  if (caseMode) {
    // Case sites save mail from every sender, company addresses included. Only the mailbox writing to
    // itself is skipped, so a mail loop can never open cases.
    if (sender?.toLowerCase() === mailbox.toLowerCase()) {
      return "skipped-internal";
    }
    const siteAddress = row.siteAddress as string;
    return saveCaseMail(await resolveCaseSite(siteAddress), mailbox, message, log, (caseId) =>
      // Asked for after the mail is safely saved, so a summary problem can never lose a mail.
      summaryRequests?.push({ mailbox, messageId, siteAddress, caseId })
    );
  }
  if (!isExternalSender(sender, getConfig().INTERNAL_DOMAINS)) {
    return "skipped-internal";
  }
  const listId = row.listId;

  const existing = await findMailItemByMessageId(listId, message.internetMessageId);
  let itemId: string;
  if (existing) {
    // A previous run may have stopped before the attachments finished: resume only that part.
    if (!message.hasAttachments || existing.hasFolder) {
      return "skipped-duplicate";
    }
    itemId = existing.id;
  } else {
    try {
      itemId = await createMailItem(listId, toFields(message));
    } catch (error) {
      // A parallel run may have just created it (the MessageId column is unique).
      if (error instanceof GraphError && (await findMailItemByMessageId(listId, message.internetMessageId))) {
        return "skipped-duplicate";
      }
      throw error;
    }
  }

  if (message.hasAttachments) {
    await saveAttachments(mailbox, message.id, listId, itemId, log);
  }
  return "saved";
}

export type SentResult = "saved" | "skipped-inactive" | "skipped-duplicate" | "skipped-no-attachments";

/**
 * A mail found in Sent Items. Only mailboxes that save into a case site take part. Nothing is created
 * except the attachment files and their links on the row the app already wrote for that mail.
 */
export async function processSentMessage(
  mailbox: string,
  messageId: string,
  log: (message: string) => void = () => undefined
): Promise<SentResult> {
  const row = await findControlRow(mailbox);
  if (!row || row.flowActivated !== "Yes" || !row.siteAddress) {
    return "skipped-inactive";
  }
  const message = await getMessage(mailbox, messageId);
  if (!message.hasAttachments) {
    return "skipped-no-attachments";
  }
  return attachSentMailFiles(await resolveCaseSite(row.siteAddress), mailbox, message, log);
}

export interface CatchUpSummary {
  found: number;
  saved: number;
  "skipped-internal": number;
  "skipped-inactive": number;
  "skipped-duplicate": number;
}

/** Re-checks the last couple of days of inbox mail after Graph reported missed notifications. */
export async function catchUpMailbox(mailbox: string, log: (message: string) => void): Promise<CatchUpSummary> {
  const since = new Date(Date.now() - CATCHUP_DAYS * 24 * 3_600_000).toISOString();
  const ids = await listRecentMessageIds(mailbox, since);
  const summary: CatchUpSummary = {
    found: ids.length,
    saved: 0,
    "skipped-internal": 0,
    "skipped-inactive": 0,
    "skipped-duplicate": 0,
  };
  for (const id of ids) {
    const result = await processMessage(mailbox, id, log);
    summary[result] += 1;
  }
  return summary;
}
