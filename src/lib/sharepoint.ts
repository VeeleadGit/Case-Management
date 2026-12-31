// SharePoint operations through Microsoft Graph (control list, per-mailbox lists, attachments library).
// This module never deletes a list, library, site or item.

import { getConfig } from "./config.js";
import { getToken, graphList, graphRequest, GraphError, odataString } from "./graph.js";

const NON_INDEXED_OK = { Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly" };
const UPLOAD_SMALL_MAX = 3_000_000; // bytes; larger files use an upload session
const UPLOAD_CHUNK = 320 * 1024 * 16; // 5 MiB, a multiple of 320 KiB as Graph requires

// ---- Column definitions ---------------------------------------------------------------------

interface ColumnDef {
  name: string;
  displayName?: string;
  indexed?: boolean;
  enforceUniqueValues?: boolean;
  [type: string]: unknown;
}

const text = (name: string, extra: Partial<ColumnDef> = {}): ColumnDef => ({ name, text: {}, ...extra });
const longText = (name: string): ColumnDef => ({
  name,
  text: { allowMultipleLines: true, textType: "plain" },
});
const dateTime = (name: string): ColumnDef => ({ name, dateTime: { displayAs: "default", format: "dateTime" } });

const CONTROL_COLUMNS: ColumnDef[] = [
  {
    name: "FlowActivated",
    displayName: "Flow Activated",
    choice: { allowTextEntry: false, choices: ["Yes", "No", "Failed"], displayAs: "dropDownMenu" },
  },
  text("SubscriptionId"),
  dateTime("SubscriptionExpiry"),
  text("ListId"),
  longText("LastError"),
  text("SentSubscriptionId"),
  dateTime("SentSubscriptionExpiry"),
];

const MAIL_COLUMNS: ColumnDef[] = [
  text("Sender"),
  dateTime("Received"),
  longText("Body"),
  text("MessageId", { indexed: true, enforceUniqueValues: true }),
  text("ConversationId"),
  { name: "HasAttachments", boolean: {} },
  { name: "AttachmentsFolder", hyperlinkOrPicture: { isPicture: false } },
];

// ---- Site and lists -------------------------------------------------------------------------

let siteIdCache: string | undefined;
let controlListIdCache: string | undefined;
let controlColumnsChecked = false;
let libraryCache: { listId: string; driveId: string } | undefined;

export async function getSiteId(): Promise<string> {
  if (!siteIdCache) {
    const { SP_SITE_HOSTNAME, SP_SITE_PATH } = getConfig();
    const site = await graphRequest<{ id: string }>("GET", `/sites/${SP_SITE_HOSTNAME}:${SP_SITE_PATH}?$select=id`);
    siteIdCache = site.id;
  }
  return siteIdCache;
}

async function findListId(title: string): Promise<string | null> {
  const siteId = await getSiteId();
  try {
    const list = await graphRequest<{ id: string }>(
      "GET",
      `/sites/${siteId}/lists/${encodeURIComponent(title)}?$select=id`
    );
    return list.id;
  } catch (error) {
    if (error instanceof GraphError && error.status === 404) {
      return null;
    }
    throw error;
  }
}

async function ensureColumns(listId: string, wanted: ColumnDef[]): Promise<void> {
  const siteId = await getSiteId();
  const existing = await graphList<{ name: string }>(`/sites/${siteId}/lists/${listId}/columns?$select=name`);
  const have = new Set(existing.map((c) => c.name));
  for (const column of wanted) {
    if (!have.has(column.name)) {
      await graphRequest("POST", `/sites/${siteId}/lists/${listId}/columns`, { body: column });
    }
  }
}

async function getControlListId(): Promise<string> {
  if (!controlListIdCache) {
    const id = await findListId(getConfig().CONTROL_LIST_NAME);
    if (!id) {
      throw new Error("The control list was not found on the SharePoint site");
    }
    controlListIdCache = id;
  }
  if (!controlColumnsChecked) {
    await ensureColumns(controlListIdCache, CONTROL_COLUMNS);
    controlColumnsChecked = true;
  }
  return controlListIdCache;
}

// ---- Control list (SharedMailboxAddress) ----------------------------------------------------

export interface ControlRow {
  id: string;
  email: string;
  flowActivated: string;
  subscriptionId: string;
  listId: string;
  lastError?: string;
  sentSubscriptionId?: string;
  /** Subsite whose Cases / CaseActivities / CaseDocuments receive this mailbox's mail. Empty = per-mailbox list mode. */
  siteAddress?: string;
  /** Paused on the control list: automatic features leave this mailbox alone. */
  isPaused?: boolean;
}

interface RawItem {
  id: string;
  fields: Record<string, unknown>;
}

const str = (value: unknown): string => (typeof value === "string" ? value : "");

function toRow(item: RawItem): ControlRow {
  return {
    id: item.id,
    email: str(item.fields[getConfig().CONTROL_LIST_EMAIL_COLUMN]).toLowerCase(),
    flowActivated: str(item.fields["FlowActivated"]),
    subscriptionId: str(item.fields["SubscriptionId"]),
    listId: str(item.fields["ListId"]),
    lastError: str(item.fields["LastError"]),
    sentSubscriptionId: str(item.fields["SentSubscriptionId"]),
    siteAddress: str(item.fields["SiteAddress"]).trim(),
    isPaused: item.fields["IsPaused"] === true,
  };
}

export async function findControlRow(email: string): Promise<ControlRow | null> {
  const siteId = await getSiteId();
  const listId = await getControlListId();
  const column = getConfig().CONTROL_LIST_EMAIL_COLUMN;
  const items = await graphList<RawItem>(
    `/sites/${siteId}/lists/${listId}/items?$expand=fields&$filter=fields/${column} eq '${odataString(email)}'`,
    NON_INDEXED_OK
  );
  return items[0] ? toRow(items[0]) : null;
}

export async function listActiveRows(): Promise<ControlRow[]> {
  const siteId = await getSiteId();
  const listId = await getControlListId();
  const items = await graphList<RawItem>(
    `/sites/${siteId}/lists/${listId}/items?$expand=fields&$filter=fields/FlowActivated eq 'Yes'`,
    NON_INDEXED_OK
  );
  return items.map(toRow);
}

/** Rows that are off. The caller keeps only those waiting for access (LastError is a long-text column, so it cannot be filtered here). */
export async function listInactiveRows(): Promise<ControlRow[]> {
  const siteId = await getSiteId();
  const listId = await getControlListId();
  const items = await graphList<RawItem>(
    `/sites/${siteId}/lists/${listId}/items?$expand=fields&$filter=fields/FlowActivated eq 'No'`,
    NON_INDEXED_OK
  );
  return items.map(toRow);
}

export async function updateControlRow(rowId: string, fields: Record<string, unknown>): Promise<void> {
  const siteId = await getSiteId();
  const listId = await getControlListId();
  await graphRequest("PATCH", `/sites/${siteId}/lists/${listId}/items/${rowId}/fields`, { body: fields });
}

/** Returns the row for this mailbox, creating it when SPFx has not added one yet. */
export async function getOrCreateControlRow(email: string): Promise<ControlRow> {
  const existing = await findControlRow(email);
  if (existing) {
    return existing;
  }
  const siteId = await getSiteId();
  const listId = await getControlListId();
  const created = await graphRequest<RawItem>("POST", `/sites/${siteId}/lists/${listId}/items`, {
    body: { fields: { [getConfig().CONTROL_LIST_EMAIL_COLUMN]: email, FlowActivated: "No" } },
  });
  return toRow({ id: created.id, fields: { ...created.fields, [getConfig().CONTROL_LIST_EMAIL_COLUMN]: email } });
}

// ---- Per-mailbox mail list ------------------------------------------------------------------

export const mailListTitle = (email: string): string => `Mail - ${email}`;

/** Finds or creates the mailbox's own list and returns its id. */
export async function ensureMailList(email: string): Promise<string> {
  const title = mailListTitle(email);
  const existing = await findListId(title);
  if (existing) {
    await ensureColumns(existing, MAIL_COLUMNS);
    return existing;
  }
  const siteId = await getSiteId();
  const created = await graphRequest<{ id: string }>("POST", `/sites/${siteId}/lists`, {
    body: { displayName: title, columns: MAIL_COLUMNS, list: { template: "genericList" } },
  });
  return created.id;
}

export interface MailItemFields {
  Title: string;
  Sender: string;
  Received: string;
  Body: string;
  MessageId: string;
  ConversationId: string;
  HasAttachments: boolean;
}

export async function findMailItemByMessageId(
  listId: string,
  messageId: string
): Promise<{ id: string; hasFolder: boolean } | null> {
  const siteId = await getSiteId();
  const items = await graphList<RawItem>(
    `/sites/${siteId}/lists/${listId}/items?$expand=fields&$filter=fields/MessageId eq '${odataString(messageId)}'`,
    NON_INDEXED_OK
  );
  const item = items[0];
  return item ? { id: item.id, hasFolder: Boolean(item.fields["AttachmentsFolder"]) } : null;
}

export async function createMailItem(listId: string, fields: MailItemFields): Promise<string> {
  const siteId = await getSiteId();
  const created = await graphRequest<{ id: string }>("POST", `/sites/${siteId}/lists/${listId}/items`, {
    body: { fields },
  });
  return created.id;
}

export async function setAttachmentsFolderLink(listId: string, itemId: string, url: string): Promise<void> {
  const siteId = await getSiteId();
  await graphRequest("PATCH", `/sites/${siteId}/lists/${listId}/items/${itemId}/fields`, {
    // SharePoint hyperlink columns require Prefer: apiversion=2.1 on Graph PATCH /fields.
    headers: { Prefer: "apiversion=2.1" },
    body: { AttachmentsFolder: { Url: url, Description: "Attachments" } },
  });
}

// ---- Attachments library --------------------------------------------------------------------

export async function ensureAttachmentsLibrary(): Promise<{ listId: string; driveId: string }> {
  if (libraryCache) {
    return libraryCache;
  }
  const siteId = await getSiteId();
  const name = getConfig().ATTACHMENTS_LIBRARY;
  let listId = await findListId(name);
  if (!listId) {
    const created = await graphRequest<{ id: string }>("POST", `/sites/${siteId}/lists`, {
      body: { displayName: name, list: { template: "documentLibrary" } },
    });
    listId = created.id;
  }
  const drive = await graphRequest<{ id: string }>("GET", `/sites/${siteId}/lists/${listId}/drive?$select=id`);
  libraryCache = { listId, driveId: drive.id };
  return libraryCache;
}

const encodePath = (path: string): string => path.split("/").map(encodeURIComponent).join("/");

export interface UploadedFile {
  id: string;
  webUrl: string;
}

/** Uploads a file, replacing a file with the same name (so a retry never duplicates). */
export async function uploadFile(driveId: string, path: string, bytes: Buffer): Promise<UploadedFile> {
  const target = `/drives/${driveId}/root:/${encodePath(path)}`;
  if (bytes.length <= UPLOAD_SMALL_MAX) {
    return putSmall(target, bytes);
  }
  const session = await graphRequest<{ uploadUrl: string }>("POST", `${target}:/createUploadSession`, {
    body: { item: { "@microsoft.graph.conflictBehavior": "replace" } },
  });
  let uploaded: UploadedFile | undefined;
  for (let start = 0; start < bytes.length; start += UPLOAD_CHUNK) {
    const end = Math.min(start + UPLOAD_CHUNK, bytes.length);
    // The upload URL is pre-authorized: no bearer token must be sent to it.
    const response = await fetch(session.uploadUrl, {
      method: "PUT",
      headers: { "Content-Length": String(end - start), "Content-Range": `bytes ${start}-${end - 1}/${bytes.length}` },
      body: new Uint8Array(bytes.subarray(start, end)),
    });
    if (!response.ok) {
      throw new Error(`Attachment upload failed with status ${response.status}`);
    }
    if (end === bytes.length) {
      uploaded = (await response.json()) as UploadedFile;
    }
  }
  if (!uploaded) {
    throw new Error("Attachment upload did not return the saved file");
  }
  return uploaded;
}

async function putSmall(target: string, bytes: Buffer): Promise<UploadedFile> {
  const token = await getToken("https://graph.microsoft.com/.default");
  const response = await fetch(`https://graph.microsoft.com/v1.0${target}:/content?@microsoft.graph.conflictBehavior=replace`, {
    method: "PUT",
    headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/octet-stream" },
    body: new Uint8Array(bytes),
  });
  if (!response.ok) {
    throw new Error(`Attachment upload failed with status ${response.status}`);
  }
  return (await response.json()) as UploadedFile;
}

export async function getFolderUrl(driveId: string, folderPath: string): Promise<string> {
  const folder = await graphRequest<{ webUrl: string }>(
    "GET",
    `/drives/${driveId}/root:/${encodePath(folderPath)}?$select=webUrl`
  );
  return folder.webUrl;
}
