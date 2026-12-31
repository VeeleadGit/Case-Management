// Saves mail into a mailbox's case site (a subsite with Cases, CaseActivities and CaseDocuments).
// It only reads and writes items and files. It never creates or deletes a site, list, library or column.

import sanitizeHtml from "sanitize-html";
import { randomBytes } from "node:crypto";
import { getConfig } from "./config.js";
import { getAttachmentBytes, graphList, graphRequest, listAttachments, odataString, type MailMessage } from "./graph.js";
import { uniqueFileNames } from "./mail.js";
import { uploadFile } from "./sharepoint.js";

const NON_INDEXED_OK = { Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly" };
const CASES_LIST = "Cases";
const ACTIVITIES_LIST = "CaseActivities";
const DOCUMENTS_LIBRARY = "CaseDocuments";
const MAX_HTML_CHARS = 60_000;
const MAX_TITLE_CHARS = 255;
/** A reply to a case in one of these states starts a new case. */
const CLOSED_STATUSES = new Set(["Resolved", "Closed", "Merged-Closed", "Cancelled"]);

const REQUIRED_COLUMNS: Record<string, string[]> = {
  [CASES_LIST]: [
    "Title", "CaseID", "RequesterEmail", "Status", "Priority", "ConversationId", "InternetMessageId_First",
    "EscalationLevel", "AssignmentStatus", "PendingSLACalculation", "MailCount",
  ],
  [ACTIVITIES_LIST]: [
    "Case", "ActivityType", "Status", "InternetMessageId", "ConversationId", "FromToCC", "AttachmentLinks", "MessageHtml",
  ],
  [DOCUMENTS_LIBRARY]: ["Case", "ConversationId", "InternetMessageId", "FileSource"],
};

/** An error whose message is safe to show to the caller. */
export class CaseSiteError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "CaseSiteError";
  }
}

export interface CaseSite {
  siteId: string;
  casesListId: string;
  activitiesListId: string;
  driveId: string;
}

// ---- Pure helpers ---------------------------------------------------------------------------

/** Returns the site path when the address is an https subsite directly under the Cases site, else null. */
export function parseSiteAddress(address: string, host: string, basePath: string): string | null {
  let url: URL;
  try {
    url = new URL(address.trim());
  } catch {
    return null;
  }
  if (
    url.protocol !== "https:" || url.hostname.toLowerCase() !== host.toLowerCase() ||
    url.port || url.username || url.password || url.search || url.hash
  ) {
    return null;
  }
  const path = url.pathname.replace(/\/+$/, "");
  const prefix = `${basePath.replace(/\/+$/, "")}/`;
  if (!path.toLowerCase().startsWith(prefix.toLowerCase())) {
    return null;
  }
  return /^[A-Za-z0-9_-]+$/.test(path.slice(prefix.length)) ? path : null;
}

/** The same JSON the existing incoming-email rows use: {"from":"...","to":"...","cc":"..."}. */
export function formatFromToCc(message: Pick<MailMessage, "from" | "toRecipients" | "ccRecipients">): string {
  const join = (list?: { emailAddress?: { address?: string } }[]) =>
    (list ?? []).map((r) => r.emailAddress?.address ?? "").filter(Boolean).join(", ");
  return JSON.stringify({
    from: message.from?.emailAddress?.address ?? "",
    to: join(message.toRecipients),
    cc: join(message.ccRecipients),
  });
}

/** 17 digits, yyyyMMddHHmmssSSS in UTC, as in the existing file names. */
export function fileTimestamp(receivedIso: string): string {
  const date = new Date(receivedIso);
  return (Number.isNaN(date.getTime()) ? new Date() : date).toISOString().replace(/\D/g, "").slice(0, 17);
}

/** "report.pdf" -> "report_20261210080000000.pdf". */
export function timestampedName(name: string, timestamp: string): string {
  const dot = name.lastIndexOf(".");
  return dot > 0 ? `${name.slice(0, dot)}_${timestamp}${name.slice(dot)}` : `${name}_${timestamp}`;
}

/** One line per file: "<name> | <link>". */
export function formatAttachmentLinks(files: { name: string; url: string }[]): string {
  return files.map((f) => `${f.name} | ${f.url}`).join("\n") + "\n";
}

export function makeCaseId(now = new Date()): string {
  const stamp = now.toISOString().replace(/\D/g, "");
  return `CS-${stamp.slice(0, 8)}-${stamp.slice(8, 14)}-${randomBytes(2).toString("hex")}`;
}

const ALLOWED_TAGS = [
  "p", "br", "div", "span", "b", "strong", "i", "em", "u", "a", "ul", "ol", "li", "blockquote", "pre",
  "h1", "h2", "h3", "h4", "table", "thead", "tbody", "tr", "td", "th", "hr",
];

const escapeHtml = (text: string): string =>
  text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

/** Removes scripts, forms, images, event handlers and unsafe links. Too-long bodies fall back to escaped plain text. */
export function cleanHtml(html: string): string {
  const clean = sanitizeHtml(html, {
    allowedTags: ALLOWED_TAGS,
    allowedAttributes: { a: ["href", "rel", "target"] },
    allowedSchemes: ["http", "https", "mailto"],
    allowedSchemesAppliedToAttributes: ["href"],
    allowProtocolRelative: false,
    transformTags: { a: sanitizeHtml.simpleTransform("a", { rel: "noopener noreferrer", target: "_blank" }) },
  });
  if (clean.length <= MAX_HTML_CHARS) {
    return clean;
  }
  const text = sanitizeHtml(html, { allowedTags: [], allowedAttributes: {} });
  return `<p>${escapeHtml(text.slice(0, MAX_HTML_CHARS - 200))}</p><p>[Message shortened]</p>`;
}

// ---- Site lookup ----------------------------------------------------------------------------

const siteCache = new Map<string, CaseSite>();

/** Checks the address, the three areas and their columns, and returns their ids. Creates nothing. */
export async function resolveCaseSite(siteAddress: string): Promise<CaseSite> {
  const { SP_SITE_HOSTNAME, SP_SITE_PATH } = getConfig();
  const path = parseSiteAddress(siteAddress, SP_SITE_HOSTNAME, SP_SITE_PATH);
  if (!path) {
    throw new CaseSiteError(`SiteAddress must be a subsite directly under ${SP_SITE_PATH} on ${SP_SITE_HOSTNAME}.`);
  }
  const cached = siteCache.get(path.toLowerCase());
  if (cached) {
    return cached;
  }

  const site = await graphRequest<{ id: string }>("GET", `/sites/${SP_SITE_HOSTNAME}:${path}?$select=id`).catch(() => {
    throw new CaseSiteError("The SiteAddress site could not be opened. It may not exist, or the function has no access to it.");
  });
  const lists = await graphList<{ id: string; displayName: string }>(`/sites/${site.id}/lists?$select=id,displayName`);
  const idOf = (name: string): string => {
    const found = lists.find((l) => l.displayName === name);
    if (!found) {
      throw new CaseSiteError(`The site is missing the ${name} list or library. It was not created.`);
    }
    return found.id;
  };
  const ids: Record<string, string> = {
    [CASES_LIST]: idOf(CASES_LIST),
    [ACTIVITIES_LIST]: idOf(ACTIVITIES_LIST),
    [DOCUMENTS_LIBRARY]: idOf(DOCUMENTS_LIBRARY),
  };

  for (const [name, wanted] of Object.entries(REQUIRED_COLUMNS)) {
    const have = new Set((await graphList<{ name: string }>(`/sites/${site.id}/lists/${ids[name]}/columns?$select=name`)).map((c) => c.name));
    const missing = wanted.filter((column) => !have.has(column));
    if (missing.length > 0) {
      throw new CaseSiteError(`${name} is missing the column(s): ${missing.join(", ")}.`);
    }
  }

  const drive = await graphRequest<{ id: string }>("GET", `/sites/${site.id}/lists/${ids[DOCUMENTS_LIBRARY]}/drive?$select=id`);
  const resolved: CaseSite = {
    siteId: site.id,
    casesListId: ids[CASES_LIST] ?? "",
    activitiesListId: ids[ACTIVITIES_LIST] ?? "",
    driveId: drive.id,
  };
  siteCache.set(path.toLowerCase(), resolved);
  return resolved;
}

// ---- Saving ---------------------------------------------------------------------------------

interface RawItem {
  id: string;
  fields: Record<string, unknown>;
}

const itemsPath = (site: CaseSite, listId: string) => `/sites/${site.siteId}/lists/${listId}/items`;

async function findActivity(site: CaseSite, internetMessageId: string) {
  const items = await graphList<RawItem>(
    `${itemsPath(site, site.activitiesListId)}?$expand=fields&$filter=fields/InternetMessageId eq '${odataString(internetMessageId)}'`,
    NON_INDEXED_OK
  );
  const item = items[0];
  return item ? { id: item.id, caseId: String(item.fields["CaseLookupId"] ?? ""), hasLinks: Boolean(item.fields["AttachmentLinks"]) } : null;
}

/** Newest case of this conversation that is still open (not closed, cancelled, merged away or deleted). */
async function findOpenCaseId(site: CaseSite, conversationId: string): Promise<string | null> {
  if (!conversationId) {
    return null;
  }
  const items = await graphList<RawItem>(
    `${itemsPath(site, site.casesListId)}?$expand=fields&$filter=fields/ConversationId eq '${odataString(conversationId)}'`,
    NON_INDEXED_OK
  );
  const open = items
    .filter((i) => !CLOSED_STATUSES.has(String(i.fields["Status"] ?? "")) && i.fields["IsDeleted"] !== true)
    .sort((a, b) => Number(b.id) - Number(a.id));
  return open[0]?.id ?? null;
}

async function createCase(site: CaseSite, message: MailMessage): Promise<string> {
  const created = await graphRequest<{ id: string }>("POST", itemsPath(site, site.casesListId), {
    body: {
      fields: {
        Title: (message.subject?.trim() || "(no subject)").slice(0, MAX_TITLE_CHARS),
        CaseID: makeCaseId(),
        RequesterEmail: message.from?.emailAddress?.address ?? "",
        Status: "New",
        Priority: "Medium",
        ConversationId: message.conversationId ?? "",
        InternetMessageId_First: message.internetMessageId,
        EscalationLevel: "None",
        AssignmentStatus: "Pending",
        PendingSLACalculation: true,
        MailCount: 1,
      },
    },
  });
  return created.id;
}

async function createActivity(site: CaseSite, caseId: string, message: MailMessage): Promise<string> {
  const created = await graphRequest<{ id: string }>("POST", itemsPath(site, site.activitiesListId), {
    body: {
      fields: {
        CaseLookupId: Number(caseId),
        ActivityType: "Incoming Email",
        Status: "Waiting for Reply",
        InternetMessageId: message.internetMessageId,
        ConversationId: message.conversationId ?? "",
        FromToCC: formatFromToCc(message),
        MessageHtml: cleanHtml(message.body?.content ?? ""),
      },
    },
  });
  return created.id;
}

async function saveFiles(
  site: CaseSite,
  mailbox: string,
  message: MailMessage,
  caseId: string,
  activityId: string,
  log: (message: string) => void,
  fileSource: "Incoming" | "AgentReply" = "Incoming"
): Promise<void> {
  const all = await listAttachments(mailbox, message.id);
  const files = all.filter((a) => a["@odata.type"] === "#microsoft.graph.fileAttachment" && !a.isInline);
  if (files.length < all.length) {
    log(`Skipped ${all.length - files.length} inline or non-file attachment(s)`);
  }
  if (files.length === 0) {
    return;
  }
  // The timestamp comes from the mail's received time, so a retry produces the same names and replaces, not duplicates.
  const stamp = fileTimestamp(message.receivedDateTime);
  const names = uniqueFileNames(files.map((f) => f.name)).map((n) => timestampedName(n, stamp));
  const saved: { name: string; url: string }[] = [];
  for (const [index, file] of files.entries()) {
    const name = names[index] as string;
    const uploaded = await uploadFile(site.driveId, name, await getAttachmentBytes(mailbox, message.id, file.id));
    await graphRequest("PATCH", `/drives/${site.driveId}/items/${uploaded.id}/listItem/fields`, {
      body: {
        CaseLookupId: Number(caseId),
        ConversationId: message.conversationId ?? "",
        InternetMessageId: message.internetMessageId,
        FileSource: fileSource,
        // The existing sent-mail files carry the mailbox address here.
        ...(fileSource === "AgentReply" ? { FromMessageId: mailbox } : {}),
      },
    });
    saved.push({ name, url: uploaded.webUrl });
  }
  await graphRequest("PATCH", `${itemsPath(site, site.activitiesListId)}/${activityId}/fields`, {
    body: { AttachmentLinks: formatAttachmentLinks(saved) },
  });
}

/** MailCount counts the case's incoming emails. It is recounted, so a retry can never inflate it. */
async function refreshMailCount(site: CaseSite, caseId: string): Promise<void> {
  const items = await graphList<RawItem>(
    `${itemsPath(site, site.activitiesListId)}?$expand=fields&$filter=fields/CaseLookupId eq ${Number(caseId)}`,
    NON_INDEXED_OK
  );
  const count = items.filter((i) => i.fields["ActivityType"] === "Incoming Email").length;
  await graphRequest("PATCH", `${itemsPath(site, site.casesListId)}/${caseId}/fields`, { body: { MailCount: Math.max(count, 1) } });
}

/** Saves one incoming mail. Safe to run twice for the same message. */
export async function saveCaseMail(
  site: CaseSite,
  mailbox: string,
  message: MailMessage,
  log: (message: string) => void = () => undefined,
  onSaved?: (caseId: string) => void
): Promise<"saved" | "skipped-duplicate"> {
  const existing = await findActivity(site, message.internetMessageId);
  let caseId: string;
  let activityId: string;
  if (existing) {
    // A previous run may have stopped before the files finished: resume only that part.
    if (!message.hasAttachments || existing.hasLinks) {
      return "skipped-duplicate";
    }
    caseId = existing.caseId;
    activityId = existing.id;
  } else {
    caseId = (await findOpenCaseId(site, message.conversationId ?? "")) ?? (await createCase(site, message));
    activityId = await createActivity(site, caseId, message);
  }
  if (message.hasAttachments) {
    await saveFiles(site, mailbox, message, caseId, activityId, log);
  }
  await refreshMailCount(site, caseId);
  onSaved?.(caseId);
  return "saved";
}

/** The app has not yet written the CaseActivities row for this sent mail. Try again shortly. */
export class ActivityNotReadyError extends Error {
  constructor() {
    super("The activity row for this sent mail does not exist yet");
    this.name = "ActivityNotReadyError";
  }
}

/**
 * A mail the app sent from the mailbox. The app writes the activity row (body, status and so on).
 * This only saves the attachments in CaseDocuments and writes their links on that same row.
 */
export async function attachSentMailFiles(
  site: CaseSite,
  mailbox: string,
  message: MailMessage,
  log: (message: string) => void = () => undefined
): Promise<"saved" | "skipped-duplicate" | "skipped-no-attachments"> {
  if (!message.hasAttachments) {
    return "skipped-no-attachments";
  }
  const activity = await findActivity(site, message.internetMessageId);
  if (!activity) {
    throw new ActivityNotReadyError();
  }
  if (activity.hasLinks) {
    return "skipped-duplicate";
  }
  await saveFiles(site, mailbox, message, activity.caseId, activity.id, log, "AgentReply");
  return "saved";
}
