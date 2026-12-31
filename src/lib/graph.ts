import { DefaultAzureCredential } from "@azure/identity";

const credential = new DefaultAzureCredential();
const GRAPH_ROOT = "https://graph.microsoft.com/v1.0";
const RETRYABLE = new Set([429, 502, 503, 504]);
const MAX_RETRIES = 4;

export class GraphError extends Error {
  constructor(
    readonly status: number,
    message: string,
    readonly code?: string
  ) {
    super(message);
    this.name = "GraphError";
  }
}

export async function getToken(scope: string): Promise<string> {
  const token = await credential.getToken(scope);
  return token.token;
}

const sleep = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));

/**
 * Escapes a value for use inside an OData string literal that is placed in a URL. Quotes are doubled, then
 * everything (including & # % and quotes) is percent-encoded so the value cannot change the query.
 */
export function odataString(value: string): string {
  return encodeURIComponent(value.replace(/'/g, "''")).replace(/'/g, "%27");
}

interface RequestOptions {
  body?: unknown;
  headers?: Record<string, string>;
  /** Return the raw bytes instead of parsing JSON. */
  binary?: boolean;
}

/** Calls Microsoft Graph as the app. Retries 429/5xx with back-off. Throws GraphError. */
export async function graphRequest<T = unknown>(
  method: string,
  path: string,
  options: RequestOptions = {}
): Promise<T> {
  const url = path.startsWith("https://") ? path : `${GRAPH_ROOT}${path}`;
  for (let attempt = 0; ; attempt += 1) {
    const token = await getToken("https://graph.microsoft.com/.default");
    const response = await fetch(url, {
      method,
      headers: {
        Authorization: `Bearer ${token}`,
        ...(options.body !== undefined ? { "Content-Type": "application/json" } : {}),
        ...options.headers,
      },
      body: options.body !== undefined ? JSON.stringify(options.body) : undefined,
    });

    if (response.ok) {
      if (response.status === 204) {
        return undefined as T;
      }
      if (options.binary) {
        return Buffer.from(await response.arrayBuffer()) as T;
      }
      const text = await response.text();
      return (text ? JSON.parse(text) : undefined) as T;
    }

    if (RETRYABLE.has(response.status) && attempt < MAX_RETRIES) {
      const retryAfter = Number(response.headers.get("retry-after"));
      await sleep(Number.isFinite(retryAfter) && retryAfter > 0 ? Math.min(retryAfter, 30) * 1000 : 500 * 2 ** attempt);
      continue;
    }

    let code: string | undefined;
    let message = `Graph ${method} failed with status ${response.status}`;
    try {
      const json = (await response.json()) as { error?: { code?: string; message?: string } };
      code = json.error?.code;
      if (json.error?.message) {
        message += `: ${json.error.message}`;
      }
    } catch {
      // body was not JSON; keep the generic message
    }
    throw new GraphError(response.status, message, code);
  }
}

/** Follows @odata.nextLink and returns all items (bounded by maxPages). */
export async function graphList<T>(path: string, headers?: Record<string, string>, maxPages = 20): Promise<T[]> {
  const items: T[] = [];
  let next: string | undefined = path;
  for (let page = 0; next && page < maxPages; page += 1) {
    const result: { value: T[]; "@odata.nextLink"?: string } = await graphRequest("GET", next, { headers });
    items.push(...result.value);
    next = result["@odata.nextLink"];
  }
  return items;
}

// ---- Mailbox --------------------------------------------------------------------------------

const userPath = (mailbox: string) => `/users/${encodeURIComponent(mailbox)}`;

/** "ok": the app can read the inbox. "denied": no permission yet. Throws for anything else (404 = no such mailbox). */
export async function probeMailboxAccess(mailbox: string): Promise<"ok" | "denied"> {
  try {
    await graphRequest("GET", `${userPath(mailbox)}/mailFolders/inbox?$select=id`);
    return "ok";
  } catch (error) {
    if (error instanceof GraphError && error.status === 403) {
      return "denied";
    }
    throw error;
  }
}

export interface MailMessage {
  id: string;
  subject: string | null;
  from?: { emailAddress?: { address?: string; name?: string } };
  receivedDateTime: string;
  internetMessageId: string;
  conversationId?: string;
  hasAttachments: boolean;
  body?: { content?: string };
  toRecipients?: { emailAddress?: { address?: string } }[];
  ccRecipients?: { emailAddress?: { address?: string } }[];
}

/** Reads one message. The body comes as plain text unless HTML is asked for (case sites keep the HTML). */
export function getMessage(mailbox: string, messageId: string, bodyType: "text" | "html" = "text"): Promise<MailMessage> {
  const select =
    "id,subject,from,receivedDateTime,internetMessageId,conversationId,hasAttachments,body,toRecipients,ccRecipients";
  return graphRequest<MailMessage>(
    "GET",
    `${userPath(mailbox)}/messages/${encodeURIComponent(messageId)}?$select=${select}`,
    { headers: { Prefer: `outlook.body-content-type="${bodyType}"` } }
  );
}

/** The id of the message with this internet message id in the mailbox, or null when it is gone. */
export async function findMessageId(mailbox: string, internetMessageId: string): Promise<string | null> {
  const rows = await graphList<{ id: string }>(
    `${userPath(mailbox)}/messages?$filter=internetMessageId eq '${odataString(internetMessageId)}'&$select=id&$top=1`
  );
  return rows[0]?.id ?? null;
}

export interface AttachmentInfo {
  id: string;
  name: string;
  size: number;
  isInline: boolean;
  "@odata.type": string;
}

export function listAttachments(mailbox: string, messageId: string): Promise<AttachmentInfo[]> {
  return graphList<AttachmentInfo>(
    `${userPath(mailbox)}/messages/${encodeURIComponent(messageId)}/attachments?$select=id,name,size,isInline`
  );
}

export function getAttachmentBytes(mailbox: string, messageId: string, attachmentId: string): Promise<Buffer> {
  return graphRequest<Buffer>(
    "GET",
    `${userPath(mailbox)}/messages/${encodeURIComponent(messageId)}/attachments/${encodeURIComponent(attachmentId)}/$value`,
    { binary: true }
  );
}

/** Ids of inbox messages received since the given time (used to catch up after missed notifications). */
export async function listRecentMessageIds(mailbox: string, sinceIso: string): Promise<string[]> {
  const rows = await graphList<{ id: string }>(
    `${userPath(mailbox)}/mailFolders/inbox/messages?$select=id&$filter=receivedDateTime ge ${sinceIso}&$orderby=receivedDateTime desc&$top=50`
  );
  return rows.map((row) => row.id);
}

// ---- Subscriptions --------------------------------------------------------------------------

export interface GraphSubscription {
  id: string;
  expirationDateTime: string;
}

export type MailFolder = "inbox" | "sentitems";

export function createMailSubscription(input: {
  mailbox: string;
  folder: MailFolder;
  notificationUrl: string;
  clientState: string;
  expirationDateTime: string;
}): Promise<GraphSubscription> {
  return graphRequest<GraphSubscription>("POST", "/subscriptions", {
    body: {
      changeType: "created",
      resource: `users/${input.mailbox}/mailFolders('${input.folder}')/messages`,
      notificationUrl: input.notificationUrl,
      lifecycleNotificationUrl: input.notificationUrl,
      clientState: input.clientState,
      expirationDateTime: input.expirationDateTime,
    },
  });
}

export function renewSubscription(id: string, expirationDateTime: string): Promise<GraphSubscription> {
  return graphRequest<GraphSubscription>("PATCH", `/subscriptions/${encodeURIComponent(id)}`, {
    body: { expirationDateTime },
  });
}

/** Deletes a subscription. A missing subscription (404) counts as already deleted. */
export async function deleteSubscription(id: string): Promise<void> {
  try {
    await graphRequest("DELETE", `/subscriptions/${encodeURIComponent(id)}`);
  } catch (error) {
    if (!(error instanceof GraphError && error.status === 404)) {
      throw error;
    }
  }
}
