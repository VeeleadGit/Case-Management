import { makeClientState } from "./auth.js";
import { getConfig } from "./config.js";
import { createMailSubscription, GraphError, renewSubscription, type MailFolder } from "./graph.js";
import { describeError, maskEmail } from "./logging.js";
import { findControlRow, listActiveRows, updateControlRow, type ControlRow } from "./sharepoint.js";

// Kept well under the documented maximum (the Microsoft pages disagree: under 7 days vs under 3 days).
// The daily renewal job gives plenty of margin.
export const SUBSCRIPTION_MINUTES = 2880;

export function newExpiry(now = new Date()): string {
  return new Date(now.getTime() + SUBSCRIPTION_MINUTES * 60_000).toISOString();
}

/** The Sent Items subscription calls the same function with folder=sent, so its mail is told apart. */
export function webhookUrl(folder: MailFolder = "inbox"): string {
  const { WEBHOOK_BASE_URL, WEBHOOK_FUNCTION_KEY } = getConfig();
  const base = `${WEBHOOK_BASE_URL.replace(/\/$/, "")}/api/graph-webhook?code=${encodeURIComponent(WEBHOOK_FUNCTION_KEY)}`;
  return folder === "sentitems" ? `${base}&folder=sent` : base;
}

/**
 * Renews the subscription, or creates a new one when there is none or Graph no longer knows it.
 * Returns the subscription id and expiry to store on the control row.
 */
async function ensureFolderSubscription(
  mailbox: string,
  existingId: string,
  folder: MailFolder
): Promise<{ id: string; expiry: string }> {
  if (existingId) {
    try {
      const renewed = await renewSubscription(existingId, newExpiry());
      return { id: renewed.id, expiry: renewed.expirationDateTime };
    } catch (error) {
      if (!(error instanceof GraphError && (error.status === 404 || error.status === 400))) {
        throw error;
      }
      // Subscription was lost or is no longer renewable: create a fresh one below.
    }
  }
  const created = await createMailSubscription({
    mailbox,
    folder,
    notificationUrl: webhookUrl(folder),
    clientState: makeClientState(mailbox, getConfig().WEBHOOK_SECRET),
    expirationDateTime: newExpiry(),
  });
  return { id: created.id, expiry: created.expirationDateTime };
}

/** The Inbox subscription (incoming mail). */
export function ensureSubscription(
  mailbox: string,
  row: Pick<ControlRow, "subscriptionId">
): Promise<{ id: string; expiry: string }> {
  return ensureFolderSubscription(mailbox, row.subscriptionId, "inbox");
}

/** The Sent Items subscription (only used to add attachment links to the rows the app writes for sent mail). */
export function ensureSentSubscription(
  mailbox: string,
  row: Pick<ControlRow, "sentSubscriptionId">
): Promise<{ id: string; expiry: string }> {
  return ensureFolderSubscription(mailbox, row.sentSubscriptionId ?? "", "sentitems");
}

/** Renews one mailbox (used when Graph sends a lifecycle notification). */
export async function renewMailbox(mailbox: string): Promise<void> {
  const row = await findControlRow(mailbox);
  if (!row || row.flowActivated !== "Yes") {
    return;
  }
  const sub = await ensureSubscription(mailbox, row);
  await updateControlRow(row.id, { SubscriptionId: sub.id, SubscriptionExpiry: sub.expiry });
  if (row.siteAddress) {
    const sent = await ensureSentSubscription(mailbox, row);
    await updateControlRow(row.id, { SentSubscriptionId: sent.id, SentSubscriptionExpiry: sent.expiry });
  }
}

/**
 * Gives every active case-site mailbox that has no Sent Items subscription one, so a mailbox switched on
 * before sent-mail support existed catches up without anyone running Add again.
 */
export async function ensureMissingSentSubscriptions(
  log: (message: string) => void
): Promise<{ created: number; failed: number }> {
  const rows = (await listActiveRows()).filter((row) => row.siteAddress && !row.sentSubscriptionId);
  let created = 0;
  let failed = 0;
  for (const row of rows) {
    try {
      const sent = await ensureSentSubscription(row.email, row);
      await updateControlRow(row.id, { SentSubscriptionId: sent.id, SentSubscriptionExpiry: sent.expiry });
      created += 1;
    } catch (error) {
      failed += 1;
      log(`Sent Items subscription failed for ${maskEmail(row.email)}: ${describeError(error)}`);
    }
  }
  return { created, failed };
}

/**
 * Renews every active mailbox. One failure never stops the others.
 * A mailbox that saves into a case site also gets its Sent Items subscription here, so it appears by itself.
 */
export async function renewAll(log: (message: string) => void): Promise<{ renewed: number; failed: number }> {
  const rows = await listActiveRows();
  let renewed = 0;
  let failed = 0;
  for (const row of rows) {
    try {
      const sub = await ensureSubscription(row.email, row);
      const fields: Record<string, unknown> = { SubscriptionId: sub.id, SubscriptionExpiry: sub.expiry, LastError: "" };
      if (row.siteAddress) {
        const sent = await ensureSentSubscription(row.email, row);
        fields["SentSubscriptionId"] = sent.id;
        fields["SentSubscriptionExpiry"] = sent.expiry;
      }
      await updateControlRow(row.id, fields);
      renewed += 1;
    } catch (error) {
      failed += 1;
      log(`Renewal failed for ${maskEmail(row.email)}: ${describeError(error)}`);
      await updateControlRow(row.id, { LastError: `Renewal failed: ${describeError(error)}` }).catch(() => undefined);
    }
  }
  return { renewed, failed };
}
