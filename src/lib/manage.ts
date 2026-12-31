import { CaseSiteError, resolveCaseSite } from "./caseSite.js";
import { deleteSubscription, GraphError, probeMailboxAccess } from "./graph.js";
import { describeError } from "./logging.js";
import {
  ensureAttachmentsLibrary,
  ensureMailList,
  findControlRow,
  getOrCreateControlRow,
  listInactiveRows,
  updateControlRow,
} from "./sharepoint.js";
import { maskEmail } from "./logging.js";
import { ensureSentSubscription, ensureSubscription } from "./subscriptions.js";

export interface ManageResult {
  status: "active" | "inactive" | "pending-access";
  message: string;
}

/** An error whose message is safe to show to the caller. */
export class ManageError extends Error {
  constructor(
    readonly httpStatus: number,
    message: string
  ) {
    super(message);
    this.name = "ManageError";
  }
}

const PENDING_ACCESS_MESSAGE =
  "Ask an admin to add this mailbox to the group grp-case-mail-auto-mailboxes, then run Add again";

/**
 * Prepares a shared mailbox for automation. Every step can be repeated safely.
 * Exchange automation is off: an admin adds the mailbox to the Exchange scope group manually.
 */
export async function addMailbox(email: string): Promise<ManageResult> {
  const row = await getOrCreateControlRow(email);
  try {
    let access: "ok" | "denied";
    try {
      access = await probeMailboxAccess(email);
    } catch (error) {
      if (error instanceof GraphError && error.status === 404) {
        throw new ManageError(404, "That mailbox was not found in Microsoft 365.");
      }
      throw error;
    }

    if (access === "denied") {
      await updateControlRow(row.id, { FlowActivated: "No", LastError: PENDING_ACCESS_MESSAGE });
      return { status: "pending-access", message: PENDING_ACCESS_MESSAGE };
    }

    if (row.siteAddress) {
      // Case-site mode: the site's own lists are only checked, never created.
      try {
        await resolveCaseSite(row.siteAddress);
      } catch (error) {
        if (error instanceof CaseSiteError) {
          throw new ManageError(400, error.message);
        }
        throw error;
      }
      const sub = await ensureSubscription(email, row);
      const sent = await ensureSentSubscription(email, row);
      await updateControlRow(row.id, {
        FlowActivated: "Yes",
        SubscriptionId: sub.id,
        SubscriptionExpiry: sub.expiry,
        SentSubscriptionId: sent.id,
        SentSubscriptionExpiry: sent.expiry,
        LastError: "",
      });
      return { status: "active", message: "Mail automation is on for this mailbox." };
    }

    const listId = await ensureMailList(email);
    await ensureAttachmentsLibrary();
    const sub = await ensureSubscription(email, row);
    await updateControlRow(row.id, {
      FlowActivated: "Yes",
      ListId: listId,
      SubscriptionId: sub.id,
      SubscriptionExpiry: sub.expiry,
      LastError: "",
    });
    return { status: "active", message: "Mail automation is on for this mailbox." };
  } catch (error) {
    await updateControlRow(row.id, { FlowActivated: "Failed", LastError: describeError(error) }).catch(
      () => undefined
    );
    throw error;
  }
}

/**
 * Switches on mailboxes that were waiting for an admin to grant access, as soon as access appears.
 * Only rows left by addMailbox's pending-access path are retried. A row switched off with Delete has an
 * empty LastError, so it is never switched back on here. Still-denied rows are left untouched.
 */
export async function recheckPendingAccess(
  log: (message: string) => void
): Promise<{ activated: number; stillPending: number; failed: number }> {
  const rows = (await listInactiveRows()).filter((row) => row.lastError === PENDING_ACCESS_MESSAGE);
  let activated = 0;
  let stillPending = 0;
  let failed = 0;
  for (const row of rows) {
    try {
      if ((await probeMailboxAccess(row.email)) === "denied") {
        stillPending += 1;
        continue;
      }
      await addMailbox(row.email);
      activated += 1;
    } catch (error) {
      failed += 1;
      log(`Recheck failed for ${maskEmail(row.email)}: ${describeError(error)}`);
    }
  }
  return { activated, stillPending, failed };
}

/**
 * Switches the flow off. Only the mail subscription is removed: the mailbox, site, lists,
 * library and every saved item stay exactly as they are.
 */
export async function removeMailbox(email: string): Promise<ManageResult> {
  const row = await findControlRow(email);
  if (!row) {
    return { status: "inactive", message: "This mailbox was not set up, so there is nothing to switch off." };
  }
  if (row.subscriptionId) {
    await deleteSubscription(row.subscriptionId);
  }
  if (row.sentSubscriptionId) {
    await deleteSubscription(row.sentSubscriptionId);
  }
  await updateControlRow(row.id, {
    FlowActivated: "No",
    SubscriptionId: "",
    SubscriptionExpiry: null,
    ...(row.sentSubscriptionId ? { SentSubscriptionId: "", SentSubscriptionExpiry: null } : {}),
    LastError: "",
  });
  return { status: "inactive", message: "Mail automation is off. Saved mail was kept." };
}
