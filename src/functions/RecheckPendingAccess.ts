import { app, type InvocationContext, type Timer } from "@azure/functions";
import { recheckPendingAccess } from "../lib/manage.js";
import { ensureMissingSentSubscriptions } from "../lib/subscriptions.js";

/**
 * Runs every 15 minutes. Mailboxes that were refused because an admin had not yet granted access are
 * checked again, and switched on automatically once access exists. It also gives any active case-site
 * mailbox that has no Sent Items subscription one. It never reads mail.
 */
export async function recheckPendingAccessHandler(_timer: Timer, context: InvocationContext): Promise<void> {
  const { activated, stillPending, failed } = await recheckPendingAccess((text) => context.warn(text));
  context.log(`RecheckPendingAccess: activated ${activated}, still pending ${stillPending}, failed ${failed}`);
  const sent = await ensureMissingSentSubscriptions((text) => context.warn(text));
  if (sent.created > 0 || sent.failed > 0) {
    context.log(`RecheckPendingAccess: Sent Items subscriptions created ${sent.created}, failed ${sent.failed}`);
  }
}

app.timer("RecheckPendingAccess", {
  schedule: "0 */15 * * * *",
  runOnStartup: false,
  handler: recheckPendingAccessHandler,
});
