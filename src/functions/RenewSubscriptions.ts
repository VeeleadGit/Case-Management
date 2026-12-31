import { app, type InvocationContext, type Timer } from "@azure/functions";
import { renewAll } from "../lib/subscriptions.js";

/**
 * Runs daily at 03:00 UTC and extends every active mail subscription so mail never stops arriving.
 * It does not read any mail. A failure for one mailbox does not stop the others, but the run is
 * marked failed at the end so an alert can fire.
 */
export async function renewSubscriptionsHandler(_timer: Timer, context: InvocationContext): Promise<void> {
  const { renewed, failed } = await renewAll((text) => context.warn(text));
  context.log(`RenewSubscriptions: renewed ${renewed}, failed ${failed}`);
  if (failed > 0) {
    throw new Error(`${failed} mailbox subscription(s) could not be renewed`);
  }
}

app.timer("RenewSubscriptions", {
  schedule: "0 0 3 * * *",
  runOnStartup: false,
  handler: renewSubscriptionsHandler,
});
