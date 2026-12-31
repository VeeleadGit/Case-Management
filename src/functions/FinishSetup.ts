import { app, type InvocationContext, type Timer } from "@azure/functions";
import { describeError } from "../lib/logging.js";
import { finishSetup } from "../lib/finishSetup.js";

/**
 * Runs every 2 minutes after an install until the config list holds the finished `azureSetup` row, then only reads
 * that one row. It checks everything first and saves the app's addresses and key only when all checks pass.
 */
export async function finishSetupHandler(_timer: Timer, context: InvocationContext): Promise<void> {
  try {
    const result = await finishSetup();
    if (result.done) {
      if (!result.alreadyDone) {
        context.log("FinishSetup: all checks passed, the settings were saved and azureSetup is done.");
      }
      return;
    }
    const failing = result.checks.filter((c) => !c.ok).map((c) => `${c.name}: ${c.detail}`);
    context.log(`FinishSetup: not ready yet. ${failing.join(" | ")}`);
  } catch (error) {
    context.warn(`FinishSetup could not run yet: ${describeError(error)}`);
  }
}

app.timer("FinishSetup", {
  schedule: "0 */2 * * * *",
  runOnStartup: false,
  handler: finishSetupHandler,
});
