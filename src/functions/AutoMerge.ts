import { app, type InvocationContext, type Timer } from "@azure/functions";
import { runMergePass } from "../lib/merge.js";

let running = false;

/**
 * Runs every 3 minutes. Finds duplicate cases (same sender, same problem) and merges or suggests them, per the
 * AutoMergeMode:<mailbox> row in CMSettings (missing = Suggest, Off = nothing). One run at a time.
 */
export async function autoMergeHandler(_timer: Timer, context: InvocationContext): Promise<void> {
  if (running) {
    return;
  }
  running = true;
  try {
    await runMergePass((text) => context.log(text));
  } catch (error) {
    context.error(`AutoMerge failed: ${error instanceof Error ? error.message.slice(0, 300) : "unknown error"}`);
  } finally {
    running = false;
  }
}

app.timer("AutoMerge", {
  schedule: "0 */3 * * * *",
  runOnStartup: false,
  handler: autoMergeHandler,
});
