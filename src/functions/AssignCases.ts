import { app, type InvocationContext, type Timer } from "@azure/functions";
import { runAssignmentPass } from "../lib/assign.js";

let running = false;

/**
 * Runs about every 20 seconds. Gives cases that have no AssignedTo to the active agents, in turn. It does
 * nothing unless the CMSettings row DispatcherMode says "azure" (live) or "azure-dry-run" (decide and log only).
 * A pass that is still running makes the next one wait, and each mailbox also has a lock in its AssignmentQueue row.
 */
export async function assignCasesHandler(_timer: Timer, context: InvocationContext): Promise<void> {
  if (running) {
    return;
  }
  running = true;
  try {
    const summary = await runAssignmentPass((text) => context.log(text));
    if (summary.mode === "off") {
      return;
    }
  } catch (error) {
    context.error(`AssignCases failed: ${error instanceof Error ? error.message.slice(0, 300) : "unknown error"}`);
  } finally {
    running = false;
  }
}

app.timer("AssignCases", {
  schedule: "*/20 * * * * *",
  runOnStartup: false,
  handler: assignCasesHandler,
});
