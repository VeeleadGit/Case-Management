// Gives people Full Access to a shared mailbox (or takes it away) for the front end, so an admin does not have to
// do it by hand. Only a mailbox that is switched on in the control list and is a shared mailbox is touched, and only
// the people named in the request are changed.

import {
  addFullAccess,
  addSendAs,
  addToAgentGroup,
  ExchangeError,
  getMailbox,
  isSharedMailbox,
  listFullAccess,
  removeFromAgentGroup,
  removeFullAccess,
  removeSendAs,
} from "./exchange.js";
import { findControlRow, listActiveRows } from "./sharepoint.js";

export type AccessAction = "Add" | "Remove" | "List";
export type AccessOutcome = "done" | "failed";

export interface AccessResult {
  status: "ok" | "mailbox-not-found" | "not-shared";
  people?: string[];
  results?: { user: string; outcome: AccessOutcome }[];
}

/** True when the person still has Full Access to another mailbox that is switched on. */
async function worksElsewhere(user: string, exceptMailbox: string): Promise<boolean> {
  for (const row of await listActiveRows()) {
    if (row.email !== exceptMailbox && (await listFullAccess(row.email)).includes(user)) {
      return true;
    }
  }
  return false;
}

/**
 * Add: open the mailbox, send as it, and join the case agents group, so the person can work cases and use the
 * draft button. Remove: undo the mailbox permissions, and leave the group only when no other mailbox is left.
 */
async function applyToPerson(action: "Add" | "Remove", mailbox: string, user: string): Promise<void> {
  if (action === "Add") {
    await addFullAccess(mailbox, user);
    await addSendAs(mailbox, user);
    await addToAgentGroup(user);
    return;
  }
  await removeFullAccess(mailbox, user);
  await removeSendAs(mailbox, user);
  if (!(await worksElsewhere(user, mailbox))) {
    await removeFromAgentGroup(user);
  }
}

export async function changeAccess(input: { mailbox: string; action: AccessAction; users: string[] }): Promise<AccessResult> {
  const row = await findControlRow(input.mailbox);
  if (!row) {
    return { status: "mailbox-not-found" };
  }
  const mailbox = await getMailbox(input.mailbox);
  if (!mailbox) {
    return { status: "mailbox-not-found" };
  }
  if (!isSharedMailbox(mailbox)) {
    return { status: "not-shared" };
  }
  if (input.action === "List") {
    return { status: "ok", people: await listFullAccess(input.mailbox) };
  }
  const results: { user: string; outcome: AccessOutcome }[] = [];
  for (const user of [...new Set(input.users)]) {
    try {
      await applyToPerson(input.action, input.mailbox, user);
      results.push({ user, outcome: "done" });
    } catch (error) {
      // No permission at all (the function lacks the Exchange role) is a setup problem, not one person's failure.
      if (!(error instanceof ExchangeError) || error.status === 401 || error.status === 403) {
        throw error;
      }
      results.push({ user, outcome: "failed" });
    }
  }
  return { status: "ok", results };
}
