// Exchange Online operations through the Exchange admin REST endpoint ("InvokeCommand"),
// signed in as the app's managed identity.
//
// UNVERIFIED (brief, section 9, spike 2): this endpoint is beta and not fully documented.
// Run the spike with a test mailbox before relying on it. If it does not work, do not change
// the language of this app: use a separate PowerShell step or a one-time admin script.

import { getToken } from "./graph.js";
import { getConfig } from "./config.js";

const EXCHANGE_ROOT = "https://outlook.office365.com";

export class ExchangeError extends Error {
  constructor(
    readonly status: number,
    message: string
  ) {
    super(message);
    this.name = "ExchangeError";
  }
}

async function invoke<T>(cmdlet: string, parameters: Record<string, unknown>): Promise<T[]> {
  const { TENANT_ID } = getConfig();
  const token = await getToken(`${EXCHANGE_ROOT}/.default`);
  const response = await fetch(`${EXCHANGE_ROOT}/adminapi/beta/${TENANT_ID}/InvokeCommand`, {
    method: "POST",
    headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
    body: JSON.stringify({ CmdletInput: { CmdletName: cmdlet, Parameters: parameters } }),
  });
  if (!response.ok) {
    let detail = "";
    try {
      const json = (await response.json()) as { error?: { message?: string } };
      detail = json.error?.message ?? "";
    } catch {
      // not JSON
    }
    throw new ExchangeError(response.status, `Exchange ${cmdlet} failed (${response.status}) ${detail}`.trim());
  }
  const json = (await response.json()) as { value?: T[] };
  return json.value ?? [];
}

export interface ExchangeMailbox {
  RecipientTypeDetails?: string;
}

/** Returns the mailbox, or null when it does not exist. */
export async function getMailbox(email: string): Promise<ExchangeMailbox | null> {
  try {
    const rows = await invoke<ExchangeMailbox>("Get-Mailbox", { Identity: email });
    return rows[0] ?? null;
  } catch (error) {
    if (error instanceof ExchangeError && /couldn't be found|not found|404/i.test(error.message)) {
      return null;
    }
    throw error;
  }
}

export const isSharedMailbox = (mailbox: ExchangeMailbox): boolean =>
  mailbox.RecipientTypeDetails === "SharedMailbox";

export async function convertToShared(email: string): Promise<void> {
  await invoke("Set-Mailbox", { Identity: email, Type: "Shared" });
}

/** Adds the mailbox to the scope group, which is what gives the app read access to it. */
export async function addToScopeGroup(email: string): Promise<void> {
  try {
    await invoke("Add-DistributionGroupMember", { Identity: getConfig().EXCHANGE_SCOPE_GROUP, Member: email });
  } catch (error) {
    if (error instanceof ExchangeError && /already a member/i.test(error.message)) {
      return;
    }
    throw error;
  }
}

// ---- Who can open a shared mailbox (Full Access) ---------------------------------------------

export interface MailboxPermissionRow {
  User?: string;
  AccessRights?: string[] | string;
  IsInherited?: boolean;
  Deny?: boolean;
}

/** People (not system accounts) who have Full Access to the mailbox through a direct, non-inherited grant. */
export async function listFullAccess(mailbox: string): Promise<string[]> {
  const rows = await invoke<MailboxPermissionRow>("Get-MailboxPermission", { Identity: mailbox });
  return rows
    .filter((r) => !r.IsInherited && !r.Deny && String(r.User ?? "").includes("@"))
    .filter((r) => [r.AccessRights ?? []].flat().some((a) => /fullaccess/i.test(String(a))))
    .map((r) => String(r.User).toLowerCase());
}

/** Gives one person Full Access and shows the mailbox in their Outlook. Already having it is not an error. */
export async function addFullAccess(mailbox: string, user: string): Promise<void> {
  await invoke("Add-MailboxPermission", {
    Identity: mailbox,
    User: user,
    AccessRights: "FullAccess",
    InheritanceType: "All",
    AutoMapping: true,
    Confirm: false,
  });
}

/** Takes Full Access away from one person. Not having it is not an error. */
export async function removeFullAccess(mailbox: string, user: string): Promise<void> {
  try {
    await invoke("Remove-MailboxPermission", { Identity: mailbox, User: user, AccessRights: "FullAccess", InheritanceType: "All", Confirm: false });
  } catch (error) {
    if (error instanceof ExchangeError && /no matching|couldn't be found|isn't|not exist|doesn't have/i.test(error.message)) {
      return;
    }
    throw error;
  }
}

// ---- Send As and the case agents group --------------------------------------------------------

const ALREADY = /already|exists/i;
const NOT_THERE = /no matching|couldn't be found|isn't|is not|not exist|doesn't have|not a member/i;

/** Lets one person send mail as the shared mailbox. Already having it is not an error. */
export async function addSendAs(mailbox: string, user: string): Promise<void> {
  try {
    await invoke("Add-RecipientPermission", { Identity: mailbox, Trustee: user, AccessRights: "SendAs", Confirm: false });
  } catch (error) {
    if (!(error instanceof ExchangeError && ALREADY.test(error.message))) {
      throw error;
    }
  }
}

export async function removeSendAs(mailbox: string, user: string): Promise<void> {
  try {
    await invoke("Remove-RecipientPermission", { Identity: mailbox, Trustee: user, AccessRights: "SendAs", Confirm: false });
  } catch (error) {
    if (!(error instanceof ExchangeError && NOT_THERE.test(error.message))) {
      throw error;
    }
  }
}

/** Adds the person to the case agents group (a mail-enabled security group, so Entra tokens carry it). */
export async function addToAgentGroup(user: string): Promise<void> {
  const group = getConfig().EXCHANGE_AGENT_GROUP;
  if (!group) {
    return;
  }
  try {
    await invoke("Add-DistributionGroupMember", { Identity: group, Member: user, BypassSecurityGroupManagerCheck: true });
  } catch (error) {
    if (!(error instanceof ExchangeError && /already a member/i.test(error.message))) {
      throw error;
    }
  }
}

export async function removeFromAgentGroup(user: string): Promise<void> {
  const group = getConfig().EXCHANGE_AGENT_GROUP;
  if (!group) {
    return;
  }
  try {
    await invoke("Remove-DistributionGroupMember", { Identity: group, Member: user, BypassSecurityGroupManagerCheck: true, Confirm: false });
  } catch (error) {
    if (!(error instanceof ExchangeError && NOT_THERE.test(error.message))) {
      throw error;
    }
  }
}
