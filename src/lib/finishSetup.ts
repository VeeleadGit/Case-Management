// Final step of the one-click install. It checks everything (SharePoint, every list and column, mail access, the AI
// model) and ONLY when all checks pass saves the app's addresses and function key in the config list, with the
// `azureSetup` row written last. It creates nothing in SharePoint except those rows, and never deletes anything.

import { getConfig } from "./config.js";
import { resolveCaseSite } from "./caseSite.js";
import { graphList, graphRequest } from "./graph.js";
import { getSiteId, listActiveRows } from "./sharepoint.js";
import { runSetupCheck, type SetupCheckItem } from "./setupCheck.js";

/** Lists on the site root and the columns the app needs in each (internal names). The control list is checked by the app itself. */
const SETTINGS_COLUMNS = ["Title", "Value"];
/** Lists every mailbox subsite must have for assignment, on top of Cases / CaseActivities / CaseDocuments (checked by resolveCaseSite). */
const SUBSITE_ASSIGNMENT_LISTS: Record<string, string[]> = {
  AssignmentQueue: ["LastAgentId", "LeaseOwner", "LeaseUntil"],
  AssignmentQueueAgents: ["Agent", "IsActive", "OrderIndex", "CapacityPerDay"],
  SLASettings: ["AssignmentMode", "DailyCapacity"],
};

interface ListInfo {
  id: string;
  name: string;
}

async function columnsMissing(siteId: string, lists: ListInfo[], listName: string, wanted: string[]): Promise<string | null> {
  const list = lists.find((l) => l.name.toLowerCase() === listName.toLowerCase());
  if (!list) {
    return `The list ${listName} is missing.`;
  }
  const have = new Set((await graphList<{ name: string }>(`/sites/${siteId}/lists/${list.id}/columns?$select=name`)).map((c) => c.name));
  const missing = wanted.filter((w) => !have.has(w));
  return missing.length > 0 ? `${listName} is missing the column(s): ${missing.join(", ")}.` : null;
}

/** Checks every list and column. Returns one item per area; the text names lists and columns only. */
export async function checkSchema(): Promise<SetupCheckItem[]> {
  const cfg = getConfig();
  const items: SetupCheckItem[] = [];
  try {
    const siteId = await getSiteId();
    const lists = await graphList<ListInfo>(`/sites/${siteId}/lists?$select=id,name`);
    const problems = (
      await Promise.all([
        columnsMissing(siteId, lists, "CMSettings", SETTINGS_COLUMNS),
        columnsMissing(siteId, lists, cfg.CONFIG_LIST_NAME, SETTINGS_COLUMNS),
      ])
    ).filter((p): p is string => p !== null);
    items.push({
      name: "Settings lists",
      ok: problems.length === 0,
      detail: problems.length === 0 ? "CMSettings and the config list have their columns." : problems.join(" "),
    });
  } catch {
    items.push({ name: "Settings lists", ok: false, detail: "The lists could not be read yet. New permissions take 5 to 10 minutes." });
    return items;
  }

  let rows: Awaited<ReturnType<typeof listActiveRows>> = [];
  try {
    rows = await listActiveRows();
  } catch {
    items.push({ name: "Mailbox sites", ok: false, detail: "The mailbox control list could not be read." });
    return items;
  }
  if (rows.length === 0) {
    items.push({ name: "Mailbox sites", ok: true, detail: "No mailbox is switched on yet, so there are no mailbox sites to check." });
    return items;
  }
  const problems: string[] = [];
  for (const row of rows) {
    if (!row.siteAddress) {
      continue;
    }
    try {
      const site = await resolveCaseSite(row.siteAddress); // Cases, CaseActivities, CaseDocuments and their columns
      const lists = await graphList<ListInfo>(`/sites/${site.siteId}/lists?$select=id,name`);
      for (const [name, wanted] of Object.entries(SUBSITE_ASSIGNMENT_LISTS)) {
        const problem = await columnsMissing(site.siteId, lists, name, wanted);
        if (problem) {
          problems.push(`${row.siteAddress.split("/").pop()}: ${problem}`);
        }
      }
    } catch (error) {
      problems.push(`${row.siteAddress.split("/").pop()}: ${error instanceof Error ? error.message : "could not be checked."}`);
    }
  }
  items.push({
    name: "Mailbox sites",
    ok: problems.length === 0,
    detail: problems.length === 0 ? `${rows.length} mailbox site(s) have all lists and columns.` : problems.join(" "),
  });
  return items;
}

interface ConfigRow {
  id: string;
  fields: { Title?: string };
}

async function upsertRow(siteId: string, listId: string, title: string, value: unknown): Promise<void> {
  const json = JSON.stringify(value);
  const items = await graphList<ConfigRow>(`/sites/${siteId}/lists/${listId}/items?$expand=fields($select=Title)&$top=200`, {
    Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly",
  });
  const existing = items.find((i) => i.fields.Title === title);
  if (existing) {
    await graphRequest("PATCH", `/sites/${siteId}/lists/${listId}/items/${existing.id}/fields`, { body: { Value: json } });
  } else {
    await graphRequest("POST", `/sites/${siteId}/lists/${listId}/items`, { body: { fields: { Title: title, Value: json } } });
  }
}

export type FinishResult = { done: true; alreadyDone: boolean } | { done: false; checks: SetupCheckItem[] };

/**
 * True when this install has nothing to do: the config list already says "done" for this app, or for a newer install.
 * An older app never overwrites a newer one, and a newer app takes over from an older one.
 */
async function settled(siteId: string, listId: string): Promise<boolean> {
  const cfg = getConfig();
  const items = await graphList<{ fields: { Title?: string; Value?: string } }>(
    `/sites/${siteId}/lists/${listId}/items?$expand=fields($select=Title,Value)&$top=200`,
    { Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly" }
  );
  const row = items.find((i) => i.fields.Title === "azureSetup");
  if (!row?.fields.Value) {
    return false;
  }
  let saved: { stage?: string; functionAppName?: string; installedAt?: string };
  try {
    saved = JSON.parse(row.fields.Value) as typeof saved;
  } catch {
    return false;
  }
  if (saved.stage !== "done") {
    return false;
  }
  if (saved.functionAppName === cfg.FUNCTION_APP_NAME) {
    return true;
  }
  return (saved.installedAt ?? "") >= (cfg.INSTALLED_AT ?? "9999");
}

/** Runs all checks. Saves the rows only when every check passes; the `azureSetup` row goes in last. */
export async function finishSetup(now = new Date()): Promise<FinishResult> {
  const cfg = getConfig();
  const siteId = await getSiteId();
  const lists = await graphList<ListInfo>(`/sites/${siteId}/lists?$select=id,name`);
  const configList = lists.find((l) => l.name.toLowerCase() === cfg.CONFIG_LIST_NAME.toLowerCase());
  if (configList && (await settled(siteId, configList.id))) {
    return { done: true, alreadyDone: true };
  }

  const base = await runSetupCheck();
  const checks = [...base.checks, ...(await checkSchema())];
  if (!checks.every((c) => c.ok || c.required === false) || !configList) {
    if (!configList) {
      checks.push({ name: "Config list", ok: false, detail: `The list ${cfg.CONFIG_LIST_NAME} was not found on the site. The front-end team creates it.` });
    }
    return { done: false, checks };
  }

  const apiBaseUrl = `${cfg.WEBHOOK_BASE_URL.replace(/\/$/, "")}/api`;
  await upsertRow(siteId, configList.id, "AzureBackend", {
    apiBaseUrl,
    setupCheckUrl: `${apiBaseUrl}/setup/check`,
    functionAppName: cfg.FUNCTION_APP_NAME ?? "",
    functionKey: cfg.SETUP_KEY ?? "",
    templateVersion: cfg.TEMPLATE_VERSION ?? "",
  });
  await upsertRow(siteId, configList.id, "azureSetup", {
    stage: "done",
    functionAppName: cfg.FUNCTION_APP_NAME ?? "",
    installedAt: cfg.INSTALLED_AT ?? "",
    completedAt: now.toISOString(),
  });
  return { done: true, alreadyDone: false };
}
