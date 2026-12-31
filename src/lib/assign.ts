// Automatic case assignment ("round-robin"): reads the lists, asks assignLogic who gets each case, and saves it.
// It only ever PATCHES existing case rows and adds notification / audit rows. It never deletes anything.
// A case is picked up only when its AssignedTo column is empty. Every save carries the row's ETag, so a person's
// own assignment made a moment earlier always wins.

import {
  assignmentFields, buildAgentList, DEFAULTS, emailsOnLeave, isHiddenCase, localDate, parseBusinessHours, planAssignments, restrictAgents, slaMinutes,
  type AgentRow, type BusinessHours, type LeaveRow, type PickContext,
} from "./assignLogic.js";
import { resolveCaseSite } from "./caseSite.js";
import { GraphError, graphList, graphRequest, odataString } from "./graph.js";
import { findControlRow, getSiteId, listActiveRows } from "./sharepoint.js";

const NON_INDEXED_OK = { Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly" };
const LEASE_OWNER = "azure-function";
const LEASE_SECONDS = 60;
/** Cases in these states are never handed out. */
const FINISHED = new Set(["resolved", "closed", "merged-closed", "cancelled"]);

/** off = do nothing, dry-run = decide and log but write nothing, live = assign. Anything unknown means off. */
export type DispatcherMode = "off" | "dry-run" | "live";

interface Raw {
  id: string;
  "@odata.etag"?: string;
  fields: Record<string, unknown>;
}

const text = (v: unknown): string => (typeof v === "string" ? v : "");
const num = (v: unknown): number => {
  const n = typeof v === "number" ? v : Number(v);
  return Number.isFinite(n) ? n : 0;
};

// ---- Settings on the main site --------------------------------------------------------------

interface MainSettings {
  mode: DispatcherMode;
  assignWithoutLimit: boolean;
  holidays: Set<string>;
  leave: LeaveRow[];
  nameToEmail: Map<string, string>;
  /** "active" for a mailbox whose CMSettings row AssignAvailability:<name> says so (a test switch); otherwise "app". */
  availability: (mailbox: string) => "app" | "active";
  /** A test switch: CMSettings row AssignOnly:<name> lists the only people who may receive cases there. */
  onlyFor: (mailbox: string) => string[] | null;
}

async function listItems(siteId: string, listName: string, select: string): Promise<Raw[]> {
  return graphList<Raw>(
    `/sites/${siteId}/lists/${encodeURIComponent(listName)}/items?$expand=fields($select=${select})&$top=500`,
    NON_INDEXED_OK
  );
}

export function parseMode(value: string): DispatcherMode {
  const v = value.trim().toLowerCase();
  return v === "azure" ? "live" : v === "azure-dry-run" ? "dry-run" : "off";
}

async function readMainSettings(): Promise<MainSettings> {
  const siteId = await getSiteId();
  const settings = await listItems(siteId, "CMSettings", "Title,Value");
  const value = (key: string) => text(settings.find((r) => text(r.fields["Title"]).trim().toLowerCase() === key.toLowerCase())?.fields["Value"]);
  const [holidays, leave, covers] = await Promise.all([
    listItems(siteId, "CMHolidays", "Day").catch(() => []),
    listItems(siteId, "CMLeave", "PersonEmail,PersonName,FromDay,ToDay,Status").catch(() => []),
    listItems(siteId, "CMTeamCover", "SupervisorEmail,SupervisorName,CoverEmail,CoverName").catch(() => []),
  ]);
  // SharePoint gives this app only the user id of an agent, not the address. Names found in the leave and
  // cover lists give the address where there is one; an agent not found there simply has no address.
  const nameToEmail = new Map<string, string>();
  const learn = (name: unknown, email: unknown) => {
    if (text(name).trim() && text(email).trim()) {
      nameToEmail.set(text(name).trim().toLowerCase(), text(email).trim().toLowerCase());
    }
  };
  for (const r of leave) learn(r.fields["PersonName"], r.fields["PersonEmail"]);
  for (const r of covers) {
    learn(r.fields["SupervisorName"], r.fields["SupervisorEmail"]);
    learn(r.fields["CoverName"], r.fields["CoverEmail"]);
  }
  return {
    mode: parseMode(value("DispatcherMode")),
    assignWithoutLimit: value("AssignWithoutLimit").trim().toLowerCase() === "on",
    holidays: new Set(holidays.map((r) => text(r.fields["Day"]).trim()).filter(Boolean)),
    leave: leave.map((r) => ({
      email: text(r.fields["PersonEmail"]),
      fromDay: text(r.fields["FromDay"]),
      toDay: text(r.fields["ToDay"]),
      status: text(r.fields["Status"]),
    })),
    nameToEmail,
    onlyFor: (mailbox) => {
      const raw = value(`AssignOnly:${mailbox}`).trim();
      return raw ? raw.split(",") : null;
    },
    availability: (mailbox) => (value(`AssignAvailability:${mailbox}`).trim().toLowerCase() === "active" ? "active" : "app"),
  };
}

// ---- One mailbox ----------------------------------------------------------------------------

interface MailboxData {
  label: string;
  siteId: string;
  casesListId: string;
  ids: Record<string, string>;
  autoMode: boolean;
  sla: number;
  waitAlertPercent: number;
  dailyCapacity: number;
  bh: BusinessHours;
  agents: AgentRow[];
  queue: Raw | null;
}

const SUB_LISTS = ["AssignmentQueueAgents", "SLASettings", "AssignmentQueue", "BusinessHours", "NotificationHistory", "CaseAuditHistory"];

async function loadMailbox(siteAddress: string, label: string, names: Map<string, string>): Promise<MailboxData> {
  const site = await resolveCaseSite(siteAddress);
  const lists = await graphList<{ id: string; displayName: string }>(`/sites/${site.siteId}/lists?$select=id,displayName`);
  const ids: Record<string, string> = {};
  for (const name of SUB_LISTS) {
    const found = lists.find((l) => l.displayName === name);
    if (!found) {
      throw new Error(`${label}: the list ${name} is missing`);
    }
    ids[name] = found.id;
  }
  const rows = (name: string, select: string) =>
    graphList<Raw>(`/sites/${site.siteId}/lists/${ids[name]}/items?$expand=fields($select=${select})&$top=500`, NON_INDEXED_OK);
  const [agentRows, slaRows, queueRows, bhRows] = await Promise.all([
    rows("AssignmentQueueAgents", "Title,AgentLookupId,OrderIndex,IsActive,CapacityPerDay,LastSeen,AutoPausedByPresence"),
    rows("SLASettings", "AssignmentMode,SLA_Due,SLA_Unit,WaitAlertPercent,DailyCapacity"),
    rows("AssignmentQueue", "Title,LastAgentId,LeaseOwner,LeaseUntil"),
    rows("BusinessHours", "Active,WorkingDates,Workday_Start,Workday_End,TimeZone"),
  ]);
  const sla = slaRows[0]?.fields ?? {};
  const agents: AgentRow[] = agentRows
    .filter((r) => num(r.fields["AgentLookupId"]) > 0)
    .map((r) => ({
      rowId: Number(r.id),
      userId: num(r.fields["AgentLookupId"]),
      name: text(r.fields["Title"]),
      email: names.get(text(r.fields["Title"]).trim().toLowerCase()) ?? "",
      isActive: r.fields["IsActive"] === true,
      orderIndex: num(r.fields["OrderIndex"]),
      capacityPerDay: num(r.fields["CapacityPerDay"]),
      lastSeen: text(r.fields["LastSeen"]) || null,
      autoPausedByPresence: r.fields["AutoPausedByPresence"] === true,
    }));
  return {
    label,
    siteId: site.siteId,
    casesListId: site.casesListId,
    ids,
    autoMode: text(sla["AssignmentMode"]) === "Auto",
    sla: slaMinutes(typeof sla["SLA_Due"] === "number" ? sla["SLA_Due"] : undefined, text(sla["SLA_Unit"])),
    waitAlertPercent: num(sla["WaitAlertPercent"]) || DEFAULTS.waitAlertPercent,
    dailyCapacity: num(sla["DailyCapacity"]),
    bh: parseBusinessHours((bhRows.find((r) => r.fields["Active"] === true) ?? bhRows[0])?.fields ?? null),
    agents,
    queue: queueRows.find((r) => text(r.fields["Title"]) === "Dispatcher") ?? queueRows[0] ?? null,
  };
}

interface WaitingRaw {
  id: number;
  etag: string;
  assignmentStatus: string;
}

async function readWaiting(m: MailboxData): Promise<WaitingRaw[]> {
  const items = await graphList<Raw>(
    `/sites/${m.siteId}/lists/${m.casesListId}/items?$expand=fields($select=AssignmentStatus,Status,AssignedToLookupId,IsMergedSource,IsSpam,IsDeleted)` +
      `&$filter=fields/AssignedToLookupId eq null&$top=500`,
    NON_INDEXED_OK
  );
  return items
    .filter((r) => !FINISHED.has(text(r.fields["Status"]).trim().toLowerCase()) && !isHiddenCase(r.fields))
    .map((r) => ({ id: Number(r.id), etag: r["@odata.etag"] ?? "", assignmentStatus: text(r.fields["AssignmentStatus"]) }))
    .sort((a, b) => a.id - b.id);
}

/** Cases handed out today, per person, in this mailbox. Day starts at midnight in the mailbox's time zone. */
async function countToday(m: MailboxData, nowMs: number): Promise<Map<number, number>> {
  const today = localDate(nowMs, m.bh.timeZone);
  // Look back one day more than needed, then keep only what the mailbox's own clock calls today.
  const since = new Date(nowMs - 36 * 3_600_000).toISOString();
  const items = await graphList<Raw>(
    `/sites/${m.siteId}/lists/${m.casesListId}/items?$expand=fields($select=AssignedToLookupId,AgentAssignedTime,IsMergedSource,IsSpam,IsDeleted)` +
      `&$filter=fields/AgentAssignedTime ge '${odataString(since)}'&$top=500`,
    NON_INDEXED_OK
  );
  const counts = new Map<number, number>();
  for (const r of items) {
    if (isHiddenCase(r.fields)) {
      continue;
    }
    const owner = num(r.fields["AssignedToLookupId"]);
    const at = Date.parse(text(r.fields["AgentAssignedTime"]));
    if (owner > 0 && Number.isFinite(at) && localDate(at, m.bh.timeZone) === today) {
      counts.set(owner, (counts.get(owner) ?? 0) + 1);
    }
  }
  return counts;
}

const sumCounts = (maps: Map<number, number>[]): Map<number, number> => {
  const out = new Map<number, number>();
  for (const map of maps) for (const [k, v] of map) out.set(k, (out.get(k) ?? 0) + v);
  return out;
};

// ---- Lease ----------------------------------------------------------------------------------

/**
 * Takes the mailbox's lock. This runs only in live mode (DispatcherMode = azure), where the function is the
 * one dispatcher and the browser app is meant to stand down. A lock still held by the browser app is taken
 * over, otherwise an open browser would block assignment forever. Double assignment stays impossible:
 * every case is re-read and saved with its own ETag. False only when another function run got there first.
 */
async function takeLease(m: MailboxData, nowMs: number): Promise<boolean> {
  if (!m.queue) {
    return false;
  }
  const holder = text(m.queue.fields["LeaseOwner"]);
  const until = Date.parse(text(m.queue.fields["LeaseUntil"]));
  const heldByOther = holder !== "" && holder !== LEASE_OWNER && Number.isFinite(until) && until > nowMs;
  try {
    await graphRequest("PATCH", `/sites/${m.siteId}/lists/${m.ids["AssignmentQueue"]}/items/${m.queue.id}/fields`, {
      body: { LeaseOwner: LEASE_OWNER, LeaseUntil: new Date(nowMs + LEASE_SECONDS * 1000).toISOString() },
      headers: { "If-Match": heldByOther ? "*" : (m.queue["@odata.etag"] ?? "*") },
    });
    return true;
  } catch (error) {
    if (error instanceof GraphError && error.status === 412) {
      return false;
    }
    throw error;
  }
}

async function releaseLease(m: MailboxData, lastAgent: number | null): Promise<void> {
  if (!m.queue) {
    return;
  }
  const fields: Record<string, unknown> = { LeaseOwner: "", LeaseUntil: new Date(0).toISOString() };
  if (lastAgent !== null) {
    fields["LastAgentId"] = lastAgent;
  }
  await graphRequest("PATCH", `/sites/${m.siteId}/lists/${m.ids["AssignmentQueue"]}/items/${m.queue.id}/fields`, { body: fields });
}

// ---- Saving one assignment ------------------------------------------------------------------

type SaveResult = "assigned" | "already-owned" | "changed";

async function assignOne(m: MailboxData, caseId: number, agent: AgentRow, nowMs: number, holidays: Set<string>): Promise<SaveResult> {
  const path = `/sites/${m.siteId}/lists/${m.casesListId}/items/${caseId}`;
  const fresh = await graphRequest<Raw>("GET", `${path}?$expand=fields($select=Title,AssignedToLookupId,AssignmentStatus,AgentAssignedTime,SLA_DueDate,IsMergedSource,IsSpam,IsDeleted)`, {
    headers: NON_INDEXED_OK,
  });
  const f = fresh.fields;
  if (num(f["AssignedToLookupId"]) > 0) {
    return "already-owned";
  }
  if (isHiddenCase(f)) {
    return "changed";
  }
  if (text(f["AssignmentStatus"]).trim().toLowerCase() === "manual") {
    return "changed";
  }
  const fields = assignmentFields(
    agent.userId, nowMs,
    { agentAssignedTime: text(f["AgentAssignedTime"]) || null, slaDueDate: text(f["SLA_DueDate"]) || null },
    m.sla, m.bh, holidays
  );
  try {
    await graphRequest("PATCH", `${path}/fields`, { body: fields, headers: { "If-Match": fresh["@odata.etag"] ?? "*" } });
  } catch (error) {
    if (error instanceof GraphError && error.status === 412) {
      return "changed";
    }
    throw error;
  }
  // The assignment is saved. The notification and the history row are best effort: a failure here is only logged.
  const title = text(f["Title"]).slice(0, 200);
  const add = (list: string, body: Record<string, unknown>) =>
    graphRequest("POST", `/sites/${m.siteId}/lists/${m.ids[list]}/items`, { body: { fields: body } });
  await Promise.allSettled([
    add("NotificationHistory", {
      Title: title, CaseItemId: caseId, RecipientName: agent.name, RecipientEmail: agent.email,
      Event: "Assigned to you", Message: "A case was assigned to you.", Channel: "In-app", IsRead: false, TriggeredBy: "Round-robin",
    }),
    add("CaseAuditHistory", {
      Title: title, CaseItemId: caseId, Action: "Assigned", Changes: "Assigned by round-robin",
      ChangedFields: "AssignedTo", ChangedBy: "Round-robin", Source: "Round-robin",
    }),
  ]);
  return "assigned";
}

// ---- The pass -------------------------------------------------------------------------------

export interface PassSummary {
  mode: DispatcherMode;
  mailboxes: number;
  planned: number;
  assigned: number;
  skipped: number;
  notes: string[];
}

/**
 * Read fresh, right before assigning. A mailbox that is paused, switched off, or whose row cannot be read counts
 * as paused: nothing is assigned there.
 */
async function mayAssign(email: string): Promise<boolean> {
  try {
    const row = await findControlRow(email);
    return Boolean(row && row.flowActivated === "Yes" && row.isPaused === false);
  } catch {
    return false;
  }
}

/** One pass over every active mailbox that has a case site. `log` receives counts and reasons only, never mail text. */
export async function runAssignmentPass(log: (message: string) => void, nowMs = Date.now()): Promise<PassSummary> {
  const summary: PassSummary = { mode: "off", mailboxes: 0, planned: 0, assigned: 0, skipped: 0, notes: [] };
  let main: MainSettings;
  try {
    main = await readMainSettings();
  } catch {
    // A safety read failed (for example the setting could not be read): assign nothing.
    summary.notes.push("settings could not be read; nothing assigned");
    log(`AssignCases: ${summary.notes[0]}`);
    return summary;
  }
  summary.mode = main.mode;
  if (main.mode === "off") {
    return summary;
  }

  const rows = (await listActiveRows()).filter((r) => r.siteAddress);
  const boxes: MailboxData[] = [];
  const emailOf = new Map<string, string>();
  for (const row of rows) {
    if (row.isPaused !== false) {
      summary.notes.push(`${row.siteAddress?.split("/").pop() ?? "site"}: paused, skipped`);
      continue;
    }
    emailOf.set(row.siteAddress?.split("/").pop() ?? "site", row.email);
    try {
      boxes.push(await loadMailbox(row.siteAddress ?? "", row.siteAddress?.split("/").pop() ?? "site", main.nameToEmail));
    } catch {
      summary.notes.push(`${row.siteAddress?.split("/").pop() ?? "site"}: could not be read`);
    }
  }
  summary.mailboxes = boxes.length;
  const counts = sumCounts(await Promise.all(boxes.map((b) => countToday(b, nowMs).catch(() => new Map<number, number>()))));

  for (const m of boxes) {
    if (!m.autoMode) {
      summary.notes.push(`${m.label}: AssignmentMode is not Auto, skipped`);
      continue;
    }
    const list = restrictAgents(buildAgentList(m.agents), main.onlyFor(m.label));
    const waiting = await readWaiting(m);
    if (waiting.length === 0 || list.length === 0) {
      continue;
    }
    const today = localDate(nowMs, m.bh.timeZone);
    const ctx: PickContext = {
      mode: main.availability(m.label), presence: null, nowMs,
      onLeave: emailsOnLeave(main.leave, today),
      countsToday: counts,
      mailboxDailyCapacity: m.dailyCapacity,
      assignWithoutLimit: main.assignWithoutLimit,
    };
    const pointer = num(m.queue?.fields["LastAgentId"]) || null;
    const plan = planAssignments(waiting, list, pointer, ctx);
    summary.planned += plan.assignments.length;
    const detail = plan.assignments.map((a) => `${a.caseId}->${a.agent.userId}`).join(" ");
    log(`AssignCases ${m.label}: waiting ${waiting.length}, plan ${plan.assignments.length} (${plan.ended})${detail ? ` [${detail}]` : ""}`);
    if (main.mode === "dry-run" || plan.assignments.length === 0) {
      continue;
    }
    if (!(await mayAssign(emailOf.get(m.label) ?? ""))) {
      summary.notes.push(`${m.label}: paused or not readable, nothing assigned`);
      continue;
    }
    if (!(await takeLease(m, nowMs))) {
      summary.notes.push(`${m.label}: another worker holds the lock`);
      continue;
    }
    let last: number | null = null;
    try {
      for (const a of plan.assignments) {
        if (!(await mayAssign(emailOf.get(m.label) ?? ""))) {
          summary.notes.push(`${m.label}: paused or not readable, stopped`);
          break;
        }
        const result = await assignOne(m, a.caseId, a.agent, nowMs, main.holidays);
        if (result === "assigned") {
          summary.assigned += 1;
          last = a.agent.userId;
          counts.set(a.agent.userId, (counts.get(a.agent.userId) ?? 0) + 1);
        } else {
          summary.skipped += 1;
        }
      }
    } finally {
      await releaseLease(m, last).catch(() => undefined);
    }
  }
  log(`AssignCases: mode ${summary.mode}, mailboxes ${summary.mailboxes}, planned ${summary.planned}, assigned ${summary.assigned}, skipped ${summary.skipped}${summary.notes.length ? `; ${summary.notes.join("; ")}` : ""}`);
  return summary;
}
