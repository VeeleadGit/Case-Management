/**
 * The decisions of automatic case assignment ("round-robin"). Everything here is a pure function of its
 * inputs: no SharePoint, no clock, no network. The service reads the lists, calls these, and writes the result.
 */

// ---- Agents, presence and eligibility -------------------------------------------------------

export type PresenceState =
  | "Available" | "AvailableIdle" | "Busy" | "BusyIdle" | "DoNotDisturb"
  | "Away" | "BeRightBack" | "Offline" | "PresenceUnknown";

export interface AgentRow {
  rowId: number;
  /** SharePoint user id of the person (what AssignedTo and LastAgentId hold). */
  userId: number;
  name: string;
  email: string;
  isActive: boolean;
  orderIndex: number;
  /** Daily limit for this person. 0 or empty = none. */
  capacityPerDay: number;
  lastSeen: string | null;
  autoPausedByPresence: boolean;
}

/** The application writes LastSeen every 60 seconds. Open means seen within the last 150 seconds. */
export const HEARTBEAT_FRESH_MS = 150_000;
export const MAX_ASSIGNMENTS_PER_PASS = 25;

const CAN_RECEIVE = new Set<string>(["Available", "AvailableIdle"]);
const CANNOT_RECEIVE = new Set<string>(["Busy", "BusyIdle", "DoNotDisturb", "Away", "BeRightBack"]);

export const appIsOpen = (lastSeen: string | null, nowMs: number): boolean => {
  if (!lastSeen) {
    return false;
  }
  const seen = Date.parse(lastSeen);
  return Number.isFinite(seen) && nowMs - seen <= HEARTBEAT_FRESH_MS;
};

/**
 * "active": the Active switch alone decides (the list is already limited to active people). "app": only while the application is open. "teams": Teams presence decides; Offline, unknown or an unreadable
 * presence (null map) falls back to the application rule.
 */
export function isAvailable(
  agent: AgentRow,
  mode: "app" | "teams" | "active",
  presence: Map<string, string> | null,
  nowMs: number
): boolean {
  if (mode === "active") {
    return true;
  }
  if (mode === "teams" && presence) {
    const state = presence.get(agent.email.toLowerCase());
    if (state && CAN_RECEIVE.has(state)) {
      return true;
    }
    if (state && CANNOT_RECEIVE.has(state)) {
      return false;
    }
  }
  return appIsOpen(agent.lastSeen, nowMs);
}

/** Rows switched on, ordered by OrderIndex then row id. A person listed twice keeps only the first row. */
export function buildAgentList(rows: AgentRow[]): AgentRow[] {
  const seen = new Set<number>();
  return rows
    .filter((r) => r.isActive)
    .sort((a, b) => a.orderIndex - b.orderIndex || a.rowId - b.rowId)
    .filter((r) => {
      if (seen.has(r.userId)) {
        return false;
      }
      seen.add(r.userId);
      return true;
    });
}

/**
 * A test switch: when a mailbox has an allow-list (names as shown on the agent rows, or SharePoint user ids),
 * only those people may receive cases. An allow-list that matches nobody means nobody.
 */
export function restrictAgents(list: AgentRow[], allow: string[] | null): AgentRow[] {
  if (!allow) {
    return list;
  }
  const wanted = new Set(allow.map((a) => a.trim().toLowerCase()).filter(Boolean));
  return list.filter((a) => wanted.has(String(a.userId)) || wanted.has(a.name.trim().toLowerCase()));
}

export interface LeaveRow {
  email: string;
  fromDay: string;
  toDay: string;
  status: string;
}

/** Only APPROVED leave counts. Days are "yyyy-mm-dd" text, inclusive at both ends. */
export function emailsOnLeave(rows: LeaveRow[], today: string): Set<string> {
  const out = new Set<string>();
  for (const row of rows) {
    if (row.status.trim().toLowerCase() === "approved" && row.fromDay <= today && today <= row.toDay) {
      out.add(row.email.trim().toLowerCase());
    }
  }
  return out;
}

export interface PickContext {
  mode: "app" | "teams" | "active";
  presence: Map<string, string> | null;
  nowMs: number;
  onLeave: Set<string>;
  /** Cases given today per user id, across all mailboxes. */
  countsToday: Map<number, number>;
  mailboxDailyCapacity: number;
  assignWithoutLimit: boolean;
}

export function dailyLimit(agent: AgentRow, ctx: Pick<PickContext, "mailboxDailyCapacity" | "assignWithoutLimit">): number {
  if (ctx.assignWithoutLimit) {
    return 0;
  }
  return agent.capacityPerDay > 0 ? agent.capacityPerDay : Math.max(ctx.mailboxDailyCapacity, 0);
}

export function isEligible(agent: AgentRow, ctx: PickContext): boolean {
  if (!isAvailable(agent, ctx.mode, ctx.presence, ctx.nowMs)) {
    return false;
  }
  if (ctx.onLeave.has(agent.email.trim().toLowerCase())) {
    return false;
  }
  const limit = dailyLimit(agent, ctx);
  return limit === 0 || (ctx.countsToday.get(agent.userId) ?? 0) < limit;
}

/** Fewest cases today wins. The walk starts after the pointer, so a tie goes to the first one met. */
export function pickAgent(list: AgentRow[], pointerUserId: number | null, ctx: PickContext): AgentRow | null {
  if (list.length === 0) {
    return null;
  }
  const at = pointerUserId === null ? -1 : list.findIndex((a) => a.userId === pointerUserId);
  const start = at >= 0 ? at + 1 : 0;
  let best: AgentRow | null = null;
  let bestCount = Infinity;
  for (let i = 0; i < list.length; i += 1) {
    const agent = list[(start + i) % list.length] as AgentRow;
    if (!isEligible(agent, ctx)) {
      continue;
    }
    const count = ctx.countsToday.get(agent.userId) ?? 0;
    if (count < bestCount) {
      best = agent;
      bestCount = count;
    }
  }
  return best;
}

/** Merged-away, spam and deleted cases are never handed out and never count towards a person's daily limit. */
export const isHiddenCase = (fields: Record<string, unknown>): boolean =>
  fields["IsMergedSource"] === true || fields["IsSpam"] === true || fields["IsDeleted"] === true;

export interface WaitingCase {
  id: number;
  assignmentStatus: string;
}

export interface Plan {
  assignments: { caseId: number; agent: AgentRow }[];
  pointer: number | null;
  /** Why the pass ended: everything given out, the pass limit, or nobody could take the next case. */
  ended: "done" | "pass-limit" | "nobody-eligible";
}

/** Gives waiting cases (oldest first) to agents. Never touches a Manual case. The counts are updated as it goes. */
export function planAssignments(
  cases: WaitingCase[],
  list: AgentRow[],
  pointerUserId: number | null,
  ctx: PickContext,
  max = MAX_ASSIGNMENTS_PER_PASS
): Plan {
  const counts = new Map(ctx.countsToday);
  const local: PickContext = { ...ctx, countsToday: counts };
  const assignments: Plan["assignments"] = [];
  let pointer = pointerUserId;
  for (const c of cases) {
    if (c.assignmentStatus.trim().toLowerCase() === "manual") {
      continue;
    }
    if (assignments.length >= max) {
      return { assignments, pointer, ended: "pass-limit" };
    }
    const agent = pickAgent(list, pointer, local);
    if (!agent) {
      return { assignments, pointer, ended: "nobody-eligible" };
    }
    assignments.push({ caseId: c.id, agent });
    counts.set(agent.userId, (counts.get(agent.userId) ?? 0) + 1);
    pointer = agent.userId;
  }
  return { assignments, pointer, ended: "done" };
}

// ---- Working hours --------------------------------------------------------------------------

export interface BusinessHours {
  active: boolean;
  days: Set<string>;
  startMin: number;
  endMin: number;
  timeZone: string;
}

const DAY_NAMES = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"];
const toMinutes = (hhmm: string): number => {
  const m = /^(\d{1,2}):(\d{2})$/.exec(hhmm.trim());
  return m ? Number(m[1]) * 60 + Number(m[2]) : NaN;
};

/** Working hours off (and 24/7 time) when a row cannot be read. */
export const NO_BUSINESS_HOURS: BusinessHours = { active: false, days: new Set(), startMin: 0, endMin: 1440, timeZone: "UTC" };

export function parseBusinessHours(raw: {
  Active?: unknown;
  WorkingDates?: unknown;
  Workday_Start?: unknown;
  Workday_End?: unknown;
  TimeZone?: unknown;
} | null): BusinessHours {
  if (!raw || raw.Active !== true) {
    return { ...NO_BUSINESS_HOURS, timeZone: typeof raw?.TimeZone === "string" && raw.TimeZone ? raw.TimeZone : "UTC" };
  }
  const days = new Set(
    String(raw.WorkingDates ?? "")
      .split(",")
      .map((d) => d.trim().slice(0, 3).toLowerCase())
      .filter(Boolean)
      .map((d) => DAY_NAMES.find((n) => n.toLowerCase() === d))
      .filter((d): d is string => Boolean(d))
  );
  const startMin = toMinutes(String(raw.Workday_Start ?? ""));
  const endMin = toMinutes(String(raw.Workday_End ?? ""));
  const timeZone = typeof raw.TimeZone === "string" && raw.TimeZone ? raw.TimeZone : "UTC";
  if (days.size === 0 || !Number.isFinite(startMin) || !Number.isFinite(endMin) || endMin <= startMin) {
    return { ...NO_BUSINESS_HOURS, timeZone };
  }
  return { active: true, days, startMin, endMin, timeZone };
}

interface LocalParts {
  date: string;
  day: string;
  minutes: number;
}

function localParts(ms: number, timeZone: string): LocalParts {
  const parts = new Intl.DateTimeFormat("en-CA", {
    timeZone, year: "numeric", month: "2-digit", day: "2-digit", hour: "2-digit", minute: "2-digit", hourCycle: "h23", weekday: "short",
  }).formatToParts(new Date(ms));
  const get = (type: string) => parts.find((p) => p.type === type)?.value ?? "";
  return { date: `${get("year")}-${get("month")}-${get("day")}`, day: get("weekday"), minutes: Number(get("hour")) * 60 + Number(get("minute")) };
}

/** "yyyy-mm-dd" of an instant in the given time zone. */
export const localDate = (ms: number, timeZone: string): string => localParts(ms, timeZone).date;

const offsetMs = (ms: number, timeZone: string): number => {
  const p = localParts(ms, timeZone);
  const [y, mo, d] = p.date.split("-").map(Number) as [number, number, number];
  return Date.UTC(y, mo - 1, d, 0, p.minutes) - Math.floor(ms / 60_000) * 60_000;
};

/** The instant at which the local clock in the zone shows this date and minute of the day. */
function localToInstant(date: string, minutes: number, timeZone: string): number {
  const [y, mo, d] = date.split("-").map(Number) as [number, number, number];
  const naive = Date.UTC(y, mo - 1, d, 0, minutes);
  const first = naive - offsetMs(naive, timeZone);
  return naive - offsetMs(first, timeZone);
}

const addDays = (date: string, n: number): string => {
  const [y, mo, d] = date.split("-").map(Number) as [number, number, number];
  return new Date(Date.UTC(y, mo - 1, d + n)).toISOString().slice(0, 10);
};

const isWorkDay = (bh: BusinessHours, p: Pick<LocalParts, "date" | "day">, holidays: Set<string>): boolean =>
  bh.days.has(p.day) && !holidays.has(p.date);

export function isWorkingTime(ms: number, bh: BusinessHours, holidays: Set<string>): boolean {
  if (!bh.active) {
    return true;
  }
  const p = localParts(ms, bh.timeZone);
  return isWorkDay(bh, p, holidays) && p.minutes >= bh.startMin && p.minutes < bh.endMin;
}

/** The start of the next working period at or after this instant. */
function nextWorkStart(ms: number, bh: BusinessHours, holidays: Set<string>): number {
  const p = localParts(ms, bh.timeZone);
  if (isWorkDay(bh, p, holidays) && p.minutes < bh.startMin) {
    return localToInstant(p.date, bh.startMin, bh.timeZone);
  }
  if (isWorkingTime(ms, bh, holidays)) {
    return ms;
  }
  let date = p.date;
  for (let i = 0; i < 400; i += 1) {
    date = addDays(date, 1);
    const instant = localToInstant(date, bh.startMin, bh.timeZone);
    if (isWorkDay(bh, localParts(instant, bh.timeZone), holidays)) {
      return instant;
    }
  }
  return ms;
}

const workEnd = (ms: number, bh: BusinessHours): number => localToInstant(localParts(ms, bh.timeZone).date, bh.endMin, bh.timeZone);

/** The instant after the given number of WORKING minutes. Off: plain minutes. */
export function addWorkingMinutes(startMs: number, minutes: number, bh: BusinessHours, holidays: Set<string>): number {
  if (!bh.active) {
    return startMs + minutes * 60_000;
  }
  let cur = nextWorkStart(startMs, bh, holidays);
  let remaining = minutes;
  for (let i = 0; i < 2000 && remaining > 0; i += 1) {
    const room = (workEnd(cur, bh) - cur) / 60_000;
    const used = Math.min(remaining, room);
    cur += used * 60_000;
    remaining -= used;
    if (remaining > 0) {
      cur = nextWorkStart(cur, bh, holidays);
    }
  }
  return cur;
}

/** Working minutes between two instants. Off: plain minutes. */
export function workingMinutesBetween(fromMs: number, toMs: number, bh: BusinessHours, holidays: Set<string>): number {
  if (toMs <= fromMs) {
    return 0;
  }
  if (!bh.active) {
    return (toMs - fromMs) / 60_000;
  }
  let cur = fromMs;
  let total = 0;
  for (let i = 0; i < 2000 && cur < toMs; i += 1) {
    if (isWorkingTime(cur, bh, holidays)) {
      const end = Math.min(workEnd(cur, bh), toMs);
      total += (end - cur) / 60_000;
      cur = Math.max(end, cur + 1);
    } else {
      const next = nextWorkStart(cur, bh, holidays);
      if (next <= cur) {
        break;
      }
      cur = next;
    }
  }
  return total;
}

// ---- SLA and the fields written on assignment ----------------------------------------------

export const DEFAULTS = { slaMinutes: 60, waitAlertPercent: 20, dailyCapacity: 0 } as const;

export function slaMinutes(due: number | null | undefined, unit: string | null | undefined): number {
  if (typeof due !== "number" || !Number.isFinite(due) || due <= 0) {
    return DEFAULTS.slaMinutes;
  }
  return (unit ?? "").trim().toLowerCase() === "hours" ? due * 60 : due;
}

export function waitAlertDue(
  createdMs: number,
  nowMs: number,
  sla: number,
  percent: number | null | undefined,
  bh: BusinessHours,
  holidays: Set<string>
): { due: boolean; waited: number; percent: number } {
  const pct = typeof percent === "number" && percent >= 1 && percent <= 100 ? percent : DEFAULTS.waitAlertPercent;
  const waited = workingMinutesBetween(createdMs, nowMs, bh, holidays);
  return { due: waited >= (sla * pct) / 100, waited: Math.floor(waited), percent: pct };
}

/**
 * What to save on the case. The SLA clock starts at the FIRST assignment: a case that already has an
 * SLA_DueDate (returned to the queue) keeps it, and keeps its original AgentAssignedTime.
 */
export function assignmentFields(
  agentUserId: number,
  nowMs: number,
  existing: { agentAssignedTime?: string | null; slaDueDate?: string | null },
  sla: number,
  bh: BusinessHours,
  holidays: Set<string>
): Record<string, unknown> {
  const fields: Record<string, unknown> = { AssignedToLookupId: agentUserId, AssignmentStatus: "Assigned" };
  if (!existing.agentAssignedTime) {
    fields["AgentAssignedTime"] = new Date(nowMs).toISOString();
  }
  if (!existing.slaDueDate) {
    fields["SLA_DueDate"] = new Date(addWorkingMinutes(nowMs, sla, bh, holidays)).toISOString();
  }
  return fields;
}

// ---- Waiting alerts -------------------------------------------------------------------------

export interface RoleRow {
  email: string;
  role: string;
}

export interface CoverRow {
  supervisorEmail: string;
  coverEmail: string;
  day: string;
}

/** Supervisors and admins who are not on leave today, plus whoever covers any of them today. No duplicates. */
export function alertRecipients(roles: RoleRow[], covers: CoverRow[], onLeave: Set<string>, today: string): string[] {
  const lower = (e: string) => e.trim().toLowerCase();
  const bosses = roles.filter((r) => ["supervisor", "admin"].includes(r.role.trim().toLowerCase())).map((r) => lower(r.email));
  const out = new Set<string>(bosses.filter((e) => e && !onLeave.has(e)));
  const bossSet = new Set(bosses);
  for (const c of covers) {
    if (c.day === today && bossSet.has(lower(c.supervisorEmail)) && c.coverEmail.trim()) {
      out.add(lower(c.coverEmail));
    }
  }
  return [...out];
}

// ---- Following Teams ------------------------------------------------------------------------

export interface PresenceAction {
  rowId: number;
  isActive: boolean;
  autoPausedByPresence: boolean;
}

const PAUSE_STATES = new Set<string>(["Away", "BeRightBack", "Offline"]);
const RESUME_STATES = new Set<string>(["Available", "AvailableIdle", "Busy", "BusyIdle", "DoNotDisturb"]);

/**
 * Pauses active people who went Away/Offline and resumes only those THIS rule paused. A row paused any other way
 * (break, sign-off, a supervisor) never carries AutoPausedByPresence, so it is never resumed here.
 */
export function presenceActions(rows: AgentRow[], presence: Map<string, string> | null): PresenceAction[] {
  if (!presence) {
    return [];
  }
  const actions: PresenceAction[] = [];
  for (const row of rows) {
    const state = presence.get(row.email.toLowerCase());
    if (!state) {
      continue;
    }
    if (row.isActive && PAUSE_STATES.has(state)) {
      actions.push({ rowId: row.rowId, isActive: false, autoPausedByPresence: true });
    } else if (!row.isActive && row.autoPausedByPresence && RESUME_STATES.has(state)) {
      actions.push({ rowId: row.rowId, isActive: true, autoPausedByPresence: false });
    }
  }
  return actions;
}
