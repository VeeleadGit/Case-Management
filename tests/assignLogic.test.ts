import { describe, expect, it } from "vitest";
import {
  addWorkingMinutes,
  alertRecipients,
  assignmentFields,
  buildAgentList,
  emailsOnLeave,
  isHiddenCase,
  isWorkingTime,
  parseBusinessHours,
  planAssignments,
  restrictAgents,
  presenceActions,
  slaMinutes,
  waitAlertDue,
  workingMinutesBetween,
  type AgentRow,
  type PickContext,
} from "../src/lib/assignLogic.js";

const NOW = Date.parse("2026-12-22T06:00:00Z");
const fresh = new Date(NOW - 30_000).toISOString();
const stale = new Date(NOW - 200_000).toISOString();

const agent = (userId: number, over: Partial<AgentRow> = {}): AgentRow => ({
  rowId: userId,
  userId,
  name: `Agent ${userId}`,
  email: `agent${userId}@x.com`,
  isActive: true,
  orderIndex: userId,
  capacityPerDay: 0,
  lastSeen: fresh,
  autoPausedByPresence: false,
  ...over,
});

const ctx = (over: Partial<PickContext> = {}): PickContext => ({
  mode: "app",
  presence: null,
  nowMs: NOW,
  onLeave: new Set(),
  countsToday: new Map(),
  mailboxDailyCapacity: 0,
  assignWithoutLimit: false,
  ...over,
});

const cases = (n: number, status = "Pending") => Array.from({ length: n }, (_, i) => ({ id: 100 + i, assignmentStatus: status }));
const owners = (plan: ReturnType<typeof planAssignments>) => plan.assignments.map((a) => a.agent.userId);

describe("rotation and fairness", () => {
  const list = [agent(1), agent(2), agent(3)];

  it("1. with equal counts and the pointer at B, cases go to C, then A, then B", () => {
    expect(owners(planAssignments(cases(3), list, 2, ctx()))).toEqual([3, 1, 2]);
  });

  it("2. the person with the fewest cases today wins over the rotation order", () => {
    const counts = new Map([[1, 3], [2, 1], [3, 1]]);
    expect(owners(planAssignments(cases(1), list, 1, ctx({ countsToday: counts })))).toEqual([2]);
  });

  it("starts from the top when the pointer person is no longer listed", () => {
    expect(owners(planAssignments(cases(1), list, 99, ctx()))).toEqual([1]);
  });

  it("lists a person once, ordered by OrderIndex then row id, and only people who are switched on", () => {
    const rows = [agent(5, { orderIndex: 2 }), agent(6, { orderIndex: 1, isActive: false }), agent(7, { orderIndex: 1 }), agent(7, { orderIndex: 1, rowId: 99 })];
    expect(buildAgentList(rows).map((a) => a.userId)).toEqual([7, 5]);
  });

  it("assigns nothing when the list is empty", () => {
    expect(planAssignments(cases(2), [], null, ctx())).toMatchObject({ assignments: [], ended: "nobody-eligible" });
  });
});

describe("who is eligible", () => {
  it("3. approved leave blocks a person; pending and rejected leave does not", () => {
    const leave = emailsOnLeave(
      [
        { email: "agent1@x.com", fromDay: "2026-12-21", toDay: "2026-12-23", status: "Approved" },
        { email: "agent2@x.com", fromDay: "2026-12-21", toDay: "2026-12-23", status: "Pending" },
        { email: "agent3@x.com", fromDay: "2026-12-21", toDay: "2026-12-23", status: "Rejected" },
        { email: "agent4@x.com", fromDay: "2026-12-23", toDay: "2026-12-24", status: "Approved" },
      ],
      "2026-12-22"
    );
    expect([...leave]).toEqual(["agent1@x.com"]);
    expect(owners(planAssignments(cases(3), [agent(1), agent(2), agent(3)], null, ctx({ onLeave: leave })))).toEqual([2, 3, 2]);
  });

  it("4. a daily limit of 5 stops a person with 5 cases today, unless AssignWithoutLimit is on", () => {
    const counts = new Map([[1, 5]]);
    const one = [agent(1, { capacityPerDay: 5 })];
    expect(planAssignments(cases(1), one, null, ctx({ countsToday: counts })).assignments).toHaveLength(0);
    expect(planAssignments(cases(1), one, null, ctx({ countsToday: counts, assignWithoutLimit: true })).assignments).toHaveLength(1);
  });

  it("uses the mailbox daily capacity when the person has none, and 0 means no limit", () => {
    const counts = new Map([[1, 3]]);
    expect(planAssignments(cases(1), [agent(1)], null, ctx({ countsToday: counts, mailboxDailyCapacity: 3 })).assignments).toHaveLength(0);
    expect(planAssignments(cases(1), [agent(1)], null, ctx({ countsToday: counts, mailboxDailyCapacity: 0 })).assignments).toHaveLength(1);
  });

  it("5. Teams mode: Busy is skipped, Available is picked, Offline falls back to the application heartbeat", () => {
    const presence = new Map([["agent1@x.com", "Busy"], ["agent2@x.com", "Available"], ["agent3@x.com", "Offline"], ["agent4@x.com", "Offline"]]);
    const list = [agent(1), agent(2), agent(3), agent(4, { lastSeen: stale })];
    expect(owners(planAssignments(cases(3), list, null, ctx({ mode: "teams", presence })))).toEqual([2, 3, 2]);
  });

  it("5. Teams mode with unreadable presence uses the application rule for everyone", () => {
    expect(owners(planAssignments(cases(1), [agent(1, { lastSeen: stale }), agent(2)], null, ctx({ mode: "teams", presence: null })))).toEqual([2]);
  });

  it("6. app mode: a heartbeat 200 seconds old is skipped even if Teams says Available", () => {
    const presence = new Map([["agent1@x.com", "Available"]]);
    expect(planAssignments(cases(1), [agent(1, { lastSeen: stale })], null, ctx({ mode: "app", presence })).assignments).toHaveLength(0);
  });

  it("active mode: a closed app (old heartbeat or none) still receives cases", () => {
    const list = [agent(1, { lastSeen: stale }), agent(2, { lastSeen: null })];
    expect(owners(planAssignments(cases(2), list, null, ctx({ mode: "active" })))).toEqual([1, 2]);
  });

  it("stops when nobody is eligible and leaves the rest waiting", () => {
    const plan = planAssignments(cases(2), [agent(1, { lastSeen: stale })], null, ctx());
    expect(plan).toMatchObject({ assignments: [], ended: "nobody-eligible" });
  });
});

describe("manual hold and pass limit", () => {
  it("8. a Manual case is skipped, and handed out once it is Pending again", () => {
    const list = [agent(1)];
    expect(planAssignments([{ id: 1, assignmentStatus: "Manual" }], list, null, ctx()).assignments).toHaveLength(0);
    expect(planAssignments([{ id: 1, assignmentStatus: " manual " }], list, null, ctx()).assignments).toHaveLength(0);
    expect(planAssignments([{ id: 1, assignmentStatus: "Pending" }], list, null, ctx()).assignments).toHaveLength(1);
  });

  it("13. at most 25 cases per pass, oldest first", () => {
    const plan = planAssignments(cases(40), [agent(1)], null, ctx());
    expect(plan.assignments).toHaveLength(25);
    expect(plan.assignments[0]?.caseId).toBe(100);
    expect(plan.assignments[24]?.caseId).toBe(124);
    expect(plan.ended).toBe("pass-limit");
  });

  it("remembers the last person who received a case as the pointer", () => {
    expect(planAssignments(cases(2), [agent(1), agent(2), agent(3)], null, ctx()).pointer).toBe(2);
  });
});

describe("working hours and SLA", () => {
  const bh = parseBusinessHours({ Active: true, WorkingDates: "Mon,Tue,Wed,Thu,Fri", Workday_Start: "09:00", Workday_End: "18:00", TimeZone: "Asia/Kolkata" });
  const none = new Set<string>();
  const ist = (iso: string) => Date.parse(`${iso}+05:30`);

  it("knows working time in the mailbox's time zone", () => {
    expect(isWorkingTime(ist("2026-12-22T10:00:00"), bh, none)).toBe(true);
    expect(isWorkingTime(ist("2026-12-22T18:00:00"), bh, none)).toBe(false);
    expect(isWorkingTime(ist("2026-12-26T10:00:00"), bh, none)).toBe(false);
    expect(isWorkingTime(ist("2026-12-22T10:00:00"), bh, new Set(["2026-12-22"]))).toBe(false);
  });

  it("10. a 60 minute SLA given at 17:55 is due at 09:55 the next working day", () => {
    expect(new Date(addWorkingMinutes(ist("2026-12-22T17:55:00"), 60, bh, none)).toISOString()).toBe(new Date(ist("2026-12-23T09:55:00")).toISOString());
  });

  it("skips weekends and holidays", () => {
    expect(addWorkingMinutes(ist("2026-12-25T17:55:00"), 60, bh, none)).toBe(ist("2026-12-28T09:55:00"));
    expect(addWorkingMinutes(ist("2026-12-22T17:55:00"), 60, bh, new Set(["2026-12-23"]))).toBe(ist("2026-12-24T09:55:00"));
  });

  it("starts the clock at opening time when the case is assigned before hours", () => {
    expect(addWorkingMinutes(ist("2026-12-22T07:00:00"), 60, bh, none)).toBe(ist("2026-12-22T10:00:00"));
  });

  it("with working hours off, time runs 24/7", () => {
    const off = parseBusinessHours(null);
    expect(addWorkingMinutes(ist("2026-12-26T10:00:00"), 90, off, none)).toBe(ist("2026-12-26T11:30:00"));
    expect(workingMinutesBetween(ist("2026-12-26T10:00:00"), ist("2026-12-26T11:00:00"), off, none)).toBe(60);
  });

  it("counts only working minutes between two instants", () => {
    expect(workingMinutesBetween(ist("2026-12-22T17:30:00"), ist("2026-12-23T09:10:00"), bh, none)).toBe(40);
  });

  it("10. the first assignment sets the due date and time; a returned case keeps both", () => {
    const first = assignmentFields(7, ist("2026-12-22T17:55:00"), {}, 60, bh, none);
    expect(first).toMatchObject({ AssignedToLookupId: 7, AssignmentStatus: "Assigned" });
    expect(first["SLA_DueDate"]).toBe(new Date(ist("2026-12-23T09:55:00")).toISOString());
    expect(first["AgentAssignedTime"]).toBe(new Date(ist("2026-12-22T17:55:00")).toISOString());
    const again = assignmentFields(8, ist("2026-12-24T10:00:00"), { agentAssignedTime: "2026-12-22T12:25:00.000Z", slaDueDate: "2026-12-23T04:25:00.000Z" }, 60, bh, none);
    expect(again).toEqual({ AssignedToLookupId: 8, AssignmentStatus: "Assigned" });
  });

  it("turns SLA settings into minutes, with defaults for missing values", () => {
    expect(slaMinutes(3, "Hours")).toBe(180);
    expect(slaMinutes(45, "Minutes")).toBe(45);
    expect(slaMinutes(undefined, undefined)).toBe(60);
  });
});

describe("waiting alerts", () => {
  const bh = parseBusinessHours({ Active: true, WorkingDates: "Mon,Tue,Wed,Thu,Fri", Workday_Start: "09:00", Workday_End: "18:00", TimeZone: "Asia/Kolkata" });
  const ist = (iso: string) => Date.parse(`${iso}+05:30`);
  const none = new Set<string>();

  it("11. alerts at 20 percent of the SLA in working time, and not before", () => {
    const created = ist("2026-12-22T17:30:00");
    expect(waitAlertDue(created, ist("2026-12-23T09:10:00"), 180, 20, bh, none)).toMatchObject({ due: true, waited: 40, percent: 20 });
    expect(waitAlertDue(created, ist("2026-12-23T09:03:00"), 180, 20, bh, none).due).toBe(false);
    expect(waitAlertDue(created, ist("2026-12-23T09:10:00"), 180, undefined, bh, none).percent).toBe(20);
  });

  it("11. recipients: supervisors and admins not on leave, plus their cover for today, once each", () => {
    const roles = [
      { email: "Sup1@x.com", role: "Supervisor" },
      { email: "sup2@x.com", role: "Supervisor" },
      { email: "admin@x.com", role: "Admin" },
      { email: "agent@x.com", role: "Agent" },
    ];
    const covers = [
      { supervisorEmail: "sup2@x.com", coverEmail: "Cover@x.com", day: "2026-12-22" },
      { supervisorEmail: "sup2@x.com", coverEmail: "other@x.com", day: "2026-12-23" },
      { supervisorEmail: "agent@x.com", coverEmail: "nobody@x.com", day: "2026-12-22" },
      { supervisorEmail: "sup1@x.com", coverEmail: "admin@x.com", day: "2026-12-22" },
    ];
    const out = alertRecipients(roles, covers, new Set(["sup2@x.com"]), "2026-12-22");
    expect(out.sort()).toEqual(["admin@x.com", "cover@x.com", "sup1@x.com"]);
  });
});

describe("following Teams", () => {
  const presence = (entries: [string, string][]) => new Map(entries);

  it("12. pauses an Away person and resumes them when they are back", () => {
    const active = agent(1);
    expect(presenceActions([active], presence([["agent1@x.com", "Away"]]))).toEqual([{ rowId: 1, isActive: false, autoPausedByPresence: true }]);
    const paused = agent(1, { isActive: false, autoPausedByPresence: true });
    expect(presenceActions([paused], presence([["agent1@x.com", "Available"]]))).toEqual([{ rowId: 1, isActive: true, autoPausedByPresence: false }]);
    expect(presenceActions([paused], presence([["agent1@x.com", "Busy"]]))).toHaveLength(1);
  });

  it("12. never resumes someone paused any other way (a break, leave, a supervisor)", () => {
    const onBreak = agent(2, { isActive: false, autoPausedByPresence: false });
    expect(presenceActions([onBreak], presence([["agent2@x.com", "Available"]]))).toEqual([]);
  });

  it("does nothing when presence cannot be read or a person has no presence", () => {
    expect(presenceActions([agent(1)], null)).toEqual([]);
    expect(presenceActions([agent(1)], presence([]))).toEqual([]);
  });

  it("leaves an Offline person who is already paused alone", () => {
    expect(presenceActions([agent(1, { isActive: false, autoPausedByPresence: true })], presence([["agent1@x.com", "Offline"]]))).toEqual([]);
  });
});

describe("hidden cases", () => {
  it("merged-away, spam and deleted cases are hidden; others are not", () => {
    expect(isHiddenCase({ IsMergedSource: true })).toBe(true);
    expect(isHiddenCase({ IsSpam: true })).toBe(true);
    expect(isHiddenCase({ IsDeleted: true })).toBe(true);
    expect(isHiddenCase({ IsMergedPrimary: true, IsMergedSource: false })).toBe(false);
    expect(isHiddenCase({})).toBe(false);
  });
});

describe("allow-list (test switch)", () => {
  const list = [agent(1, { name: "Alex Rivera" }), agent(2, { name: "Sam Patel" }), agent(3, { name: "Jo Adams" }), agent(4, { name: "Other" })];
  it("keeps only the people named, by name (any case) or by user id", () => {
    expect(restrictAgents(list, ["alex rivera", " Sam Patel", "3"]).map((a) => a.userId)).toEqual([1, 2, 3]);
  });
  it("no allow-list changes nothing; a list that matches nobody means nobody", () => {
    expect(restrictAgents(list, null)).toHaveLength(4);
    expect(restrictAgents(list, ["nobody"])).toEqual([]);
  });
});
