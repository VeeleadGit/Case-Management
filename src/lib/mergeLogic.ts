/**
 * The decisions of automatic duplicate-case merging. Pure functions: no SharePoint, no clock, no network.
 * The service (merge.ts) reads the lists, asks these functions, and writes the result.
 */

export type MergeMode = "Off" | "Suggest" | "Auto";

export const FINISHED_STATUSES = new Set(["resolved", "closed", "merged-closed", "cancelled"]);
export const DEFAULT_IGNORE_SENDERS = ["no-reply", "noreply", "mailer-daemon", "postmaster"];
export const DEFAULTS = { windowDays: 7, minScore: 90, suggestScore: 70, minRuleScore: 60, settleMs: 3 * 60_000 } as const;

// ---- Settings -------------------------------------------------------------------------------

/** A missing row means Suggest. A value that is not Off, Suggest or Auto means Off, so nothing is merged by mistake. */
export function parseMode(value: string | null | undefined): MergeMode {
  if (value === null || value === undefined || value.trim() === "") {
    return "Suggest";
  }
  const v = value.trim().toLowerCase();
  return v === "auto" ? "Auto" : v === "suggest" ? "Suggest" : "Off";
}

export function parseNumber(value: string | null | undefined, fallback: number, min: number, max: number): number {
  const n = Number(value);
  return value && Number.isFinite(n) && n >= min && n <= max ? n : fallback;
}

export function parseIgnoreList(extra: string | null | undefined): string[] {
  const more = (extra ?? "").split(",").map((s) => s.trim().toLowerCase()).filter(Boolean);
  return [...new Set([...DEFAULT_IGNORE_SENDERS, ...more])];
}

// ---- Text helpers ---------------------------------------------------------------------------

const STOP = new Set([
  "the", "and", "for", "you", "are", "with", "have", "this", "that", "please", "hi", "hello", "dear", "thanks", "thank",
  "regards", "team", "kind", "from", "your", "our", "can", "will", "was", "has", "not", "but", "all", "any", "would",
]);

export function tokens(text: string): Set<string> {
  const out = new Set<string>();
  for (const t of text.toLowerCase().split(/[^\p{L}\p{N}]+/u)) {
    if (t.length >= 2 && !STOP.has(t)) {
      out.add(t);
    }
  }
  return out;
}

/** Share of words the two texts have in common, 0-100. Two empty texts count as 0, not as equal. */
export function similarity(a: string, b: string): number {
  const x = tokens(a);
  const y = tokens(b);
  if (x.size === 0 || y.size === 0) {
    return 0;
  }
  let common = 0;
  for (const t of x) {
    if (y.has(t)) {
      common += 1;
    }
  }
  return Math.round((100 * common) / (x.size + y.size - common));
}

/** Subject without Re:/Fwd: prefixes and without words that look like reference numbers. */
export function normalizeSubject(subject: string): string {
  let s = subject.trim();
  for (;;) {
    const next = s.replace(/^\s*(re|fw|fwd|aw|sv|antw)\s*:\s*/i, "");
    if (next === s) {
      break;
    }
    s = next;
  }
  return s
    .split(/\s+/)
    .filter((w) => !(/\d/.test(w) && w.replace(/\W/g, "").length >= 4))
    .join(" ")
    .toLowerCase()
    .trim();
}

/** The customer's own words: quoted earlier mail, forwarded headers and common footers are cut away. */
export function ownWords(text: string): string {
  const kept: string[] = [];
  for (const line of text.split(/\r?\n/)) {
    const t = line.trim();
    if (
      t.startsWith(">") || /^on .{5,120} wrote:?$/i.test(t) || /^-{2,}\s*(original|forwarded) message/i.test(t) ||
      /^from:\s/i.test(t) || /^_{5,}$/.test(t) || /^--\s*$/.test(t) || /^sent from my /i.test(t) || /^get outlook for /i.test(t)
    ) {
      break;
    }
    kept.push(line);
  }
  return kept.join("\n").trim();
}

/** File names without the "_<17 digit timestamp>" the intake adds, lower case. */
export function attachmentNames(links: string): string[] {
  return links
    .split(/\r?\n/)
    .map((l) => l.split("|")[0]?.trim().toLowerCase() ?? "")
    .filter(Boolean)
    .map((n) => n.replace(/_\d{17}(?=\.[^.]+$|$)/, ""))
    .sort();
}

// ---- Explicit references (order, invoice, booking, ticket, account numbers) -----------------

const REF_PATTERN = /\b(order|invoice|booking|ticket|account|reference|ref)\b\s*(?:no\.?|number|num|id|#|:|-)?\s*[:#-]?\s*([A-Za-z]{0,4}[-_]?\d[\w-]{2,})/gi;

export function extractReferences(text: string): Map<string, Set<string>> {
  const out = new Map<string, Set<string>>();
  for (const m of text.matchAll(REF_PATTERN)) {
    const kind = (m[1] ?? "").toLowerCase().replace(/^reference$/, "ref");
    const value = (m[2] ?? "").toUpperCase().replace(/[^A-Z0-9]/g, "");
    if (value) {
      const set = out.get(kind) ?? new Set<string>();
      set.add(value);
      out.set(kind, set);
    }
  }
  return out;
}

/** True when both mails quote the same kind of reference and share none of them: a different matter. */
export function referencesConflict(a: Map<string, Set<string>>, b: Map<string, Set<string>>): boolean {
  for (const [kind, x] of a) {
    const y = b.get(kind);
    if (y && ![...x].some((v) => y.has(v))) {
      return true;
    }
  }
  return false;
}

// ---- When a case is looked at again --------------------------------------------------------

/**
 * A case is judged when it is new, or changed after its last check. In Auto mode a case that only has a suggestion
 * is judged again too, so switching a mailbox from Suggest to Auto acts on the suggestions already waiting.
 */
export function needsJudging(c: { checkedMs: number | null; modifiedMs: number; hasSuggestion: boolean }, mode: MergeMode, toleranceMs = 60_000): boolean {
  if (c.checkedMs === null || c.modifiedMs > c.checkedMs + toleranceMs) {
    return true;
  }
  return mode === "Auto" && c.hasSuggestion;
}

// ---- Candidates -----------------------------------------------------------------------------

export interface CaseInfo {
  id: number;
  caseId: string;
  requester: string;
  status: string;
  spam: boolean;
  deleted: boolean;
  isSource: boolean;
  isPrimary: boolean;
  mergedInto: string;
  conversationId: string;
  createdMs: number;
}

export const isOpen = (c: Pick<CaseInfo, "status" | "spam" | "deleted">): boolean =>
  !FINISHED_STATUSES.has(c.status.trim().toLowerCase()) && !c.spam && !c.deleted;

export function isIgnoredSender(email: string, ignore: string[]): boolean {
  const e = email.trim().toLowerCase();
  const local = e.split("@")[0] ?? e;
  return ignore.some((i) => local.includes(i) || e === i);
}

export type RejectReason =
  | "no-requester" | "ignored-sender" | "different-sender" | "not-open" | "already-merged-away"
  | "same-conversation" | "outside-window" | "same-case";

/** null when the pair may be compared; otherwise why not. Fixed rules only: no text is read here. */
export function pairRejection(a: CaseInfo, b: CaseInfo, ignore: string[], windowDays: number): RejectReason | null {
  if (a.id === b.id) return "same-case";
  const ra = a.requester.trim().toLowerCase();
  const rb = b.requester.trim().toLowerCase();
  if (!ra || !rb) return "no-requester";
  if (isIgnoredSender(ra, ignore) || isIgnoredSender(rb, ignore)) return "ignored-sender";
  if (ra !== rb) return "different-sender";
  if (!isOpen(a) || !isOpen(b)) return "not-open";
  if (a.isSource || b.isSource) return "already-merged-away";
  if (a.conversationId && a.conversationId === b.conversationId) return "same-conversation";
  if (Math.abs(a.createdMs - b.createdMs) > windowDays * 86_400_000) return "outside-window";
  return null;
}

/** Older stays. A case that is already a primary stays the primary. Ties go to the lower id. */
export function choosePrimary(a: CaseInfo, b: CaseInfo): { primary: CaseInfo; source: CaseInfo } {
  const older = a.createdMs !== b.createdMs ? (a.createdMs < b.createdMs ? a : b) : a.id < b.id ? a : b;
  const newer = older === a ? b : a;
  if (newer.isPrimary && !older.isPrimary) {
    return { primary: newer, source: older };
  }
  return { primary: older, source: newer };
}

/**
 * A comparison target that was itself merged away stands for its primary, so a case never merges into a source
 * (no chains) and never into itself (no loops). Returns null when the primary cannot be found or is the case itself.
 */
export function redirectTarget(target: CaseInfo, self: CaseInfo, byCaseId: Map<string, CaseInfo>): CaseInfo | null {
  if (!target.isSource) {
    return target.id === self.id ? null : target;
  }
  const primary = byCaseId.get(target.mergedInto);
  if (!primary || primary.isSource || primary.id === self.id) {
    return null;
  }
  return primary;
}

// ---- Score ----------------------------------------------------------------------------------

export interface RuleScore {
  score: number;
  subject: number;
  wording: number;
  sameAttachments: boolean;
  reason: string;
}

/** Explainable text similarity of two cases that already passed the fixed rules. */
export function ruleScore(a: { subject: string; firstMail: string; attachments: string[] }, b: typeof a): RuleScore {
  const subject = similarity(normalizeSubject(a.subject), normalizeSubject(b.subject));
  const wording = similarity(ownWords(a.firstMail), ownWords(b.firstMail));
  const sameAttachments = a.attachments.length > 0 && a.attachments.join("|") === b.attachments.join("|");
  const score = Math.min(100, Math.round(0.3 * subject + 0.7 * wording) + (sameAttachments ? 10 : 0));
  return {
    score, subject, wording, sameAttachments,
    reason: `Same sender, subject ${subject} percent alike, wording ${wording} percent alike${sameAttachments ? ", same attachments" : ""}`,
  };
}

export type Decision = "merge" | "suggest" | "none";

/** A merge needs mode Auto, a rule score of at least 60 AND an AI score of at least the merge score. */
export function decide(
  mode: MergeMode, rule: number, ai: number | null,
  limits: { minScore: number; suggestScore: number; minRuleScore: number } = DEFAULTS
): Decision {
  if (mode === "Off" || ai === null || rule < limits.minRuleScore) {
    return "none";
  }
  if (mode === "Auto" && ai >= limits.minScore) {
    return "merge";
  }
  return ai >= limits.suggestScore ? "suggest" : "none";
}

// ---- What a merge writes (same fields, same order as the application) -----------------------

/** Adds the source's CaseID to the primary's JSON list. Plain non-JSON text counts as one id. No duplicates, order kept. */
export function mergedSourceList(existing: string | null | undefined, sourceCaseId: string): string {
  const text = (existing ?? "").trim();
  let list: string[] = [];
  if (text) {
    try {
      const parsed: unknown = JSON.parse(text);
      list = Array.isArray(parsed) ? parsed.filter((x): x is string => typeof x === "string") : [text];
    } catch {
      list = [text];
    }
  }
  return JSON.stringify([...new Set([...list, sourceCaseId])]);
}

export const sourceStep1 = (primaryCaseId: string, nowIso: string) => ({
  IsMergedSource: true, MergedIntoCaseID: primaryCaseId, MergedOn: nowIso,
});

export const primaryStep2 = (existing: string | null | undefined, sourceCaseId: string) => ({
  IsMergedPrimary: true, MergedSourceCaseIDs: mergedSourceList(existing, sourceCaseId),
});

/** Step 3: each optional column is written on its own, so a missing column can never fail the merge. */
export const optionalWrites = (primaryCaseId: string): { on: "source" | "primary"; fields: Record<string, unknown> }[] => [
  { on: "source", fields: { MergeFlag: "Source" } },
  { on: "source", fields: { PrimaryCaseLookup: primaryCaseId } },
  { on: "source", fields: { ClosedReason: `Merged into ${primaryCaseId}` } },
  { on: "primary", fields: { MergeFlag: "Primary" } },
];

/** Puts the source back when step 2 failed after step 1 worked. */
export const revertStep1 = () => ({ IsMergedSource: false, MergedIntoCaseID: "", MergedOn: null });

/** The history text for both cases. Field labels are the ones the application shows. */
export function historyTexts(primaryCaseId: string, sourceCaseId: string, score: number, reason: string) {
  const why = `Auto-merge, score ${score}. ${reason}`.slice(0, 600);
  return {
    source: { fields: "IsMergedSource, MergedIntoCaseID", changes: `Merged into: ${primaryCaseId}; Merged away: yes. ${why}` },
    primary: { fields: "IsMergedPrimary, MergedSourceCaseIDs", changes: `Merged cases: ${sourceCaseId} added; Primary of a merge: yes. ${why}` },
  };
}
