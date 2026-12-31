import { describe, expect, it } from "vitest";
import {
  attachmentNames, choosePrimary, decide, needsJudging, extractReferences, historyTexts, mergedSourceList, normalizeSubject, optionalWrites,
  ownWords, pairRejection, parseIgnoreList, parseMode, primaryStep2, redirectTarget, referencesConflict, revertStep1, ruleScore,
  similarity, sourceStep1, type CaseInfo,
} from "../src/lib/mergeLogic.js";

const day = 86_400_000;
const T0 = Date.parse("2026-12-20T10:00:00Z");
const mk = (id: number, over: Partial<CaseInfo> = {}): CaseInfo => ({
  id, caseId: `CS-${id}`, requester: "a@x.com", status: "New", spam: false, deleted: false, isSource: false, isPrimary: false,
  mergedInto: "", conversationId: `conv-${id}`, createdMs: T0 + id * 1000, ...over,
});
const ignore = parseIgnoreList("");

describe("settings", () => {
  it("a missing row means Suggest; Off, Suggest and Auto are read; anything else means Off", () => {
    expect(parseMode(undefined)).toBe("Suggest");
    expect(parseMode("")).toBe("Suggest");
    expect(parseMode(" auto ")).toBe("Auto");
    expect(parseMode("Off")).toBe("Off");
    expect(parseMode("sugest")).toBe("Off");
  });
  it("the ignore list keeps the defaults and adds the owner's entries", () => {
    expect(parseIgnoreList("Billing-Bot, x")).toEqual(expect.arrayContaining(["no-reply", "noreply", "mailer-daemon", "postmaster", "billing-bot", "x"]));
  });
});

describe("fixed rules (test 5, 6)", () => {
  it("same sender, both open, different conversation, inside the window: may be compared", () => {
    expect(pairRejection(mk(1), mk(2), ignore, 7)).toBeNull();
  });
  it("is case and space insensitive on the sender", () => {
    expect(pairRejection(mk(1, { requester: " A@X.com " }), mk(2), ignore, 7)).toBeNull();
  });
  it("different senders, empty sender and ignored senders are never compared", () => {
    expect(pairRejection(mk(1), mk(2, { requester: "b@x.com" }), ignore, 7)).toBe("different-sender");
    expect(pairRejection(mk(1, { requester: "" }), mk(2, { requester: "" }), ignore, 7)).toBe("no-requester");
    expect(pairRejection(mk(1, { requester: "no-reply@x.com" }), mk(2, { requester: "no-reply@x.com" }), ignore, 7)).toBe("ignored-sender");
    expect(pairRejection(mk(1, { requester: "Mailer-Daemon@x.com" }), mk(2, { requester: "mailer-daemon@x.com" }), ignore, 7)).toBe("ignored-sender");
  });
  it("closed, resolved, cancelled, merged-closed, spam, deleted or merged-away cases are not compared", () => {
    for (const status of ["Resolved", "Closed", "Cancelled", "Merged-Closed"]) {
      expect(pairRejection(mk(1, { status }), mk(2), ignore, 7)).toBe("not-open");
    }
    expect(pairRejection(mk(1, { spam: true }), mk(2), ignore, 7)).toBe("not-open");
    expect(pairRejection(mk(1), mk(2, { deleted: true }), ignore, 7)).toBe("not-open");
    expect(pairRejection(mk(1, { isSource: true }), mk(2), ignore, 7)).toBe("already-merged-away");
  });
  it("a case that is already a primary may receive more", () => {
    expect(pairRejection(mk(1, { isPrimary: true }), mk(2), ignore, 7)).toBeNull();
  });
  it("the same conversation and cases far apart are not compared", () => {
    expect(pairRejection(mk(1, { conversationId: "c" }), mk(2, { conversationId: "c" }), ignore, 7)).toBe("same-conversation");
    expect(pairRejection(mk(1), mk(2, { createdMs: T0 + 8 * day }), ignore, 7)).toBe("outside-window");
    expect(pairRejection(mk(1), mk(2, { createdMs: T0 + 6 * day }), ignore, 7)).toBeNull();
  });
});

describe("references (test 5)", () => {
  it("finds order, invoice and ticket numbers", () => {
    const refs = extractReferences("Please check Invoice No. INV-2044 and order #55812. Ticket: T-9981");
    expect(refs.get("invoice")).toEqual(new Set(["INV2044"]));
    expect(refs.get("order")).toEqual(new Set(["55812"]));
    expect(refs.get("ticket")).toEqual(new Set(["T9981"]));
  });
  it("two different invoice numbers conflict; the same number or a different kind does not", () => {
    expect(referencesConflict(extractReferences("invoice 1001"), extractReferences("invoice 2002"))).toBe(true);
    expect(referencesConflict(extractReferences("invoice 1001"), extractReferences("Invoice number 1001 again"))).toBe(false);
    expect(referencesConflict(extractReferences("invoice 1001"), extractReferences("order 2002"))).toBe(false);
    expect(referencesConflict(extractReferences("no numbers"), extractReferences("invoice 2002"))).toBe(false);
  });
});

describe("text similarity (test 1, 5)", () => {
  it("subjects ignore Re:/Fwd: and reference numbers", () => {
    expect(normalizeSubject("Re: RE: Fwd: Login problem INV-20441")).toBe("login problem");
  });
  it("own words stop at quoted mail and footers", () => {
    expect(ownWords("I cannot log in.\nPlease help.\nOn Mon, 5 Jan 2026, Bob wrote:\n> old text")).toBe("I cannot log in.\nPlease help.");
    expect(ownWords("Hello\n> quoted")).toBe("Hello");
  });
  it("the same wording scores high and different problems score low", () => {
    const login = { subject: "Cannot log in", firstMail: "I cannot log in to the portal since this morning. The password reset does not work.", attachments: [] };
    const login2 = { subject: "Re: Cannot log in", firstMail: "I cannot log in to the portal since this morning, the password reset does not work.", attachments: [] };
    const address = { subject: "Change of delivery address", firstMail: "Please change my delivery address to 12 Park Road before the next shipment.", attachments: [] };
    expect(ruleScore(login, login2).score).toBeGreaterThanOrEqual(85);
    expect(ruleScore(login, address).score).toBeLessThan(30);
    expect(ruleScore(login, login2).reason).toMatch(/^Same sender, subject \d+ percent alike, wording \d+ percent alike/);
  });
  it("empty texts never count as alike", () => {
    expect(similarity("", "")).toBe(0);
  });
  it("same attachments add ten points and are compared without the intake timestamp", () => {
    expect(attachmentNames("Report_20261220100000123.pdf | https://x\nb.txt | https://y")).toEqual(["b.txt", "report.pdf"]);
    const a = { subject: "x y", firstMail: "alpha beta", attachments: ["report.pdf"] };
    expect(ruleScore(a, { ...a }).sameAttachments).toBe(true);
  });
});

describe("decision (test 7)", () => {
  it("Auto merges only with a rule score of 60+ and an AI score of 90+", () => {
    expect(decide("Auto", 75, 95)).toBe("merge");
    expect(decide("Auto", 59, 99)).toBe("none");
    expect(decide("Auto", 80, 89)).toBe("suggest");
    expect(decide("Auto", 80, 69)).toBe("none");
  });
  it("Suggest never merges and suggests from 70; Off and a missing AI score do nothing", () => {
    expect(decide("Suggest", 80, 99)).toBe("suggest");
    expect(decide("Suggest", 80, 70)).toBe("suggest");
    expect(decide("Suggest", 80, 69)).toBe("none");
    expect(decide("Off", 99, 99)).toBe("none");
    expect(decide("Auto", 99, null)).toBe("none");
  });
});

describe("primary choice (test 8)", () => {
  it("the older case stays; a case that is already a primary stays", () => {
    expect(choosePrimary(mk(2), mk(1)).primary.id).toBe(1);
    expect(choosePrimary(mk(1), mk(2, { isPrimary: true })).primary.id).toBe(2);
    expect(choosePrimary(mk(1, { isPrimary: true }), mk(2, { isPrimary: true })).primary.id).toBe(1);
  });
  it("a twin that was merged away stands for its primary; never itself, never a chain", () => {
    const p = mk(1);
    const s = mk(2, { isSource: true, mergedInto: p.caseId });
    const self = mk(3);
    const map = new Map([[p.caseId, p], [s.caseId, s], [self.caseId, self]]);
    expect(redirectTarget(s, self, map)?.id).toBe(1);
    expect(redirectTarget(p, self, map)?.id).toBe(1);
    expect(redirectTarget(self, self, map)).toBeNull();
    const loop = mk(4, { isSource: true, mergedInto: self.caseId });
    expect(redirectTarget(loop, self, new Map([[self.caseId, self]]))).toBeNull();
    const chain = mk(5, { isSource: true, mergedInto: s.caseId });
    expect(redirectTarget(chain, self, map)).toBeNull();
  });
});

describe("what a merge writes (test 1, 2, 3, 4, 10)", () => {
  it("step 1 marks the source with the primary's CaseID and the time", () => {
    expect(sourceStep1("CS-1", "2026-12-28T10:00:00.000Z")).toEqual({ IsMergedSource: true, MergedIntoCaseID: "CS-1", MergedOn: "2026-12-28T10:00:00.000Z" });
  });
  it("step 2 adds to the list, keeps the order and never duplicates", () => {
    expect(mergedSourceList("", "B")).toBe('["B"]');
    expect(mergedSourceList('["A"]', "B")).toBe('["A","B"]');
    expect(mergedSourceList('["A","B"]', "B")).toBe('["A","B"]');
    expect(primaryStep2('["A"]', "B")).toEqual({ IsMergedPrimary: true, MergedSourceCaseIDs: '["A","B"]' });
  });
  it("plain text that is not JSON counts as one case id", () => {
    expect(mergedSourceList("A", "B")).toBe('["A","B"]');
    expect(mergedSourceList("{bad", "B")).toBe('["{bad","B"]');
    expect(mergedSourceList('{"a":1}', "B")).toBe(JSON.stringify(['{"a":1}', "B"]));
  });
  it("the optional columns are separate writes, source first, and the primary's flag last", () => {
    const w = optionalWrites("CS-1");
    expect(w.map((x) => [x.on, Object.keys(x.fields)[0]])).toEqual([["source", "MergeFlag"], ["source", "PrimaryCaseLookup"], ["source", "ClosedReason"], ["primary", "MergeFlag"]]);
    expect(w[2]?.fields).toEqual({ ClosedReason: "Merged into CS-1" });
    expect(w.every((x) => Object.keys(x.fields).length === 1)).toBe(true);
  });
  it("the revert clears exactly what step 1 set", () => {
    expect(Object.keys(revertStep1()).sort()).toEqual(Object.keys(sourceStep1("x", "y")).sort());
  });
  it("history texts use the application's labels and carry the score and reason", () => {
    const h = historyTexts("CS-1", "CS-2", 93, "Same sender");
    expect(h.source.changes).toContain("Merged into: CS-1");
    expect(h.primary.changes).toContain("Merged cases: CS-2");
    expect(h.source.changes).toContain("score 93");
  });
});

describe("when a case is judged again", () => {
  const checked = { checkedMs: 1_000_000, modifiedMs: 1_000_500, hasSuggestion: false };
  it("a new case, or one changed after its last check, is judged", () => {
    expect(needsJudging({ ...checked, checkedMs: null }, "Suggest")).toBe(true);
    expect(needsJudging({ ...checked, modifiedMs: 1_200_000 }, "Suggest")).toBe(true);
  });
  it("a case checked and unchanged is left alone", () => {
    expect(needsJudging(checked, "Suggest")).toBe(false);
    expect(needsJudging(checked, "Auto")).toBe(false);
  });
  it("in Auto a case that is only waiting with a suggestion is judged again; in Suggest it is not", () => {
    expect(needsJudging({ ...checked, hasSuggestion: true }, "Auto")).toBe(true);
    expect(needsJudging({ ...checked, hasSuggestion: true }, "Suggest")).toBe(false);
  });
});
