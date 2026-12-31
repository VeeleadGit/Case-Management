import { describe, expect, it } from "vitest";
import { makeClientState } from "../src/lib/auth.js";
import { processNotifications } from "../src/lib/webhook.js";

const SECRET = "w".repeat(40);
const good = makeClientState("hr@contoso.com", SECRET);

describe("processNotifications", () => {
  it("queues one message per genuine new-mail notification", () => {
    const outcome = processNotifications(
      {
        value: [
          { subscriptionId: "s1", clientState: good, changeType: "created", resourceData: { id: "m1" } },
          { subscriptionId: "s1", clientState: good, changeType: "created", resourceData: { id: "m2" } },
        ],
      },
      SECRET
    );
    expect(outcome).toEqual({
      ok: true,
      rejected: 0,
      messages: [
        { kind: "message", mailbox: "hr@contoso.com", messageId: "m1", subscriptionId: "s1" },
        { kind: "message", mailbox: "hr@contoso.com", messageId: "m2", subscriptionId: "s1" },
      ],
    });
  });

  it("marks messages from the Sent Items subscription, and does not catch up on a missed sent notification", () => {
    const outcome = processNotifications(
      {
        value: [
          { subscriptionId: "s2", clientState: good, changeType: "created", resourceData: { id: "m9" } },
          { subscriptionId: "s2", clientState: good, lifecycleEvent: "missed" },
        ],
      },
      SECRET,
      "sent"
    );
    expect(outcome).toEqual({
      ok: true,
      rejected: 0,
      messages: [{ kind: "message", mailbox: "hr@contoso.com", messageId: "m9", subscriptionId: "s2", folder: "sent" }],
    });
  });

  it("ignores notifications with a wrong clientState and counts them", () => {
    const outcome = processNotifications(
      { value: [{ subscriptionId: "s1", clientState: "forged|abc", changeType: "created", resourceData: { id: "m1" } }] },
      SECRET
    );
    expect(outcome).toEqual({ ok: true, messages: [], rejected: 1 });
  });

  it("maps lifecycle events to catch-up and renew work", () => {
    const outcome = processNotifications(
      {
        value: [
          { subscriptionId: "s1", clientState: good, lifecycleEvent: "missed" },
          { subscriptionId: "s1", clientState: good, lifecycleEvent: "reauthorizationRequired" },
          { subscriptionId: "s1", clientState: good, lifecycleEvent: "somethingNew" },
        ],
      },
      SECRET
    );
    expect(outcome).toMatchObject({
      ok: true,
      messages: [
        { kind: "catchup", mailbox: "hr@contoso.com" },
        { kind: "renew", mailbox: "hr@contoso.com" },
      ],
    });
  });

  it("reports malformed bodies", () => {
    expect(processNotifications("nope", SECRET)).toEqual({ ok: false, reason: "malformed" });
    expect(processNotifications({ value: "x" }, SECRET)).toEqual({ ok: false, reason: "malformed" });
    expect(processNotifications({}, SECRET)).toEqual({ ok: false, reason: "malformed" });
  });
});
