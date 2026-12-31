import { generateKeyPair, SignJWT } from "jose";
import { beforeEach, describe, expect, it } from "vitest";
import {
  AuthError,
  isRateLimited,
  makeClientState,
  parseClientState,
  resetRateLimits,
  verifyCaller,
} from "../src/lib/auth.js";

const SECRET = "s".repeat(40);

describe("clientState", () => {
  it("round-trips the mailbox", () => {
    const state = makeClientState("HR@contoso.com", SECRET);
    expect(parseClientState(state, SECRET)).toBe("hr@contoso.com");
  });
  it("rejects a wrong secret, a tampered mailbox and junk", () => {
    const state = makeClientState("hr@contoso.com", SECRET);
    expect(parseClientState(state, "x".repeat(40))).toBeNull();
    expect(parseClientState(state.replace("hr@", "it@"), SECRET)).toBeNull();
    expect(parseClientState("no-separator", SECRET)).toBeNull();
    expect(parseClientState(undefined, SECRET)).toBeNull();
    expect(parseClientState("a".repeat(200), SECRET)).toBeNull();
  });
});

describe("verifyCaller", () => {
  const tenant = "11111111-1111-4111-8111-111111111111";
  const group = "11111111-1111-4111-8111-111111111111";
  const cfg = { TENANT_ID: tenant, API_AUDIENCE: "api://case-mail-auto", ALLOWED_CALLER_GROUP: group, ALLOWED_CALLER_ROLE: undefined };

  async function makeToken(overrides: Record<string, unknown> = {}, opts: { aud?: string; exp?: string } = {}) {
    const { publicKey, privateKey } = await generateKeyPair("RS256");
    const claims = { tid: tenant, oid: "user-1", scp: "access_as_user", groups: [group], ...overrides };
    const token = await new SignJWT(claims)
      .setProtectedHeader({ alg: "RS256" })
      .setIssuer(`https://login.microsoftonline.com/${tenant}/v2.0`)
      .setAudience(opts.aud ?? cfg.API_AUDIENCE)
      .setExpirationTime(opts.exp ?? "5m")
      .sign(privateKey);
    return { token, publicKey };
  }

  it("accepts a valid token from an allowed group member", async () => {
    const { token, publicKey } = await makeToken();
    const caller = await verifyCaller(`Bearer ${token}`, cfg, publicKey);
    expect(caller.oid).toBe("user-1");
  });

  it("accepts the bare client ID as audience (what version 2 tokens carry)", async () => {
    const guid = "22222222-2222-2222-2222-222222222222";
    const { token, publicKey } = await makeToken({}, { aud: guid });
    const caller = await verifyCaller(`Bearer ${token}`, { ...cfg, API_AUDIENCE: `api://${guid}` }, publicKey);
    expect(caller.oid).toBe("user-1");
  });

  it("rejects a missing header with 401", async () => {
    await expect(verifyCaller(undefined, cfg)).rejects.toMatchObject({ status: 401 });
  });

  it("rejects the wrong audience, an expired token and a foreign key with 401", async () => {
    const wrongAud = await makeToken({}, { aud: "api://other" });
    await expect(verifyCaller(`Bearer ${wrongAud.token}`, cfg, wrongAud.publicKey)).rejects.toBeInstanceOf(AuthError);

    const expired = await makeToken({}, { exp: "-1m" });
    await expect(verifyCaller(`Bearer ${expired.token}`, cfg, expired.publicKey)).rejects.toMatchObject({ status: 401 });

    const real = await makeToken();
    const other = await makeToken();
    await expect(verifyCaller(`Bearer ${real.token}`, cfg, other.publicKey)).rejects.toMatchObject({ status: 401 });
  });

  it("rejects another tenant with 401", async () => {
    const { token, publicKey } = await makeToken({ tid: "22222222-2222-2222-2222-222222222222" });
    await expect(verifyCaller(`Bearer ${token}`, cfg, publicKey)).rejects.toMatchObject({ status: 401 });
  });

  it("rejects a missing scope or a caller outside the allowed group with 403", async () => {
    const noScope = await makeToken({ scp: "something_else" });
    await expect(verifyCaller(`Bearer ${noScope.token}`, cfg, noScope.publicKey)).rejects.toMatchObject({ status: 403 });

    const noGroup = await makeToken({ groups: ["33333333-3333-3333-3333-333333333333"] });
    await expect(verifyCaller(`Bearer ${noGroup.token}`, cfg, noGroup.publicKey)).rejects.toMatchObject({ status: 403 });
  });

  it("lets a case agent in only on agent endpoints", async () => {
    const agents = "44444444-4444-4444-4444-444444444444";
    const { token, publicKey } = await makeToken({ groups: [agents] });
    const withAgents = { ...cfg, ALLOWED_AGENT_GROUP: agents };
    await expect(verifyCaller(`Bearer ${token}`, withAgents, publicKey)).rejects.toMatchObject({ status: 403 });
    await expect(verifyCaller(`Bearer ${token}`, withAgents, publicKey, true)).resolves.toMatchObject({ oid: "user-1" });
    await expect(verifyCaller(`Bearer ${token}`, cfg, publicKey, true)).rejects.toMatchObject({ status: 403 });
  });

  it("accepts the allowed role when no group matches", async () => {
    const { token, publicKey } = await makeToken({ groups: [], roles: ["MailAdmin"] });
    const caller = await verifyCaller(`Bearer ${token}`, { ...cfg, ALLOWED_CALLER_ROLE: "MailAdmin" }, publicKey);
    expect(caller.roles).toContain("MailAdmin");
  });
});

describe("isRateLimited", () => {
  beforeEach(() => resetRateLimits());
  it("blocks after the limit and frees up after the window", () => {
    const t0 = 1_000_000;
    for (let i = 0; i < 3; i += 1) {
      expect(isRateLimited("u", 3, 60_000, t0 + i)).toBe(false);
    }
    expect(isRateLimited("u", 3, 60_000, t0 + 10)).toBe(true);
    expect(isRateLimited("other", 3, 60_000, t0 + 10)).toBe(false);
    expect(isRateLimited("u", 3, 60_000, t0 + 61_000)).toBe(false);
  });
});
