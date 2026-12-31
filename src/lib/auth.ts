import { createHmac, timingSafeEqual } from "node:crypto";
import { createRemoteJWKSet, jwtVerify, type JWTPayload } from "jose";
import type { AppConfig } from "./config.js";

export interface AuthenticatedCaller {
  oid: string;
  upn?: string;
  /** True when the caller is in the managers group or role (not only the case agents group). */
  isManager: boolean;
  roles: string[];
  groups: string[];
}

export class AuthError extends Error {
  constructor(
    readonly status: 401 | 403,
    message: string
  ) {
    super(message);
    this.name = "AuthError";
  }
}

// ---- Graph webhook clientState: "<mailbox>|<hmac>" ------------------------------------------

const CLIENT_STATE_MAX = 128;

function sign(mailbox: string, secret: string): string {
  return createHmac("sha256", secret).update(mailbox).digest("hex").slice(0, 32);
}

export function makeClientState(mailbox: string, secret: string): string {
  const normalized = mailbox.toLowerCase();
  const state = `${normalized}|${sign(normalized, secret)}`;
  if (state.length > CLIENT_STATE_MAX) {
    throw new Error("Mailbox address is too long for a subscription clientState");
  }
  return state;
}

/** Returns the mailbox when the clientState is genuine, otherwise null (constant-time compare). */
export function parseClientState(clientState: string | undefined, secret: string): string | null {
  if (!clientState || clientState.length > CLIENT_STATE_MAX) {
    return null;
  }
  const split = clientState.lastIndexOf("|");
  if (split < 1) {
    return null;
  }
  const mailbox = clientState.slice(0, split);
  const given = Buffer.from(clientState.slice(split + 1));
  const expected = Buffer.from(sign(mailbox, secret));
  if (given.length !== expected.length || !timingSafeEqual(given, expected)) {
    return null;
  }
  return mailbox;
}

// ---- Entra ID token check for ManageMailbox -------------------------------------------------

type KeyInput = Parameters<typeof jwtVerify>[1];

let remoteKeys: KeyInput | undefined;

function entraKeys(tenantId: string): KeyInput {
  remoteKeys ??= createRemoteJWKSet(
    new URL(`https://login.microsoftonline.com/${tenantId}/discovery/v2.0/keys`)
  );
  return remoteKeys;
}

function asStringArray(value: unknown): string[] {
  return Array.isArray(value) ? value.filter((v): v is string => typeof v === "string") : [];
}

/**
 * Validates the caller's bearer token: signature, expiry, issuer, audience, tenant, the
 * `access_as_user` scope, and membership of the allowed group or role. Throws AuthError.
 * `keys` lets tests inject a key; production uses the tenant's published signing keys.
 */
export async function verifyCaller(
  authorizationHeader: string | null | undefined,
  cfg: Pick<AppConfig, "TENANT_ID" | "API_AUDIENCE" | "ALLOWED_CALLER_GROUP" | "ALLOWED_CALLER_ROLE"> &
    Partial<Pick<AppConfig, "ALLOWED_AGENT_GROUP">>,
  keys?: KeyInput,
  /** True for agent endpoints: members of the case agents group are let in as well as the managers. */
  allowAgents = false
): Promise<AuthenticatedCaller> {
  const match = /^Bearer\s+(\S+)$/i.exec(authorizationHeader ?? "");
  if (!match?.[1]) {
    throw new AuthError(401, "Missing bearer token");
  }

  let payload: JWTPayload;
  try {
    const result = await jwtVerify(match[1], keys ?? entraKeys(cfg.TENANT_ID), {
      issuer: [
        `https://login.microsoftonline.com/${cfg.TENANT_ID}/v2.0`,
        `https://sts.windows.net/${cfg.TENANT_ID}/`,
      ],
      // Version 2 tokens carry the bare client ID as audience, version 1 tokens the "api://<client id>" URI.
      audience: [cfg.API_AUDIENCE, cfg.API_AUDIENCE.replace(/^api:\/\//, "")],
    });
    payload = result.payload;
  } catch {
    throw new AuthError(401, "Invalid or expired token");
  }

  if (payload["tid"] !== cfg.TENANT_ID) {
    throw new AuthError(401, "Token is from another tenant");
  }
  const scopes = typeof payload["scp"] === "string" ? payload["scp"].split(" ") : [];
  if (!scopes.includes("access_as_user")) {
    throw new AuthError(403, "Missing required scope");
  }

  const roles = asStringArray(payload["roles"]);
  const groups = asStringArray(payload["groups"]);
  const isManager =
    (cfg.ALLOWED_CALLER_GROUP !== undefined && groups.includes(cfg.ALLOWED_CALLER_GROUP)) ||
    (cfg.ALLOWED_CALLER_ROLE !== undefined && roles.includes(cfg.ALLOWED_CALLER_ROLE));
  const allowed =
    isManager ||
    (allowAgents && Boolean(cfg.ALLOWED_AGENT_GROUP) && groups.includes(cfg.ALLOWED_AGENT_GROUP as string));
  if (!allowed) {
    throw new AuthError(403, "Caller is not allowed to manage mailboxes");
  }

  const oid = typeof payload["oid"] === "string" ? payload["oid"] : "";
  if (!oid) {
    throw new AuthError(401, "Token has no object id");
  }
  const upnClaim = payload["preferred_username"] ?? payload["upn"];
  const upn = typeof upnClaim === "string" ? upnClaim : undefined;
  return { oid, upn, isManager, roles, groups };
}

// ---- Simple per-instance rate limit ---------------------------------------------------------

const hits = new Map<string, number[]>();

/** True when this key already used up its calls in the window. Per Function instance only. */
export function isRateLimited(key: string, limit = 20, windowMs = 60_000, now = Date.now()): boolean {
  const recent = (hits.get(key) ?? []).filter((t) => now - t < windowMs);
  if (recent.length >= limit) {
    hits.set(key, recent);
    return true;
  }
  recent.push(now);
  hits.set(key, recent);
  return false;
}

export function resetRateLimits(): void {
  hits.clear();
}
