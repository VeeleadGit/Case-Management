// Pure helpers for addresses and file names (no I/O, easy to unit test).

const EMAIL_PATTERN = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

export function emailDomain(address: string): string {
  const at = address.lastIndexOf("@");
  return at < 0 ? "" : address.slice(at + 1).toLowerCase();
}

/** True when the address is well formed (max 90 chars, so clientState stays under 128) and in an allowed domain. */
export function isAllowedEmail(email: string, allowedDomains: string[]): boolean {
  if (email.length > 90 || !EMAIL_PATTERN.test(email)) {
    return false;
  }
  return allowedDomains.includes(emailDomain(email));
}

/** Only senders outside the company domains are saved. An unknown sender is not saved. */
export function isExternalSender(address: string | undefined, internalDomains: string[]): boolean {
  if (!address || !EMAIL_PATTERN.test(address)) {
    return false;
  }
  return !internalDomains.includes(emailDomain(address));
}

// Control characters are deliberately matched: they are not allowed in SharePoint file names.
// eslint-disable-next-line no-control-regex
const FORBIDDEN_FILE_CHARS =/[\u0000-\u001f"*:<>?/\\|#%~]/g;
const MAX_FILE_NAME = 120;

/** Makes a file name safe for SharePoint: no forbidden characters, no trailing dots/spaces, bounded length. */
export function sanitizeFileName(name: string): string {
  let clean = name.replace(FORBIDDEN_FILE_CHARS, "_").trim().replace(/[. ]+$/, "");
  if (clean.length === 0 || /^\.+$/.test(clean)) {
    clean = "file";
  }
  if (clean.length > MAX_FILE_NAME) {
    const dot = clean.lastIndexOf(".");
    const ext = dot > 0 && clean.length - dot <= 10 ? clean.slice(dot) : "";
    clean = clean.slice(0, MAX_FILE_NAME - ext.length) + ext;
  }
  return clean;
}

/**
 * Sanitizes all names and makes them unique in a deterministic way ("a.pdf", "a (2).pdf"),
 * so re-running the same message produces the same names and uploads replace instead of duplicate.
 */
export function uniqueFileNames(names: string[]): string[] {
  const used = new Set<string>();
  return names.map((original) => {
    const base = sanitizeFileName(original);
    let candidate = base;
    let n = 2;
    while (used.has(candidate.toLowerCase())) {
      const dot = base.lastIndexOf(".");
      const stem = dot > 0 ? base.slice(0, dot) : base;
      const ext = dot > 0 ? base.slice(dot) : "";
      candidate = `${stem} (${n})${ext}`;
      n += 1;
    }
    used.add(candidate.toLowerCase());
    return candidate;
  });
}
