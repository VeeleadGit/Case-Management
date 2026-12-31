import { describe, expect, it } from "vitest";
import { isAllowedEmail, isExternalSender, sanitizeFileName, uniqueFileNames } from "../src/lib/mail.js";

describe("isAllowedEmail", () => {
  it("accepts a well-formed address in an allowed domain", () => {
    expect(isAllowedEmail("hr@contoso.com", ["contoso.com"])).toBe(true);
  });
  it("rejects other domains, bad formats and overlong addresses", () => {
    expect(isAllowedEmail("hr@evil.com", ["contoso.com"])).toBe(false);
    expect(isAllowedEmail("not-an-email", ["contoso.com"])).toBe(false);
    expect(isAllowedEmail(`${"a".repeat(90)}@contoso.com`, ["contoso.com"])).toBe(false);
    expect(isAllowedEmail("a b@contoso.com", ["contoso.com"])).toBe(false);
  });
});

describe("isExternalSender", () => {
  const internal = ["contoso.com", "contoso.com"];
  it("treats other domains as external", () => {
    expect(isExternalSender("someone@gmail.com", internal)).toBe(true);
  });
  it("treats company domains as internal, ignoring case", () => {
    expect(isExternalSender("Boss@Contoso.com", internal)).toBe(false);
  });
  it("does not save mail with a missing or malformed sender", () => {
    expect(isExternalSender(undefined, internal)).toBe(false);
    expect(isExternalSender("garbage", internal)).toBe(false);
  });
});

describe("sanitizeFileName", () => {
  it("replaces characters SharePoint does not allow", () => {
    expect(sanitizeFileName('re:port*"2026"?.pdf')).toBe("re_port__2026__.pdf");
    expect(sanitizeFileName("a/b\\c#d%e.txt")).toBe("a_b_c_d_e.txt");
  });
  it("never returns an empty or dots-only name", () => {
    expect(sanitizeFileName("")).toBe("file");
    expect(sanitizeFileName("...")).toBe("file");
  });
  it("shortens long names but keeps the extension", () => {
    const result = sanitizeFileName(`${"x".repeat(300)}.pdf`);
    expect(result.length).toBeLessThanOrEqual(120);
    expect(result.endsWith(".pdf")).toBe(true);
  });
});

describe("uniqueFileNames", () => {
  it("adds a number to repeated names, deterministically", () => {
    const names = ["a.pdf", "A.pdf", "b.txt", "a.pdf"];
    expect(uniqueFileNames(names)).toEqual(["a.pdf", "A (2).pdf", "b.txt", "a (3).pdf"]);
    expect(uniqueFileNames(names)).toEqual(uniqueFileNames(names));
  });
});
