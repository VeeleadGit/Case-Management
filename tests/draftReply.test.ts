import { describe, expect, it } from "vitest";
import { buildDraftPrompt, draftToHtml, parseDraft } from "../src/lib/draftReply.js";

describe("draftToHtml", () => {
  it("makes paragraphs and line breaks", () => {
    expect(draftToHtml("Hello Asha,\n\nWe got your mail.\nKind regards,")).toBe("<p>Hello Asha,</p><p>We got your mail.<br>Kind regards,</p>");
  });
  it("escapes markup so a draft can never carry HTML or script", () => {
    expect(draftToHtml('<script>alert(1)</script> & "x"')).toBe("<p>&lt;script&gt;alert(1)&lt;/script&gt; &amp; &quot;x&quot;</p>");
  });
  it("returns nothing for empty or control-character-only text", () => {
    expect(draftToHtml("  \u0000 \n")).toBe("");
  });
  it("cuts a very long draft", () => {
    expect(draftToHtml("a".repeat(10_000)).length).toBeLessThan(6_100);
  });
});

describe("parseDraft", () => {
  it("keeps a draft when a reply is needed", () => {
    expect(parseDraft('{"needs_reply":true,"draft":"Hi,\\n\\nThanks."}')).toEqual({ needsReply: true, html: "<p>Hi,</p><p>Thanks.</p>" });
  });
  it("writes nothing when no reply is needed, even if the model sent text", () => {
    expect(parseDraft('{"needs_reply":false,"draft":"Hi"}')).toEqual({ needsReply: false, html: "" });
  });
  it("writes nothing for an empty draft or a broken answer", () => {
    expect(parseDraft('{"needs_reply":true,"draft":"  "}').needsReply).toBe(false);
    expect(parseDraft("not json").needsReply).toBe(false);
    expect(parseDraft('{"needs_reply":true}').needsReply).toBe(false);
  });
});

describe("buildDraftPrompt", () => {
  const base = { subject: "Leave", sender: "A <a@x.com>", body: "Need leave", files: [] };
  it("puts earlier mails first and the latest mail after", () => {
    const text = buildDraftPrompt({ ...base, earlier: [{ from: "customer", text: "first" }, { from: "agent", text: "second" }] })[0]?.text ?? "";
    expect(text.indexOf("[customer]")).toBeLessThan(text.indexOf("[agent]"));
    expect(text.indexOf("[agent]")).toBeLessThan(text.indexOf("LATEST MAIL"));
  });
  it("lists unread attachments and sends images as separate parts", () => {
    const parts = buildDraftPrompt({
      ...base, earlier: [],
      files: [{ kind: "skipped", name: "a.mp3", reason: "mp3 files are not read" }, { kind: "image", name: "p.png", dataUrl: "data:image/png;base64,AA" }],
    });
    expect(parts[0]?.text).toContain("ATTACHMENT a.mp3: not read");
    expect(parts).toHaveLength(2);
    expect(parts[1]?.type).toBe("image_url");
  });
  it("adds the agent's change request only when one is given", () => {
    expect(buildDraftPrompt({ ...base, earlier: [] })[0]?.text).not.toContain("THE AGENT ASKS");
    expect(buildDraftPrompt({ ...base, earlier: [], instruction: "shorter" })[0]?.text).toContain("THE AGENT ASKS");
  });
});
