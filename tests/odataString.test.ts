import { describe, expect, it } from "vitest";
import { odataString } from "../src/lib/graph.js";

describe("odataString", () => {
  it("doubles quotes and percent-encodes them", () => {
    expect(odataString("a'b")).toBe("a%27%27b");
  });

  it("encodes characters that could change the query", () => {
    const out = odataString("x' &$top=1 #y%");
    expect(out).not.toMatch(/[&#' $]/);
    expect(decodeURIComponent(out)).toBe("x'' &$top=1 #y%");
  });
});
