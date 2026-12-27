import { describe, expect, it } from "vitest";
import { alphaOf as coreAlpha } from "../src/core/color";
import { alphaOf, hex, hexOr } from "../skill/scripts/pptx-paint.mjs";

/** The skill's deck read a 4- or 8-digit hex without its # as a colour with an alpha; the preview and the add-in read it as a typo. */
describe("a hex without its #", () => {
  it("is a colour with 3 or 6 digits", () => {
    expect(hex("abc")).toBe("aabbcc");
    expect(hex("4682b4")).toBe("4682b4");
  });

  it.each(["abcd", "aabbcc80"])("is unreadable and opaque with 4 or 8 digits (%s)", (c) => {
    expect(hexOr(c, "ffffff")).toBe("ffffff");
    expect(hex(c)).toBe("000000");
    expect(alphaOf(c)).toBe(1);
    expect(coreAlpha(c)).toBe(1);
  });

  it.each(["#abcd", "#aabbcc80"])("keeps its colour and alpha with the # (%s)", (c) => {
    expect(hex(c)).toBe("aabbcc");
    expect(alphaOf(c)).toBeCloseTo(coreAlpha(c), 5);
    expect(alphaOf(c)).toBeLessThan(1);
  });

  it.each(["12#3456", "a#bc", "##abc"])("is unreadable with a # anywhere but at its start (%s)", (c) => {
    expect(hexOr(c, "ffffff")).toBe("ffffff");
  });
});
