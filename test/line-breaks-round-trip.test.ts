import { describe, expect, it } from "vitest";
import { BREAK_GLYPH, readBreaks, showBreaks } from "../src/taskpane/line-breaks";

const WJ = "⁠";

describe("the break stand-in round-trips every string", () => {
  it("a label that contains the glyph itself is not turned into a newline", () => {
    expect(readBreaks(showBreaks("Press ↵ to confirm"))).toBe("Press ↵ to confirm");
  });
  it("a real break still shows as the glyph and reads back as a newline", () => {
    expect(showBreaks("Revenue\n(EURm)")).toBe(`Revenue${BREAK_GLYPH}(EURm)`);
    expect(readBreaks(`Revenue${BREAK_GLYPH}(EURm)`)).toBe("Revenue\n(EURm)");
  });
  it("text without the glyph is shown unchanged", () => {
    expect(showBreaks("plain, 1.5 kg")).toBe("plain, 1.5 kg");
  });
  it("every combination of break, glyph, escape and letters comes back unchanged", () => {
    const parts = ["\n", "\r\n", "↵", WJ, "a", "‍", " "];
    const seen: string[] = [];
    const walk = (s: string, depth: number) => {
      seen.push(s);
      if (depth === 0) return;
      for (const p of parts) walk(s + p, depth - 1);
    };
    walk("", 5);
    for (const s of seen) expect(readBreaks(showBreaks(s)), JSON.stringify(s)).toBe(s.replace(/\r\n/g, "\n"));
  });
});
