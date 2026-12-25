import { describe, expect, it } from "vitest";
import { checkStyleFields } from "../src/taskpane/style-check";
import { isReadableColor } from "../src/core/color";

// A style import may only say "usable" about a colour the engine can read; a colour it paints grey is no colour.
describe("style import accepts only colours the engine reads", () => {
  const unreadable = [
    "oklch(0.7 0.1 200)",
    "lab(50% 40 59)",
    "hwb(194 0% 0%)",
    "color(display-p3 1 0 0)",
    "currentcolor",
    "none",
  ];
  for (const c of unreadable) {
    it(`${c} is refused, and named`, () => {
      expect(isReadableColor(c)).toBe(false);
      const r = checkStyleFields({ palette: ["#1c5cab", c], background: c });
      expect(r.dropped).toEqual(["palette", "background"]);
      expect(r.rejected).toContain(c);
      expect(r.style).toEqual({});
    });
  }
  for (const c of ["hsl(200,50%,50%)", "#1c5cab", "rgb(1,2,3)", "teal", "transparent"]) {
    it(`${c} is kept`, () => {
      expect(checkStyleFields({ palette: [c], background: c }).dropped).toEqual([]);
    });
  }

  it("an object is named by its JSON text, cut to 40 characters, never [object Object]", () => {
    const r = checkStyleFields({ palette: [{ r: 1 }, { big: "x".repeat(5000) }], background: { a: [1, 2] } });
    expect(r.rejected[0]).toBe('{"r":1}');
    expect(r.rejected[1]).toHaveLength(40);
    expect(r.rejected[1]!.startsWith('{"big":"xxx')).toBe(true);
    expect(r.rejected[2]).toBe('{"a":[1,2]}');
    expect(r.rejected.join("")).not.toMatch(/object Object/);
  });
  it("a value JSON has no text for is still named", () => {
    expect(checkStyleFields({ palette: [undefined] }).rejected).toEqual(["undefined"]);
  });
  it('an empty or blank value is shown as "", not as nothing', () => {
    expect(checkStyleFields({ background: "" }).rejected).toEqual(['""']);
    expect(checkStyleFields({ palette: ["   "] }).rejected).toEqual(['""']);
  });
});
