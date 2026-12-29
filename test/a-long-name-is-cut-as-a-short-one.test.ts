import { describe, expect, it } from "vitest";
import { ellipsize, ellipsizeName, textWidth } from "../src/core/scene";

/**
 * What stands far behind the cut of a long text has no say in it. The answer is the one the whole text gives: the longest start that fits
 * with its ellipsis, and what follows far behind changes nothing.
 */
const WORDS = ["Omsætning nord ", "Salg – nord ", "المبيعات ", "销售收入", "👨‍👩‍👧 1.234 ", "a\u0301", "12 345 678 "];
const long = (word: string) => word.repeat(Math.ceil(2000 / word.length));

describe.each(WORDS)("a long name of %j", (word) => {
  const name = long(word);
  it.each([12, 40, 95, 240, 700])("in %s points", (room) => {
    for (const bold of [false, true]) {
      const cut = ellipsize(name, 10, bold, room);
      // Long enough to settle the cut, short enough to be read whole up to 128 characters in the narrow rooms.
      expect(ellipsize(name.slice(0, 1200), 10, bold, room)).toBe(cut);
      expect(textWidth(cut, 10, bold)).toBeLessThanOrEqual(room);
      if (cut) expect(cut).toContain("…");
      const beside = ellipsizeName(name, "12%", 10, bold, room, "value");
      expect(ellipsizeName(name.slice(0, 1200), "12%", 10, bold, room, "value")).toBe(beside);
      expect(textWidth(beside, 10, bold)).toBeLessThanOrEqual(room);
    }
  });
});

it("a name that fits is not cut, and one with lines is cut line by line", () => {
  const name = long("Omsætning ");
  expect(ellipsize(name, 10, false, 1e6)).toBe(name);
  const lines = `${name}\n${name}`;
  expect(ellipsize(lines, 10, false, 60).split("\n")).toHaveLength(2);
  expect(ellipsize(lines, 10, false, 1e6)).toBe(lines);
});
