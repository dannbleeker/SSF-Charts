import { describe, expect, it } from "vitest";
import { ellipsize, ellipsizeName, textWidth } from "../src/core/scene";

/**
 * A cut right after a space left "Area …" where the width a character wider or
 * narrower gives "Area…". The space before the ellipsis is trimmed.
 */
describe("ellipsize", () => {
  it("never leaves a space before the ellipsis of cut words, at any width", () => {
    const text = "Area under the curve";
    const bad: string[] = [];
    for (let w = 10; w < textWidth(text, 10, false); w += 0.25) {
      const out = ellipsize(text, 10, false, w);
      if (/\s…/.test(out)) bad.push(`${w}: "${out}"`);
      if (out && textWidth(out, 10, false) > w + 1e-6) bad.push(`${w}: "${out}" is too wide`);
    }
    expect(bad).toEqual([]);
  });

  it("the reported cut", () => {
    const text = "Area chart";
    // Wide enough for "Area " plus the ellipsis but not for the next letter.
    const w = textWidth("Area …", 10, false) + 0.01;
    expect(ellipsize(text, 10, false, w)).toBe("Area…");
  });

  it("after a whole figure the space stays, so the figure does not read as a cut one", () => {
    const w = textWidth("720,000,000 …", 10, false) + 0.01;
    expect(ellipsize("720,000,000 (-12%)", 10, false, w)).toBe("720,000,000 …");
  });
});

it("where not even a cut name fits beside its value, a row a chip tells apart keeps the value, and any other its name", () => {
  const value = "1,234,567.00";
  const room = textWidth(value, 10) + 2;
  expect(ellipsizeName("North region", value, 10, false, room, "value")).toBe(value);
  expect(ellipsizeName("North region", value, 10, false, room, "name")).toBe(
    ellipsize("North region", 10, false, room),
  );
  expect(ellipsizeName("North region", value, 10, false, room + 40, "name")).toMatch(/^N.*… 1,234,567\.00$/);
});
