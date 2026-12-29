import { describe, expect, it } from "vitest";
import { parseDateToken } from "../src/core/format";
import { nameAxes } from "../src/taskpane/nudge-names";

it.each([
  ["gantt", "owner-2", ["category"]],
  ["gantt", "remark-2", ["category"]],
  ["combo", "label-2-s0", ["category", "series"]],
] as const)("a %s nudge on %s follows the grid", (kind, key, axes) => {
  expect(nameAxes(kind, key)?.axes).toEqual(axes);
});

describe("a number no month has as a day is its year", () => {
  it.each([
    ["Mar 49", "2049-03-01"],
    ["Mar 00", "2000-03-01"],
    ["Jun 32", "2032-06-01"],
  ])("%s", (text, iso) => expect(parseDateToken(text)).toBe(Date.parse(`${iso}T00:00:00Z`) / 86400000));
  it("a day the month lacks is still no date", () => expect(parseDateToken("Feb 30")).toBeNull());
});
