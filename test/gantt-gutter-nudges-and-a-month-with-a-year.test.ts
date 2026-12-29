import { expect, it } from "vitest";
import { nameAxes } from "../src/taskpane/nudge-names";

it.each([
  ["gantt", "owner-2", ["category"]],
  ["gantt", "remark-2", ["category"]],
  ["combo", "label-2-s0", ["category", "series"]],
] as const)("a %s nudge on %s follows the grid", (kind, key, axes) => {
  expect(nameAxes(kind, key)?.axes).toEqual(axes);
});
