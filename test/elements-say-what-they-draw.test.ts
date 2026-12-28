import { expect, it } from "vitest";
import { buildHarveyBall, buildProcessFlow } from "../src/core/elements";
import { altLine } from "../src/render/svg";

it.each([0.5, null, "1"])("a process flow with highlight %j names no step it does not highlight", (highlight) => {
  expect(buildProcessFlow(["a", "b", "c"], highlight as number).desc).not.toMatch(/highlighted/);
});

it("a process flow names the step it highlights", () => {
  expect(buildProcessFlow(["a", "b", "c"], 1).desc).toMatch(/ b highlighted\.$/);
});

it.each([
  [0, 0],
  [0.004, 1],
  [0.5, 50],
  [0.998, 99],
  [1, 100],
])("a Harvey ball of %d is described as %d percent filled", (fraction, percent) => {
  expect(buildHarveyBall(fraction).desc).toContain(` ${percent}% filled`);
});

it("alt text is put on one line in a time that does not grow with its square", () => {
  expect(altLine("a \n\n b  c\u0085d\ve")).toBe("a b  c d e");
  const started = performance.now();
  altLine(" ".repeat(200_000));
  expect(performance.now() - started).toBeLessThan(1000);
});
