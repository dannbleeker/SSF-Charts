// @vitest-environment jsdom
import { expect, it } from "vitest";
import { flowNamesCut, flowScene } from "../src/taskpane/elements-ui";

const cut = (steps: string[]) =>
  flowNamesCut(flowScene({ width: 480 }, { steps, highlight: 0, background: "#ffffff" }), steps);

/** A list pasted from Word has a tab after its number. The names were drawn whole, with a space, and called cut short. */
it("a tab drawn as a space is no name cut short", () => {
  expect(cut(["1.\tPlan", "2.\tBuild"])).toBe(0);
  expect(cut(["Plan", "A name far too long for its place in the row of five steps ".repeat(4), "C", "D", "E"])).toBe(1);
});
