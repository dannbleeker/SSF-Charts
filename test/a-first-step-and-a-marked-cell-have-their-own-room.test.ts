import { expect, it } from "vitest";
import { buildProcessFlow, buildTableScene } from "../src/core/elements";

/** The first step of a flow has no notch and was measured as if it had one: a long first name shrank every step's text, or was cut. */
it("the first step has the room its missing notch leaves", () => {
  const text = (i: number, steps: string[], w?: number, h?: number) => {
    const n = buildProcessFlow(steps, -1, w, h).nodes.find((x) => x.name === `step-label-${i}`);
    if (n?.kind !== "text") throw new Error("no label");
    return n;
  };
  const first = text(0, ["Requirements", "Design", "Build", "Test", "Pilot", "Rollout", "Run", "Close"]);
  const last = text(7, ["Close", "Design", "Build", "Test", "Pilot", "Rollout", "Run", "Requirements"]);
  expect(first.fontSize).toBeGreaterThan(last.fontSize);
  expect(first.w).toBeGreaterThan(last.w);
  expect(text(0, ["Discover", "Build", "Run"], 200, 60).text).toBe("Discover");
});

/** The arrow stands at the number's left edge, and "+" and "%" are wider than the one width a letter is reckoned at: it touched them. */
it.each(["+14%", "+100%", "0%", "+12.5%"])("the arrow in a cell keeps clear of %s", (number) => {
  const { nodes } = buildTableScene(
    [
      ["KPI", "Change"],
      ["Sales", `[up] ${number}`],
    ],
    300,
  );
  const arrow = nodes.find((n) => n.name === "cell-trend-1-1");
  const cell = nodes.find((n) => n.name === "cell-text-1-1");
  if (arrow?.kind !== "arrowhead" || cell?.kind !== "text") throw new Error("no arrow, or no number");
  /** Segoe UI's own widths, in ems. */
  const em: Record<string, number> = { "+": 0.684, "%": 0.818, ".": 0.217 };
  const wide = [...number].reduce((sum, ch) => sum + (em[ch] ?? 0.539), 0) * cell.fontSize;
  expect(cell.x + cell.w - wide - (arrow.x + arrow.size)).toBeGreaterThan(1);
});
