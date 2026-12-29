import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { segmentLabel } from "../src/core/format";
import { ellipsizeName, nameBeside } from "../src/core/scene";
import type { ChartKind } from "../src/core/types";

/**
 * After Arabic letters "50%" is read as part of the name, and its percent sign was drawn on the other side of it: "50 المبيعات%". A mark
 * between the two (U+200E) keeps the number whole. Every label that is a name and its number is joined by one function, so every kind is asked.
 */
const LRM = "\u{200e}";
const SALES = "المبيعات";

it("puts the mark between a right-to-left name and its number, and nowhere else", () => {
  expect(nameBeside(SALES, "50%")).toBe(`${SALES}${LRM} 50%`);
  expect(nameBeside(`${SALES} (2024)`, "50%")).toBe(`${SALES} (2024)${LRM} 50%`);
  expect(nameBeside("Sales", "50%")).toBe("Sales 50%");
  // A letter of two code units (Adlam), and a name without any.
  expect(nameBeside("\u{1e900}\u{1e901} (2)", "50%")).toBe(`\u{1e900}\u{1e901} (2)${LRM} 50%`);
  expect(nameBeside("2024 😀", "50%")).toBe("2024 😀 50%");
  // Two names, or a number with an Arabic unit, are one run already and read in order; the mark would turn it.
  expect(nameBeside(SALES, "الرياض")).toBe(`${SALES} الرياض`);
  expect(nameBeside(SALES, "50 مليون")).toBe(`${SALES} 50 مليون`);
});

it("in a label of parts, in either order", () => {
  const ctx = { value: 5, fraction: 0.5, series: "S", category: SALES, fmt: {} };
  expect(segmentLabel(["category", "percent"], ctx)).toBe(`${SALES}${LRM} 50%`);
  expect(segmentLabel(["percent", "category"], ctx)).toBe(`50% ${SALES}`);
  expect(segmentLabel(["value"], ctx)).toBe("5");
  expect(segmentLabel(["value", "percent"], { ...ctx, fraction: null })).toBe("5");
});

it("in a name that is cut", () => {
  expect(ellipsizeName(`${SALES} ${SALES} ${SALES}`, "50%", 12, false, 100, "value")).toMatch(
    /…\u{200f}\u{200e} 50%$/u,
  );
  expect(ellipsizeName(SALES, "", 12, false, 400, "name")).toBe(SALES);
});

it.each(["pie", "doughnut", "mekko", "waffle", "sunburst", "cascade"] as ChartKind[])("on a %s", (kind) => {
  const data = { categories: [SALES, "Other"], series: [{ name: SALES, values: [60, 40] }] };
  const decorations = { labelContent: ["category", "percent"] as ("category" | "percent")[], segmentLabels: true };
  const { nodes } = buildChart({ kind, width: 900, height: 500, data, decorations });
  const said = nodes.flatMap((n) => (n.kind === "text" && n.text.includes(SALES) ? [n.text] : []));
  const joined = said.filter((t) => /\d/.test(t));
  for (const text of joined) expect(text).toMatch(/\u{200e} \(?\d/u);
  if (kind !== "sunburst" && kind !== "cascade") expect(joined.length).toBeGreaterThan(0);
});
