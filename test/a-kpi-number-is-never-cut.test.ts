import { expect, it } from "vitest";
import { buildKpiTile } from "../src/core/elements";

const value = (text: string, w = 160, h = 90) => {
  const node = buildKpiTile({ label: "Revenue", value: text }, w, h).nodes.find((n) => n.name === "kpi-value");
  if (node?.kind !== "text") throw new Error("no value");
  return node;
};

/** The tile stopped shrinking at 11 pt and then cut the number: "DKK…", or nothing at all. */
it.each(["DKK 1,234,567,890,123.45", "1,234,567,890,123,456,789", "-12,345,678,901,234,567 kr."])("%s", (text) => {
  expect(value(text).text).toBe(text);
  expect(value(text).fontSize).toBeGreaterThanOrEqual(5);
});

it("words are cut at 11 pt, at every size of tile", () => {
  for (const [w, h] of [
    [160, 90],
    [120, 60],
  ]) {
    const node = value("Ahead of the plan in all of the regions", w, h);
    expect(node.fontSize).toBe(11);
    expect(node.text).toMatch(/…$/);
  }
});
