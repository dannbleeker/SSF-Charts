import { expect, it } from "vitest";
import { MAX_CONFIG_PARTS, tooManyParts } from "../src/core/config-parts";
import { buildKpiTile } from "../src/core/elements";
import type { TextNode } from "../src/core/scene";
import { configTagValue } from "../src/render/chart-tags";
import { shapeRefusal } from "../src/taskpane/config-check";

const chart = { kind: "stacked", data: { categories: ["A"], series: [{ name: "S", values: [1] }] } };

it("one object of more fields than any chart has is refused, before anything goes over them", () => {
  const labels = Object.fromEntries(Array.from({ length: MAX_CONFIG_PARTS }, (_, i) => [`k${i}`, 0]));
  const wide = { ...chart, labels };
  expect(tooManyParts(wide)).toBe(true);
  expect(shapeRefusal(wide, wide)?.text).toMatch(/more parts/);
  expect(configTagValue({ isNullObject: false, value: JSON.stringify(wide) })).toBe("{}");
  const usual = JSON.stringify(chart);
  expect(tooManyParts(chart)).toBe(false);
  expect(configTagValue({ isNullObject: false, value: usual })).toBe(usual);
});

it("a colon in a text is no field", () => {
  const text = JSON.stringify({ ...chart, title: ":".repeat(MAX_CONFIG_PARTS + 1) });
  expect(configTagValue({ isNullObject: false, value: text })).toBe(text);
});

const tile = (delta: string) => {
  const { nodes } = buildKpiTile({ label: "L", value: "1", delta });
  const arrow = nodes.find((n) => n.name === "kpi-arrow");
  const text = nodes.find((n): n is TextNode => n.kind === "text" && n.name === "kpi-delta")!.text;
  return { way: arrow?.kind === "arrowhead" ? (arrow.angle === 90 ? "down" : "up") : "flat", text };
};
it.each([
  ["⬇ 3%", "down", "3%"],
  ["⬇️ 3%", "down", "3%"],
  ["↘ 3", "down", "3"],
  ["▽3", "down", "3"],
  ["⬆ 3%", "up", "3%"],
  ["↗ 3", "up", "3"],
  ["△ 3", "up", "3"],
  ["3-", "down", "3-"],
  ["1.234,5 −", "down", "1.234,5 −"],
  ["€3%-", "down", "€3%-"],
  ["3-5 pts", "flat", "3-5 pts"],
  ["3", "flat", "3"],
])("the change %s is %s", (delta, way, text) => {
  expect(tile(delta)).toEqual({ way, text });
});
it("a long hostile change is read at once", () => {
  const from = performance.now();
  for (const s of ["1,".repeat(100_000), "€ ".repeat(100_000), "-".repeat(200_000), "1 %".repeat(70_000)]) tile(s);
  expect(performance.now() - from).toBeLessThan(5_000);
});
