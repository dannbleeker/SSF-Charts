import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { buildKpiTile } from "../src/core/elements";
import type { ChartConfig } from "../src/core/types";

/** `"title": false` turns a text off. A true or false is no text anywhere a chart or an element takes one. */
const texts = (nodes: { kind: string }[]) =>
  nodes.flatMap((n) => (n.kind === "text" ? [(n as { text?: string }).text] : []));
const base = {
  kind: "stacked",
  width: 480,
  height: 300,
  data: { categories: ["a", "b", "c"], series: [{ name: "S", values: [10, 20, 30] }] },
};
const off = [false, true];

it.each([
  ["title", (v: unknown) => ({ title: v })],
  ["footnote", (v: unknown) => ({ footnote: v })],
  ["valueAxisTitle", (v: unknown) => ({ valueAxisTitle: v })],
  ["numberFormat.suffix", (v: unknown) => ({ numberFormat: { suffix: v } })],
  ["callout text", (v: unknown) => ({ decorations: { callouts: [{ category: 1, text: v }] } })],
  ["band label", (v: unknown) => ({ decorations: { bands: [{ axis: "y", from: 1, to: 9, label: v }] } })],
  ["value line label", (v: unknown) => ({ decorations: { valueLines: [{ mode: "value", value: 9, label: v }] } })],
])("%s draws no word for true or false", (_name, part) => {
  for (const v of off) {
    const scene = buildChart({ ...base, ...part(v) } as unknown as ChartConfig);
    expect(texts(scene.nodes).join("|")).not.toMatch(/true|false/);
  }
});

it("a KPI tile draws no word for true or false", () => {
  for (const v of off)
    expect(texts(buildKpiTile({ value: "5", label: v, delta: v } as never).nodes).join("|")).not.toMatch(/true|false/);
});
