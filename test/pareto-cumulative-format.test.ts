import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { formatPercent } from "../src/core/format";
import type { ChartConfig } from "../src/core/types";
import type { TextNode } from "../src/core/scene";

const build = (horizontal: boolean, extra: object = {}) =>
  buildChart({
    kind: "clustered",
    pareto: true,
    horizontal,
    width: 640,
    height: 360,
    numberFormat: { decimals: "auto", suffix: " k€", forceSign: true },
    data: { categories: ["A", "B", "C", "D"], series: [{ name: "Cost", values: [400, 250, 120, 30] }] },
    decorations: { valueAxis: true, categoryAxis: true, segmentLabels: true, totals: true },
    ...extra,
  } as unknown as ChartConfig);

const shareTexts = (sc: ReturnType<typeof build>) =>
  sc.nodes
    .filter(
      (n): n is TextNode => n.kind === "text" && (n.name === "secondary-axis" || /^combo-label-/.test(n.name ?? "")),
    )
    .map((n) => n.text);

describe("pareto cumulative share is a percentage, not the data's unit", () => {
  for (const horizontal of [false, true]) {
    it(`horizontal=${horizontal}: percent suffix, no data unit, no forced sign`, () => {
      const t = shareTexts(build(horizontal));
      expect(t.length).toBeGreaterThan(0);
      expect(t.filter((s) => s.includes("k€") || s.includes("+"))).toEqual([]);
      expect(t.every((s) => s.endsWith("%"))).toBe(true);
    });
  }
  it("the bars keep the data's own unit", () => {
    const sc = build(false);
    const bars = sc.nodes.filter((n): n is TextNode => n.kind === "text" && /k€/.test(n.text));
    expect(bars.length).toBeGreaterThan(0);
  });
  it("the chart's locale still applies to the share", () => {
    const t = shareTexts(build(false, { numberFormat: { decimals: 1, suffix: " k€", locale: "de-DE" } }));
    expect(t.some((s) => /\d,\d/.test(s))).toBe(true);
    expect(t.filter((s) => s.includes("k€"))).toEqual([]);
  });
  it("takes the locale's percent sign, also beside digits that are not 0 to 9", () => {
    const last = (locale: string) => shareTexts(build(false, { numberFormat: { decimals: 0, locale } })).pop();
    for (const locale of ["da-DK", "ar-EG", "fa-IR", "mr-IN"])
      expect(last(locale)).toBe(formatPercent(1, 0, false, locale));
  });
});
