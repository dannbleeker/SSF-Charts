import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * A long slice name beside a semi gauge was shrunk to 6.5 pt at 480x300 and, at 300x200, dropped
 * with nothing to name the slice; a long group name inside a sunburst was shrunk to the floor and
 * then dropped. Below the readable size (`READABLE_FS`) the NAME is cut with an ellipsis and the
 * percentage kept, before the label is dropped.
 */
const texts = (cfg: ChartConfig, re: RegExp) =>
  buildChart(cfg).nodes.filter((n): n is TextNode => n.kind === "text" && re.test(n.name ?? ""));

describe("a long name is cut at the readable size, not shrunk or dropped", () => {
  const gauge = (width: number, height: number): ChartConfig =>
    ({
      kind: "doughnut",
      width,
      height,
      pie: { semi: true },
      data: {
        categories: ["Spent: personnel and external consultants", "Committed", "Remaining headroom for the year"],
        series: [{ name: "EUR k", values: [540, 210, 250] }],
      },
      decorations: { segmentLabels: true },
    }) as ChartConfig;

  it("a semi gauge names every slice, at the readable size, with the percentage kept", () => {
    for (const [w, h] of [
      [480, 300],
      [300, 200],
    ]) {
      const labels = texts(gauge(w, h), /^label-\d$/);
      expect(labels, `${w}x${h}`).toHaveLength(3);
      for (const l of labels) expect(l.fontSize, `${w}x${h} ${l.text}`).toBeGreaterThanOrEqual(8);
      expect(labels[0].text).toMatch(/^Spent.*… 54%$/);
      expect(labels[1].text).toBe("Committed 21%");
    }
  });

  it("a sunburst's inner group name is whole down to the floor, and cut only where even that does not fit", () => {
    const cfg = {
      kind: "sunburst",
      width: 480,
      height: 300,
      data: {
        categories: [
          "Europe, Middle East and Africa | Enterprise cloud subscriptions",
          "Europe, Middle East and Africa | Licences",
          "Americas | Cloud",
          "Americas | Professional services",
          "APAC | Cloud",
        ],
        series: [{ name: "Rev", values: [120, 60, 150, 40, 70] }],
      },
      decorations: { segmentLabels: true },
    } as ChartConfig;
    const first = texts(cfg, /^group-label-0$/);
    expect(first).toHaveLength(1);
    expect(first[0].text.endsWith("…")).toBe(true);
    expect(first[0].text.replace("…", "").length).toBeGreaterThanOrEqual(3);
    expect(first[0].fontSize).toBeGreaterThanOrEqual(8);
    // a name that fits whole at a smaller size is not cut to be bigger
    const americas = texts(cfg, /^group-label-1$/);
    expect(americas).toHaveLength(1);
    expect(americas[0].text).toBe("Americas");
  });
});
