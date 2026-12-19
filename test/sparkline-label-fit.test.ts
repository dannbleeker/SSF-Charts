import { describe, expect, it } from "vitest";
import { textWidth } from "../src/core/scene";
import { build } from "./text-ink-overlap-helpers";

const spark = (title: string, extra: Record<string, unknown> = {}) =>
  build({
    kind: "line",
    decorations: { sparkline: true },
    title,
    data: { categories: ["a", "b", "c"], series: [{ name: "S", values: [1, 2, 3] }] },
    ...extra,
  }).find((n) => n.name === "spark-label");

describe("the sparkline's leading label stays inside the gutter reserved for it", () => {
  it("a descriptive title is shrunk then clipped to the gutter", () => {
    const label = spark("Revenue by quarter over the last eight quarters, all regions");
    expect(textWidth(label.text, label.fontSize, label.bold)).toBeLessThanOrEqual(label.w + 1);
    expect(label.text.endsWith("…")).toBe(true);
  });
  it("a title that is a little too wide is shrunk and kept whole", () => {
    const label = spark("Revenue by quarter, last eight quarters", { style: { fontSize: 10 } });
    expect(textWidth(label.text, label.fontSize, label.bold)).toBeLessThanOrEqual(label.w + 1);
    expect(label.fontSize).toBeLessThan(10);
    expect(label.text).toBe("Revenue by quarter, last eight quarters");
  });
  it("a short title keeps the chart font and its text", () => {
    const label = spark("Revenue", { style: { fontSize: 10 } });
    expect(label.fontSize).toBe(10);
    expect(label.text).toBe("Revenue");
  });
});
