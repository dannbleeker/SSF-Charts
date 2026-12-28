import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { textWidth } from "../src/core/scene";

const day = (i: number) => new Date(Date.UTC(2015, 0, 1) + i * 86400000).toISOString().slice(0, 10);
const cal = (n: number) =>
  ({
    kind: "heatmap",
    width: 640,
    height: 360,
    heatmap: { calendar: true },
    data: {
      categories: Array.from({ length: n }, (_, i) => day(i)),
      series: [{ name: "v", values: Array.from({ length: n }, (_, i) => (i * 7) % 11) }],
    },
  }) as any;
const months = (s: any) => (s.nodes as any[]).filter((n) => n.kind === "text" && /^month-/.test(n.name));
const negative = (s: any) => (s.nodes as any[]).filter((n) => n.kind === "rect" && (n.w < 0 || n.h < 0));
const overprints = (m: any[]) => {
  let n = 0;
  for (let i = 1; i < m.length; i++) if (m[i - 1].x + textWidth(m[i - 1].text, m[i - 1].fontSize) > m[i].x + 0.5) n++;
  return n;
};

describe("a dense heatmap never draws a cell with a negative size", () => {
  it("calendar of 4000 daily categories", () => {
    expect(negative(buildChart(cal(4000))).length).toBe(0);
  });
  it("grid of 800 columns", () => {
    const n = 800;
    const s = buildChart({
      kind: "heatmap",
      width: 640,
      height: 360,
      data: {
        categories: Array.from({ length: n }, (_, i) => `C${i}`),
        series: [{ name: "a", values: Array.from({ length: n }, (_, i) => i % 5) }],
      },
    } as any);
    expect(negative(s).length).toBe(0);
  });
  it("grid of 800 rows", () => {
    const n = 800;
    const s = buildChart({
      kind: "heatmap",
      width: 640,
      height: 360,
      data: {
        categories: ["A", "B"],
        series: Array.from({ length: n }, (_, i) => ({ name: `R${i}`, values: [i % 5, (i + 1) % 5] })),
      },
    } as any);
    expect(negative(s).length).toBe(0);
  });
});

describe("calendar month labels", () => {
  it("do not overprint at 8 years of daily data", () => {
    expect(overprints(months(buildChart(cal(2920))))).toBe(0);
  });
  it("names every month of a year that begins with three days of December", () => {
    const start = Date.UTC(2025, 11, 29);
    const days = Array.from({ length: 364 }, (_, i) => new Date(start + i * 86400000).toISOString().slice(0, 10));
    const m = months(
      buildChart({
        kind: "heatmap",
        width: 480,
        height: 300,
        heatmap: { calendar: true },
        data: { categories: days, series: [{ name: "v", values: days.map((_, i) => i % 7) }] },
      }),
    );
    expect(m.map((n) => n.text).join(" ")).toBe("Jan 2026 Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec");
    expect(overprints(m)).toBe(0);
  });
  it("names a whole first month, and the years", () => {
    const start = Date.UTC(2025, 11, 1);
    const days = Array.from({ length: 365 }, (_, i) => new Date(start + i * 86400000).toISOString().slice(0, 10));
    const data = { categories: days, series: [{ name: "v", values: days.map((_, i) => i % 7) }] };
    const at = (width: number) =>
      months(buildChart({ kind: "heatmap", width, height: 300, heatmap: { calendar: true }, data })).map((n) => n.text);
    expect(at(480)[0]).toBe("Dec 2025");
    expect(at(480).some((t: string) => t.endsWith("2026"))).toBe(true);
  });
  it("a Jan-Dec calendar labels its first column Jan, not the Dec its Monday falls in", () => {
    const m = months(buildChart(cal(365)));
    expect(m[0].text).toBe("Jan");
    expect(overprints(m)).toBe(0);
  });
});
