import { describe, expect, it } from "vitest";
import { buildChart, describeChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { textsOf } from "./helpers/label-ink";

/** The engine's "Other" and the user's own were two entries of one name: a legend, a pie or a plan with "Other" twice. */
const size = { width: 700, height: 400 };
const texts = (cfg: ChartConfig) => textsOf(buildChart(cfg)).map((n) => n.text);
const others = (cfg: ChartConfig) => texts(cfg).filter((t) => /^Other\b/.test(t));

describe("a chart whose own data has an Other", () => {
  it.each(["stacked", "clustered", "stacked100"] as const)("%s: the rest goes into that series", (kind) => {
    const rows: [string, number][] = [
      ["Hardware", 50],
      ["Other", 45],
      ["Services", 20],
      ["Support", 10],
    ];
    const cfg: ChartConfig = {
      ...size,
      kind,
      data: { categories: ["2025"], series: rows.map(([name, v]) => ({ name, values: [v] })) },
      otherBucket: { max: 3 },
      decorations: { seriesLabels: true, segmentLabels: true, totals: false },
    };
    expect(others(cfg)).toEqual(["Other"]);
    expect(buildChart(cfg).desc).toContain("3 data series: Hardware, Services, Other");
    if (kind !== "stacked100") expect(texts(cfg)).toContain("55");
  });

  it("a pie's Other slice takes the category of that name with it", () => {
    const cfg: ChartConfig = {
      ...size,
      kind: "pie",
      data: { categories: ["A", "B", "C", "Other"], series: [{ name: "S", values: [60, 20, 10, 10] }] },
      pie: { breakout: [2] },
    };
    const slices = buildChart(cfg).nodes.flatMap((n) => (/^slice-/.test(n.name ?? "") ? [n.name] : []));
    expect(slices.sort()).toEqual(["slice-0", "slice-1", "slice-other"]);
  });

  it("a plan's tasks without an owner join the owner of that name, last", () => {
    const day = (s: string) => Date.parse(s) / 864e5;
    const cfg: ChartConfig = {
      ...size,
      kind: "gantt",
      gantt: { lanes: "owner" },
      data: {
        categories: ["Design | Other", "Build | Ann", "Test"],
        series: [
          { name: "Start", values: ["2026-01-01", "2026-01-05", "2026-01-10"].map(day) },
          { name: "End", values: ["2026-01-04", "2026-01-09", "2026-01-15"].map(day) },
        ],
      },
    };
    expect(texts(cfg).filter((t) => /^(Other|Ann|Design|Build|Test)$/.test(t))).toEqual([
      "Ann",
      "Build",
      "Other",
      "Design",
      "Test",
    ]);
  });

  it("the name is the caller's own word for it", () => {
    const cfg: ChartConfig = {
      ...size,
      kind: "stacked",
      labels: { other: "Andet" },
      data: { categories: ["2025"], series: ["A", "andet", "B", "C"].map((name) => ({ name, values: [5] })) },
      otherBucket: { max: 2 },
    };
    expect(buildChart(cfg).desc).toContain("2 data series: A, Andet");
  });
});

it("a legend entry in a config is not drawn: only the layout adds one", () => {
  const data = { categories: ["a"], series: [{ name: "S", values: [1] }] };
  for (const kind of ["stacked", "line", "combo"] as const) {
    const decorations = { seriesLabels: true, legendAlso: [{ label: "EXTRA", color: "#000" }] };
    expect(texts({ ...size, kind, horizontal: kind === "stacked", data, decorations })).not.toContain("EXTRA");
  }
});

it("a box plot's summary rows are named without the bar that packs them", () => {
  const rows = ["Min | 2025", "Q1 | 2025", "Median | 2025", "Q3 | 2025", "Max | 2025"];
  const series = rows.map((name, i) => ({ name, values: [i + 1] }));
  const said = describeChart({ ...size, kind: "boxplot", data: { categories: ["a"], series } });
  expect(said).toContain("Min (2025)");
  expect(said).not.toContain("|");
});
