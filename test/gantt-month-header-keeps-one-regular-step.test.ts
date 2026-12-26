import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { inkOf, textsOf } from "./helpers/label-ink";

/**
 * Months differ in width, and a keep-or-skip test per label dropped the lone short one
 * ("Jan 26, Feb, Apr, May ..."): the header is one regular step, every tick, every second ...
 */

const day = (iso: string) => Math.round(Date.parse(iso) / 86400000);
const chart = (width: number, from: string, to: string): ChartConfig =>
  ({
    kind: "gantt",
    width,
    height: 300,
    style: { fontSize: width / 40 },
    data: {
      categories: ["Scope", "Vendor", "Build", "Go-live"],
      series: [
        { name: "Start", values: [day(from), day(from) + 20, day(from) + 60, day(from) + 150] },
        { name: "End", values: [day(from) + 19, day(from) + 59, day(from) + 149, day(to)] },
      ],
      dates: true,
    },
  }) as ChartConfig;

const ticks = (width: number, from: string, to: string) =>
  textsOf(buildChart(chart(width, from, to)))
    .filter((t) => t.name === "timeline")
    .map((t) => ({ text: t.text, ink: inkOf(t) }));

describe("the gantt timeline header's step", () => {
  it("does not skip a month in the middle of a month strip", () => {
    // the picture of the finding: owner lanes, a 28-day February between Jan 26 and Mar
    const tasks = [
      ["Business case and scoping | Maria Hansen", "2026-01-05", "2026-01-30"],
      ["Vendor selection and contracting | Jonas Eriksen", "2026-02-02", "2026-03-13"],
      ["Core platform build | Jonas Eriksen", "2026-03-16", "2026-06-26"],
      ["Go-live and hypercare | Jonas Eriksen", "2026-07-13", "2026-08-14"],
    ];
    for (const [width, fontSize] of [
      [480, 12],
      [800, 16],
    ]) {
      const c = {
        kind: "gantt",
        width,
        height: 300,
        style: { fontSize },
        gantt: { lanes: "owner" },
        data: {
          categories: tasks.map((t) => t[0]),
          series: [
            { name: "Start", values: tasks.map((t) => day(t[1])) },
            { name: "End", values: tasks.map((t) => day(t[2])) },
          ],
          dates: true,
        },
      } as ChartConfig;
      const names = textsOf(buildChart(c))
        .filter((t) => t.name === "timeline")
        .map((t) => t.text);
      expect(names.slice(0, 4), `${width}`).toEqual(["Jan 26", "Feb", "Mar", "Apr"]);
    }
  });

  it("keeps every name clear of the next and inside the chart, on every tier", () => {
    const tiers: [string, string][] = [
      ["2026-01-05", "2026-09-01"],
      ["2026-03-02", "2026-05-20"],
      ["2026-03-02", "2026-03-18"],
      ["2024-01-05", "2027-02-01"],
      ["2010-01-05", "2030-02-01"],
    ];
    for (const [from, to] of tiers)
      for (const width of [320, 480, 640, 800, 960]) {
        const t = ticks(width, from, to);
        expect(t.length, `${from} ${width}`).toBeGreaterThan(1);
        for (let i = 1; i < t.length; i++)
          expect(t[i].ink.x0 - t[i - 1].ink.x1, `${from} ${width} ${i}`).toBeGreaterThanOrEqual(1);
        expect(t[t.length - 1].ink.x1, `${from} ${width}`).toBeLessThanOrEqual(width);
        // one regular step: the gaps between kept labels are near-equal, never one tick then two
        const gaps = t
          .slice(1)
          .map((l, i) => l.ink.x0 + (l.ink.x1 - l.ink.x0) / 2 - (t[i].ink.x0 + (t[i].ink.x1 - t[i].ink.x0) / 2));
        const ratio = Math.max(...gaps) / Math.min(...gaps);
        expect(ratio, `${from} ${width}`).toBeLessThan(1.5);
      }
  });
});

it("a month whose January is not named says its year all the same", () => {
  const nodes = buildChart({
    kind: "gantt",
    width: 480,
    height: 260,
    style: { fontSize: 12 },
    data: {
      dates: true,
      categories: ["Plan", "Build"],
      series: [
        { name: "Start", values: [Date.UTC(2025, 11, 10) / 864e5, Date.UTC(2026, 5, 1) / 864e5] },
        { name: "End", values: [Date.UTC(2026, 4, 1) / 864e5, Date.UTC(2026, 11, 20) / 864e5] },
      ],
    },
  } as never).nodes;
  const names = nodes.flatMap((n) => (n.kind === "text" && n.name === "timeline" ? [n.text] : []));
  expect(names[0]).toMatch(/ 25$/);
  expect(names.filter((n) => / 26$/.test(n))).toHaveLength(1);
});
