// @vitest-environment jsdom
/** A logarithmic axis is never broken, so the pane greys the Axis break boxes while Log scale is ticked. */
import { describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";
import { bootPane, importConfig } from "./helpers/pane-boot";

describe("axis break on a log scale", () => {
  it("is greyed while the box is ticked, and comes back", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig({ kind: "clustered", data: { categories: ["a"], series: [{ name: "x", values: [5] }] } });
    const from = () => document.querySelector<HTMLInputElement>('[aria-label="Axis break from value"]')!;
    const log = () =>
      [...document.querySelectorAll("label")].find((l) => l.textContent === " log scale")!.querySelector("input")!;
    log().click();
    expect(from().disabled).toBe(true);
    log().click();
    expect(from().disabled).toBe(false);
  });
});

describe("axis break with Log scale ticked and nothing over zero", () => {
  it("stays live, as the axis is an ordinary one", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig({
      kind: "clustered",
      logScale: true,
      data: { categories: ["a"], series: [{ name: "x", values: [-5] }] },
    });
    expect(document.querySelector<HTMLInputElement>('[aria-label="Axis break from value"]')!.disabled).toBe(false);
  });
});

describe("a Pareto chart", () => {
  const data = { categories: ["a", "b", "c", "d"], series: [{ name: "x", values: [500, 40, 7, 3] }] };
  const box = (text: string) =>
    [...document.querySelectorAll("label")].find((l) => l.textContent === text)!.querySelector("input")!;

  it("greys Log scale, not the Axis break of its linear axis", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig({ kind: "clustered", pareto: true, logScale: true, data });
    expect(box(" log scale").disabled).toBe(true);
    expect(document.querySelector<HTMLInputElement>('[aria-label="Axis break from value"]')!.disabled).toBe(false);
  });

  it("keeps its pinned percent axis with the log box ticked", () => {
    const nodes = (logScale: boolean) =>
      buildChart({ kind: "clustered", pareto: true, logScale, data } as ChartConfig).nodes;
    expect(nodes(true)).toEqual(nodes(false));
  });

  it("keeps the log axis of clustered columns", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig({ kind: "combo", pareto: true, combo: { columns: "clustered" }, logScale: true, data });
    expect(box(" log scale").disabled).toBe(false);
    expect(document.querySelector<HTMLInputElement>('[aria-label="Axis break from value"]')!.disabled).toBe(true);
  });
});

describe("axis break on a very large sheet", () => {
  // Over 10 seconds on a GitHub runner, too near the general limit for a slow one.
  it("is greyed with Log scale ticked without building the chart to ask", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const frame = await import("../src/core/layout/frame");
    const asked = vi.spyOn(frame, "drawsLogAxis");
    await importConfig({
      kind: "clustered",
      logScale: true,
      data: {
        categories: Array.from({ length: 4000 }, (_, i) => `c${i}`),
        series: Array.from({ length: 30 }, (_, s) => ({
          name: `s${s}`,
          values: Array.from({ length: 4000 }, () => -5),
        })),
      },
    });
    asked.mockClear();
    const log = [...document.querySelectorAll("label")]
      .find((l) => l.textContent === " log scale")!
      .querySelector("input")!;
    log.click();
    log.click();
    expect(document.querySelector<HTMLInputElement>('[aria-label="Axis break from value"]')!.disabled).toBe(true);
    expect(asked).not.toHaveBeenCalled();
  }, 60_000);
});
