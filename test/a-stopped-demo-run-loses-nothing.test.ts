import { afterEach, expect, it, vi } from "vitest";
import { insertDemoDeck } from "../src/render/powerpoint";
import { requestStop, resetStop } from "../src/render/run-stop";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";

afterEach(() => {
  resetStop();
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

const cfg: ChartConfig = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  data: { categories: ["A", "B"], series: [{ name: "S1", values: [1, 2] }] },
};

it("a demo run that was stopped is not repaired and judged against what it never tried", async () => {
  vi.spyOn(console, "warn").mockImplementation(() => {});
  installHost([makeSlide("s1")]);
  const report = await insertDemoDeck(
    ["one", "two", "three"].map((title) => ({ scene: buildChart(cfg), title })),
    () => requestStop(),
    { reconcile: true },
  );
  expect(report.results.length).toBe(1);
  expect(report.reconcile).toBeUndefined();
});
