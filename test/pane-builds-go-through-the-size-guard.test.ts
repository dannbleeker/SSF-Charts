// @vitest-environment jsdom
import { afterAll, afterEach, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";

/** Every config `buildChart` was asked to build, whatever module asked. */
const built: ChartConfig[] = [];
vi.mock("../src/core/chart", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/core/chart")>();
  return {
    ...real,
    buildChart: (cfg: ChartConfig) => {
      built.push(cfg);
      return real.buildChart(cfg);
    },
  };
});

afterAll(async () => {
  await sleep(250);
});
afterEach(async () => {
  (await import("../src/render/scene-limit")).useNodeEstimator();
});

/**
 * A config the pre-build estimate refuses. The estimator is swapped for one that answers "far too many"
 * so the test pays for no 196k shapes: what it checks is that every pane entry point ASKS before building.
 */
const config = (): ChartConfig => ({
  kind: "line",
  width: 480,
  height: 320,
  title: "hostile",
  data: { categories: ["a", "b", "c"], series: [{ name: "S", values: [1, 2, 3] }] },
});
const refuseEverything = async () => (await import("../src/render/scene-limit")).useNodeEstimator(() => 1e9);

describe("every pane build of a config is behind the size guard", () => {
  it("the preview says 'too large', and download, PNG and insert build nothing", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await refuseEverything();
    built.length = 0;
    await importConfig(config());
    await sleep(300);
    const preview = $("preview");
    expect(preview.textContent).toMatch(/too large to draw/i);
    expect(preview.querySelectorAll("svg *").length).toBe(0);

    $("download").click();
    $("download-png").click();
    $("insert").click();
    await sleep(400);
    expect(built.length, "buildChart ran for a config the guard should have refused").toBe(0);
  });

  it("batch insert and in-place update refuse it before building", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await refuseEverything();
    built.length = 0;
    const { insertChartBatch } = await import("../src/taskpane/batch-insert");
    const out = await insertChartBatch([config()]);
    expect(out.landed).toBe(0);
    expect(out.skipped).toHaveLength(1);
    expect(out.skipped[0].why).toMatch(/too large/i);
    const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
    await expect(
      updateChartOnSlide(config(), { slideId: "s1", shapeId: "x", left: 0, top: 0 } as never, { width: 1, height: 1 }),
    ).rejects.toThrow(/too large/i);
    expect(built.length).toBe(0);
  });

  it("without the guard's refusal the same config does build", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    built.length = 0;
    await importConfig(config());
    await sleep(300);
    expect(built.length).toBeGreaterThan(0);
    expect($("preview").textContent).not.toMatch(/too large/i);
  });
});
