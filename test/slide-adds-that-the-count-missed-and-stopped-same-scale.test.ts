// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * W1: A deck count that stays short makes `addSlides` hand out nothing though the adds were committed: Insert batch said "went on the
 * current slide because PowerPoint would not add a slide" and nothing of the blank slides. It now says slides may have been added.
 * W2: A Stop between Same scale's charts says how many were rescaled, or that nothing was changed.
 */
const run = { stopAfter: 0, calls: 0, stopAtScan: false };
vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    listChartsInDeck: async (...a: Parameters<typeof real.listChartsInDeck>) => {
      const r = await real.listChartsInDeck(...a);
      if (run.stopAtScan) real.requestStop();
      return r;
    },
    updateChartsInSlides: async (...a: Parameters<typeof real.updateChartsInSlides>) => {
      run.calls++;
      if (run.stopAfter && run.calls === run.stopAfter + 1) real.requestStop();
      return real.updateChartsInSlides(...a);
    },
  };
});
afterEach(() => {
  faults.slideCountCeiling = null;
  faults.slideCountCeilingBinds = 0;
  run.stopAfter = 0;
  run.calls = 0;
  run.stopAtScan = false;
});

const press = async (id: string, ms = 600) => {
  $(id).click();
  await sleep(ms);
  const b = $<HTMLButtonElement>(id);
  for (let i = 0; i < 900 && b.disabled; i++) await sleep(10);
  await sleep(50);
  return $("host-note").textContent ?? "";
};

describe("Insert batch when the deck's slide count stays short", () => {
  it("says slides may have been added", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    faults.slideCountCeiling = 1;
    faults.slideCountCeilingBinds = 8;
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify([sampleConfig("clustered")]);
    const said = await press("json-insert-batch", 1500);
    expect(said).toMatch(/If an empty slide was added for it, delete it/);
  }, 90000);
});

describe("a stopped Same scale", () => {
  const twoCharts = async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const R = await import("../src/render/powerpoint");
    for (const [k, scale] of [
      [0, 1],
      [1, 100],
    ]) {
      const cfg: any = JSON.parse(JSON.stringify(sampleConfig("clustered")));
      for (const s of cfg.data.series) s.values = s.values.map((v: number) => v * scale);
      await R.insertSceneIntoSlide(buildChart(cfg), {
        tagData: JSON.stringify(cfg),
        slideId: "s1",
        left: 20 + Number(k) * 300,
        top: 20,
      });
    }
  };
  it("between charts says how many were rescaled", async () => {
    await twoCharts();
    run.calls = 0;
    run.stopAfter = 1;
    const said = await press("same-scale");
    expect(said).toMatch(/Rescaled 1 of 2 charts\..*Stopped/);
  }, 90000);
  it("before any chart says nothing was changed", async () => {
    await twoCharts();
    run.calls = 0;
    run.stopAtScan = true;
    const said = await press("same-scale");
    // One sentence: "anything already drawn was kept" after it would contradict it.
    expect(said).toBe("Stopped — nothing was changed.");
  }, 90000);
});
