// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

/**
 * SAME SCALE NAMES A CHART IT LEFT HALF WRITTEN, AND NEVER LISTS IT AS UNCHANGED.
 *
 * Live, 2026-12-23 (trace f4, chart B1): 34 of 40 shapes were written in place, one sync never answered, the redraw stalled too, and
 * the note said the chart "was not rescaled and is unchanged" over a chart whose bars stood at two scales (heights 52, 51, 60, 71.4
 * for values 34, 40, 47, 56).
 */
afterEach(async () => {
  faults.writeFates = [];
  faults.rollsBackOnStall = false;
  faults.stallNextDrawBatch = false;
  const timing = await import("../src/render/host-timing");
  timing._setBatchTimeoutForTest(45_000);
  timing._setReadbackTimeoutForTest(45_000);
  vi.resetModules();
  vi.unstubAllGlobals();
});

async function run(fate: "lands" | "dropped") {
  vi.resetModules();
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0], () => true);
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  const SS = await import("../src/taskpane/same-scale");
  R._resetSlideSizeCache();
  for (let i = 0; i < 2; i++) {
    const cfg = JSON.parse(JSON.stringify(sampleConfig("stacked")));
    cfg.title = i ? "Beta" : "Alpha";
    // Different peaks, so the shared scale changes the first chart's bars.
    if (i) cfg.data.series[0].values = cfg.data.series[0].values.map((v: number) => v * 3);
    await R.insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
      left: 20 + i * 250,
      top: 30,
    });
  }
  // The pane's modules were loaded afresh by bootPane: the timings are set on THAT copy.
  const timing = await import("../src/render/host-timing");
  timing._setBatchTimeoutForTest(25);
  timing._setReadbackTimeoutForTest(25);
  faults.rollsBackOnStall = true;
  faults.stallNextDrawBatch = true;
  // From the third write sync on, the host loses four writes (the first chart's write in place and the one that puts it back), then answers again: a host that never wrote again would also fail the SECOND chart's redraw, which the new chart's proof rightly refuses.
  faults.writeFates =
    fate === "dropped"
      ? Array.from({ length: 4 }, (_, k) => ({ nth: 3 + k, fate: "dropped" as const }))
      : [
          { nth: 3, fate: "lands" as const },
          ...Array.from({ length: 4 }, (_, k) => ({ nth: 4 + k, fate: "dropped" as const })),
        ];
  const tr = await import("../src/core/trace");
  tr.setTracing(true);
  try {
    await SS.doSameScale("deck");
  } catch {
    /* the pane prints the failure */
  }
  // The pane prints its note when the action ends: wait for it (a dead page makes every read give up on its own deadline).
  for (let k = 0; k < 400 && !document.getElementById("host-note")?.textContent; k++)
    await new Promise((r) => setTimeout(r, 25));
  if (process.env.HALF_DEBUG)
    for (const e of tr.traceLog().entries)
      console.log("T", e.scope, e.message, JSON.stringify(e.data ?? {}).slice(0, 260));
  if (process.env.HALF_DEBUG)
    console.log(
      "NOTE",
      JSON.stringify(
        [...document.querySelectorAll("[role=status],[aria-live],#host-note,.status-busy,#status-text")].map(
          (e) => e.id + ":" + e.textContent?.slice(0, 200),
        ),
      ),
    );
  return document.getElementById("host-note")?.textContent ?? "";
}

describe("Same scale over a chart that was half written", () => {
  for (const fate of ["dropped", "lands"] as const) {
    it(`says the chart may not match its data, by name, and does not call it unchanged (${fate})`, async () => {
      const note = await run(fate);
      expect(note).toMatch(/may no longer match (its|their) data/);
      expect(note, "the half written chart was listed as unchanged").not.toMatch(/unchanged|was not rescaled/);
      expect(note).toMatch(/Press Same scale again \(or Undo\)/);
      expect(note).toMatch(/Alpha|Beta/);
    }, 60_000);
  }
});
