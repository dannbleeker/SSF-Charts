// @vitest-environment jsdom
/**
 * A settle run's value-load cap grows with the pending charts, like its character budget.
 *
 * The cap was a flat 32 for the whole run, so with 40 pending charts (one per slide, each in a PowerChart group that already carries
 * its own config) the 33rd onward could not be recognised and were reported lost: a false "no longer editable".
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { settleUntaggedCharts } from "../src/render/settle";
import { installHost, makeShape, makeSlide } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());

describe("the settle run's value-load cap", () => {
  it("settles 40 pending charts that each already carry their own config on their own slide", async () => {
    const slides = [];
    const pending = [];
    for (let i = 0; i < 40; i++) {
      const slide = makeSlide(`sl${i}`);
      const box = { left: 100, top: 80, width: 400, height: 300 };
      const config = JSON.stringify({ kind: "pie", title: `Chart ${i}` });
      const g = makeShape("group", undefined, box);
      (g as unknown as { name: string }).name = "PowerChart";
      g.tagStore.set("POWERCHART_CONFIG", config);
      slide.created.push(g);
      slides.push(slide);
      pending.push({ key: `k${i}`, slideId: `sl${i}`, tagData: config, box });
    }
    installHost(slides, [], slides[0]);
    const settled = await settleUntaggedCharts(pending);
    expect(settled.size).toBe(40);
  });
});
