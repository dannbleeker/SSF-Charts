// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { buildDeckBase64 } from "../src/render/pptx-deck";
import { slideSize } from "../src/render/slide-size";
import { _setBatchTimeoutForTest } from "../src/render/host-timing";
import { replaceSlideWithDeck, slideHoldsOnlyChart } from "../src/render/powerpoint";
import { installHost, makeSlide } from "./helpers/office-host";

type Host = { run: (f: unknown) => Promise<unknown> };
const host = () => (globalThis as unknown as { PowerPoint: Host }).PowerPoint;
const cfg = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  title: "A",
  data: { categories: ["A", "B"], series: [{ name: "S1", values: [3, 4] }] },
} as ChartConfig;

afterEach(() => {
  vi.unstubAllGlobals();
  _setBatchTimeoutForTest(45_000);
});

describe("the slide-swap gate and its recheck are bounded by a deadline", () => {
  it("a recheck the host never answers ends the swap as duplicated, not as a hang", async () => {
    installHost([makeSlide("s1")]);
    _setBatchTimeoutForTest(150);
    const b64 = (
      await buildDeckBase64(
        [{ scene: buildChart(cfg), title: "Chart", configJson: JSON.stringify(cfg) }],
        await slideSize(),
      )
    ).base64;
    const real = host().run.bind(host());
    let runs = 0;
    let armed = false;
    let after = 0;
    host().run = (f: unknown) => {
      const n = ++runs;
      if (armed && ++after >= 2) return new Promise(() => {});
      const r = real(f);
      // runs of replaceSlideWithDeck: 1 the slide count, 2 the insert; what follows is the settle and the recheck
      return n === 2 ? r.then((v) => ((armed = true), v)) : r;
    };
    const out = await Promise.race([
      replaceSlideWithDeck("s1", b64, { shapeId: "none" }),
      new Promise((res) => setTimeout(() => res("HUNG"), 6000)),
    ]);
    expect(out).toBe("duplicated");
  }, 30000);

  it("a gate read the host never answers is a no, not a hang", async () => {
    installHost([makeSlide("s1")]);
    _setBatchTimeoutForTest(150);
    host().run = () => new Promise(() => {});
    const out = await Promise.race([
      slideHoldsOnlyChart("s1", { shapeId: "none" }),
      new Promise((res) => setTimeout(() => res("HUNG"), 6000)),
    ]);
    expect(out).toBe(false);
  }, 30000);

  it("a recheck listing that takes five seconds (an idle host's first call) still lets the swap finish", async () => {
    // The gate and recheck list EVERY shape on the slide in three syncs, so their deadline is the batch budget and not the
    // 4s selection one: a host that has been idle stalls its first call for 4s and then answers.
    installHost([makeSlide("s1")]);
    const b64 = (
      await buildDeckBase64(
        [{ scene: buildChart(cfg), title: "Chart", configJson: JSON.stringify(cfg) }],
        await slideSize(),
      )
    ).base64;
    const real = host().run.bind(host());
    let runs = 0;
    let armed = false;
    host().run = (f: unknown) => {
      const n = ++runs;
      // runs of replaceSlideWithDeck: 1 the slide count, 2 the insert; the recheck is the first run after them
      const r = armed ? new Promise((res, rej) => setTimeout(() => real(f).then(res, rej), 5000)) : real(f);
      if (n === 2) armed = true;
      return r;
    };
    const out = await replaceSlideWithDeck("s1", b64, { shapeId: "none" });
    expect(out).toBe("swapped");
  }, 60000);
});
