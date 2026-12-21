// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { buildDeckBase64 } from "../src/render/pptx-deck";
import { slideSize } from "../src/render/slide-size";
import { replaceSlideWithDeck, requestStop, resetStop, slideHoldsOnlyChart } from "../src/render/powerpoint";
import { installHost, makeSlide } from "./helpers/office-host";

/**
 * A STOP ENDS THE WAIT AT THE SLIDE-SWAP GATE, AND IS A NO.
 *
 * Round 35 gave the gate's listing the batch budget (45 s) and the swap's recheck asks up to twice, so on a host that
 * never answers a user who pressed Stop waited 135 s with nothing reading the Stop flag between the stall and the
 * delete. A requested Stop now ends the wait at once; before the insert nothing is swapped, after the new slide landed
 * both slides stay, and nothing is deleted after a Stop.
 */
type Host = { run: (f: unknown) => Promise<unknown> };
const host = () => (globalThis as unknown as { PowerPoint: Host }).PowerPoint;
const cfg = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  title: "A",
  data: { categories: ["A", "B"], series: [{ name: "S1", values: [3, 4] }] },
} as ChartConfig;
const deck = async () =>
  (
    await buildDeckBase64(
      [{ scene: buildChart(cfg), title: "Chart", configJson: JSON.stringify(cfg) }],
      await slideSize(),
    )
  ).base64;

afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllGlobals();
  resetStop();
});

describe("a Stop at the slide-swap gate", () => {
  it("ends a gate read the host never answers within a second, as a no", async () => {
    installHost([makeSlide("s1")]);
    host().run = () => new Promise(() => {});
    vi.useFakeTimers();
    let answer: boolean | undefined;
    void slideHoldsOnlyChart("s1", { shapeId: "none" }).then((v) => (answer = v));
    await vi.advanceTimersByTimeAsync(2_000);
    expect(answer, "still waiting on the host").toBeUndefined();
    requestStop();
    await vi.advanceTimersByTimeAsync(1_000);
    expect(answer).toBe(false);
  });

  it("answers no at once, without asking the host, when a Stop is already pressed", async () => {
    installHost([makeSlide("s1")]);
    let asked = 0;
    const real = host().run.bind(host());
    host().run = (f: unknown) => (asked++, real(f));
    requestStop();
    expect(await slideHoldsOnlyChart("s1", { shapeId: "none" })).toBe(false);
    expect(asked).toBe(0);
  });

  it("keeps both slides, and deletes nothing, when Stop is pressed while the recheck waits on a wedged host", async () => {
    const slide = makeSlide("s1");
    const slides = [slide];
    installHost(slides, [], slide);
    const b64 = await deck();
    const real = host().run.bind(host());
    let runs = 0;
    let armed = false;
    let after = 0;
    host().run = (f: unknown) => {
      const n = ++runs;
      // what follows the insert is the settled count (answers) and then the recheck (never answers)
      if (armed && ++after >= 2) return new Promise(() => {});
      // runs of replaceSlideWithDeck: 1 the slide count, 2 the insert; after them the host answers nothing
      const r = real(f);
      return n === 2 ? r.then((v) => ((armed = true), v)) : r;
    };
    const started = Date.now();
    const out = replaceSlideWithDeck("s1", b64, { shapeId: "gone" });
    setTimeout(() => requestStop(), 1_500);
    const verdict = await Promise.race([out, new Promise((res) => setTimeout(() => res("HUNG"), 6_000))]);
    expect(verdict).toBe("duplicated");
    expect(Date.now() - started, "the wait outlived the Stop").toBeLessThan(5_000);
    expect(slides.includes(slide), "the original slide was deleted after a Stop").toBe(true);
    expect(slides.length, "the new slide landed").toBe(2);
  }, 30000);

  it("keeps both slides when the Stop lands just after the recheck answered yes", async () => {
    const slide = makeSlide("s1");
    const slides = [slide];
    installHost(slides, [], slide);
    const b64 = await deck();
    const real = host().run.bind(host());
    let runs = 0;
    host().run = (f: unknown) => {
      const r = real(f);
      // the first run after the insert (run 2) and its settle is the recheck's listing: press Stop as it answers
      return ++runs >= 3 ? r.then((v) => (requestStop(), v)) : r;
    };
    expect(await replaceSlideWithDeck("s1", b64, { shapeId: "gone" })).toBe("duplicated");
    expect(slides.includes(slide), "the original slide was deleted after a Stop").toBe(true);
    expect(slides.length).toBe(2);
  }, 30000);
});
