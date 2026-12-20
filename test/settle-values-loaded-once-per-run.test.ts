// @vitest-environment jsdom
/**
 * A settle run loads a decoy's config value at most once, and a run's value loads are capped.
 *
 * The value loads were per pending chart: 12 charts redrawn on one slide re-read the same decoys 12 times, each up to 32 MiB
 * (1.5 GB asked for). One run now loads each slide's candidate values once (keyed by slide and shape id), compares every pending
 * chart's config against them, and stops loading at a total of characters and loads.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { settleUntaggedCharts } from "../src/render/settle";
import { installHost, makeShape, makeSlide } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());

const TAG = "POWERCHART_CONFIG";
const FRAME = { left: 100, top: 80, width: 400, height: 300 };

/** A shape carrying `config`, every read of which is counted as characters. */
function counted(config: string, at: typeof FRAME, tally: { reads: number; chars: number }, name?: string) {
  const s = makeShape(name ? "group" : "rect", undefined, at);
  if (name) (s as unknown as { name: string }).name = name;
  s.tagStore.set(TAG, config);
  const get = s.tagStore.get.bind(s.tagStore);
  s.tagStore.get = (k: string) => {
    const v = get(k);
    if (k === TAG && v) {
      tally.reads++;
      tally.chars += v.length;
    }
    return v;
  };
  return s;
}

describe("a settle run's value loads", () => {
  it("12 pending charts over 6 large decoys read the decoys once, and no more than the run's cap", async () => {
    const slide = makeSlide("s1");
    const tally = { reads: 0, chars: 0 };
    const big = "x".repeat(1024 * 1024);
    for (let i = 0; i < 6; i++)
      slide.created.push(counted(big + i, { ...FRAME, left: FRAME.left + 10 + i, width: 40, height: 30 }, tally));
    installHost([slide], [], slide);
    const pending = Array.from({ length: 12 }, (_, i) => ({
      key: `k${i}`,
      slideId: "s1",
      tagData: `{"t":${i}}`,
      box: FRAME,
    }));
    await settleUntaggedCharts(pending);
    // Stand-ins for 32 MiB tags: more than the one budget a scan or selection read shares, times 32, is the finding.
    expect(tally.chars, "characters of config read across the run").toBeLessThanOrEqual(2 * 1024 * 1024);
  });

  it("small decoys are each read once however many charts are pending", async () => {
    const slide = makeSlide("s1");
    const tally = { reads: 0, chars: 0 };
    for (let i = 0; i < 6; i++)
      slide.created.push(
        counted(JSON.stringify({ decoy: i }), { ...FRAME, left: FRAME.left + 10 + i, width: 40, height: 30 }, tally),
      );
    installHost([slide], [], slide);
    const pending = Array.from({ length: 12 }, (_, i) => ({
      key: `k${i}`,
      slideId: "s1",
      tagData: `{"t":${i}}`,
      box: FRAME,
    }));
    await settleUntaggedCharts(pending);
    expect(tally.reads, "6 decoys, 12 charts: one read each").toBeLessThanOrEqual(6);
  });

  it("one pending chart whose config is 3 MB is settled by value, among decoys", async () => {
    const slide = makeSlide("s1");
    const tally = { reads: 0, chars: 0 };
    const own = JSON.stringify({ rows: "y".repeat(3 * 1024 * 1024) });
    const decoy = (i: number) =>
      counted(
        JSON.stringify({ d: i, pad: "x".repeat(500 * 1024) }),
        { ...FRAME, left: FRAME.left + i },
        tally,
        "PowerChart",
      );
    slide.created.push(decoy(1), decoy(2), decoy(3), counted(own, FRAME, tally, "PowerChart"));
    installHost([slide], [], slide);
    const settled = await settleUntaggedCharts([{ key: "k", slideId: "s1", tagData: own, box: FRAME }]);
    expect(settled.has("k"), "a fixed budget under the config's own length reported it lost").toBe(true);
    expect(tally.chars, "decoys cost in proportion to what is settled").toBeLessThanOrEqual(
      2 * own.length + 512 * 1024 + own.length,
    );
  });

  it("twelve charts that each already carry their own config are all settled", async () => {
    const slide = makeSlide("s1");
    const tally = { reads: 0, chars: 0 };
    const pending = Array.from({ length: 12 }, (_, i) => {
      const box = { left: 20 + (i % 4) * 230, top: 20 + Math.floor(i / 4) * 170, width: 200, height: 150 };
      const config = JSON.stringify({ kind: "pie", title: `Chart ${i}` });
      slide.created.push(counted(config, box, tally, "PowerChart"));
      return { key: `k${i}`, slideId: "s1", tagData: config, box };
    });
    installHost([slide], [], slide);
    const settled = await settleUntaggedCharts(pending);
    expect(settled.size).toBe(12);
  });
});
