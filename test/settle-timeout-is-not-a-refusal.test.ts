// @vitest-environment jsdom
/**
 * A config write whose sync TIMED OUT is not a refused write.
 *
 * The host never answered, and a timed-out write may have landed (office-js#1650, `withTimeoutOrVerify`). The settle's collection
 * read answered `false` ("no longer editable") when its write's sync timed out, over a chart whose config had landed. Three facts
 * must not share an answer: the host refused the write (the config is not there), the host never answered (it may be), and the
 * look saw nothing. A timed-out write is "blind" (`unknown-shape`: click the chart and press Edit it); a chart whose earlier write was
 * unanswered is blind whatever the later ones say, and `unanswered` carries why (`afterSettle`'s `refused`).
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_TAG } from "../src/render/chart-tags";
import { _setBatchTimeoutForTest } from "../src/render/host-timing";
import { faults, installHost, makeSlide, stallSyncOn, trips } from "./helpers/office-host";

afterEach(() => {
  _setBatchTimeoutForTest(45_000);
  stallSyncOn.clear();
  faults.refuseTagWrites = 0;
  vi.unstubAllGlobals();
});

const cfg = {
  kind: "stacked",
  title: "ONE",
  width: 387,
  height: 270,
  data: {
    categories: ["A", "B", "C", "D"],
    series: [
      { name: "S", values: [3, 5, 2, 6] },
      { name: "T", values: [1, 2, 3, 4] },
    ],
  },
};

async function groupOnASlide() {
  const R = await import("../src/render/powerpoint");
  const { settleUntaggedCharts } = await import("../src/render/settle");
  const slide = makeSlide("s1");
  installHost([slide], [], slide);
  await R.insertSceneIntoSlide(buildChart(cfg as never), { slideId: "s1", left: 60, top: 90 });
  const group = slide.created.find((s) => !s.deleted && s.type === "group")!;
  group.tagStore.delete(CHART_TAG);
  return { group, settleUntaggedCharts };
}

describe("the settle's config write", () => {
  it("a write whose sync timed out (and landed) is blind, not refused", async () => {
    const { group, settleUntaggedCharts } = await groupOnASlide();
    _setBatchTimeoutForTest(15);
    const at = trips.syncs;
    // by-id write (+1) stalls; the collection read (+2) answers; its write (+3) stalls. Both landed.
    stallSyncOn.add(at + 1);
    stallSyncOn.add(at + 3);
    const blind = new Set<string>();
    const unanswered = new Set<string>();
    const settled = await settleUntaggedCharts(
      [{ key: "k", slideId: "s1", tagData: "CFG", shapeId: group.id }],
      blind,
      undefined,
      unanswered,
    );
    await new Promise((r) => setTimeout(r, 100));
    expect(group.tagStore.has(CHART_TAG), "precondition: the stalled write landed").toBe(true);
    expect(settled.has("k")).toBe(false);
    expect(blind.has("k"), "the host never answered: the config may be there").toBe(true);
    expect(unanswered.has("k")).toBe(true);
  }, 60000);

  it("CONTROL: a write the host REFUSED is not blind: the config is not there", async () => {
    const { group, settleUntaggedCharts } = await groupOnASlide();
    faults.refuseTagWrites = 100000;
    const blind = new Set<string>();
    const unanswered = new Set<string>();
    const settled = await settleUntaggedCharts(
      [{ key: "k", slideId: "s1", tagData: "CFG", shapeId: group.id }],
      blind,
      undefined,
      unanswered,
    );
    expect(group.tagStore.has(CHART_TAG), "precondition: nothing landed").toBe(false);
    expect(settled.has("k")).toBe(false);
    expect(blind.has("k"), "a refusal is a fact about the request: no-config stands").toBe(false);
    expect(unanswered.has("k")).toBe(false);
  }, 60000);
});
