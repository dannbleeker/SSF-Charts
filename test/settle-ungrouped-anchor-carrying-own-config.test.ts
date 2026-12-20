// @vitest-environment jsdom
/**
 * An Update whose id/left/top read-back is refused AND whose grouping is refused leaves the chart ungrouped, with its config tag
 * on the anchor (its first loose shape). The settle looked only for shapes named `PowerChart`, found none, and the Update said
 * "no longer editable ... Undo" over a chart whose new config was on the slide and found by the deck scan. A no-id caller now
 * also looks among the loose shapes for one that carries exactly the config it is writing, inside the drawn frame, and never
 * writes onto it.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { settleUntaggedCharts } from "../src/render/settle";
import { faults, hostSlideSize, installHost, makeShape, makeSlide, trips } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

afterEach(() => {
  vi.resetModules();
  vi.unstubAllGlobals();
  faults.groupHidesChildren = false;
  faults.refuseIdLeftTopLoads = 0;
  faults.refuseGroups = 0;
});

const TAG = "POWERCHART_CONFIG";
const FRAME = { left: 100, top: 80, width: 400, height: 300 };
const OWN = JSON.stringify({ kind: "clustered", title: "new" });

/** A loose shape (ordinary name), optionally carrying a config, whose tag writes are counted. */
function loose(slide: ReturnType<typeof makeSlide>, at: typeof FRAME, config?: string, writes?: { n: number }) {
  const s = makeShape("rect", undefined, at);
  if (config) s.tagStore.set(TAG, config);
  const set = s.tagStore.set.bind(s.tagStore);
  s.tagStore.set = (k: string, v: string) => {
    if (writes) writes.n++;
    return set(k, v);
  };
  slide.created.push(s);
  return s;
}

/** The anchor is NOT among the first few shapes in the frame: the chart's neighbour's parts come before it. */
function slideWithAnchorAt(
  position: number,
  config: string | undefined,
  anchorAt = { ...FRAME, width: 120, height: 20 },
) {
  const slide = makeSlide("s1");
  const writes = { n: 0 };
  for (let i = 0; i < 30; i++) {
    const at = { left: FRAME.left + 10 + i, top: FRAME.top + 10, width: 40, height: 30 };
    loose(slide, i === position ? anchorAt : at, i === position ? config : undefined, writes);
  }
  installHost([slide], [], slide);
  return writes;
}

describe("an ungrouped chart's anchor that already carries the config being written is settled", () => {
  it("settles it with no write, even when it is the tenth shape in the frame", async () => {
    const writes = slideWithAnchorAt(9, OWN);
    const settled = await settleUntaggedCharts([{ key: "k", slideId: "s1", tagData: OWN, box: FRAME }]);
    expect(settled.has("k")).toBe(true);
    expect(writes.n, "nothing is written onto a shape found this way").toBe(0);
  });

  it("is a constant number of syncs, and settles nothing without a frame or with an id held", async () => {
    slideWithAnchorAt(9, OWN);
    const before = trips.syncs;
    await settleUntaggedCharts([{ key: "k", slideId: "s1", tagData: OWN, box: FRAME }]);
    expect(trips.syncs - before, "the read, the measuring, the value").toBeLessThanOrEqual(3);
    const none = await settleUntaggedCharts([{ key: "k", slideId: "s1", tagData: OWN }]);
    expect(none.has("k"), "no frame, nothing to tell it from a bystander").toBe(false);
  });

  it("never takes a shape with a different config (I1)", async () => {
    const writes = slideWithAnchorAt(9, JSON.stringify({ kind: "clustered", title: "somebody else's" }));
    const settled = await settleUntaggedCharts([{ key: "k", slideId: "s1", tagData: OWN, box: FRAME }]);
    expect(settled.has("k")).toBe(false);
    expect(writes.n).toBe(0);
  });

  it("never takes one outside the drawn frame", async () => {
    slideWithAnchorAt(9, OWN, { left: 900, top: 700, width: 50, height: 20 });
    const settled = await settleUntaggedCharts([{ key: "k", slideId: "s1", tagData: OWN, box: FRAME }]);
    expect(settled.has("k")).toBe(false);
  });
});

describe("an Update with the id read-back and the grouping both refused does not say the chart is no longer editable", () => {
  it("answers anything but no-config while the new config is on the slide", async () => {
    const slides = [makeSlide("s1"), makeSlide("s2")];
    installHost(slides, [], slides[0]);
    hostSlideSize.cx = 12192000;
    hostSlideSize.cy = 6858000;
    await bootPane();
    const R = await import("../src/render/powerpoint");
    R._resetSlideSizeCache();
    const cfg = JSON.parse(JSON.stringify(sampleConfig("clustered")));
    cfg.title = "Old";
    await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 30, top: 30 });
    const found = (await R.listChartsInDeck()).charts[0];
    const next = JSON.parse(JSON.stringify(cfg));
    next.width = 460;
    next.title = "New";
    faults.refuseIdLeftTopLoads = 2;
    faults.refuseGroups = 100000;
    const r = await R.updateChartInSlide(buildChart(next), found.target, { tagData: JSON.stringify(next) });
    faults.refuseIdLeftTopLoads = 0;
    faults.refuseGroups = 0;
    const titles = (await R.listChartsInDeck()).charts.map((c) => JSON.parse(c.configJson).title);
    expect(titles, "the new config is on the slide").toEqual(["New"]);
    expect(r?.lost, "unknown-shape: click the chart and Edit it").toBe("unknown-shape");
  }, 60000);
});
